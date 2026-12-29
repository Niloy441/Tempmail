import crypto from 'node:crypto';
import dns from 'node:dns/promises';
import net from 'node:net';
import {ImapFlow} from 'imapflow';
import {simpleParser} from 'mailparser';

export type OutlookAuthMode = 'graph' | 'imap';
export type DirectInboxMode = 'graph' | 'oauth2_imap' | 'roundcube';

export interface OutlookAccount {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  refreshToken: string;
  clientId: string;
  clientSecret?: string;
  accessToken: string;
  accessTokenExpiresAt: number;
  mode: OutlookAuthMode | null;
  addedAt: number;
  isAdminManaged?: boolean;
  visibility?: 'owner' | 'all' | 'selected' | 'admin';
}

export interface OutlookPublicAccount {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  mode: OutlookAuthMode | null;
  isAdminManaged?: boolean;
  visibility?: 'owner' | 'all' | 'selected' | 'admin';
}

export interface ParsedEmailDetail {
  id: string;
  from: string;
  subject: string;
  excerpt: string;
  date: string;
  timestamp: number;
  read: boolean;
  recipient: string;
  replyTo: string;
  hasAttachments: boolean;
  contentType: string;
  sanitizedHtml: string;
  plainText: string;
  rawSource: string;
  detectedCodes: string[];
}

export interface OutlookHelpers {
  sanitizeEmailBody: (html: string) => string;
  htmlToPlainText: (html: string) => string;
  extractVerificationCodes: (text: string, subject?: string) => string[];
  buildEmlContent: (detail: {
    from: string;
    to: string;
    subject: string;
    date: string;
    replyTo: string;
    plainText: string;
    htmlBody: string;
  }) => string;
  onTokensUpdated?: (account: OutlookAccount) => void;
}

const MS_TOKEN_ENDPOINTS = [
  'https://login.microsoftonline.com/consumers/oauth2/v2.0/token',
  'https://login.microsoftonline.com/common/oauth2/v2.0/token',
] as const;

const MS_GRAPH_MESSAGES_URL =
  'https://graph.microsoft.com/v1.0/me/messages?$top=20&$select=id,subject,from,toRecipients,receivedDateTime,bodyPreview,isRead,hasAttachments,body&$orderby=receivedDateTime%20desc';

const OUTLOOK_IMAP_HOST = 'outlook.office365.com';
const OUTLOOK_IMAP_PORT = 993;

export const EMAIL_BASIC_RE = /^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/i;
export const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export function toPublicOutlookAccount(acc: OutlookAccount): OutlookPublicAccount {
  return {
    id: acc.id,
    email: acc.email,
    baseUser: acc.baseUser,
    domain: acc.domain,
    mode: acc.mode,
    ...(acc.isAdminManaged !== undefined ? {isAdminManaged: acc.isAdminManaged} : {}),
    ...(acc.visibility ? {visibility: acc.visibility} : {}),
  };
}

export function generateOutlookAliasTag(): string {
  const chars = 'abcdefghijklmnopqrstuvwxyz0123456789';
  let tag = '';
  for (let i = 0; i < 6; i += 1) {
    tag += chars[crypto.randomInt(0, chars.length)];
  }
  return tag;
}

export function makeOutlookMessageId(rawId: string): string {
  return 'ol_' + crypto.createHash('sha1').update(rawId).digest('hex').slice(0, 20);
}

async function requestMicrosoftToken(
  endpoint: string,
  refreshToken: string,
  clientId: string,
  scope?: string,
  clientSecret?: string,
): Promise<{ok: boolean; status: number; accessToken?: string; refreshToken?: string; expiresIn?: number; scope?: string}> {
  const params = new URLSearchParams({
    client_id: clientId,
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
  });
  if (clientSecret && clientSecret.trim()) {
    params.set('client_secret', clientSecret.trim());
  }
  if (scope) {
    params.set('scope', scope);
  }
  const res = await fetch(endpoint, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body: params.toString(),
    signal: AbortSignal.timeout(10000),
  });
  if (!res.ok) {
    return {ok: false, status: res.status};
  }
  const data = (await res.json()) as {
    access_token?: string;
    refresh_token?: string;
    expires_in?: number;
    scope?: string;
  };
  if (!data.access_token) {
    return {ok: false, status: 401};
  }
  return {
    ok: true,
    status: res.status,
    accessToken: data.access_token,
    refreshToken: data.refresh_token,
    expiresIn: typeof data.expires_in === 'number' ? data.expires_in : 3000,
    scope: typeof data.scope === 'string' ? data.scope : '',
  };
}

export async function ensureOutlookAccessToken(
  account: OutlookAccount,
  preferredScope?: 'imap' | 'graph',
): Promise<{accessToken: string; mode: OutlookAuthMode | null}> {
  if (
    !preferredScope &&
    account.accessToken &&
    account.accessTokenExpiresAt > Date.now() + 60_000
  ) {
    return {accessToken: account.accessToken, mode: account.mode};
  }

  const scopeValue =
    preferredScope === 'imap'
      ? 'https://outlook.office.com/IMAP.AccessAsUser.All offline_access'
      : preferredScope === 'graph'
        ? 'https://graph.microsoft.com/Mail.Read offline_access'
        : undefined;

  for (const endpoint of MS_TOKEN_ENDPOINTS) {
    try {
      const result = await requestMicrosoftToken(
        endpoint,
        account.refreshToken,
        account.clientId,
        scopeValue,
        account.clientSecret,
      );
      if (result.ok && result.accessToken) {
        account.accessToken = result.accessToken;
        account.accessTokenExpiresAt = Date.now() + Math.max(60, (result.expiresIn ?? 3000) - 60) * 1000;
        if (result.refreshToken) {
          account.refreshToken = result.refreshToken;
        }
        const scopeStr = (result.scope ?? '').toLowerCase();
        if (scopeStr.includes('mail.read')) {
          account.mode = 'graph';
        } else if (scopeStr.includes('imap.accessasuser.all')) {
          account.mode = 'imap';
        } else if (preferredScope) {
          account.mode = preferredScope;
        }
        return {accessToken: account.accessToken, mode: account.mode};
      }
    } catch {
      // Try next endpoint cleanly without logging secrets
    }
  }

  throw new Error('Outlook OAuth টোকেন যাচাই করা যায়নি। রিফ্রেশ টোকেন বা Client ID সঠিক কি না দেখুন।');
}

async function fetchViaGraph(
  account: OutlookAccount,
  accessToken: string,
  helpers: OutlookHelpers,
): Promise<{ok: boolean; status: number; details: ParsedEmailDetail[]}> {
  const res = await fetch(MS_GRAPH_MESSAGES_URL, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: 'application/json',
    },
    signal: AbortSignal.timeout(12000),
  });
  if (!res.ok) {
    return {ok: false, status: res.status, details: []};
  }
  const data = (await res.json()) as {
    value?: Array<{
      id?: string;
      subject?: string;
      from?: {emailAddress?: {name?: string; address?: string}};
      toRecipients?: Array<{emailAddress?: {address?: string}}>;
      receivedDateTime?: string;
      bodyPreview?: string;
      isRead?: boolean;
      hasAttachments?: boolean;
      body?: {contentType?: string; content?: string};
    }>;
  };
  const items = Array.isArray(data.value) ? data.value : [];
  const details: ParsedEmailDetail[] = items
    .filter((m) => m && typeof m.id === 'string' && m.id.length > 0)
    .map((m) => {
      const id = makeOutlookMessageId(String(m.id));
      const senderName = m.from?.emailAddress?.name?.trim() ?? '';
      const senderAddr = m.from?.emailAddress?.address?.trim() ?? 'unknown@sender';
      const from = senderName ? `${senderName} <${senderAddr}>` : senderAddr;
      const subject = String(m.subject ?? '').trim() || '(বিষয় নেই)';
      const rawContent = String(m.body?.content ?? m.bodyPreview ?? '');
      const isHtml = String(m.body?.contentType ?? '').toLowerCase() === 'html';
      const sanitizedHtml = helpers.sanitizeEmailBody(rawContent);
      const plainText = isHtml ? helpers.htmlToPlainText(rawContent) : rawContent;
      const ts = m.receivedDateTime ? Date.parse(m.receivedDateTime) || Date.now() : Date.now();
      const dateStr = m.receivedDateTime ?? new Date(ts).toUTCString();
      const recipient =
        m.toRecipients?.[0]?.emailAddress?.address?.trim() || account.email;
      return {
        id,
        from,
        subject,
        excerpt: String(m.bodyPreview ?? plainText).replace(/\s+/g, ' ').trim().slice(0, 140),
        date: dateStr,
        timestamp: ts,
        read: Boolean(m.isRead),
        recipient,
        replyTo: '',
        hasAttachments: Boolean(m.hasAttachments),
        contentType: isHtml ? 'html' : 'text',
        sanitizedHtml,
        plainText,
        detectedCodes: helpers.extractVerificationCodes(`${subject}\n${plainText}`, subject),
        rawSource: helpers.buildEmlContent({
          from,
          to: recipient,
          subject,
          date: dateStr,
          replyTo: '',
          plainText,
          htmlBody: sanitizedHtml,
        }),
      };
    })
    .sort((a, b) => b.timestamp - a.timestamp);

  return {ok: true, status: 200, details};
}

async function fetchViaImap(
  account: OutlookAccount,
  accessToken: string,
  helpers: OutlookHelpers,
): Promise<ParsedEmailDetail[]> {
  const client = new ImapFlow({
    host: OUTLOOK_IMAP_HOST,
    port: OUTLOOK_IMAP_PORT,
    secure: true,
    tls: {rejectUnauthorized: true},
    auth: {
      user: account.email,
      accessToken,
    },
    logger: false,
    connectionTimeout: 10000,
    greetingTimeout: 8000,
    socketTimeout: 12000,
  });

  await client.connect();
  const details: ParsedEmailDetail[] = [];

  try {
    const lock = await client.getMailboxLock('INBOX');
    try {
      const mailboxStatus = client.mailbox;
      const total = mailboxStatus && typeof mailboxStatus === 'object' ? mailboxStatus.exists : 0;
      if (!total || total <= 0) return [];
      const startSeq = Math.max(1, total - 19);
      const range = `${startSeq}:${total}`;

      for await (const msg of client.fetch(range, {
        uid: true,
        flags: true,
        internalDate: true,
        source: true,
      })) {
        if (!msg.source) continue;
        const parsed = await simpleParser(msg.source);
        const from = parsed.from?.text || 'unknown@sender';
        const subject = (parsed.subject ?? '').trim() || '(বিষয় নেই)';
        const htmlBody = typeof parsed.html === 'string' ? parsed.html : '';
        const textBody = parsed.text ?? '';
        const rawCandidate = htmlBody || textBody || '';
        const sanitizedHtml = helpers.sanitizeEmailBody(rawCandidate);
        const plainText = textBody || helpers.htmlToPlainText(rawCandidate);
        const dateObj = parsed.date ?? (msg.internalDate instanceof Date ? msg.internalDate : new Date());
        const ts = dateObj.getTime();
        const dateStr = dateObj.toUTCString();
        const toAddr =
          parsed.to && !Array.isArray(parsed.to)
            ? parsed.to.text
            : Array.isArray(parsed.to) && parsed.to[0]
              ? parsed.to[0].text
              : account.email;
        const isRead = msg.flags ? msg.flags.has('\\Seen') : false;
        const rawId = `${account.id}:${msg.uid}:${parsed.messageId ?? ts}`;
        const id = makeOutlookMessageId(rawId);

        details.push({
          id,
          from,
          subject,
          excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
          date: dateStr,
          timestamp: ts,
          read: isRead,
          recipient: toAddr || account.email,
          replyTo: parsed.replyTo?.text ?? '',
          hasAttachments: Array.isArray(parsed.attachments) && parsed.attachments.length > 0,
          contentType: htmlBody ? 'html' : 'text',
          sanitizedHtml,
          plainText,
          detectedCodes: helpers.extractVerificationCodes(`${subject}\n${plainText}`, subject),
          rawSource: msg.source.toString('utf8'),
        });
      }
    } finally {
      lock.release();
    }
  } finally {
    await client.logout().catch(() => undefined);
  }

  return details.sort((a, b) => b.timestamp - a.timestamp);
}

export async function verifyAndSyncOutlookAccount(
  account: OutlookAccount,
  helpers: OutlookHelpers,
): Promise<ParsedEmailDetail[]> {
  // 1. Acquire initial token without overriding originally granted scope
  const initial = await ensureOutlookAccessToken(account, account.mode ?? undefined);

  // 2. If scope indicates Graph or mode is unknown, attempt Microsoft Graph first
  if (initial.mode === 'graph' || initial.mode === null) {
    const graphRes = await fetchViaGraph(account, initial.accessToken, helpers);
    if (graphRes.ok) {
      account.mode = 'graph';
      helpers.onTokensUpdated?.(account);
      return graphRes.details;
    }
  }

  // 3. Fall back to Outlook IMAP XOAUTH2 (for Thunderbird / IMAP.AccessAsUser.All tokens)
  let imapToken = initial.accessToken;
  if (initial.mode !== 'imap') {
    const upgraded = await ensureOutlookAccessToken(account, 'imap').catch(() => null);
    if (upgraded) imapToken = upgraded.accessToken;
  }

  try {
    const details = await fetchViaImap(account, imapToken, helpers);
    account.mode = 'imap';
    helpers.onTokensUpdated?.(account);
    return details;
  } catch {
    throw new Error(
      'Outlook ইনবক্স পড়া যায়নি। টোকেনের মেয়াদ শেষ অথবা IMAP/Graph অনুমতি নেই।',
    );
  }
}

const KNOWN_IMAP_HOSTS: Record<string, {host: string; port: number}> = {
  'outlook.com': {host: 'outlook.office365.com', port: 993},
  'hotmail.com': {host: 'outlook.office365.com', port: 993},
  'live.com': {host: 'outlook.office365.com', port: 993},
  'msn.com': {host: 'outlook.office365.com', port: 993},
  'gmail.com': {host: 'imap.gmail.com', port: 993},
  'googlemail.com': {host: 'imap.gmail.com', port: 993},
  'yahoo.com': {host: 'imap.mail.yahoo.com', port: 993},
  'ymail.com': {host: 'imap.mail.yahoo.com', port: 993},
  'mail.ru': {host: 'imap.mail.ru', port: 993},
  'inbox.ru': {host: 'imap.mail.ru', port: 993},
  'bk.ru': {host: 'imap.mail.ru', port: 993},
  'list.ru': {host: 'imap.mail.ru', port: 993},
  'yandex.ru': {host: 'imap.yandex.com', port: 993},
  'yandex.com': {host: 'imap.yandex.com', port: 993},
  'gmx.com': {host: 'imap.gmx.com', port: 993},
  'gmx.net': {host: 'imap.gmx.net', port: 993},
  'zoho.com': {host: 'imap.zoho.com', port: 993},
  'rambler.ru': {host: 'imap.rambler.ru', port: 993},
  'icloud.com': {host: 'imap.mail.me.com', port: 993},
  'me.com': {host: 'imap.mail.me.com', port: 993},
  'firstmail.ltd': {host: 'imap.firstmail.ltd', port: 993},
};

function isPrivateOrBlockedIp(ip: string): boolean {
  const family = net.isIP(ip);
  if (family === 4) {
    const parts = ip.split('.').map((n) => Number.parseInt(n, 10));
    if (parts.length !== 4 || parts.some((n) => Number.isNaN(n))) return true;
    const [a, b] = parts;
    if (a === 0 || a === 10 || a === 127) return true;
    if (a === 169 && b === 254) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 192 && b === 168) return true;
    if (a === 100 && b >= 64 && b <= 127) return true;
    if (a >= 224) return true;
    return false;
  }
  if (family === 6) {
    const lower = ip.toLowerCase();
    if (lower === '::' || lower === '::1') return true;
    if (lower.startsWith('fc') || lower.startsWith('fd')) return true;
    if (lower.startsWith('fe80') || lower.startsWith('ff')) return true;
    if (lower.startsWith('::ffff:')) {
      return isPrivateOrBlockedIp(lower.slice(7));
    }
    return false;
  }
  return true;
}

async function assertSafePublicImapHost(rawHost: string): Promise<string> {
  const host = rawHost.trim().toLowerCase().replace(/^\[|\]$/g, '');
  if (!host || host.length > 253 || /[\s/\\:@?#]/.test(host)) {
    throw new Error('অবৈধ IMAP সার্ভার ঠিকানা।');
  }
  if (
    host === 'localhost' ||
    host.endsWith('.localhost') ||
    host.endsWith('.local') ||
    host.endsWith('.internal')
  ) {
    throw new Error('লোকাল বা প্রাইভেট IMAP হোস্ট অনুমোদিত নয়।');
  }
  if (net.isIP(host)) {
    if (isPrivateOrBlockedIp(host)) {
      throw new Error('প্রাইভেট বা রিজার্ভড IP ঠিকানা অনুমোদিত নয়।');
    }
    return host;
  }
  const records = await dns.lookup(host, {all: true, verbatim: true}).catch(() => []);
  if (!records.length) {
    throw new Error(`IMAP সার্ভার "${host}" খুঁজে পাওয়া যায়নি।`);
  }
  for (const rec of records) {
    if (isPrivateOrBlockedIp(rec.address)) {
      throw new Error('প্রাইভেট বা রিজার্ভড নেটওয়ার্ক ঠিকানা ব্লক করা হয়েছে।');
    }
  }
  return host;
}

async function fetchViaImapPassword(
  params: {
    email: string;
    password: string;
    host: string;
    port: number;
  },
  helpers: OutlookHelpers,
): Promise<ParsedEmailDetail[]> {
  const safeHost = await assertSafePublicImapHost(params.host);
  const safePort = Number.isInteger(params.port) && params.port >= 1 && params.port <= 65535 ? params.port : 993;
  const secure = safePort === 993 || safePort !== 143;

  const client = new ImapFlow({
    host: safeHost,
    port: safePort,
    secure,
    tls: {rejectUnauthorized: true},
    auth: {
      user: params.email,
      pass: params.password,
    },
    logger: false,
    connectionTimeout: 10000,
    greetingTimeout: 8000,
    socketTimeout: 12000,
  });

  await client.connect();
  const details: ParsedEmailDetail[] = [];

  try {
    const lock = await client.getMailboxLock('INBOX');
    try {
      const mailboxStatus = client.mailbox;
      const total = mailboxStatus && typeof mailboxStatus === 'object' ? mailboxStatus.exists : 0;
      if (!total || total <= 0) return [];
      const startSeq = Math.max(1, total - 19);
      const range = `${startSeq}:${total}`;

      for await (const msg of client.fetch(range, {
        uid: true,
        flags: true,
        internalDate: true,
        source: true,
      })) {
        if (!msg.source) continue;
        const parsed = await simpleParser(msg.source);
        const from = parsed.from?.text || 'unknown@sender';
        const subject = (parsed.subject ?? '').trim() || '(বিষয় নেই)';
        const htmlBody = typeof parsed.html === 'string' ? parsed.html : '';
        const textBody = parsed.text ?? '';
        const rawCandidate = htmlBody || textBody || '';
        const sanitizedHtml = helpers.sanitizeEmailBody(rawCandidate);
        const plainText = textBody || helpers.htmlToPlainText(rawCandidate);
        const dateObj = parsed.date ?? (msg.internalDate instanceof Date ? msg.internalDate : new Date());
        const ts = dateObj.getTime();
        const dateStr = dateObj.toUTCString();
        const toAddr =
          parsed.to && !Array.isArray(parsed.to)
            ? parsed.to.text
            : Array.isArray(parsed.to) && parsed.to[0]
              ? parsed.to[0].text
              : params.email;
        const isRead = msg.flags ? msg.flags.has('\\Seen') : false;
        const rawId = `rc:${params.email}:${msg.uid}:${parsed.messageId ?? ts}`;
        const id = makeOutlookMessageId(rawId);

        details.push({
          id,
          from,
          subject,
          excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
          date: dateStr,
          timestamp: ts,
          read: isRead,
          recipient: toAddr || params.email,
          replyTo: parsed.replyTo?.text ?? '',
          hasAttachments: Array.isArray(parsed.attachments) && parsed.attachments.length > 0,
          contentType: htmlBody ? 'html' : 'text',
          sanitizedHtml,
          plainText,
          detectedCodes: helpers.extractVerificationCodes(`${subject}\n${plainText}`, subject),
          rawSource: msg.source.toString('utf8'),
        });
      }
    } finally {
      lock.release();
    }
  } finally {
    await client.logout().catch(() => undefined);
  }

  return details.sort((a, b) => b.timestamp - a.timestamp);
}

/**
 * Fetches inbox messages on-the-fly for the MailGen-style serial bulk reader.
 * Supports Graph API, OAuth2 IMAP (XOAUTH2), and Roundcube/IMAP password login.
 * Never persists or logs secrets.
 */
export async function fetchInboxDirect(
  params: {
    mode: DirectInboxMode;
    email: string;
    refreshToken?: string;
    clientId?: string;
    clientSecret?: string;
    password?: string;
    host?: string;
    port?: number;
  },
  helpers: OutlookHelpers,
): Promise<{modeUsed: DirectInboxMode; messages: ParsedEmailDetail[]}> {
  const email = params.email.trim().toLowerCase();
  if (!EMAIL_BASIC_RE.test(email)) {
    throw new Error('সঠিক ইমেইল ঠিকানা দিন।');
  }
  const atIdx = email.indexOf('@');
  const baseUser = email.slice(0, atIdx);
  const domain = email.slice(atIdx + 1);

  if (params.mode === 'roundcube') {
    const password = params.password ?? '';
    if (!password) {
      throw new Error('Roundcube/IMAP মোডের জন্য পাসওয়ার্ড দিন।');
    }
    const preset = KNOWN_IMAP_HOSTS[domain];
    const hostCandidates = params.host?.trim()
      ? [{host: params.host.trim(), port: params.port ?? 993}]
      : preset
        ? [preset]
        : [
            {host: `imap.${domain}`, port: 993},
            {host: `mail.${domain}`, port: 993},
          ];

    let lastError = 'Roundcube/IMAP লগইন ব্যর্থ হয়েছে। ইমেইল, পাসওয়ার্ড বা সার্ভার ঠিক আছে কি না দেখুন।';
    for (const candidate of hostCandidates) {
      try {
        const messages = await fetchViaImapPassword(
          {email, password, host: candidate.host, port: candidate.port},
          helpers,
        );
        return {modeUsed: 'roundcube', messages};
      } catch (err) {
        if (err instanceof Error && err.message) {
          lastError = err.message.includes('অনুমোদিত নয়') || err.message.includes('ব্লক')
            ? err.message
            : 'Roundcube/IMAP লগইন ব্যর্থ হয়েছে। ইমেইল, পাসওয়ার্ড বা অ্যাপ পাসওয়ার্ড যাচাই করুন।';
        }
      }
    }
    throw new Error(lastError);
  }

  // Graph API or OAuth2 (IMAP/POP3)
  const refreshToken = (params.refreshToken ?? '').trim();
  const clientId = (params.clientId ?? '').trim();
  const clientSecret = (params.clientSecret ?? '').trim() || undefined;
  if (!refreshToken || refreshToken.length < 20) {
    throw new Error('বৈধ Refresh Token পাওয়া যায়নি।');
  }
  if (!UUID_RE.test(clientId)) {
    throw new Error('বৈধ Client ID (UUID) পাওয়া যায়নি।');
  }

  const tempAccount: OutlookAccount = {
    id: `direct_${crypto.randomBytes(6).toString('hex')}`,
    email,
    baseUser,
    domain,
    refreshToken,
    clientId,
    clientSecret,
    accessToken: '',
    accessTokenExpiresAt: 0,
    mode: params.mode === 'graph' ? 'graph' : 'imap',
    addedAt: Date.now(),
  };

  if (params.mode === 'graph') {
    const tokenRes = await ensureOutlookAccessToken(tempAccount, 'graph').catch(() =>
      ensureOutlookAccessToken(tempAccount),
    );
    const graphRes = await fetchViaGraph(tempAccount, tokenRes.accessToken, helpers);
    if (!graphRes.ok) {
      // Friendly auto-fallback message if token is IMAP-only
      throw new Error(
        `Graph API ইনবক্স পড়া যায়নি (HTTP ${graphRes.status})। টোকেনটি IMAP হলে "OAuth2 (IMAP/POP3)" মোড বেছে নিন।`,
      );
    }
    return {modeUsed: 'graph', messages: graphRes.details};
  }

  // OAuth2 IMAP (XOAUTH2)
  const tokenRes = await ensureOutlookAccessToken(tempAccount, 'imap').catch(() =>
    ensureOutlookAccessToken(tempAccount),
  );
  try {
    const messages = await fetchViaImap(tempAccount, tokenRes.accessToken, helpers);
    return {modeUsed: 'oauth2_imap', messages};
  } catch {
    throw new Error(
      'OAuth2 IMAP ইনবক্স পড়া যায়নি। টোকেনটি Graph API হলে "Graph API" মোড বেছে নিন অথবা টোকেনের মেয়াদ যাচাই করুন।',
    );
  }
}
