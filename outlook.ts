import crypto from 'node:crypto';
import {ImapFlow} from 'imapflow';
import {simpleParser} from 'mailparser';

export type OutlookAuthMode = 'graph' | 'imap';

export interface OutlookAccount {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  refreshToken: string;
  clientId: string;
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
): Promise<{ok: boolean; status: number; accessToken?: string; refreshToken?: string; expiresIn?: number; scope?: string}> {
  const params = new URLSearchParams({
    client_id: clientId,
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
  });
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
