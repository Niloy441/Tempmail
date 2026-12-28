import crypto from 'node:crypto';
import {ImapFlow} from 'imapflow';
import {simpleParser} from 'mailparser';
import type {OutlookHelpers, ParsedEmailDetail} from './outlook.ts';

export type GmailAuthMode = 'rest' | 'imap';

export interface GmailAccount {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  refreshToken: string;
  clientId: string;
  clientSecret: string;
  accessToken: string;
  accessTokenExpiresAt: number;
  mode: GmailAuthMode | null;
  addedAt: number;
}

export interface GmailPublicAccount {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  mode: GmailAuthMode | null;
}

const GOOGLE_TOKEN_ENDPOINT = 'https://oauth2.googleapis.com/token';
const GMAIL_REST_BASE = 'https://gmail.googleapis.com/gmail/v1/users/me';
const GMAIL_IMAP_HOST = 'imap.gmail.com';
const GMAIL_IMAP_PORT = 993;

export function toPublicGmailAccount(acc: GmailAccount): GmailPublicAccount {
  return {
    id: acc.id,
    email: acc.email,
    baseUser: acc.baseUser,
    domain: acc.domain,
    mode: acc.mode,
  };
}

export function makeGmailMessageId(rawId: string): string {
  return 'gm_' + crypto.createHash('sha1').update(rawId).digest('hex').slice(0, 20);
}

export async function ensureGmailAccessToken(account: GmailAccount): Promise<{
  accessToken: string;
  mode: GmailAuthMode | null;
}> {
  if (account.accessToken && account.accessTokenExpiresAt > Date.now() + 60_000) {
    return {accessToken: account.accessToken, mode: account.mode};
  }

  const params = new URLSearchParams({
    client_id: account.clientId,
    grant_type: 'refresh_token',
    refresh_token: account.refreshToken,
  });
  if (account.clientSecret) {
    params.set('client_secret', account.clientSecret);
  }

  const res = await fetch(GOOGLE_TOKEN_ENDPOINT, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Accept: 'application/json',
    },
    body: params.toString(),
    signal: AbortSignal.timeout(10000),
  });

  if (!res.ok) {
    throw new Error('Gmail OAuth টোকেন যাচাই করা যায়নি। Refresh Token, Client ID বা Client Secret সঠিক কি না দেখুন।');
  }

  const data = (await res.json()) as {
    access_token?: string;
    expires_in?: number;
    scope?: string;
  };
  if (!data.access_token) {
    throw new Error('Gmail OAuth থেকে access token পাওয়া যায়নি।');
  }

  account.accessToken = data.access_token;
  account.accessTokenExpiresAt =
    Date.now() + Math.max(60, (typeof data.expires_in === 'number' ? data.expires_in : 3000) - 60) * 1000;

  const scopeStr = String(data.scope ?? '').toLowerCase();
  if (scopeStr.includes('gmail.readonly') || scopeStr.includes('mail.google.com')) {
    account.mode = scopeStr.includes('gmail.readonly') ? 'rest' : account.mode;
  }

  return {accessToken: account.accessToken, mode: account.mode};
}

function decodeBase64Url(input: string): string {
  const normalized = input.replace(/-/g, '+').replace(/_/g, '/');
  return Buffer.from(normalized, 'base64').toString('utf8');
}

interface GmailPayloadPart {
  mimeType?: string;
  body?: {data?: string};
  parts?: GmailPayloadPart[];
}

function extractGmailBodies(payload: GmailPayloadPart | undefined): {html: string; text: string} {
  let html = '';
  let text = '';
  const walk = (part: GmailPayloadPart | undefined) => {
    if (!part) return;
    if (part.mimeType === 'text/html' && part.body?.data && !html) {
      html = decodeBase64Url(part.body.data);
    } else if (part.mimeType === 'text/plain' && part.body?.data && !text) {
      text = decodeBase64Url(part.body.data);
    }
    if (Array.isArray(part.parts)) {
      for (const child of part.parts) walk(child);
    }
  };
  walk(payload);
  return {html, text};
}

async function fetchViaGmailRest(
  account: GmailAccount,
  accessToken: string,
  helpers: OutlookHelpers,
): Promise<{ok: boolean; details: ParsedEmailDetail[]}> {
  const listRes = await fetch(`${GMAIL_REST_BASE}/messages?maxResults=20`, {
    headers: {Authorization: `Bearer ${accessToken}`, Accept: 'application/json'},
    signal: AbortSignal.timeout(10000),
  });
  if (!listRes.ok) {
    return {ok: false, details: []};
  }
  const listData = (await listRes.json()) as {
    messages?: Array<{id?: string}>;
  };
  const ids = (listData.messages ?? [])
    .map((m) => String(m.id ?? '').trim())
    .filter(Boolean)
    .slice(0, 15);

  const fetched = await Promise.all(
    ids.map(async (msgId) => {
      const res = await fetch(
        `${GMAIL_REST_BASE}/messages/${encodeURIComponent(msgId)}?format=full`,
        {
          headers: {Authorization: `Bearer ${accessToken}`, Accept: 'application/json'},
          signal: AbortSignal.timeout(10000),
        },
      );
      if (!res.ok) return null;
      return (await res.json()) as {
        id?: string;
        snippet?: string;
        internalDate?: string;
        labelIds?: string[];
        payload?: GmailPayloadPart & {
          headers?: Array<{name?: string; value?: string}>;
        };
      };
    }),
  );

  const details: ParsedEmailDetail[] = [];
  for (const m of fetched) {
    if (!m || !m.id) continue;
    const headers = m.payload?.headers ?? [];
    const header = (name: string) =>
      headers.find((h) => (h.name ?? '').toLowerCase() === name.toLowerCase())?.value ?? '';
    const from = header('From') || 'unknown@sender';
    const to = header('To') || account.email;
    const replyTo = header('Reply-To') || '';
    const subject = header('Subject').trim() || '(বিষয় নেই)';
    const dateStr = header('Date') || new Date(Number(m.internalDate ?? Date.now())).toUTCString();
    const ts = Number(m.internalDate ?? Date.parse(dateStr)) || Date.now();
    const bodies = extractGmailBodies(m.payload);
    const rawCandidate = bodies.html || bodies.text || m.snippet || '';
    const sanitizedHtml = helpers.sanitizeEmailBody(rawCandidate);
    const plainText = bodies.text || helpers.htmlToPlainText(rawCandidate);
    const isUnread = Array.isArray(m.labelIds) && m.labelIds.includes('UNREAD');

    details.push({
      id: makeGmailMessageId(`${account.id}:${m.id}`),
      from,
      subject,
      excerpt: String(m.snippet ?? plainText).replace(/\s+/g, ' ').trim().slice(0, 140),
      date: dateStr,
      timestamp: ts,
      read: !isUnread,
      recipient: to,
      replyTo,
      hasAttachments: false,
      contentType: bodies.html ? 'html' : 'text',
      sanitizedHtml,
      plainText,
      detectedCodes: helpers.extractVerificationCodes(`${subject}\n${plainText}`, subject),
      rawSource: helpers.buildEmlContent({
        from,
        to,
        subject,
        date: dateStr,
        replyTo,
        plainText,
        htmlBody: sanitizedHtml,
      }),
    });
  }

  return {ok: true, details: details.sort((a, b) => b.timestamp - a.timestamp)};
}

async function fetchViaGmailImap(
  account: GmailAccount,
  accessToken: string,
  helpers: OutlookHelpers,
): Promise<ParsedEmailDetail[]> {
  const client = new ImapFlow({
    host: GMAIL_IMAP_HOST,
    port: GMAIL_IMAP_PORT,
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
        const dateObj =
          parsed.date ?? (msg.internalDate instanceof Date ? msg.internalDate : new Date());
        const ts = dateObj.getTime();
        const dateStr = dateObj.toUTCString();
        const toAddr =
          parsed.to && !Array.isArray(parsed.to)
            ? parsed.to.text
            : Array.isArray(parsed.to) && parsed.to[0]
              ? parsed.to[0].text
              : account.email;
        const isRead = msg.flags ? msg.flags.has('\\Seen') : false;

        details.push({
          id: makeGmailMessageId(`${account.id}:${msg.uid}:${parsed.messageId ?? ts}`),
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

export async function verifyAndSyncGmailAccount(
  account: GmailAccount,
  helpers: OutlookHelpers,
): Promise<ParsedEmailDetail[]> {
  const {accessToken, mode} = await ensureGmailAccessToken(account);

  if (mode === 'rest' || mode === null) {
    const restRes = await fetchViaGmailRest(account, accessToken, helpers);
    if (restRes.ok) {
      account.mode = 'rest';
      return restRes.details;
    }
  }

  try {
    const details = await fetchViaGmailImap(account, accessToken, helpers);
    account.mode = 'imap';
    return details;
  } catch {
    throw new Error(
      'Gmail ইনবক্স পড়া যায়নি। টোকেনে gmail.readonly বা IMAP (mail.google.com) অনুমতি আছে কি না দেখুন।',
    );
  }
}
