export interface ParsedOutlookEntry {
  email: string;
  refreshToken: string;
  clientId: string;
}

export interface InvalidOutlookLine {
  lineNumber: number;
  preview: string;
  reason: string;
}

export interface OutlookBulkParseResult {
  entries: ParsedOutlookEntry[];
  totalDetected: number;
  duplicateCount: number;
  invalidLines: InvalidOutlookLine[];
}

const EMAIL_TOKEN_RE = /[a-z0-9][a-z0-9._%+-]*@[a-z0-9.-]+\.[a-z]{2,}/i;
const UUID_TOKEN_RE = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i;
const UUID_EXACT_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const EMAIL_EXACT_RE = /^[a-z0-9][a-z0-9._%+-]*@[a-z0-9.-]+\.[a-z]{2,}$/i;

function stripWrappingQuotes(value: string): string {
  return value.trim().replace(/^["'`]+|["'`]+$/g, '').trim();
}

function maskPreview(raw: string): string {
  const emailMatch = raw.match(EMAIL_TOKEN_RE);
  if (emailMatch) return emailMatch[0].toLowerCase();
  const clean = raw.trim().slice(0, 24);
  return clean.length < raw.trim().length ? `${clean}...` : clean;
}

function extractEntryFromObject(obj: Record<string, unknown>): ParsedOutlookEntry | null {
  const entries = Object.entries(obj);
  let email = '';
  let clientId = '';
  let refreshToken = '';

  for (const [k, v] of entries) {
    if (typeof v !== 'string') continue;
    const key = k.toLowerCase().replace(/[^a-z0-9]/g, '');
    const val = stripWrappingQuotes(v);
    if (!val) continue;
    if ((key.includes('email') || key.includes('mail') || key === 'user' || key === 'account') && EMAIL_EXACT_RE.test(val)) {
      email = val.toLowerCase();
    } else if (key.includes('client') && UUID_EXACT_RE.test(val)) {
      clientId = val.toLowerCase();
    } else if ((key.includes('refresh') || key === 'token' || key.includes('oauth')) && val.length >= 20) {
      if (!UUID_EXACT_RE.test(val) && !EMAIL_EXACT_RE.test(val)) {
        refreshToken = val;
      }
    }
  }

  // Fallback: inspect values regardless of key names
  if (!email || !clientId || !refreshToken) {
    const vals = entries
      .map(([, v]) => (typeof v === 'string' ? stripWrappingQuotes(v) : ''))
      .filter(Boolean);
    if (!email) {
      const found = vals.find((v) => EMAIL_EXACT_RE.test(v));
      if (found) email = found.toLowerCase();
    }
    if (!clientId) {
      const found = vals.find((v) => UUID_EXACT_RE.test(v));
      if (found) clientId = found.toLowerCase();
    }
    if (!refreshToken) {
      const tokenCandidates = vals
        .filter((v) => v.length >= 20 && !EMAIL_EXACT_RE.test(v) && !UUID_EXACT_RE.test(v))
        .sort((a, b) => {
          const aMs = a.startsWith('M.') ? 1 : 0;
          const bMs = b.startsWith('M.') ? 1 : 0;
          if (aMs !== bMs) return bMs - aMs;
          return b.length - a.length;
        });
      if (tokenCandidates[0]) refreshToken = tokenCandidates[0];
    }
  }

  if (!email || !clientId || !refreshToken || refreshToken.length < 20) return null;
  return {email, refreshToken, clientId};
}

function tryParseJson(rawText: string): ParsedOutlookEntry[] | null {
  const trimmed = rawText.trim();
  if (!trimmed.startsWith('[') && !trimmed.startsWith('{')) return null;
  try {
    const parsed: unknown = JSON.parse(trimmed);
    const items = Array.isArray(parsed) ? parsed : [parsed];
    const results: ParsedOutlookEntry[] = [];
    for (const item of items) {
      if (item && typeof item === 'object' && !Array.isArray(item)) {
        const entry = extractEntryFromObject(item as Record<string, unknown>);
        if (entry) results.push(entry);
      }
    }
    return results.length > 0 ? results : null;
  } catch {
    return null;
  }
}

function splitLineFlexibly(line: string): string[] {
  // Remove optional leading list numbering like "1. " or "12) "
  const normalized = line
    .trim()
    .replace(/^\d{1,5}[.)]\s+/, '')
    .trim();

  // Split by any common delimiter: |, ----, ---, ::, ;, tab, comma, or colon when not inside M. tokens
  const firstPass = normalized
    .split(/\s*\|\s*|\s*-{3,}\s*|\s*::+\s*|\s*;\s*|\t+|\s*,\s*/)
    .map(stripWrappingQuotes)
    .filter(Boolean);

  if (firstPass.length >= 3) {
    return firstPass;
  }

  // Handle colon-separated lines (email:pass:token:clientId or email:token:clientId)
  if (normalized.includes(':')) {
    const colonParts = normalized
      .split(':')
      .map(stripWrappingQuotes)
      .filter(Boolean);
    if (colonParts.length >= 3) {
      return colonParts;
    }
  }

  // Handle whitespace-separated lines (email pass token clientId)
  const spaceParts = normalized
    .split(/\s+/)
    .map(stripWrappingQuotes)
    .filter(Boolean);
  if (spaceParts.length >= 3) {
    return spaceParts;
  }

  return firstPass;
}

function parseSingleLine(rawLine: string): {entry: ParsedOutlookEntry | null; reason?: string} {
  const cleaned = rawLine.trim();
  if (!cleaned) return {entry: null};

  // Skip obvious CSV/Excel/Google Sheet header rows (even with leading SL/No/# column)
  if (
    !EMAIL_TOKEN_RE.test(cleaned) &&
    !UUID_TOKEN_RE.test(cleaned) &&
    /(email|e-?mail|mail|account|username)/i.test(cleaned) &&
    /(refresh|token|client|app\s*id|password|pass)/i.test(cleaned)
  ) {
    return {entry: null};
  }

  // Smart token extraction from parts first (handles any order & any delimiter, discards passwords)
  const parts = splitLineFlexibly(cleaned);
  let email = '';
  let clientId = '';
  let refreshToken = '';

  const emailPart = parts.find((p) => EMAIL_EXACT_RE.test(p)) ?? '';
  if (emailPart) {
    email = emailPart.toLowerCase();
  } else {
    const match = cleaned.match(EMAIL_TOKEN_RE);
    if (match) email = match[0].toLowerCase();
  }

  const uuidPart = parts.find((p) => UUID_EXACT_RE.test(p)) ?? '';
  if (uuidPart) {
    clientId = uuidPart.toLowerCase();
  } else {
    const match = cleaned.match(UUID_TOKEN_RE);
    if (match) clientId = match[0].toLowerCase();
  }

  // Prefer Microsoft OAuth refresh token pattern (starts with M.), then longest non-email/non-UUID segment
  const tokenCandidates = parts
    .filter((p) => {
      if (p.length < 20 || p.length > 4096) return false;
      if (EMAIL_EXACT_RE.test(p) || UUID_EXACT_RE.test(p)) return false;
      if (/^https?:\/\//i.test(p)) return false;
      return true;
    })
    .sort((a, b) => {
      const aMs = /^M\./i.test(a) ? 1 : 0;
      const bMs = /^M\./i.test(b) ? 1 : 0;
      if (aMs !== bMs) return bMs - aMs;
      const aBase64 = /[._!$-]{1,}/.test(a) && a.length >= 40 ? 1 : 0;
      const bBase64 = /[._!$-]{1,}/.test(b) && b.length >= 40 ? 1 : 0;
      if (aBase64 !== bBase64) return bBase64 - aBase64;
      return b.length - a.length;
    });

  if (tokenCandidates[0]) {
    refreshToken = tokenCandidates[0];
  } else {
    // Fallback regex for lines with mixed delimiters like "email:token client_id"
    const msToken = cleaned.match(/M\.[A-Za-z0-9._!$-]{20,}/);
    if (msToken) refreshToken = msToken[0];
  }

  if (!email) return {entry: null, reason: 'ইমেইল ঠিকানা পাওয়া যায়নি'};
  if (!clientId) return {entry: null, reason: 'Client ID (UUID) পাওয়া যায়নি'};
  if (!refreshToken || refreshToken.length < 20) {
    return {entry: null, reason: 'বৈধ Refresh Token পাওয়া যায়নি'};
  }
  return {entry: {email, refreshToken, clientId}};
}

/**
 * Universal Outlook / Outmail bulk parser.
 * Accepts any common delimiter (|, :, ::, ;, ,, tab, ----, space), any column order,
 * optional password column (stripped immediately in browser), JSON arrays/objects, or CSV files.
 */
export function parseOutlookBulk(rawText: string): OutlookBulkParseResult {
  const deduped = new Map<string, ParsedOutlookEntry>();
  const invalidLines: InvalidOutlookLine[] = [];
  let duplicateCount = 0;
  let totalDetected = 0;

  // 1. Check JSON array/object input first
  const jsonEntries = tryParseJson(rawText);
  if (jsonEntries) {
    for (const entry of jsonEntries) {
      totalDetected += 1;
      if (deduped.has(entry.email)) {
        duplicateCount += 1;
      }
      deduped.set(entry.email, entry);
    }
    return {
      entries: Array.from(deduped.values()),
      totalDetected,
      duplicateCount,
      invalidLines,
    };
  }

  // 2. Check multi-line key-value blocks (e.g. Email: ... \n Refresh Token: ... \n Client ID: ...)
  const lines = rawText.split(/\r?\n/);
  let currentBlock: {email?: string; clientId?: string; refreshToken?: string} = {};
  let sawKeyValue = false;

  const flushBlock = () => {
    if (currentBlock.email && currentBlock.clientId && currentBlock.refreshToken) {
      totalDetected += 1;
      const email = currentBlock.email.toLowerCase();
      if (deduped.has(email)) duplicateCount += 1;
      deduped.set(email, {
        email,
        clientId: currentBlock.clientId.toLowerCase(),
        refreshToken: currentBlock.refreshToken,
      });
    }
    currentBlock = {};
  };

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line) {
      if (sawKeyValue) flushBlock();
      continue;
    }

    // Skip decorative separator lines or comments between blocks/lines
    if (/^[-=*_#]{3,}$/.test(line) || /^(#|\/\/)/.test(line)) {
      if (sawKeyValue) flushBlock();
      continue;
    }

    const kv = line.match(
      /^(email|mail|user|account|e-?mail|refresh[_\s-]*token|oauth[_\s-]*token|token|rt|client[_\s-]*id|app[_\s-]*id|cid)\s*[:=]\s*(.+)$/i,
    );
    if (kv && !line.includes('|') && !line.includes('----')) {
      sawKeyValue = true;
      const key = kv[1].toLowerCase().replace(/[^a-z]/g, '');
      const val = stripWrappingQuotes(kv[2]);
      if ((key.includes('email') || key.includes('mail') || key === 'user' || key === 'account') && EMAIL_EXACT_RE.test(val)) {
        if (currentBlock.email) flushBlock();
        currentBlock.email = val;
      } else if ((key.includes('client') || key === 'appid' || key === 'cid') && UUID_EXACT_RE.test(val)) {
        currentBlock.clientId = val;
      } else if ((key.includes('token') || key === 'rt') && val.length >= 20) {
        currentBlock.refreshToken = val;
      }
      continue;
    }

    // Ignore non-essential metadata lines (e.g. Password:, Pass:, Recovery:, 2FA:, Note:) inside KV blocks
    if (
      sawKeyValue &&
      !line.includes('|') &&
      !line.includes('----') &&
      /^(password|pass|pwd|secret|recovery[_\s-]*(?:email|mail)?|phone|2fa|totp|otp|note|notes|status|proxy|name|created[_\s-]*at?|updated[_\s-]*at?|id)\s*[:=]\s*/i.test(line)
    ) {
      continue;
    }

    if (sawKeyValue) flushBlock();
    const {entry, reason} = parseSingleLine(line);
    if (entry) {
      totalDetected += 1;
      if (deduped.has(entry.email)) duplicateCount += 1;
      deduped.set(entry.email, entry);
    } else if (reason) {
      invalidLines.push({
        lineNumber: i + 1,
        preview: maskPreview(line),
        reason,
      });
    }
  }
  if (sawKeyValue) flushBlock();

  return {
    entries: Array.from(deduped.values()),
    totalDetected,
    duplicateCount,
    invalidLines,
  };
}

export const OUTLOOK_UPLOAD_ACCEPT =
  '.txt,.csv,.tsv,.json,.xlsx,.xls,.xlsm,.ods,text/plain,text/csv,text/tab-separated-values,application/json,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,application/vnd.oasis.opendocument.spreadsheet';

const SPREADSHEET_EXT_RE = /\.(xlsx|xls|xlsm|ods)$/i;

/**
 * Reads all sheets from an Excel / Google Sheet export (.xlsx, .xls, .xlsm, .ods)
 * into tab-separated lines in the browser without executing formulas or sending the file to the server.
 */
export async function extractTextFromSpreadsheetBuffer(
  buffer: ArrayBuffer | Uint8Array,
  options?: {separator?: string; skipHeader?: boolean},
): Promise<string> {
  const separator = options?.separator ?? '\t';
  const skipHeader = options?.skipHeader ?? false;
  const XLSX = await import('xlsx');
  const data = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const workbook = XLSX.read(data, {
    type: 'array',
    cellDates: false,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    raw: false,
  });

  const lines: string[] = [];
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const rows = XLSX.utils.sheet_to_json<Array<unknown>>(sheet, {
      header: 1,
      raw: false,
      defval: '',
      blankrows: false,
    });
    for (const row of rows) {
      if (!Array.isArray(row)) continue;
      const cells = row
        .map((cell) =>
          String(cell ?? '')
            .replace(/[\r\n\t]+/g, ' ')
            .trim(),
        )
        .filter(Boolean);
      if (cells.length === 0) continue;
      const joined = cells.join(separator);
      if (
        skipHeader &&
        !EMAIL_TOKEN_RE.test(joined) &&
        !UUID_TOKEN_RE.test(joined) &&
        /(email|e-?mail|mail|account|username)/i.test(joined) &&
        /(refresh|token|client|secret|pass|pwd|host|imap)/i.test(joined)
      ) {
        continue;
      }
      lines.push(joined);
    }
  }
  return lines.join('\n');
}

export async function readOutlookUploadFile(
  file: File,
  options?: {separator?: string; skipHeader?: boolean},
): Promise<string> {
  if (SPREADSHEET_EXT_RE.test(file.name)) {
    const buffer = await file.arrayBuffer();
    return extractTextFromSpreadsheetBuffer(buffer, options);
  }
  const text = await file.text();
  if (!options?.separator || options.separator === '\t') {
    return text;
  }
  // For CSV/TSV/TXT uploads in Get Inbox mode, convert each non-empty row into clean line-by-line pipe format
  const ext = file.name.toLowerCase();
  const isDelimitedSheet = /\.(csv|tsv)$/i.test(ext);
  if (!isDelimitedSheet) return text;

  const out: string[] = [];
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line) continue;
    const parts = line
      .split(ext.endsWith('.tsv') ? /\t+/ : /,(?=(?:[^"]*"[^"]*")*[^"]*$)/)
      .map(stripWrappingQuotes)
      .filter(Boolean);
    if (parts.length === 0) continue;
    const joined = parts.join(options.separator);
    if (
      options.skipHeader &&
      !EMAIL_TOKEN_RE.test(joined) &&
      !UUID_TOKEN_RE.test(joined) &&
      /(email|e-?mail|mail|account|username)/i.test(joined) &&
      /(refresh|token|client|secret|pass|pwd|host|imap)/i.test(joined)
    ) {
      continue;
    }
    out.push(joined);
  }
  return out.join('\n');
}

export function normalizeLinesToPipeFormat(rawText: string): string {
  const out: string[] = [];
  for (const rawLine of rawText.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || /^[-=*_#]{3,}$/.test(line)) continue;
    const parts = splitLineFlexibly(line);
    if (parts.length === 0) continue;
    if (
      !EMAIL_TOKEN_RE.test(line) &&
      !UUID_TOKEN_RE.test(line) &&
      /(email|e-?mail|mail|account|username)/i.test(line) &&
      /(refresh|token|client|secret|pass|pwd|host|imap)/i.test(line)
    ) {
      continue;
    }
    out.push(parts.join('|'));
  }
  return out.join('\n');
}

export type GetInboxAccountItem =
  | {
      kind: 'oauth';
      email: string;
      refreshToken: string;
      clientId: string;
      clientSecret?: string;
    }
  | {
      kind: 'roundcube';
      email: string;
      password: string;
      host?: string;
      port?: number;
    };

export interface GetInboxBulkParseResult {
  items: GetInboxAccountItem[];
  invalidLines: InvalidOutlookLine[];
  duplicateCount: number;
}

/**
 * Parses MailGen-style bulk inbox lines for Graph API, OAuth2 (IMAP/POP3), or Roundcube.
 * Supports:
 * - email|refresh_token|client_id|client_secret
 * - email|refresh_token|client_id
 * - email|password|refresh_token|client_id (drops password in OAuth mode)
 * - email|password (or email|password|host|port) in Roundcube mode
 * - Any delimiter (|, :, ::, ;, ,, tab, ----, space), JSON arrays/objects, or Excel/Google Sheet exports.
 */
export function parseGetInboxBulk(
  rawText: string,
  mode: 'graph' | 'oauth2_imap' | 'roundcube',
): GetInboxBulkParseResult {
  const deduped = new Map<string, GetInboxAccountItem>();
  const invalidLines: InvalidOutlookLine[] = [];
  let duplicateCount = 0;

  if (mode === 'roundcube') {
    const lines = rawText.split(/\r?\n/);
    for (let i = 0; i < lines.length; i += 1) {
      const line = lines[i].trim();
      if (!line || /^[-=*_#]{3,}$/.test(line) || /^(#|\/\/)/.test(line)) continue;
      if (
        !EMAIL_TOKEN_RE.test(line) &&
        /(email|mail|user|account)/i.test(line) &&
        /(pass|pwd|host|imap)/i.test(line)
      ) {
        continue;
      }
      const cleaned = line.replace(/^\d{1,5}[.)]\s+/, '').trim();
      let parts = cleaned
        .split(/\s*\|\s*|\s*-{3,}\s*|\s*::+\s*|\s*;\s*|\t+|\s*,\s*/)
        .map(stripWrappingQuotes)
        .filter(Boolean);
      if (parts.length < 2 && cleaned.includes(':')) {
        parts = cleaned.split(':').map(stripWrappingQuotes).filter(Boolean);
      }
      if (parts.length < 2) {
        parts = cleaned.split(/\s+/).map(stripWrappingQuotes).filter(Boolean);
      }
      const emailIdx = parts.findIndex((p) => EMAIL_EXACT_RE.test(p));
      const email = emailIdx >= 0 ? parts[emailIdx].toLowerCase() : '';
      const rest = parts.filter((_, idx) => idx !== emailIdx);
      const password = rest[0] ?? '';
      const host = rest[1] && !/^\d+$/.test(rest[1]) ? rest[1] : undefined;
      const portRaw = rest[2] ?? (rest[1] && /^\d+$/.test(rest[1]) ? rest[1] : '');
      const portNum = portRaw ? Number.parseInt(portRaw, 10) : undefined;
      const port = portNum && portNum >= 1 && portNum <= 65535 ? portNum : undefined;

      if (!email || !password) {
        invalidLines.push({
          lineNumber: i + 1,
          preview: maskPreview(line),
          reason: !email ? 'ইমেইল ঠিকানা পাওয়া যায়নি' : 'পাসওয়ার্ড পাওয়া যায়নি',
        });
        continue;
      }
      if (deduped.has(email)) duplicateCount += 1;
      deduped.set(email, {kind: 'roundcube', email, password, host, port});
    }
    return {items: Array.from(deduped.values()), invalidLines, duplicateCount};
  }

  // OAuth modes (Graph API / OAuth2 IMAP) — supports optional 4th column client_secret
  const lines = rawText.split(/\r?\n/);
  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i].trim();
    if (!line || /^[-=*_#]{3,}$/.test(line) || /^(#|\/\/)/.test(line)) continue;
    if (
      !EMAIL_TOKEN_RE.test(line) &&
      !UUID_TOKEN_RE.test(line) &&
      /(email|e-?mail|mail|account|username)/i.test(line) &&
      /(refresh|token|client|secret|pass)/i.test(line)
    ) {
      continue;
    }

    const parts = splitLineFlexibly(line);
    const emailIdx = parts.findIndex((p) => EMAIL_EXACT_RE.test(p));
    const uuidIdx = parts.findIndex((p) => UUID_EXACT_RE.test(p));
    const email =
      emailIdx >= 0
        ? parts[emailIdx].toLowerCase()
        : (line.match(EMAIL_TOKEN_RE)?.[0]?.toLowerCase() ?? '');
    const clientId =
      uuidIdx >= 0
        ? parts[uuidIdx].toLowerCase()
        : (line.match(UUID_TOKEN_RE)?.[0]?.toLowerCase() ?? '');

    // Identify refresh token (prefer M.* or longest non-email/non-UUID part >= 20 chars)
    let tokenIdx = -1;
    let bestScore = -1;
    for (let p = 0; p < parts.length; p += 1) {
      if (p === emailIdx || p === uuidIdx) continue;
      const val = parts[p];
      if (val.length < 20 || val.length > 4096 || /^https?:\/\//i.test(val)) continue;
      const score = (/^M\./i.test(val) ? 10000 : 0) + val.length;
      if (score > bestScore) {
        bestScore = score;
        tokenIdx = p;
      }
    }
    const refreshToken =
      tokenIdx >= 0
        ? parts[tokenIdx]
        : (line.match(/M\.[A-Za-z0-9._!$-]{20,}/)?.[0] ?? '');

    // In MailGen format `email|refresh_token|client_id|client_secret`, a column AFTER client_id is client_secret
    let clientSecret: string | undefined;
    if (uuidIdx >= 0 && parts.length > uuidIdx + 1) {
      const candidate = parts[uuidIdx + 1];
      if (
        uuidIdx + 1 !== emailIdx &&
        uuidIdx + 1 !== tokenIdx &&
        candidate &&
        candidate.length >= 6 &&
        candidate.length <= 512
      ) {
        clientSecret = candidate;
      }
    }

    if (!email || !clientId || !refreshToken || refreshToken.length < 20) {
      invalidLines.push({
        lineNumber: i + 1,
        preview: maskPreview(line),
        reason: !email
          ? 'ইমেইল ঠিকানা পাওয়া যায়নি'
          : !clientId
            ? 'Client ID (UUID) পাওয়া যায়নি'
            : 'বৈধ Refresh Token পাওয়া যায়নি',
      });
      continue;
    }

    if (deduped.has(email)) duplicateCount += 1;
    deduped.set(email, {
      kind: 'oauth',
      email,
      refreshToken,
      clientId,
      ...(clientSecret ? {clientSecret} : {}),
    });
  }

  // Fallback to universal JSON/KV parser if no line items matched
  if (deduped.size === 0 && (rawText.trim().startsWith('[') || rawText.trim().startsWith('{') || /refresh[_\s-]*token\s*[:=]/i.test(rawText))) {
    const universal = parseOutlookBulk(rawText);
    return {
      items: universal.entries.map((e) => ({
        kind: 'oauth',
        email: e.email,
        refreshToken: e.refreshToken,
        clientId: e.clientId,
      })),
      invalidLines: universal.invalidLines,
      duplicateCount: universal.duplicateCount,
    };
  }

  return {items: Array.from(deduped.values()), invalidLines, duplicateCount};
}
