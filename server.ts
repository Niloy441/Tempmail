import 'dotenv/config';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import express from 'express';
import type {NextFunction, Request, Response} from 'express';
import sanitizeHtml from 'sanitize-html';
import {createServer as createViteServer} from 'vite';
import {simpleParser} from 'mailparser';
import {
  EMAIL_BASIC_RE,
  UUID_RE,
  fetchInboxDirect,
  generateOutlookAliasTag,
  toPublicOutlookAccount,
  verifyAndSyncOutlookAccount,
  type DirectInboxMode,
  type OutlookAccount,
} from './outlook.ts';
import {
  autoProvisionCloudflareDomain,
  buildCloudflareWorkerCode,
  detectHostPlatform,
  syncEnvToHostPlatform,
  verifyCloudflareToken,
} from './cloudflareApi.ts';
import {detectVpnOrProxy} from './vpnDetect.ts';
import {
  toPublicGmailAccount,
  verifyAndSyncGmailAccount,
  type GmailAccount,
} from './gmail.ts';
import {
  adoptGuestOutlookAccountsForUser,
  adoptGuestSubdomainsForUser,
  countActiveCloudflareMessages,
  countActiveCloudflareSubdomainsForViewer,
  countAllActiveCloudflareSubdomains,
  countCustomDomains,
  countDisabledUsers,
  countDomainsOwnedByUser,
  countSavedOutlookAccounts,
  countUsers,
  createActivationKey,
  createCloudflareSubdomain,
  createCustomDomain,
  createUser,
  createUserSession,
  db,
  decryptSecret,
  deleteActivationKeyById,
  deleteAllSessionsForUser,
  deleteCloudflareMessage,
  deleteCloudflareSubdomainById,
  deleteCustomDomain,
  deleteOutlookAccountById,
  deleteUser,
  deleteUserSessionByToken,
  findActivationKeyById,
  findCloudflareMessage,
  findCloudflareSubdomainById,
  findCloudflareSubdomainByName,
  findCustomDomainById,
  findCustomDomainByName,
  findOutlookAccountById,
  findUserById,
  findUserBySessionToken,
  findUserByUsername,
  deleteSetting,
  getBooleanSetting,
  getDisabledPublicDomains,
  getEncryptedSetting,
  getIntSetting,
  getLatestRedemptionForClient,
  getLatestRedemptionForUser,
  getOnlineUserIds,
  getSetting,
  hashPassword,
  isTimestampActivated,
  listAllActivationKeys,
  listAllCloudflareSubdomainsForAdmin,
  listAllCustomDomains,
  listAllOutlookAccountsForAdmin,
  listAllUsers,
  listCloudflareMessages,
  listCloudflareSubdomainsForViewer,
  listDomainsForUser,
  listGlobalEnabledDomains,
  listRecentActivationRedemptions,
  listVisibleOutlookAccountsForViewer,
  makeOutlookRecordId,
  purgeExpiredCloudflareMessages,
  purgeExpiredCloudflareSubdomains,
  purgeExpiredUserSessions,
  redeemActivationKey,
  rotateCustomDomainSecret,
  saveCloudflareMessage,
  saveOutlookAccount,
  setActivationKeyStatus,
  setCustomDomainEnabled,
  setDisabledPublicDomains,
  setEncryptedSetting,
  setOutlookAssignedUsers,
  setOutlookVisibility,
  setSetting,
  setUserActivatedUntil,
  setUserActivationRequired,
  setUserDisabled,
  updateCustomDomainCfMeta,
  updateOutlookAccountTokens,
  verifyPassword,
  verifySecretSafe,
  banUserPermanently,
  checkLoginCooldown,
  clearMultiAccountStrikes,
  countBannedUsers,
  countMultiAccountStrikes,
  countUnresolvedSecurityAlerts,
  createSecurityAlert,
  deleteSecurityAlert,
  findExistingUserByIpOrDevice,
  isIpOrDeviceLocked,
  listIpLocks,
  listRecentMultiAccountStrikes,
  listSecurityAlerts,
  lockIpAddress,
  recordFailedLoginAttempt,
  recordMultiAccountStrike,
  resetLoginCooldown,
  resolveSecurityAlert,
  setUserSignupMeta,
  unbanUserAndUnlockIp,
  unlockIpAddress,
  updateUserLastSeenNetwork,
  type CloudflareSubdomainRow,
  type CustomDomainRow,
  type OutlookAccountRow,
  type UserRow,
} from './db.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number.parseInt(process.env.PORT ?? '3000', 10) || 3000;
const IS_PRODUCTION = process.env.NODE_ENV === 'production';

const SESSION_TTL_MS = 60 * 60 * 1000; // Strict 1-hour auto-expiry & deletion
const POLL_INTERVAL_MS = 4000; // Live upstream sync while SSE is connected
const HEARTBEAT_INTERVAL_MS = 20000;
const DOMAIN_CACHE_TTL_MS = 15 * 60 * 1000;
const UPSTREAM_TIMEOUT_MS = 9000;

// Hardcoded allowlisted upstream API endpoints (prevents SSRF)
const TEMP_MAIL_IO_BASE = 'https://api.internal.temp-mail.io/api/v3';
const INBOXES_BASE = 'https://inboxes.com/api/v2';
const TEMPMAIL_PLUS_BASE = 'https://tempmail.plus/api';
const GUERRILLA_BASE = 'https://api.guerrillamail.com/ajax.php';
const MAILDROP_BASE = 'https://api.maildrop.cc/graphql';
const TEMPMAIL_LOL_BASE = 'https://api.tempmail.lol/v2';
const TEMPMAIL_LOL_API_KEY = (process.env.TEMPMAIL_LOL_API_KEY ?? '').trim();

type ProviderId =
  | 'tempmail_lol'
  | 'tempmail_io'
  | 'inboxes'
  | 'tempmail_plus'
  | 'guerrilla'
  | 'maildrop'
  | 'outlook'
  | 'gmail'
  | 'cloudflare';

interface DomainOption {
  domain: string;
  label: string;
  provider: string;
  providerId: ProviderId;
  tier: 'fresh' | 'standard' | 'classic';
  blocklistHits: number;
  blocklistTotal: number;
  flaggedBy: string[];
}

interface EmailSummary {
  id: string;
  from: string;
  subject: string;
  excerpt: string;
  date: string;
  timestamp: number;
  read: boolean;
  recipient: string;
  hasAttachments: boolean;
  contentType: string;
  detectedCodes?: string[];
}

interface EmailDetail extends EmailSummary {
  replyTo: string;
  sanitizedHtml: string;
  plainText: string;
  rawSource: string;
  detectedCodes: string[];
}

interface InboxSession {
  token: string;
  providerId: ProviderId;
  emailUser: string;
  domain: string;
  upstreamToken: string; // temp-mail.io delete token or guerrilla sid_token
  alias: string;
  createdAt: number;
  expiresAt: number;
  messages: EmailSummary[];
  detailCache: Map<string, EmailDetail>;
  knownIds: Set<string>;
  readIds: Set<string>;
  clients: Set<Response>;
  pollTimer: ReturnType<typeof setInterval> | null;
  heartbeatTimer: ReturnType<typeof setInterval> | null;
  syncing: boolean;
  outlookAccounts: Map<string, OutlookAccount>;
  activeOutlookId: string | null;
  lastOutlookPollAt: number;
  gmailAccounts: Map<string, GmailAccount>;
  activeGmailId: string | null;
  lastGmailPollAt: number;
}

const DOMAIN_HOSTNAME_RE = /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,24}$/i;
const RESERVED_CUSTOM_DOMAINS = new Set([
  'gmail.com',
  'googlemail.com',
  'outlook.com',
  'hotmail.com',
  'live.com',
  'msn.com',
  'yahoo.com',
  'icloud.com',
]);
const CF_MESSAGE_TTL_MS = 24 * 60 * 60 * 1000;
const AUTH_SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const ADMIN_SESSION_TTL_MS = 12 * 60 * 60 * 1000;
const ENV_ADMIN_PASSWORD = (process.env.ADMIN_PASSWORD ?? '').trim();

function getAppFeatures() {
  return {
    allowSignup: getBooleanSetting('allow_signup', true),
    enablePublicDomains: getBooleanSetting('enable_public_domains', true),
    enableGmailOAuth: getBooleanSetting('enable_gmail_oauth', true),
    enableOutlookOAuth: getBooleanSetting('enable_outlook_oauth', true),
    enableCloudflareUserDomains: getBooleanSetting('enable_cloudflare_user_domains', true),
    enableCloudflareWebhook: getBooleanSetting('enable_cloudflare_webhook', true),
    enableCustomAddress: getBooleanSetting('enable_custom_address', true),
    enableActivationKeys: getBooleanSetting('enable_activation_keys', false),
    requireActivationGlobally: getBooleanSetting('require_activation_globally', false),
    maintenanceMode: getBooleanSetting('maintenance_mode', false),
    requireLoginGate: getBooleanSetting('require_login_gate', true),
    enforceSingleAccount: getBooleanSetting('enforce_single_account', true),
    blockVpnProxy: getBooleanSetting('block_vpn_proxy', false),
  };
}

function maskSecretValue(secret: string): string {
  const s = secret.trim();
  if (!s) return '';
  if (s.length <= 8) return '••••••••';
  return `${s.slice(0, 4)}••••${s.slice(-4)}`;
}

function resolveCloudflareConfig(): {
  apiToken: string;
  accountId: string;
  webhookSecret: string;
  source: 'env' | 'vault' | 'none';
  maskedToken: string;
} {
  const envToken = (process.env.CLOUDFLARE_API_TOKEN ?? '').trim();
  const vaultToken = getEncryptedSetting('cf_api_token_enc');
  const apiToken = envToken || vaultToken;
  const envAccountId = (process.env.CLOUDFLARE_ACCOUNT_ID ?? '').trim();
  const vaultAccountId = getSetting('cf_account_id', '').trim();
  const accountId = envAccountId || vaultAccountId;
  const envWebhookSecret = (process.env.CLOUDFLARE_WEBHOOK_SECRET ?? '').trim();
  const vaultWebhookSecret = getEncryptedSetting('cf_webhook_secret_enc');
  const webhookSecret = envWebhookSecret || vaultWebhookSecret;
  const source: 'env' | 'vault' | 'none' = envToken ? 'env' : vaultToken ? 'vault' : 'none';
  return {
    apiToken,
    accountId,
    webhookSecret,
    source,
    maskedToken: maskSecretValue(apiToken),
  };
}

async function persistCloudflareCredentials(
  apiToken: string,
  accountId: string,
  webhookSecret: string,
) {
  const cleanToken = apiToken.trim();
  const cleanAccountId = accountId.trim();
  const cleanSecret = webhookSecret.trim() || crypto.randomBytes(24).toString('hex');

  setEncryptedSetting('cf_api_token_enc', cleanToken);
  if (cleanAccountId) {
    setSetting('cf_account_id', cleanAccountId);
  }
  setEncryptedSetting('cf_webhook_secret_enc', cleanSecret);

  const varsToSync: Record<string, string> = {
    CLOUDFLARE_API_TOKEN: cleanToken,
    CLOUDFLARE_WEBHOOK_SECRET: cleanSecret,
  };
  if (cleanAccountId) {
    varsToSync.CLOUDFLARE_ACCOUNT_ID = cleanAccountId;
  }

  const syncResult = await syncEnvToHostPlatform(varsToSync);
  setSetting('cf_last_sync_platform', syncResult.platform);
  setSetting('cf_last_sync_at', String(Date.now()));
  return syncResult;
}

const USERNAME_PATTERN = /^[a-z0-9][a-z0-9._-]{2,31}$/i;
const MESSAGE_ID_PATTERN = /^[0-9a-zA-Z._-]{1,128}$/;

// Verified baseline domain catalogs (augmented live from upstream APIs every 15m)
const FALLBACK_TEMPMAIL_IO_DOMAINS = [
  'ripelane.com',
  'tanpony.com',
  'olipii.com',
  'bwmyga.com',
  'ruutukf.com',
  'gmeenramy.com',
  'ooynib.com',
];

const FALLBACK_INBOXES_DOMAINS = [
  'replyloop.com',
  'vomoto.com',
  'dropjar.com',
  'givmail.com',
  'inboxbear.com',
  'chapsmail.com',
  'clowmail.com',
  'blondmail.com',
  'fivermail.com',
  'getairmail.com',
  'getmule.com',
  'gimpmail.com',
  'guysmail.com',
  'temptami.com',
  'tupmail.com',
  'robot-mail.com',
  'getnada.com',
];

const TEMPMAIL_PLUS_DOMAINS = [
  'any.pink',
  'fextemp.com',
  'fexpost.com',
  'fexbox.org',
  'rover.info',
  'merepost.com',
  'chitthi.in',
  'mailbox.in.ua',
  'mailto.plus',
];

const GUERRILLA_DOMAINS = [
  'sharklasers.com',
  'pokemail.net',
  'spam4.me',
  'guerrillamail.org',
  'guerrillamail.net',
  'guerrillamail.biz',
  'guerrillamail.de',
  'guerrillamailblock.com',
];

const MAILDROP_DOMAINS = ['maildrop.cc'];

// Real public open-source disposable-email blocklists (checked & cached every 6 hours)
const BLOCKLIST_SOURCES: ReadonlyArray<{name: string; url: string; format: 'lines' | 'json'}> = [
  {
    name: 'disposable-email-domains',
    url: 'https://raw.githubusercontent.com/disposable-email-domains/disposable-email-domains/main/disposable_email_blocklist.conf',
    format: 'lines',
  },
  {
    name: 'mailchecker',
    url: 'https://raw.githubusercontent.com/FGRibreau/mailchecker/master/list.txt',
    format: 'lines',
  },
  {
    name: 'ivolo/disposable',
    url: 'https://raw.githubusercontent.com/ivolo/disposable-email-domains/master/index.json',
    format: 'json',
  },
];
const BLOCKLIST_CACHE_TTL_MS = 6 * 60 * 60 * 1000;

let cachedBlocklists: Array<{name: string; set: Set<string>}> = [];
let blocklistsFetchedAt = 0;

async function getBlocklists(): Promise<Array<{name: string; set: Set<string>}>> {
  if (
    cachedBlocklists.length > 0 &&
    Date.now() - blocklistsFetchedAt < BLOCKLIST_CACHE_TTL_MS
  ) {
    return cachedBlocklists;
  }
  blocklistsFetchedAt = Date.now();
  const loaded: Array<{name: string; set: Set<string>}> = [];
  const results = await Promise.allSettled(
    BLOCKLIST_SOURCES.map(async (src) => {
      const res = await fetch(src.url, {
        headers: {'User-Agent': 'BartaDrop/2.0'},
        signal: AbortSignal.timeout(8000),
      });
      if (!res.ok) return null;
      const text = await res.text();
      if (src.format === 'json') {
        const arr = JSON.parse(text) as string[];
        return {name: src.name, set: new Set(arr.map((x) => String(x).toLowerCase().trim()))};
      }
      const lines = text
        .split(/\r?\n/)
        .map((line) => line.toLowerCase().trim())
        .filter(Boolean);
      return {name: src.name, set: new Set(lines)};
    }),
  );
  for (const r of results) {
    if (r.status === 'fulfilled' && r.value) {
      loaded.push(r.value);
    }
  }
  if (loaded.length > 0) {
    cachedBlocklists = loaded;
  }
  return cachedBlocklists;
}

function evaluateDomainReputation(
  domain: string,
  lists: Array<{name: string; set: Set<string>}>,
): {blocklistHits: number; blocklistTotal: number; flaggedBy: string[]; tier: DomainOption['tier']} {
  const flaggedBy: string[] = [];
  for (const list of lists) {
    if (list.set.has(domain)) flaggedBy.push(list.name);
  }
  const blocklistTotal = lists.length;
  const blocklistHits = flaggedBy.length;
  const tier: DomainOption['tier'] =
    blocklistTotal === 0
      ? 'standard'
      : blocklistHits <= 1
        ? 'fresh'
        : blocklistHits === 2
          ? 'standard'
          : 'classic';
  return {blocklistHits, blocklistTotal, flaggedBy, tier};
}

let cachedDomains: DomainOption[] = [];
let domainMap = new Map<string, DomainOption>();
let domainsFetchedAt = 0;

function buildCatalog(
  tempMailIoList: string[],
  inboxesList: string[],
  lists: Array<{name: string; set: Set<string>}>,
): DomainOption[] {
  const seen = new Set<string>();
  const result: DomainOption[] = [];

  const push = (domain: string, providerId: ProviderId, provider: string) => {
    const clean = domain.trim().toLowerCase();
    if (!clean || !/^[a-z0-9.-]+\.[a-z]{2,}$/.test(clean) || seen.has(clean)) return;
    seen.add(clean);
    const rep = evaluateDomainReputation(clean, lists);
    result.push({
      domain: clean,
      label: clean,
      provider,
      providerId,
      tier: rep.tier,
      blocklistHits: rep.blocklistHits,
      blocklistTotal: rep.blocklistTotal,
      flaggedBy: rep.flaggedBy,
    });
  };

  for (const d of TEMPMAIL_PLUS_DOMAINS) push(d, 'tempmail_plus', 'Direct Relay C');
  // temp-mail.io currently returns HTTP 400 ("Email not found") on /messages polling,
  // so only live verified end-to-end working providers are included in the catalog.
  void tempMailIoList;
  for (const d of inboxesList) push(d, 'inboxes', 'Clean Relay B');
  for (const d of GUERRILLA_DOMAINS) push(d, 'guerrilla', 'Classic Relay D');
  for (const d of MAILDROP_DOMAINS) push(d, 'maildrop', 'Open Relay E');

  // Sort honestly: fewest blocklist hits first
  result.sort((a, b) => a.blocklistHits - b.blocklistHits || a.domain.localeCompare(b.domain));

  // Keep only the freshest (least-flagged: <= 1/3 blocklists) live verified domains
  if (lists.length > 0) {
    const freshOnly = result.filter((d) => d.blocklistHits <= 1);
    if (freshOnly.length > 0) return freshOnly;
    const minHits = result[0]?.blocklistHits ?? 0;
    return result.filter((d) => d.blocklistHits === minHits);
  }
  const verifiedFreshNames = new Set(['any.pink', 'fextemp.com']);
  const staticFresh = result.filter((d) => verifiedFreshNames.has(d.domain));
  return staticFresh.length > 0 ? staticFresh : result.slice(0, 2);
}

function initializeStaticCatalog(): void {
  cachedDomains = buildCatalog(FALLBACK_TEMPMAIL_IO_DOMAINS, FALLBACK_INBOXES_DOMAINS, []);
  domainMap = new Map(cachedDomains.map((d) => [d.domain, d]));
}
initializeStaticCatalog();

async function getDomainCatalog(): Promise<DomainOption[]> {
  if (
    Date.now() - domainsFetchedAt < DOMAIN_CACHE_TTL_MS &&
    cachedDomains.length > 0 &&
    cachedBlocklists.length > 0
  ) {
    return cachedDomains;
  }
  domainsFetchedAt = Date.now();

  const tmio = FALLBACK_TEMPMAIL_IO_DOMAINS;
  let inbx = FALLBACK_INBOXES_DOMAINS;

  const [inbxRes, lists] = await Promise.all([
    fetch(`${INBOXES_BASE}/domain`, {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(6000),
    })
      .then((r) => (r.ok ? r.json() : null))
      .catch(() => null),
    getBlocklists(),
  ]);

  if (inbxRes) {
    const raw = (inbxRes as {domains?: Array<{qdn?: string}>}).domains;
    if (Array.isArray(raw)) {
      const filtered = raw
        .filter((item) => item && typeof item.qdn === 'string')
        .map((item) => String(item.qdn));
      if (filtered.length > 0) inbx = filtered;
    }
  }

  cachedDomains = buildCatalog(tmio, inbx, lists);
  domainMap = new Map(cachedDomains.map((d) => [d.domain, d]));
  return cachedDomains;
}

function pickFreshDomain(catalog: DomainOption[], avoidDomain?: string): DomainOption {
  const minHits = catalog.reduce((min, d) => Math.min(min, d.blocklistHits), Infinity);
  const leastFlagged = catalog.filter(
    (d) => d.blocklistHits === minHits && d.domain !== avoidDomain,
  );
  const pool =
    leastFlagged.length > 0
      ? leastFlagged
      : catalog.filter((d) => d.domain !== avoidDomain);
  return pool[crypto.randomInt(0, pool.length)] ?? catalog[0];
}

function generateRealisticUsername(): string {
  const prefixes = [
    'arjun', 'rafi', 'tanvir', 'sadia', 'nabila', 'farhan', 'tahmid', 'mehedi',
    'ishrak', 'samira', 'alvi', 'zarin', 'hasib', 'mahin', 'riaz', 'shuvo',
    'alex', 'maya', 'liam', 'nora', 'omar', 'elena', 'kiran', 'devon',
  ];
  const base = prefixes[crypto.randomInt(0, prefixes.length)];
  const suffix = crypto.randomInt(104, 9899);
  return `${base}${suffix}`;
}

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#0*39;|&apos;/gi, "'")
    .replace(/&nbsp;/gi, ' ')
    .replace(/&#(\d+);/g, (_match, dec: string) => {
      const code = Number.parseInt(dec, 10);
      return Number.isFinite(code) && code >= 32 && code <= 1114111
        ? String.fromCodePoint(code)
        : '';
    })
    .replace(/&#x([0-9a-f]+);/gi, (_match, hex: string) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) && code >= 32 && code <= 1114111
        ? String.fromCodePoint(code)
        : '';
    });
}

function htmlToPlainText(html: string): string {
  const withBreaks = html
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|tr|h[1-6]|pre|blockquote)>/gi, '\n')
    .replace(/<[^>]+>/g, '');
  return decodeHtmlEntities(withBreaks)
    .replace(/\r\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function sanitizeEmailBody(rawHtml: string): string {
  const hasHtmlTags = /<[a-z][\s\S]*>/i.test(rawHtml);
  const candidate = hasHtmlTags
    ? rawHtml
    : `<pre style="white-space:pre-wrap;font-family:inherit;margin:0;">${rawHtml
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')}</pre>`;

  return sanitizeHtml(candidate, {
    allowedTags: [
      'a', 'b', 'blockquote', 'br', 'code', 'div', 'em',
      'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'hr', 'i', 'img',
      'li', 'ol', 'p', 'pre', 's', 'small', 'span', 'strong',
      'sub', 'sup', 'table', 'tbody', 'td', 'tfoot', 'th', 'thead',
      'tr', 'u', 'ul',
    ],
    allowedAttributes: {
      a: ['href', 'title', 'target', 'rel'],
      img: ['src', 'alt', 'width', 'height'],
      td: ['colspan', 'rowspan', 'align', 'valign'],
      th: ['colspan', 'rowspan', 'align', 'valign'],
      '*': ['style'],
    },
    allowedSchemes: ['http', 'https', 'mailto'],
    allowedSchemesByTag: {
      img: ['http', 'https'],
      a: ['http', 'https', 'mailto'],
    },
    allowProtocolRelative: false,
    disallowedTagsMode: 'discard',
    allowedStyles: {
      '*': {
        color: [/^#[0-9a-f]{3,8}$/i, /^rgb\(/i, /^[a-z]+$/i],
        'background-color': [/^#[0-9a-f]{3,8}$/i, /^rgb\(/i, /^[a-z]+$/i],
        'text-align': [/^(left|right|center|justify)$/i],
        'font-size': [/^\d+(?:\.\d+)?(?:px|em|rem|%)$/i],
        'font-weight': [/^(normal|bold|bolder|lighter|[1-9]00)$/i],
        'font-style': [/^(normal|italic)$/i],
        'font-family': [/^[^;<>()]+$/],
        'line-height': [/^\d+(?:\.\d+)?(?:px|em|rem|%)?$/i],
        padding: [/^[0-9.\s]+(?:px|em|rem|%)*$/i],
        margin: [/^[0-9.\sauto-]+(?:px|em|rem|%)*$/i],
        'border-collapse': [/^(collapse|separate)$/i],
        'white-space': [/^(pre|pre-wrap|normal|nowrap)$/i],
        'max-width': [/^\d+(?:\.\d+)?(?:px|em|rem|%)$/i],
      },
    },
    transformTags: {
      a: (tagName, attribs) => {
        const href = (attribs.href ?? '').trim();
        const isSafe = /^(https?:|mailto:)/i.test(href);
        const safeAttribs: Record<string, string> = isSafe
          ? {
              href,
              target: '_blank',
              rel: 'noopener noreferrer nofollow',
              ...(attribs.title ? {title: attribs.title} : {}),
            }
          : {};
        return {tagName, attribs: safeAttribs};
      },
    },
  });
}

function extractVerificationCodes(text: string, subject = ''): string[] {
  const candidates = new Set<string>();
  const addCode = (raw: string | undefined) => {
    if (!raw) return;
    const normalized = raw.replace(/[\s-]+/g, '').trim();
    if (!/^[0-9]{4,8}$/.test(normalized)) return;
    if (/^(19|20)\d{2}$/.test(normalized)) return;
    candidates.add(normalized);
  };

  // 1. Keyword before code (supports G-123456 and 123-456)
  const prefixPattern =
    /(?:code|otp|pin|passcode|verification|verify|token|security|auth|login|কোড|পিন|ওটিপি|ভেরিফিকেশন)[^0-9]{0,28}\b(?:G-)?([0-9]{3}[\s-][0-9]{3}|[0-9]{4,8})\b/gi;
  let match: RegExpExecArray | null = prefixPattern.exec(text);
  while (match !== null) {
    addCode(match[1]);
    match = prefixPattern.exec(text);
  }

  // 2. Code before keyword or action verb ("482910 is your verification code", "Enter 482910 to verify")
  const suffixPattern =
    /\b(?:G-)?([0-9]{3}[\s-][0-9]{3}|[0-9]{4,8})\b[^.\n]{0,24}(?:is your|আপনার|to verify|to confirm|to sign in|to log ?in|verification|code|otp|কোড|ওটিপি)/gi;
  match = suffixPattern.exec(text);
  while (match !== null) {
    addCode(match[1]);
    match = suffixPattern.exec(text);
  }

  // 3. Google-style "G-123456" anywhere
  const googleCodePattern = /\bG-([0-9]{6})\b/g;
  match = googleCodePattern.exec(text);
  while (match !== null) {
    addCode(match[1]);
    match = googleCodePattern.exec(text);
  }

  // 4. Fallback: standalone 4-8 digit OTP directly in subject line
  if (candidates.size === 0 && subject) {
    const subjectDigits = /\b([0-9]{4,8})\b/g;
    match = subjectDigits.exec(subject);
    while (match !== null) {
      addCode(match[1]);
      match = subjectDigits.exec(subject);
    }
  }

  return Array.from(candidates).slice(0, 3);
}

function buildEmlContent(detail: {
  from: string;
  to: string;
  subject: string;
  date: string;
  replyTo: string;
  plainText: string;
  htmlBody: string;
}): string {
  const boundary = `b_${crypto.randomBytes(8).toString('hex')}`;
  return [
    `From: ${detail.from}`,
    `To: ${detail.to}`,
    detail.replyTo ? `Reply-To: ${detail.replyTo}` : null,
    `Subject: ${detail.subject}`,
    `Date: ${detail.date}`,
    'MIME-Version: 1.0',
    `Content-Type: multipart/alternative; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    'Content-Type: text/plain; charset="UTF-8"',
    '',
    detail.plainText,
    '',
    `--${boundary}`,
    'Content-Type: text/html; charset="UTF-8"',
    '',
    detail.htmlBody,
    '',
    `--${boundary}--`,
  ]
    .filter((line): line is string => line !== null)
    .join('\r\n');
}

function buildEmailAddress(user: string, domain: string): string {
  return `${user}@${domain}`;
}

function parseTimestampMs(raw: unknown, fallback: number): number {
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 0) {
    return raw < 10_000_000_000 ? raw * 1000 : raw;
  }
  if (typeof raw === 'string' && raw.trim().length > 0) {
    const num = Number(raw);
    if (Number.isFinite(num) && num > 0) {
      return num < 10_000_000_000 ? num * 1000 : num;
    }
    const parsed = Date.parse(raw);
    if (Number.isFinite(parsed) && parsed > 0) return parsed;
  }
  return fallback;
}

// -----------------------------------------------------------------------------
// Provider Adapters (All Real Live Disposable Mail Infrastructure)
// -----------------------------------------------------------------------------

async function provisionUpstreamMailbox(
  providerId: ProviderId,
  desiredUser: string,
  domain: string,
): Promise<{emailUser: string; domain: string; upstreamToken: string; alias: string}> {
  if (providerId === 'tempmail_lol') {
    if (!TEMPMAIL_LOL_API_KEY) {
      throw new Error('TEMPMAIL_LOL_API_KEY not configured');
    }
    const payload: Record<string, string> = {};
    if (desiredUser) payload.prefix = desiredUser;
    if (domain && domain !== 'auto') payload.domain = domain;
    const res = await fetch(`${TEMPMAIL_LOL_BASE}/inbox/create`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${TEMPMAIL_LOL_API_KEY}`,
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) {
      throw new Error(`TempMail.lol create failed (${res.status})`);
    }
    const data = (await res.json()) as {address?: string; token?: string};
    if (!data.address || !data.token) {
      throw new Error('TempMail.lol missing address or token');
    }
    const [u, d] = data.address.split('@');
    return {
      emailUser: u || desiredUser,
      domain: d || domain,
      upstreamToken: data.token,
      alias: '',
    };
  }

  if (providerId === 'tempmail_io') {
    const res = await fetch(`${TEMP_MAIL_IO_BASE}/email/new`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify({name: desiredUser, domain}),
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) {
      throw new Error(`temp-mail.io create failed (${res.status})`);
    }
    const data = (await res.json()) as {email?: string; token?: string};
    if (!data.email) throw new Error('temp-mail.io missing email');
    const [u, d] = data.email.split('@');
    return {
      emailUser: u || desiredUser,
      domain: d || domain,
      upstreamToken: data.token ?? '',
      alias: '',
    };
  }

  if (providerId === 'inboxes' || providerId === 'tempmail_plus' || providerId === 'maildrop') {
    // Public catch-all disposable mailboxes: ready immediately for exact username@domain
    return {emailUser: desiredUser, domain, upstreamToken: '', alias: ''};
  }

  // Guerrilla Mail fallback
  const createUrl = new URL(GUERRILLA_BASE);
  createUrl.searchParams.set('f', 'get_email_address');
  createUrl.searchParams.set('lang', 'en');
  createUrl.searchParams.set('agent', 'BartaDrop/2.0');
  const res = await fetch(createUrl.toString(), {
    headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
    signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
  });
  if (!res.ok) throw new Error(`guerrilla create failed (${res.status})`);
  const created = (await res.json()) as {
    sid_token?: string;
    email_addr?: string;
    alias?: string;
  };
  let sidToken = created.sid_token ?? '';
  let alias = created.alias ?? '';
  let finalUser = (created.email_addr ?? desiredUser).split('@')[0] || desiredUser;

  if (sidToken && desiredUser) {
    const setUrl = new URL(GUERRILLA_BASE);
    setUrl.searchParams.set('f', 'set_email_user');
    setUrl.searchParams.set('email_user', desiredUser);
    setUrl.searchParams.set('lang', 'en');
    setUrl.searchParams.set('sid_token', sidToken);
    const setRes = await fetch(setUrl.toString(), {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    }).catch(() => null);
    if (setRes && setRes.ok) {
      const updated = (await setRes.json()) as {
        sid_token?: string;
        email_addr?: string;
        alias?: string;
      };
      if (updated.sid_token) sidToken = updated.sid_token;
      if (updated.alias) alias = updated.alias;
      if (updated.email_addr) finalUser = updated.email_addr.split('@')[0] || desiredUser;
    }
  }
  return {emailUser: finalUser, domain, upstreamToken: sidToken, alias};
}

async function fetchUpstreamMessages(session: InboxSession): Promise<EmailSummary[]> {
  const email = buildEmailAddress(session.emailUser, session.domain);

  if (session.providerId === 'cloudflare') {
    const rows = listCloudflareMessages(email);
    return rows.map((r) => {
      let codes: string[] = [];
      try {
        const parsed = JSON.parse(r.detected_codes_json);
        if (Array.isArray(parsed)) codes = parsed.map(String);
      } catch {
        codes = [];
      }
      return {
        id: r.id,
        from: r.from_addr,
        subject: r.subject,
        excerpt: r.excerpt,
        date: new Date(r.received_at).toUTCString(),
        timestamp: r.received_at,
        read: session.readIds.has(r.id),
        recipient: r.recipient,
        hasAttachments: false,
        contentType: 'html',
        detectedCodes: codes,
      };
    });
  }

  if (session.providerId === 'gmail') {
    const acc = session.activeGmailId ? session.gmailAccounts.get(session.activeGmailId) : null;
    if (!acc) return [];
    const details = await verifyAndSyncGmailAccount(acc, {
      sanitizeEmailBody,
      htmlToPlainText,
      extractVerificationCodes,
      buildEmlContent,
    });
    session.detailCache.clear();
    for (const d of details) {
      session.detailCache.set(d.id, d);
    }
    return details
      .map(({rawSource: _r, sanitizedHtml: _h, plainText: _p, replyTo: _rt, ...summary}) => ({
        ...summary,
        read: summary.read || session.readIds.has(summary.id),
      }))
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  if (session.providerId === 'outlook') {
    const acc = session.activeOutlookId ? session.outlookAccounts.get(session.activeOutlookId) : null;
    if (!acc) return [];
    const details = await verifyAndSyncOutlookAccount(acc, {
      sanitizeEmailBody,
      htmlToPlainText,
      extractVerificationCodes,
      buildEmlContent,
      onTokensUpdated: (updated) => {
        updateOutlookAccountTokens(
          updated.id,
          updated.refreshToken,
          updated.accessToken,
          updated.accessTokenExpiresAt,
          updated.mode,
        );
      },
    });
    session.detailCache.clear();
    for (const d of details) {
      session.detailCache.set(d.id, d);
    }
    return details
      .map(({rawSource: _r, sanitizedHtml: _h, plainText: _p, replyTo: _rt, ...summary}) => ({
        ...summary,
        read: summary.read || session.readIds.has(summary.id),
      }))
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  if (session.providerId === 'tempmail_lol') {
    if (!TEMPMAIL_LOL_API_KEY || !session.upstreamToken) {
      return session.messages;
    }
    const url = new URL(`${TEMPMAIL_LOL_BASE}/inbox`);
    url.searchParams.set('token', session.upstreamToken);
    const res = await fetch(url.toString(), {
      headers: {
        Authorization: `Bearer ${TEMPMAIL_LOL_API_KEY}`,
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) throw new Error(`TempMail.lol inbox failed (${res.status})`);
    const data = (await res.json()) as {
      emails?: Array<{
        from?: string;
        to?: string;
        subject?: string;
        body?: string;
        html?: string;
        date?: number | string;
      }>;
    };
    // TempMail.lol v2 consumes fetched emails on read, so cache them cleanly in server session memory
    const incomingList = Array.isArray(data.emails) ? data.emails : [];
    for (const m of incomingList) {
      const ts = parseTimestampMs(m.date, Date.now());
      const from = decodeHtmlEntities(String(m.from ?? 'unknown@sender'));
      const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
      const rawHtml = m.html || m.body || '';
      const plainText = m.body || htmlToPlainText(rawHtml);
      const id = crypto
        .createHash('sha1')
        .update(`${from}|${subject}|${ts}|${plainText.slice(0, 80)}`)
        .digest('hex')
        .slice(0, 20);
      if (session.detailCache.has(id)) continue;
      const sanitizedHtml = sanitizeEmailBody(rawHtml);
      const detail: EmailDetail = {
        id,
        from,
        subject,
        excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
        date: new Date(ts).toUTCString(),
        timestamp: ts,
        read: false,
        recipient: String(m.to ?? email),
        replyTo: '',
        hasAttachments: false,
        contentType: m.html ? 'html' : 'text',
        sanitizedHtml,
        plainText,
        detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
        rawSource: buildEmlContent({
          from,
          to: email,
          subject,
          date: new Date(ts).toUTCString(),
          replyTo: '',
          plainText,
          htmlBody: sanitizedHtml,
        }),
      };
      session.detailCache.set(id, detail);
    }
    return Array.from(session.detailCache.values())
      .map(({rawSource: _r, sanitizedHtml: _h, plainText: _p, replyTo: _rt, ...summary}) => ({
        ...summary,
        read: session.readIds.has(summary.id),
      }))
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  if (session.providerId === 'tempmail_io') {
    const res = await fetch(
      `${TEMP_MAIL_IO_BASE}/email/${encodeURIComponent(email)}/messages`,
      {
        headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
        signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
      },
    );
    if (!res.ok) throw new Error(`temp-mail.io list failed (${res.status})`);
    const raw = (await res.json()) as Array<{
      id?: string;
      from?: string;
      subject?: string;
      body_text?: string;
      body_html?: string;
      created_at?: string;
      attachments?: unknown[];
    }>;
    if (!Array.isArray(raw)) return [];
    return raw
      .filter((m) => m && m.id)
      .map((m) => {
        const id = String(m.id);
        const textPreview = (m.body_text || htmlToPlainText(m.body_html || ''))
          .replace(/\s+/g, ' ')
          .trim()
          .slice(0, 140);
        const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
        const ts = parseTimestampMs(m.created_at, session.createdAt);
        return {
          id,
          from: decodeHtmlEntities(String(m.from ?? 'unknown@sender')),
          subject,
          excerpt: textPreview,
          date: m.created_at ?? '',
          timestamp: ts,
          read: session.readIds.has(id),
          recipient: email,
          hasAttachments: Array.isArray(m.attachments) && m.attachments.length > 0,
          contentType: m.body_html ? 'html' : 'text',
          detectedCodes: extractVerificationCodes(`${subject}\n${textPreview}`, subject),
        };
      })
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  if (session.providerId === 'inboxes') {
    const res = await fetch(`${INBOXES_BASE}/inbox/${encodeURIComponent(email)}`, {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) throw new Error(`inboxes list failed (${res.status})`);
    const data = (await res.json()) as {
      msgs?: Array<{
        uid?: string;
        f?: string;
        s?: string;
        r?: string;
        fe?: string;
      }>;
    };
    const list = Array.isArray(data.msgs) ? data.msgs : [];
    return list
      .filter((m) => m && m.uid)
      .map((m) => {
        const id = String(m.uid);
        const subject = decodeHtmlEntities(String(m.s || '')).trim() || '(বিষয় নেই)';
        return {
          id,
          from: decodeHtmlEntities(String(m.f || m.fe || 'unknown@sender')),
          subject,
          excerpt: decodeHtmlEntities(String(m.r || '')),
          date: String(m.r || ''),
          timestamp: session.createdAt,
          read: session.readIds.has(id),
          recipient: email,
          hasAttachments: false,
          contentType: 'html',
          detectedCodes: extractVerificationCodes(subject, subject),
        };
      });
  }

  if (session.providerId === 'tempmail_plus') {
    const url = new URL(`${TEMPMAIL_PLUS_BASE}/mails`);
    url.searchParams.set('email', email);
    url.searchParams.set('limit', '25');
    const res = await fetch(url.toString(), {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) throw new Error(`tempmail.plus list failed (${res.status})`);
    const data = (await res.json()) as {
      mail_list?: Array<{
        mail_id?: string | number;
        from_mail?: string;
        from_name?: string;
        subject?: string;
        time?: string;
        is_new?: boolean;
        attachment_count?: number;
      }>;
    };
    const list = Array.isArray(data.mail_list) ? data.mail_list : [];
    return list
      .filter((m) => m && m.mail_id !== undefined)
      .map((m) => {
        const id = String(m.mail_id);
        const from = m.from_name
          ? `${m.from_name} <${m.from_mail ?? ''}>`
          : String(m.from_mail ?? 'unknown@sender');
        const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
        const ts = parseTimestampMs(m.time, session.createdAt);
        return {
          id,
          from: decodeHtmlEntities(from),
          subject,
          excerpt: '',
          date: String(m.time ?? ''),
          timestamp: ts,
          read: m.is_new === false || session.readIds.has(id),
          recipient: email,
          hasAttachments: Number(m.attachment_count ?? 0) > 0,
          contentType: 'html',
          detectedCodes: extractVerificationCodes(subject, subject),
        };
      })
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  if (session.providerId === 'maildrop') {
    const res = await fetch(MAILDROP_BASE, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify({
        query: 'query($mailbox: String!) { inbox(mailbox: $mailbox) { id headerfrom subject date } }',
        variables: {mailbox: session.emailUser},
      }),
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) throw new Error(`maildrop list failed (${res.status})`);
    const payload = (await res.json()) as {
      data?: {
        inbox?: Array<{
          id?: string;
          headerfrom?: string;
          subject?: string;
          date?: string;
        }>;
      };
    };
    const list = Array.isArray(payload.data?.inbox) ? payload.data!.inbox! : [];
    return list
      .filter((m) => m && m.id)
      .map((m) => {
        const id = String(m.id);
        const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
        const ts = parseTimestampMs(m.date, session.createdAt);
        return {
          id,
          from: decodeHtmlEntities(String(m.headerfrom ?? 'unknown@sender')),
          subject,
          excerpt: '',
          date: String(m.date ?? ''),
          timestamp: ts,
          read: session.readIds.has(id),
          recipient: email,
          hasAttachments: false,
          contentType: 'html',
          detectedCodes: extractVerificationCodes(subject, subject),
        };
      })
      .sort((a, b) => b.timestamp - a.timestamp);
  }

  // Guerrilla Mail
  const url = new URL(GUERRILLA_BASE);
  url.searchParams.set('f', 'get_email_list');
  url.searchParams.set('offset', '0');
  url.searchParams.set('sid_token', session.upstreamToken);
  const res = await fetch(url.toString(), {
    headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
    signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
  });
  if (!res.ok) throw new Error(`guerrilla list failed (${res.status})`);
  const data = (await res.json()) as {
    sid_token?: string;
    list?: Array<{
      mail_id?: string | number;
      mail_from?: string;
      mail_subject?: string;
      mail_excerpt?: string;
      mail_date?: string;
      mail_timestamp?: string | number;
      mail_read?: string | number;
      att?: string | number;
      content_type?: string;
    }>;
  };
  if (data.sid_token) session.upstreamToken = data.sid_token;
  const rawList = Array.isArray(data.list) ? data.list : [];
  return rawList
    .filter((m) => m && m.mail_id !== undefined)
    .map((m) => {
      const id = String(m.mail_id);
      const subject = decodeHtmlEntities(String(m.mail_subject ?? '')).trim() || '(বিষয় নেই)';
      const excerpt = decodeHtmlEntities(String(m.mail_excerpt ?? '')).replace(/\s+/g, ' ').trim();
      return {
        id,
        from: decodeHtmlEntities(String(m.mail_from ?? 'unknown@sender')),
        subject,
        excerpt,
        date: String(m.mail_date ?? ''),
        timestamp: parseTimestampMs(m.mail_timestamp, session.createdAt),
        read: Number(m.mail_read ?? 0) === 1 || session.readIds.has(id),
        recipient: email,
        hasAttachments: Number(m.att ?? 0) > 0,
        contentType: String(m.content_type ?? 'text'),
        detectedCodes: extractVerificationCodes(`${subject}\n${excerpt}`, subject),
      };
    })
    .sort((a, b) => b.timestamp - a.timestamp || Number(b.id) - Number(a.id));
}

async function fetchUpstreamMessageDetail(
  session: InboxSession,
  messageId: string,
): Promise<EmailDetail | null> {
  const cached = session.detailCache.get(messageId);
  if (cached) {
    return {...cached, read: true};
  }
  const email = buildEmailAddress(session.emailUser, session.domain);

  if (session.providerId === 'cloudflare') {
    const row = findCloudflareMessage(messageId, email);
    if (!row) return null;
    let codes: string[] = [];
    try {
      const parsed = JSON.parse(row.detected_codes_json);
      if (Array.isArray(parsed)) codes = parsed.map(String);
    } catch {
      codes = [];
    }
    return {
      id: row.id,
      from: row.from_addr,
      subject: row.subject,
      excerpt: row.excerpt,
      date: new Date(row.received_at).toUTCString(),
      timestamp: row.received_at,
      read: true,
      recipient: row.recipient,
      replyTo: '',
      hasAttachments: false,
      contentType: 'html',
      sanitizedHtml: row.sanitized_html,
      plainText: row.plain_text,
      rawSource: row.raw_source,
      detectedCodes: codes,
    };
  }

  if (
    session.providerId === 'tempmail_lol' ||
    session.providerId === 'outlook' ||
    session.providerId === 'gmail'
  ) {
    return null;
  }

  if (session.providerId === 'maildrop') {
    const res = await fetch(MAILDROP_BASE, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify({
        query:
          'query($mailbox: String!, $id: String!) { message(mailbox: $mailbox, id: $id) { id headerfrom mailfrom rcptto subject date data html } }',
        variables: {mailbox: session.emailUser, id: messageId},
      }),
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) return null;
    const payload = (await res.json()) as {
      data?: {
        message?: {
          id?: string;
          headerfrom?: string;
          mailfrom?: string;
          rcptto?: string;
          subject?: string;
          date?: string;
          data?: string;
          html?: string;
        } | null;
      };
    };
    const m = payload.data?.message;
    if (!m || !m.id) return null;
    const from = decodeHtmlEntities(String(m.headerfrom || m.mailfrom || 'unknown@sender'));
    const subject = decodeHtmlEntities(String(m.subject || '')).trim() || '(বিষয় নেই)';
    const rawHtml = m.html || m.data || '';
    const sanitizedHtml = sanitizeEmailBody(rawHtml);
    const plainText = m.data || htmlToPlainText(rawHtml);
    const timestamp = parseTimestampMs(m.date, session.createdAt);
    return {
      id: String(m.id),
      from,
      subject,
      excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
      date: String(m.date ?? new Date(timestamp).toUTCString()),
      timestamp,
      read: true,
      recipient: String(m.rcptto || email),
      replyTo: '',
      hasAttachments: false,
      contentType: m.html ? 'html' : 'text',
      sanitizedHtml,
      plainText,
      detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
      rawSource: buildEmlContent({
        from,
        to: email,
        subject,
        date: String(m.date ?? new Date(timestamp).toUTCString()),
        replyTo: '',
        plainText,
        htmlBody: sanitizedHtml,
      }),
    };
  }

  if (session.providerId === 'tempmail_io') {
    const res = await fetch(
      `${TEMP_MAIL_IO_BASE}/message/${encodeURIComponent(messageId)}`,
      {
        headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
        signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
      },
    );
    if (!res.ok) return null;
    const m = (await res.json()) as {
      id?: string;
      from?: string;
      to?: string;
      subject?: string;
      body_text?: string;
      body_html?: string;
      created_at?: string;
      attachments?: unknown[];
    };
    if (!m || !m.id) return null;
    const from = decodeHtmlEntities(String(m.from ?? 'unknown@sender'));
    const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
    const rawHtml = m.body_html || m.body_text || '';
    const sanitizedHtml = sanitizeEmailBody(rawHtml);
    const plainText = m.body_text || htmlToPlainText(rawHtml);
    const timestamp = parseTimestampMs(m.created_at, session.createdAt);
    return {
      id: String(m.id),
      from,
      subject,
      excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
      date: m.created_at ?? new Date(timestamp).toUTCString(),
      timestamp,
      read: true,
      recipient: String(m.to ?? email),
      replyTo: '',
      hasAttachments: Array.isArray(m.attachments) && m.attachments.length > 0,
      contentType: m.body_html ? 'html' : 'text',
      sanitizedHtml,
      plainText,
      detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
      rawSource: buildEmlContent({
        from,
        to: email,
        subject,
        date: m.created_at ?? new Date(timestamp).toUTCString(),
        replyTo: '',
        plainText,
        htmlBody: sanitizedHtml,
      }),
    };
  }

  if (session.providerId === 'inboxes') {
    const res = await fetch(`${INBOXES_BASE}/message/${encodeURIComponent(messageId)}`, {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) return null;
    const m = (await res.json()) as {
      uid?: string;
      f?: string;
      fe?: string;
      s?: string;
      d?: string;
      html?: string;
      text?: string;
    };
    if (!m || !m.uid) return null;
    const from = decodeHtmlEntities(String(m.f || m.fe || 'unknown@sender'));
    const subject = decodeHtmlEntities(String(m.s || '')).trim() || '(বিষয় নেই)';
    const rawHtml = m.html || m.text || '';
    const sanitizedHtml = sanitizeEmailBody(rawHtml);
    const plainText = m.text || htmlToPlainText(rawHtml);
    const timestamp = parseTimestampMs(m.d, session.createdAt);
    return {
      id: String(m.uid),
      from,
      subject,
      excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
      date: String(m.d ?? new Date(timestamp).toUTCString()),
      timestamp,
      read: true,
      recipient: email,
      replyTo: '',
      hasAttachments: false,
      contentType: m.html ? 'html' : 'text',
      sanitizedHtml,
      plainText,
      detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
      rawSource: buildEmlContent({
        from,
        to: email,
        subject,
        date: String(m.d ?? new Date(timestamp).toUTCString()),
        replyTo: '',
        plainText,
        htmlBody: sanitizedHtml,
      }),
    };
  }

  if (session.providerId === 'tempmail_plus') {
    const url = new URL(`${TEMPMAIL_PLUS_BASE}/mails/${encodeURIComponent(messageId)}`);
    url.searchParams.set('email', email);
    const res = await fetch(url.toString(), {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    });
    if (!res.ok) return null;
    const m = (await res.json()) as {
      mail_id?: string | number;
      from_mail?: string;
      from_name?: string;
      subject?: string;
      date?: string;
      html?: string;
      text?: string;
      attachments?: unknown[];
    };
    if (!m || m.mail_id === undefined) return null;
    const from = decodeHtmlEntities(
      m.from_name ? `${m.from_name} <${m.from_mail ?? ''}>` : String(m.from_mail ?? 'unknown@sender'),
    );
    const subject = decodeHtmlEntities(String(m.subject ?? '')).trim() || '(বিষয় নেই)';
    const rawHtml = m.html || m.text || '';
    const sanitizedHtml = sanitizeEmailBody(rawHtml);
    const plainText = m.text || htmlToPlainText(rawHtml);
    const timestamp = parseTimestampMs(m.date, session.createdAt);
    return {
      id: String(m.mail_id),
      from,
      subject,
      excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
      date: String(m.date ?? new Date(timestamp).toUTCString()),
      timestamp,
      read: true,
      recipient: email,
      replyTo: '',
      hasAttachments: Array.isArray(m.attachments) && m.attachments.length > 0,
      contentType: m.html ? 'html' : 'text',
      sanitizedHtml,
      plainText,
      detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
      rawSource: buildEmlContent({
        from,
        to: email,
        subject,
        date: String(m.date ?? new Date(timestamp).toUTCString()),
        replyTo: '',
        plainText,
        htmlBody: sanitizedHtml,
      }),
    };
  }

  // Guerrilla Mail
  const url = new URL(GUERRILLA_BASE);
  url.searchParams.set('f', 'fetch_email');
  url.searchParams.set('email_id', messageId);
  url.searchParams.set('sid_token', session.upstreamToken);
  const res = await fetch(url.toString(), {
    headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
    signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
  });
  if (!res.ok) return null;
  const m = (await res.json()) as {
    mail_id?: string | number;
    mail_from?: string;
    mail_subject?: string;
    mail_date?: string;
    mail_timestamp?: string | number;
    reply_to?: string;
    mail_body?: string;
    att?: string | number;
  };
  if (!m || m.mail_id === undefined) return null;
  const from = decodeHtmlEntities(String(m.mail_from ?? 'unknown@sender'));
  const subject = decodeHtmlEntities(String(m.mail_subject ?? '')).trim() || '(বিষয় নেই)';
  const replyTo = decodeHtmlEntities(String(m.reply_to ?? ''));
  const rawBody = String(m.mail_body ?? '');
  const sanitizedHtml = sanitizeEmailBody(rawBody);
  const plainText = htmlToPlainText(rawBody);
  const timestamp = parseTimestampMs(m.mail_timestamp, session.createdAt);
  return {
    id: String(m.mail_id),
    from,
    subject,
    excerpt: plainText.replace(/\s+/g, ' ').trim().slice(0, 140),
    date: String(m.mail_date ?? new Date(timestamp).toUTCString()),
    timestamp,
    read: true,
    recipient: email,
    replyTo,
    hasAttachments: Number(m.att ?? 0) > 0,
    contentType: 'html',
    sanitizedHtml,
    plainText,
    detectedCodes: extractVerificationCodes(`${subject}\n${plainText}`, subject),
    rawSource: buildEmlContent({
      from,
      to: email,
      subject,
      date: String(m.mail_date ?? new Date(timestamp).toUTCString()),
      replyTo,
      plainText,
      htmlBody: sanitizedHtml,
    }),
  };
}

async function deleteUpstreamMessage(session: InboxSession, messageId: string): Promise<void> {
  session.detailCache.delete(messageId);
  if (session.providerId === 'cloudflare') {
    deleteCloudflareMessage(messageId, buildEmailAddress(session.emailUser, session.domain));
    return;
  }
  if (
    session.providerId === 'tempmail_lol' ||
    session.providerId === 'outlook' ||
    session.providerId === 'gmail'
  ) {
    return;
  }
  const email = buildEmailAddress(session.emailUser, session.domain);
  if (session.providerId === 'tempmail_io') {
    await fetch(`${TEMP_MAIL_IO_BASE}/message/${encodeURIComponent(messageId)}`, {
      method: 'DELETE',
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    }).catch(() => undefined);
    return;
  }
  if (session.providerId === 'inboxes') {
    await fetch(`${INBOXES_BASE}/message/${encodeURIComponent(messageId)}`, {
      method: 'DELETE',
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    }).catch(() => undefined);
    return;
  }
  if (session.providerId === 'tempmail_plus') {
    const url = new URL(`${TEMPMAIL_PLUS_BASE}/mails/${encodeURIComponent(messageId)}`);
    url.searchParams.set('email', email);
    await fetch(url.toString(), {
      method: 'DELETE',
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    }).catch(() => undefined);
    return;
  }
  if (session.providerId === 'maildrop') {
    await fetch(MAILDROP_BASE, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify({
        query: 'mutation($mailbox: String!, $id: String!) { delete(mailbox: $mailbox, id: $id) }',
        variables: {mailbox: session.emailUser, id: messageId},
      }),
      signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
    }).catch(() => undefined);
    return;
  }
  const url = new URL(GUERRILLA_BASE);
  url.searchParams.set('f', 'del_email');
  url.searchParams.set('email_ids[]', messageId);
  url.searchParams.set('sid_token', session.upstreamToken);
  await fetch(url.toString(), {
    headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
    signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
  }).catch(() => undefined);
}

async function cleanupUpstreamMailbox(session: InboxSession): Promise<void> {
  const email = buildEmailAddress(session.emailUser, session.domain);
  if (session.providerId === 'tempmail_io' && session.upstreamToken) {
    await fetch(`${TEMP_MAIL_IO_BASE}/email/${encodeURIComponent(email)}`, {
      method: 'DELETE',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'User-Agent': 'BartaDrop/2.0',
      },
      body: JSON.stringify({token: session.upstreamToken}),
      signal: AbortSignal.timeout(5000),
    }).catch(() => undefined);
  } else if (session.providerId === 'guerrilla' && session.upstreamToken) {
    const url = new URL(GUERRILLA_BASE);
    url.searchParams.set('f', 'forget_me');
    url.searchParams.set('email_addr', email);
    url.searchParams.set('sid_token', session.upstreamToken);
    await fetch(url.toString(), {
      headers: {Accept: 'application/json', 'User-Agent': 'BartaDrop/2.0'},
      signal: AbortSignal.timeout(5000),
    }).catch(() => undefined);
  }
}

// -----------------------------------------------------------------------------
// Session Management & Real-Time SSE Broadcast
// -----------------------------------------------------------------------------

const sessions = new Map<string, InboxSession>();
const rateBuckets = new Map<string, {count: number; resetAt: number}>();

function checkRateLimit(key: string, maxRequests: number, windowMs: number): boolean {
  const now = Date.now();
  const bucket = rateBuckets.get(key);
  if (!bucket || bucket.resetAt <= now) {
    rateBuckets.set(key, {count: 1, resetAt: now + windowMs});
    return true;
  }
  if (bucket.count >= maxRequests) return false;
  bucket.count += 1;
  return true;
}

function writeSseEvent(res: Response, eventName: string, payload: unknown): void {
  if (res.writableEnded || res.destroyed) return;
  res.write(`event: ${eventName}\n`);
  res.write(`data: ${JSON.stringify(payload)}\n\n`);
}

function broadcastEvent(session: InboxSession, eventName: string, payload: unknown): void {
  const envelope = {type: eventName, payload};
  for (const client of session.clients) {
    writeSseEvent(client, 'message', envelope);
  }
}

const adminAuthSessions = new Map<string, {expiresAt: number}>();
const USER_COOKIE_NAME = 'bd_user_token';

function parseCookieValue(req: Request, name: string): string {
  const header = req.headers.cookie;
  if (!header) return '';
  const parts = header.split(';');
  for (const part of parts) {
    const idx = part.indexOf('=');
    if (idx === -1) continue;
    const key = part.slice(0, idx).trim();
    if (key === name) {
      return decodeURIComponent(part.slice(idx + 1).trim());
    }
  }
  return '';
}

function setUserAuthCookie(res: Response, token: string): void {
  res.cookie(USER_COOKIE_NAME, token, {
    httpOnly: true,
    secure: true,
    sameSite: 'none',
    partitioned: true,
    maxAge: AUTH_SESSION_TTL_MS,
    path: '/',
  });
}

function clearUserAuthCookie(res: Response): void {
  res.clearCookie(USER_COOKIE_NAME, {
    httpOnly: true,
    secure: true,
    sameSite: 'none',
    partitioned: true,
    path: '/',
  });
}

function getClientIdFromHeader(req: Request): string | null {
  const raw = String(req.headers['x-client-id'] ?? '').trim().toLowerCase();
  return UUID_RE.test(raw) ? raw : null;
}

function getUserFromHeader(req: Request): {token: string; user: UserRow} | null {
  const headerToken = String(req.headers['x-user-token'] ?? '').trim();
  const cookieToken = parseCookieValue(req, USER_COOKIE_NAME);
  const token = headerToken || cookieToken;
  if (!/^[0-9a-f]{48}$/.test(token)) return null;
  const user = findUserBySessionToken(token);
  if (!user) return null;
  return {token, user};
}

function toPublicUser(user: UserRow) {
  return {
    id: user.id,
    username: user.username,
    role: user.role,
    activationRequired: user.activation_required === 1,
    activatedUntil: user.activated_until ?? null,
    isActivated: isTimestampActivated(user.activated_until),
    createdAt: user.created_at,
  };
}

function getActivationStatusForViewer(user: UserRow | null, clientId: string | null) {
  const features = getAppFeatures();
  const userRequired = Boolean(user && user.activation_required === 1);
  let validUntil: number | null = user?.activated_until ?? null;
  if (!isTimestampActivated(validUntil) && clientId) {
    const guestRedemption = getLatestRedemptionForClient(clientId);
    if (guestRedemption && isTimestampActivated(guestRedemption.valid_until)) {
      validUntil = guestRedemption.valid_until;
    }
  }
  const isLifetime = validUntil === -1;
  const isActivated = isTimestampActivated(validUntil);
  const mustActivate =
    (features.enableActivationKeys && features.requireActivationGlobally) || userRequired;
  const blocked = mustActivate && !isActivated;
  return {
    enabled: features.enableActivationKeys || userRequired,
    globalEnabled: features.enableActivationKeys,
    requiredGlobally: features.requireActivationGlobally,
    userRequired,
    mustActivate,
    isActivated,
    isLifetime,
    validUntil,
    blocked,
  };
}

function rowToOutlookAccount(row: OutlookAccountRow): OutlookAccount {
  return {
    id: row.id,
    email: row.email,
    baseUser: row.base_user,
    domain: row.domain,
    refreshToken: decryptSecret(row.refresh_token_enc),
    clientId: row.client_id,
    accessToken: decryptSecret(row.access_token_enc),
    accessTokenExpiresAt: row.access_token_expires_at,
    mode: row.mode,
    addedAt: row.created_at,
    isAdminManaged: row.is_admin_managed === 1,
    visibility: row.visibility,
  };
}

function hydrateSessionOutlookAccounts(
  session: InboxSession,
  userId: string | null,
  clientId: string | null,
): void {
  const rows = listVisibleOutlookAccountsForViewer({userId, clientId});
  const nextMap = new Map<string, OutlookAccount>();
  for (const row of rows) {
    const decryptedRefresh = decryptSecret(row.refresh_token_enc);
    if (!decryptedRefresh) continue;
    nextMap.set(row.id, rowToOutlookAccount(row));
  }
  session.outlookAccounts = nextMap;
  if (session.activeOutlookId && !session.outlookAccounts.has(session.activeOutlookId)) {
    session.activeOutlookId = null;
  }
}

function getAdminTokenFromHeader(req: Request): string | null {
  const raw = String(req.headers['x-admin-token'] ?? '').trim();
  if (!/^[0-9a-f]{48}$/.test(raw)) return null;
  const sess = adminAuthSessions.get(raw);
  if (!sess || Date.now() >= sess.expiresAt) {
    if (sess) adminAuthSessions.delete(raw);
    return null;
  }
  return raw;
}

function requireAdmin(req: Request, res: Response, next: NextFunction): void {
  const token = getAdminTokenFromHeader(req);
  if (!token) {
    res.status(401).json({error: 'অ্যাডমিন অনুমোদন প্রয়োজন।'});
    return;
  }
  next();
}

function toSnapshot(session: InboxSession) {
  return {
    emailAddress: buildEmailAddress(session.emailUser, session.domain),
    emailUser: session.emailUser,
    domain: session.domain,
    alias: session.alias,
    createdAt: session.createdAt,
    expiresAt: session.expiresAt,
    messages: session.messages,
    activeOutlookId: session.activeOutlookId,
    outlookAccounts: Array.from(session.outlookAccounts.values()).map(toPublicOutlookAccount),
    activeGmailId: session.activeGmailId,
    gmailAccounts: Array.from(session.gmailAccounts.values()).map(toPublicGmailAccount),
    providerId: session.providerId,
  };
}

function stopSessionPolling(session: InboxSession): void {
  if (session.pollTimer) {
    clearInterval(session.pollTimer);
    session.pollTimer = null;
  }
  if (session.heartbeatTimer) {
    clearInterval(session.heartbeatTimer);
    session.heartbeatTimer = null;
  }
}

function destroySession(token: string): void {
  const session = sessions.get(token);
  if (!session) return;
  stopSessionPolling(session);
  void cleanupUpstreamMailbox(session);
  for (const client of session.clients) {
    if (!client.writableEnded && !client.destroyed) client.end();
  }
  session.outlookAccounts.clear();
  session.gmailAccounts.clear();
  session.detailCache.clear();
  session.clients.clear();
  sessions.delete(token);
}

// Auto-expire & delete mailboxes strictly after 1 hour + purge old auth/cloudflare records
setInterval(() => {
  const now = Date.now();
  for (const [token, session] of sessions.entries()) {
    if (now >= session.expiresAt) {
      broadcastEvent(session, 'session:expired', {
        reason: '১ ঘণ্টার মেয়াদ শেষ হওয়ায় এই ইমেইল ঠিকানাটি স্বয়ংক্রিয়ভাবে মুছে ফেলা হয়েছে।',
      });
      destroySession(token);
    }
  }
  for (const [key, bucket] of rateBuckets.entries()) {
    if (bucket.resetAt <= now) rateBuckets.delete(key);
  }
  purgeExpiredUserSessions();
  for (const [tok, s] of adminAuthSessions.entries()) {
    if (now >= s.expiresAt) adminAuthSessions.delete(tok);
  }
  purgeExpiredCloudflareMessages();
  const expiredSubdomains = purgeExpiredCloudflareSubdomains();
  if (expiredSubdomains.length > 0) {
    const expiredSet = new Set(expiredSubdomains);
    for (const [token, session] of sessions.entries()) {
      if (session.providerId === 'cloudflare' && expiredSet.has(session.domain.toLowerCase())) {
        broadcastEvent(session, 'session:expired', {
          reason: '১ ঘণ্টার মেয়াদ শেষ হওয়ায় সাবডোমেনটি স্বয়ংক্রিয়ভাবে মুছে ফেলা হয়েছে।',
        });
        destroySession(token);
      }
    }
  }
}, 30_000).unref();

function resolveCustomDomainOrSubdomain(domainName: string): {
  domain: string;
  cfRow: CustomDomainRow;
  isSubdomain: boolean;
  subdomainRow: CloudflareSubdomainRow | null;
} | null {
  const clean = domainName.trim().toLowerCase();
  if (!clean) return null;
  const direct = findCustomDomainByName(clean);
  if (direct) {
    return {domain: direct.domain, cfRow: direct, isSubdomain: false, subdomainRow: null};
  }
  const sub = findCloudflareSubdomainByName(clean);
  if (sub) {
    const parent = findCustomDomainById(sub.parent_domain_id);
    if (parent) {
      return {domain: sub.subdomain, cfRow: parent, isSubdomain: true, subdomainRow: sub};
    }
  }
  return null;
}

function generateSubdomainLabel(): string {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let out = '';
  const bytes = crypto.randomBytes(7);
  for (let i = 0; i < 7; i += 1) {
    out += chars[bytes[i] % chars.length];
  }
  return out;
}

function sanitizeSubdomainPrefix(raw: string): string {
  const cleaned = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9-]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 24);
  return cleaned;
}

function expireSessionsForSubdomain(subdomain: string, reason: string): void {
  const target = subdomain.trim().toLowerCase();
  for (const [token, session] of sessions.entries()) {
    if (session.providerId === 'cloudflare' && session.domain.toLowerCase() === target) {
      broadcastEvent(session, 'session:expired', {reason});
      destroySession(token);
    }
  }
}

async function syncSessionMessages(session: InboxSession): Promise<EmailSummary[]> {
  if (session.syncing) return session.messages;
  session.syncing = true;
  try {
    const nextMessages = await fetchUpstreamMessages(session);
    const previousIds = new Set(session.knownIds);
    const newlyArrived = nextMessages.filter((m) => !previousIds.has(m.id));
    session.knownIds = new Set(nextMessages.map((m) => m.id));
    session.messages = nextMessages;

    for (const incoming of newlyArrived) {
      broadcastEvent(session, 'message:new', incoming);
    }
    broadcastEvent(session, 'inbox:synced', {
      messages: nextMessages,
      expiresAt: session.expiresAt,
      syncedAt: Date.now(),
    });
    return nextMessages;
  } finally {
    session.syncing = false;
  }
}

function ensureSessionPolling(session: InboxSession): void {
  if (session.pollTimer) return;
  session.pollTimer = setInterval(() => {
    if (session.clients.size === 0) {
      stopSessionPolling(session);
      return;
    }
    if (Date.now() >= session.expiresAt) {
      broadcastEvent(session, 'session:expired', {
        reason: '১ ঘণ্টার মেয়াদ শেষ হওয়ায় এই ইমেইল ঠিকানাটি মুছে ফেলা হয়েছে।',
      });
      destroySession(session.token);
      return;
    }
    if (
      session.providerId === 'outlook' &&
      Date.now() - session.lastOutlookPollAt < 8000
    ) {
      return;
    }
    if (
      session.providerId === 'gmail' &&
      Date.now() - session.lastGmailPollAt < 8000
    ) {
      return;
    }
    if (session.providerId === 'outlook') {
      session.lastOutlookPollAt = Date.now();
    }
    if (session.providerId === 'gmail') {
      session.lastGmailPollAt = Date.now();
    }
    syncSessionMessages(session).catch(() => {
      broadcastEvent(session, 'error', {
        message: 'ইনবক্স সিঙ্ক করতে সাময়িক সমস্যা হয়েছে, আবার চেষ্টা করা হচ্ছে।',
      });
    });
  }, POLL_INTERVAL_MS);

  session.heartbeatTimer = setInterval(() => {
    for (const client of session.clients) {
      if (!client.writableEnded && !client.destroyed) {
        client.write(': ping\n\n');
      }
    }
  }, HEARTBEAT_INTERVAL_MS);
}

function extractBearerToken(req: Request): string | null {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) return null;
  const token = header.slice('Bearer '.length).trim();
  if (!/^[0-9a-f]{48}$/.test(token)) return null;
  return token;
}

interface AuthedRequest extends Request {
  inboxSession?: InboxSession;
}

function requireInboxSession(req: AuthedRequest, res: Response, next: NextFunction): void {
  const token = extractBearerToken(req);
  if (!token) {
    res.status(401).json({error: 'সেশন টোকেন পাওয়া যায়নি। নতুন ইমেইল তৈরি করুন।'});
    return;
  }
  const session = sessions.get(token);
  if (!session || Date.now() >= session.expiresAt) {
    if (session) destroySession(token);
    res.status(404).json({error: '১ ঘণ্টার মেয়াদ শেষ হয়েছে। নতুন ইমেইল তৈরি করুন।'});
    return;
  }
  req.inboxSession = session;
  next();
}

function getClientIp(req: Request): string {
  const forwarded = req.headers['x-forwarded-for'];
  if (typeof forwarded === 'string' && forwarded.length > 0) {
    return forwarded.split(',')[0].trim();
  }
  return req.socket.remoteAddress ?? 'local';
}

async function startServer(): Promise<void> {
  const app = express();
  app.disable('x-powered-by');
  app.set('trust proxy', 1);
  app.use(express.json({limit: '64kb'}));

  app.use((_req, res, next) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'no-referrer');
    next();
  });

  // Pre-warm live domain catalog on boot
  void getDomainCatalog();

  app.get('/api/health', (_req, res) => {
    res.json({
      ok: true,
      activeSessions: sessions.size,
      totalDomains: cachedDomains.length,
      apiKeyProvider: TEMPMAIL_LOL_API_KEY ? 'tempmail_lol' : null,
      apiKeyConfigured: Boolean(TEMPMAIL_LOL_API_KEY),
    });
  });

  // Public minimal auth policy (no internal data exposed)
  app.get('/api/auth/policy', async (req, res) => {
    const ip = getClientIp(req);
    const clientId = getClientIdFromHeader(req) ?? '';
    const features = getAppFeatures();
    const lock = isIpOrDeviceLocked(ip, clientId);
    let vpnBlocked = false;
    let vpnReason = '';
    if (features.blockVpnProxy && !lock) {
      const check = await detectVpnOrProxy(req, ip);
      if (check.isVpnOrProxy) {
        vpnBlocked = true;
        vpnReason = check.reason;
      }
    }
    res.json({
      requireLoginGate: features.requireLoginGate,
      allowSignup: features.allowSignup,
      enforceSingleAccount: features.enforceSingleAccount,
      blockVpnProxy: features.blockVpnProxy,
      maxStrikes: Math.min(10, Math.max(1, getIntSetting('max_multi_account_strikes', 3))),
      ipLocked: Boolean(lock),
      lockReason: lock?.reason ?? '',
      vpnBlocked,
      vpnReason,
    });
  });

  // Global server-side Security Gate: blocks locked IPs, VPN/Proxy (when enabled), and unauthenticated access to all inner APIs
  const PUBLIC_API_EXACT = new Set([
    '/health',
    '/auth/policy',
    '/auth/login',
    '/auth/signup',
    '/auth/logout',
    '/auth/me',
    '/webhooks/cloudflare',
  ]);

  app.use('/api', async (req, res, next) => {
    const subPath = req.path.replace(/\/+$/, '') || '/';
    if (subPath.startsWith('/admin') || PUBLIC_API_EXACT.has(subPath)) {
      next();
      return;
    }

    const ip = getClientIp(req);
    const clientId = getClientIdFromHeader(req) ?? '';
    const lock = isIpOrDeviceLocked(ip, clientId);
    if (lock) {
      clearUserAuthCookie(res);
      res.status(403).json({
        error: 'আপনার আইপি ও অ্যাকাউন্ট স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত প্রবেশ করতে পারবেন না।',
        code: 'IP_LOCKED',
      });
      return;
    }

    const features = getAppFeatures();
    if (features.blockVpnProxy) {
      const vpnCheck = await detectVpnOrProxy(req, ip);
      if (vpnCheck.isVpnOrProxy) {
        if (checkRateLimit(`vpnalert:${ip}`, 1, 5 * 60_000)) {
          createSecurityAlert({
            type: 'vpn_blocked',
            severity: 'info',
            message: `VPN/প্রক্সি ব্যবহার করে প্রবেশের চেষ্টা ব্লক করা হয়েছে (${vpnCheck.provider || 'Unknown'})।`,
            ip,
            deviceId: clientId,
          });
        }
        res.status(403).json({
          error: 'VPN বা প্রক্সি দিয়ে প্রবেশ করা যাবে না। অনুগ্রহ করে VPN বন্ধ করে আবার চেষ্টা করুন।',
          code: 'VPN_BLOCKED',
        });
        return;
      }
    }

    const userCtx = getUserFromHeader(req);
    if (userCtx) {
      if (userCtx.user.banned === 1 || userCtx.user.disabled === 1) {
        deleteUserSessionByToken(userCtx.token);
        clearUserAuthCookie(res);
        res.status(403).json({
          error:
            userCtx.user.banned === 1
              ? 'আপনার অ্যাকাউন্টটি স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত প্রবেশ করা যাবে না।'
              : 'এই অ্যাকাউন্টটি অ্যাডমিন দ্বারা স্থগিত করা হয়েছে।',
          code: 'ACCOUNT_BANNED',
        });
        return;
      }
      if (ip || clientId) {
        updateUserLastSeenNetwork(userCtx.user.id, ip, clientId);
      }
    } else if (features.requireLoginGate) {
      res.status(401).json({
        error: 'ভিতরে প্রবেশ করতে অবশ্যই লগইন করুন।',
        code: 'LOGIN_REQUIRED',
      });
      return;
    }

    next();
  });

  app.get('/api/domains', async (req, res) => {
    const features = getAppFeatures();
    const rawCatalog = await getDomainCatalog();
    const disabledPublic = getDisabledPublicDomains();
    const publicEnabled = features.enablePublicDomains
      ? rawCatalog.filter((d) => !disabledPublic.has(d.domain))
      : [];

    const globalCf: DomainOption[] = listGlobalEnabledDomains().map((row) => ({
      domain: row.domain,
      label: row.domain,
      provider: 'Cloudflare Routing',
      providerId: 'cloudflare',
      tier: 'fresh',
      blocklistHits: 0,
      blocklistTotal: 0,
      flaggedBy: [],
    }));

    const userCtx = getUserFromHeader(req);
    const userCf: DomainOption[] =
      userCtx && features.enableCloudflareUserDomains
        ? listDomainsForUser(userCtx.user.id)
            .filter((r) => r.enabled === 1)
            .map((row) => ({
              domain: row.domain,
              label: row.domain,
              provider: 'My Cloudflare Domain',
              providerId: 'cloudflare',
              tier: 'fresh',
              blocklistHits: 0,
              blocklistTotal: 0,
              flaggedBy: [],
            }))
        : [];

    const mergedMap = new Map<string, DomainOption>();
    for (const d of [...userCf, ...globalCf, ...publicEnabled]) {
      if (!mergedMap.has(d.domain)) mergedMap.set(d.domain, d);
    }
    const merged = Array.from(mergedMap.values());

    res.json({
      domains: merged,
      defaultDomain: merged.length > 0 ? pickFreshDomain(merged).domain : '',
      apiKeyConfigured: Boolean(TEMPMAIL_LOL_API_KEY),
      apiKeyProvider: TEMPMAIL_LOL_API_KEY ? 'TempMail.lol v2 API' : null,
      allowSignup: features.allowSignup,
      features,
      googleDomainNotice:
        'ফ্রি পাবলিক ডোমেনগুলোর মধ্যে সবচেয়ে কম চিহ্নিত ডোমেনগুলো রাখা হয়েছে। সম্পূর্ণ আনব্লকড নিজস্ব ইমেইলের জন্য Cloudflare Custom Domain অথবা নিজের Gmail/Outlook OAuth (+এলিয়াস) যুক্ত করতে পারেন।',
    });
  });

  app.post('/api/inbox', async (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`create:${ip}`, 40, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত অনুরোধ পাঠানো হয়েছে। কিছুক্ষণ পর চেষ্টা করুন।'});
      return;
    }

    const features = getAppFeatures();
    if (features.maintenanceMode) {
      res.status(503).json({error: 'সাইটটি বর্তমানে মেইনটেন্যান্সে আছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }

    const rawCatalog = await getDomainCatalog();
    const disabledPublic = getDisabledPublicDomains();
    const publicEnabled = features.enablePublicDomains
      ? rawCatalog.filter((d) => !disabledPublic.has(d.domain))
      : [];
    const globalCfRows = listGlobalEnabledDomains().map((row) => ({
      domain: row.domain,
      label: row.domain,
      provider: 'Cloudflare Routing',
      providerId: 'cloudflare' as ProviderId,
      tier: 'fresh' as const,
      blocklistHits: 0,
      blocklistTotal: 0,
      flaggedBy: [],
    }));
    const usableCatalog = publicEnabled.length > 0 ? publicEnabled : globalCfRows;
    const requestedDomain =
      typeof req.body?.domain === 'string' ? req.body.domain.trim().toLowerCase() : '';
    const avoidDomain =
      typeof req.body?.avoidDomain === 'string' ? req.body.avoidDomain.trim().toLowerCase() : '';

    // Check if requested domain is a Cloudflare custom domain or active generated subdomain
    const resolvedCf = requestedDomain ? resolveCustomDomainOrSubdomain(requestedDomain) : null;
    let cfRow = resolvedCf?.cfRow ?? null;
    let cfTargetDomain = resolvedCf?.domain ?? '';
    if (cfRow) {
      const userCtx = getUserFromHeader(req);
      const canUse =
        cfRow.enabled === 1 &&
        (resolvedCf?.isSubdomain ||
          cfRow.is_global === 1 ||
          (features.enableCloudflareUserDomains && userCtx && cfRow.owner_user_id === userCtx.user.id));
      if (!canUse) {
        cfRow = null;
        cfTargetDomain = '';
      }
    }

    if (!cfRow && usableCatalog.length === 0) {
      res.status(503).json({
        error: 'এই মুহূর্তে কোনো পাবলিক বা গ্লোবাল ডোমেন চালু নেই। নিজস্ব ডোমেন বা OAuth অ্যাকাউন্ট ব্যবহার করুন।',
      });
      return;
    }

    const requestedPublic = features.enablePublicDomains ? domainMap.get(requestedDomain) : undefined;
    const target = cfRow
      ? {
          domain: cfTargetDomain || cfRow.domain,
          label: cfRow.domain,
          provider: 'Cloudflare Routing',
          providerId: 'cloudflare' as ProviderId,
          tier: 'fresh' as const,
          blocklistHits: 0,
          blocklistTotal: 0,
          flaggedBy: [],
        }
      : requestedPublic && !disabledPublic.has(requestedPublic.domain)
        ? requestedPublic
        : pickFreshDomain(usableCatalog, avoidDomain);
    const desiredUser = generateRealisticUsername();

    try {
      let provisioned: {emailUser: string; domain: string; upstreamToken: string; alias: string};
      let finalProviderId: ProviderId =
        !cfRow && TEMPMAIL_LOL_API_KEY && !requestedDomain ? 'tempmail_lol' : target.providerId;

      if (finalProviderId === 'cloudflare') {
        provisioned = {
          emailUser: desiredUser,
          domain: target.domain,
          upstreamToken: '',
          alias: '',
        };
      } else {
        try {
          provisioned = await provisionUpstreamMailbox(
            finalProviderId,
            desiredUser,
            finalProviderId === 'tempmail_lol' ? '' : target.domain,
          );
        } catch {
          const backup = usableCatalog[0] ?? target;
          finalProviderId = backup.providerId;
          provisioned = await provisionUpstreamMailbox(backup.providerId, desiredUser, backup.domain);
        }
      }

      const token = crypto.randomBytes(24).toString('hex');
      const now = Date.now();
      const session: InboxSession = {
        token,
        providerId: finalProviderId,
        emailUser: provisioned.emailUser,
        domain: provisioned.domain,
        upstreamToken: provisioned.upstreamToken,
        alias: provisioned.alias,
        createdAt: now,
        expiresAt: now + SESSION_TTL_MS,
        messages: [],
        detailCache: new Map<string, EmailDetail>(),
        knownIds: new Set<string>(),
        readIds: new Set<string>(),
        clients: new Set<Response>(),
        pollTimer: null,
        heartbeatTimer: null,
        syncing: false,
        outlookAccounts: new Map<string, OutlookAccount>(),
        activeOutlookId: null,
        lastOutlookPollAt: 0,
        gmailAccounts: new Map<string, GmailAccount>(),
        activeGmailId: null,
        lastGmailPollAt: 0,
      };
      const viewerUser = getUserFromHeader(req);
      const viewerClientId = getClientIdFromHeader(req);
      hydrateSessionOutlookAccounts(session, viewerUser?.user.id ?? null, viewerClientId);
      sessions.set(token, session);

      await syncSessionMessages(session).catch(() => undefined);

      res.status(201).json({
        token: session.token,
        ...toSnapshot(session),
      });
    } catch (err) {
      console.error('Create inbox failed:', err instanceof Error ? err.message : err);
      res.status(502).json({
        error: 'মেইল সার্ভারের সাথে সংযোগ করা যায়নি। অনুগ্রহ করে আবার চেষ্টা করুন।',
      });
    }
  });

  app.get('/api/inbox', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    try {
      const viewerUser = getUserFromHeader(req);
      const viewerClientId = getClientIdFromHeader(req);
      hydrateSessionOutlookAccounts(session, viewerUser?.user.id ?? null, viewerClientId);
      await syncSessionMessages(session);
      res.json(toSnapshot(session));
    } catch {
      res.status(502).json({error: 'ইনবক্স আপডেট করতে সমস্যা হয়েছে।'});
    }
  });

  app.get('/api/inbox/stream', requireInboxSession, (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.setHeader('X-Accel-Buffering', 'no');
    res.flushHeaders();

    session.clients.add(res);
    writeSseEvent(res, 'message', {type: 'init', payload: toSnapshot(session)});
    ensureSessionPolling(session);
    syncSessionMessages(session).catch(() => undefined);

    req.on('close', () => {
      session.clients.delete(res);
      if (session.clients.size === 0) stopSessionPolling(session);
    });
  });

  app.post('/api/inbox/username', requireInboxSession, async (req: AuthedRequest, res) => {
    if (!getBooleanSetting('enable_custom_address', true)) {
      res.status(403).json({error: 'কাস্টম নাম/এলিয়াস পরিবর্তন বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
      return;
    }
    const session = req.inboxSession!;
    await getDomainCatalog();
    const rawUser =
      typeof req.body?.username === 'string' ? req.body.username.trim().toLowerCase() : '';
    const requestedDomain =
      typeof req.body?.domain === 'string' ? req.body.domain.trim().toLowerCase() : '';

    // Allow setting a custom +alias tag when an Outlook account is active
    if (
      session.providerId === 'outlook' &&
      session.activeOutlookId &&
      (!requestedDomain || requestedDomain === session.domain)
    ) {
      const acc = session.outlookAccounts.get(session.activeOutlookId);
      if (acc) {
        const cleanTag = rawUser.replace(/[^a-z0-9._-]/gi, '').slice(0, 24);
        session.emailUser = cleanTag ? `${acc.baseUser}+${cleanTag}` : acc.baseUser;
        session.alias = cleanTag;
        const snapshot = toSnapshot(session);
        broadcastEvent(session, 'session:updated', snapshot);
        res.json(snapshot);
        return;
      }
    }

    // Allow setting a custom +alias tag when a Gmail account is active
    if (
      session.providerId === 'gmail' &&
      session.activeGmailId &&
      (!requestedDomain || requestedDomain === session.domain)
    ) {
      const acc = session.gmailAccounts.get(session.activeGmailId);
      if (acc) {
        const cleanTag = rawUser.replace(/[^a-z0-9._-]/gi, '').slice(0, 24);
        session.emailUser = cleanTag ? `${acc.baseUser}+${cleanTag}` : acc.baseUser;
        session.alias = cleanTag;
        const snapshot = toSnapshot(session);
        broadcastEvent(session, 'session:updated', snapshot);
        res.json(snapshot);
        return;
      }
    }

    if (!USERNAME_PATTERN.test(rawUser)) {
      res.status(400).json({
        error: 'ইউজারনেম ৩ থেকে ৩২ অক্ষরের হতে হবে (ইংরেজি অক্ষর, সংখ্যা, ডট, হাইফেন বা আন্ডারস্কোর)।',
      });
      return;
    }

    const domName = requestedDomain || session.domain;
    const resolvedCf = resolveCustomDomainOrSubdomain(domName);
    const cfRow = resolvedCf?.cfRow ?? null;
    const userCtx = getUserFromHeader(req);
    if (
      cfRow &&
      cfRow.enabled === 1 &&
      (resolvedCf?.isSubdomain ||
        cfRow.is_global === 1 ||
        (userCtx && cfRow.owner_user_id === userCtx.user.id))
    ) {
      await cleanupUpstreamMailbox(session);
      session.providerId = 'cloudflare';
      session.activeOutlookId = null;
      session.activeGmailId = null;
      session.emailUser = rawUser;
      session.domain = resolvedCf!.domain;
      session.upstreamToken = '';
      session.alias = '';
      session.createdAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();
      await syncSessionMessages(session).catch(() => undefined);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
      return;
    }

    const target = domainMap.get(domName);
    if (!target) {
      res.status(400).json({error: 'অবৈধ ডোমেন নির্বাচন করা হয়েছে।'});
      return;
    }

    try {
      await cleanupUpstreamMailbox(session);
      const provisioned = await provisionUpstreamMailbox(target.providerId, rawUser, target.domain);
      session.providerId = target.providerId;
      session.activeOutlookId = null;
      session.activeGmailId = null;
      session.emailUser = provisioned.emailUser;
      session.domain = provisioned.domain;
      session.upstreamToken = provisioned.upstreamToken;
      session.alias = provisioned.alias;
      session.createdAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();

      await syncSessionMessages(session).catch(() => undefined);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
    } catch {
      res.status(502).json({error: 'কাস্টম নাম সেট করা যায়নি। অন্য নাম বা ডোমেন চেষ্টা করুন।'});
    }
  });

  app.patch('/api/inbox/domain', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    await getDomainCatalog();
    const requestedDomain =
      typeof req.body?.domain === 'string' ? req.body.domain.trim().toLowerCase() : '';

    // Check Cloudflare custom domains or active generated subdomains first
    const resolvedCf = resolveCustomDomainOrSubdomain(requestedDomain);
    const cfRow = resolvedCf?.cfRow ?? null;
    if (cfRow) {
      const userCtx = getUserFromHeader(req);
      const canUse =
        cfRow.enabled === 1 &&
        (resolvedCf?.isSubdomain ||
          cfRow.is_global === 1 ||
          (userCtx && cfRow.owner_user_id === userCtx.user.id));
      if (!canUse) {
        res.status(403).json({error: 'এই কাস্টম ডোমেন ব্যবহারের অনুমতি নেই।'});
        return;
      }
      await cleanupUpstreamMailbox(session);
      const safeUser =
        session.providerId === 'outlook' || session.providerId === 'gmail'
          ? generateRealisticUsername()
          : session.emailUser;
      session.providerId = 'cloudflare';
      session.activeOutlookId = null;
      session.activeGmailId = null;
      session.emailUser = safeUser;
      session.domain = resolvedCf!.domain;
      session.upstreamToken = '';
      session.alias = '';
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      await syncSessionMessages(session).catch(() => undefined);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
      return;
    }

    const target = domainMap.get(requestedDomain);
    if (!target) {
      res.status(400).json({error: 'অবৈধ ডোমেন নির্বাচন করা হয়েছে।'});
      return;
    }

    try {
      if (target.providerId !== session.providerId || target.providerId === 'tempmail_io') {
        await cleanupUpstreamMailbox(session);
        const safeUser =
          session.providerId === 'outlook' || session.providerId === 'gmail'
            ? generateRealisticUsername()
            : session.emailUser;
        const provisioned = await provisionUpstreamMailbox(
          target.providerId,
          safeUser,
          target.domain,
        );
        session.providerId = target.providerId;
        session.activeOutlookId = null;
        session.activeGmailId = null;
        session.emailUser = provisioned.emailUser;
        session.domain = provisioned.domain;
        session.upstreamToken = provisioned.upstreamToken;
        session.alias = provisioned.alias;
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        session.expiresAt = Date.now() + SESSION_TTL_MS;
        await syncSessionMessages(session).catch(() => undefined);
      } else {
        session.domain = target.domain;
      }

      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
    } catch {
      res.status(502).json({error: 'ডোমেন পরিবর্তন করা যায়নি। আবার চেষ্টা করুন।'});
    }
  });

  // Ephemeral BYO Outlook OAuth account endpoints (passwords never accepted or stored)
  app.post('/api/outlook/accounts', requireInboxSession, async (req: AuthedRequest, res) => {
    if (!getBooleanSetting('enable_outlook_oauth', true)) {
      res.status(403).json({error: 'Outlook সংযোগ বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
      return;
    }
    const session = req.inboxSession!;
    const ip = getClientIp(req);
    if (!checkRateLimit(`outlook:${ip}`, 25, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }
    if (session.outlookAccounts.size >= 1000) {
      res.status(400).json({error: 'সর্বোচ্চ ১০০০টি Outlook অ্যাকাউন্ট যোগ করা যাবে।'});
      return;
    }

    const email = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
    const refreshToken = typeof req.body?.refreshToken === 'string' ? req.body.refreshToken.trim() : '';
    const clientId = typeof req.body?.clientId === 'string' ? req.body.clientId.trim() : '';

    if (!EMAIL_BASIC_RE.test(email)) {
      res.status(400).json({error: 'সঠিক Outlook ইমেইল ঠিকানা দিন।'});
      return;
    }
    if (!UUID_RE.test(clientId)) {
      res.status(400).json({error: 'সঠিক OAuth Client ID (UUID) দিন।'});
      return;
    }
    if (refreshToken.length < 20 || refreshToken.length > 4096 || /[\r\n\0]/.test(refreshToken)) {
      res.status(400).json({error: 'সঠিক OAuth Refresh Token দিন।'});
      return;
    }

    const userCtx = getUserFromHeader(req);
    const viewerClientId = getClientIdFromHeader(req);
    const ownerScope = userCtx ? `user:${userCtx.user.id}` : `client:${viewerClientId ?? session.token}`;
    const atIdx = email.indexOf('@');
    const baseUser = email.slice(0, atIdx).split('+')[0];
    const domain = email.slice(atIdx + 1);
    const id = makeOutlookRecordId(ownerScope, email);

    const candidate: OutlookAccount = {
      id,
      email,
      baseUser,
      domain,
      refreshToken,
      clientId,
      accessToken: '',
      accessTokenExpiresAt: 0,
      mode: null,
      addedAt: Date.now(),
      isAdminManaged: false,
      visibility: 'owner',
    };

    const skipVerify = Boolean(req.body?.skipVerify);

    try {
      const details = skipVerify
        ? []
        : await verifyAndSyncOutlookAccount(candidate, {
            sanitizeEmailBody,
            htmlToPlainText,
            extractVerificationCodes,
            buildEmlContent,
          });

      // Persist encrypted Outlook account in SQLite so it survives reloads/new sessions until explicitly deleted
      saveOutlookAccount({
        id: candidate.id,
        email: candidate.email,
        baseUser: candidate.baseUser,
        domain: candidate.domain,
        refreshToken: candidate.refreshToken,
        clientId: candidate.clientId,
        accessToken: candidate.accessToken,
        accessTokenExpiresAt: candidate.accessTokenExpiresAt,
        mode: candidate.mode,
        ownerUserId: userCtx?.user.id ?? null,
        ownerClientId: viewerClientId,
        isAdminManaged: false,
        visibility: 'owner',
      });

      await cleanupUpstreamMailbox(session);
      hydrateSessionOutlookAccounts(session, userCtx?.user.id ?? null, viewerClientId);
      session.outlookAccounts.set(id, candidate);
      session.activeOutlookId = id;
      session.providerId = 'outlook';
      const aliasTag = generateOutlookAliasTag();
      session.emailUser = `${candidate.baseUser}+${aliasTag}`;
      session.domain = candidate.domain;
      session.alias = aliasTag;
      session.lastOutlookPollAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();

      for (const d of details) {
        session.detailCache.set(d.id, d);
        session.knownIds.add(d.id);
      }
      session.messages = details
        .map(({rawSource: _r, sanitizedHtml: _h, plainText: _p, replyTo: _rt, ...summary}) => summary)
        .sort((a, b) => b.timestamp - a.timestamp);

      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.status(201).json(snapshot);
    } catch (err) {
      const message =
        err instanceof Error && err.message
          ? err.message
          : 'Outlook অ্যাকাউন্টে সংযোগ করা যায়নি।';
      res.status(401).json({error: message});
    }
  });

  // Bulk Outlook / Outmail upload for users & guests (up to 500 per chunk, persists permanently encrypted)
  app.post('/api/outlook/accounts/bulk', requireInboxSession, async (req: AuthedRequest, res) => {
    if (!getBooleanSetting('enable_outlook_oauth', true)) {
      res.status(403).json({error: 'Outlook সংযোগ বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
      return;
    }
    const session = req.inboxSession!;
    const ip = getClientIp(req);
    if (!checkRateLimit(`outlook-bulk:${ip}`, 30, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হচ্ছে। একটু পর আবার চেষ্টা করুন।'});
      return;
    }
    const rawEntries = Array.isArray(req.body?.entries) ? req.body.entries : [];
    const skipVerify = Boolean(req.body?.skipVerify);
    if (rawEntries.length === 0 || rawEntries.length > 500) {
      res.status(400).json({error: 'প্রতি ব্যাচে ১ থেকে ৫০০টি Outlook অ্যাকাউন্ট দিন।'});
      return;
    }

    const userCtx = getUserFromHeader(req);
    const viewerClientId = getClientIdFromHeader(req);
    const ownerScope = userCtx ? `user:${userCtx.user.id}` : `client:${viewerClientId ?? session.token}`;
    const added: string[] = [];
    const failed: Array<{email: string; error: string}> = [];

    for (const item of rawEntries) {
      const email = typeof item?.email === 'string' ? item.email.trim().toLowerCase() : '';
      const refreshToken = typeof item?.refreshToken === 'string' ? item.refreshToken.trim() : '';
      const clientId = typeof item?.clientId === 'string' ? item.clientId.trim() : '';
      if (
        !EMAIL_BASIC_RE.test(email) ||
        !UUID_RE.test(clientId) ||
        refreshToken.length < 20 ||
        refreshToken.length > 4096 ||
        /[\r\n\0]/.test(refreshToken)
      ) {
        failed.push({email: email || '(invalid)', error: 'ফরম্যাট সঠিক নয়'});
        continue;
      }
      const atIdx = email.indexOf('@');
      const baseUser = email.slice(0, atIdx).split('+')[0];
      const domain = email.slice(atIdx + 1);
      const id = makeOutlookRecordId(ownerScope, email);
      const candidate: OutlookAccount = {
        id,
        email,
        baseUser,
        domain,
        refreshToken,
        clientId,
        accessToken: '',
        accessTokenExpiresAt: 0,
        mode: null,
        addedAt: Date.now(),
        isAdminManaged: false,
        visibility: 'owner',
      };
      try {
        if (!skipVerify) {
          await verifyAndSyncOutlookAccount(candidate, {
            sanitizeEmailBody,
            htmlToPlainText,
            extractVerificationCodes,
            buildEmlContent,
          });
        }
        saveOutlookAccount({
          id: candidate.id,
          email: candidate.email,
          baseUser: candidate.baseUser,
          domain: candidate.domain,
          refreshToken: candidate.refreshToken,
          clientId: candidate.clientId,
          accessToken: candidate.accessToken,
          accessTokenExpiresAt: candidate.accessTokenExpiresAt,
          mode: candidate.mode,
          ownerUserId: userCtx?.user.id ?? null,
          ownerClientId: viewerClientId,
          isAdminManaged: false,
          visibility: 'owner',
        });
        added.push(email);
      } catch (err) {
        failed.push({
          email,
          error: err instanceof Error ? err.message : 'টোকেন যাচাই করা যায়নি',
        });
      }
    }

    hydrateSessionOutlookAccounts(session, userCtx?.user.id ?? null, viewerClientId);
    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);

    if (added.length === 0) {
      res.status(400).json({
        error: failed[0]?.error || 'কোনো Outlook অ্যাকাউন্ট যুক্ত করা যায়নি।',
        added,
        failed,
        snapshot,
      });
      return;
    }

    res.status(201).json({ok: true, added, failed, snapshot});
  });

  app.post('/api/outlook/accounts/:id/select', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    hydrateSessionOutlookAccounts(session, userCtx?.user.id ?? null, clientId);
    const acc = session.outlookAccounts.get(accId);
    if (!acc) {
      res.status(404).json({error: 'Outlook অ্যাকাউন্টটি পাওয়া যায়নি।'});
      return;
    }

    try {
      if (session.providerId !== 'outlook') {
        await cleanupUpstreamMailbox(session);
      }
      session.providerId = 'outlook';
      session.activeOutlookId = acc.id;
      const aliasTag = generateOutlookAliasTag();
      session.emailUser = `${acc.baseUser}+${aliasTag}`;
      session.domain = acc.domain;
      session.alias = aliasTag;
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();
      session.lastOutlookPollAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;

      await syncSessionMessages(session);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
    } catch (err) {
      res.status(502).json({
        error: err instanceof Error ? err.message : 'Outlook ইনবক্স লোড করা যায়নি।',
      });
    }
  });

  app.post('/api/outlook/accounts/:id/rotate', requireInboxSession, (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    const userCtx = getUserFromHeader(req);
    const viewerClientId = getClientIdFromHeader(req);
    hydrateSessionOutlookAccounts(session, userCtx?.user.id ?? null, viewerClientId);
    const acc = session.outlookAccounts.get(accId);
    if (!acc) {
      res.status(404).json({error: 'Outlook অ্যাকাউন্টটি পাওয়া যায়নি।'});
      return;
    }
    const aliasTag = generateOutlookAliasTag();
    session.providerId = 'outlook';
    session.activeOutlookId = acc.id;
    session.emailUser = `${acc.baseUser}+${aliasTag}`;
    session.domain = acc.domain;
    session.alias = aliasTag;
    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);
    res.json(snapshot);
  });

  app.delete('/api/outlook/accounts/:id', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    const dbRow = findOutlookAccountById(accId);
    if (!dbRow) {
      if (!session.outlookAccounts.has(accId)) {
        res.status(404).json({error: 'Outlook অ্যাকাউন্টটি পাওয়া যায়নি।'});
        return;
      }
    } else {
      if (dbRow.is_admin_managed === 1) {
        res.status(403).json({error: 'অ্যাডমিন কর্তৃক যুক্ত Outlook অ্যাকাউন্ট মুছে ফেলা যাবে না।'});
        return;
      }
      const isOwnerUser = Boolean(userCtx && dbRow.owner_user_id === userCtx.user.id);
      const isOwnerClient = Boolean(clientId && dbRow.owner_client_id === clientId);
      if (!isOwnerUser && !isOwnerClient) {
        res.status(403).json({error: 'এই Outlook অ্যাকাউন্টটি মুছে ফেলার অনুমতি নেই।'});
        return;
      }
      deleteOutlookAccountById(accId);
    }
    session.outlookAccounts.delete(accId);

    if (session.activeOutlookId === accId) {
      const nextAcc = Array.from(session.outlookAccounts.values())[0];
      if (nextAcc) {
        const aliasTag = generateOutlookAliasTag();
        session.activeOutlookId = nextAcc.id;
        session.providerId = 'outlook';
        session.emailUser = `${nextAcc.baseUser}+${aliasTag}`;
        session.domain = nextAcc.domain;
        session.alias = aliasTag;
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        await syncSessionMessages(session).catch(() => undefined);
      } else {
        const catalog = await getDomainCatalog();
        const fallback = pickFreshDomain(catalog);
        const user = generateRealisticUsername();
        session.activeOutlookId = null;
        session.providerId = fallback.providerId;
        session.emailUser = user;
        session.domain = fallback.domain;
        session.alias = '';
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        await syncSessionMessages(session).catch(() => undefined);
      }
    }

    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);
    res.json(snapshot);
  });

  app.get('/api/messages/:id', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const messageId = String(req.params.id ?? '').trim();
    if (!MESSAGE_ID_PATTERN.test(messageId)) {
      res.status(400).json({error: 'অবৈধ মেসেজ আইডি।'});
      return;
    }
    try {
      const detail = await fetchUpstreamMessageDetail(session, messageId);
      if (!detail) {
        res.status(404).json({error: 'মেসেজটি পাওয়া যায়নি বা মুছে ফেলা হয়েছে।'});
        return;
      }
      session.readIds.add(messageId);
      session.messages = session.messages.map((m) =>
        m.id === messageId ? {...m, read: true} : m,
      );
      res.json(detail);
    } catch {
      res.status(502).json({error: 'মেইলটি লোড করা যায়নি। আবার চেষ্টা করুন।'});
    }
  });

  app.get('/api/messages/:id/raw', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const messageId = String(req.params.id ?? '').trim();
    if (!MESSAGE_ID_PATTERN.test(messageId)) {
      res.status(400).json({error: 'অবৈধ মেসেজ আইডি।'});
      return;
    }
    try {
      const detail = await fetchUpstreamMessageDetail(session, messageId);
      if (!detail) {
        res.status(404).json({error: 'মেইলটি পাওয়া যায়নি।'});
        return;
      }
      res.setHeader('Content-Type', 'message/rfc822; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="bartadrop-${messageId}.eml"`);
      res.send(detail.rawSource);
    } catch {
      res.status(502).json({error: 'মেইল ডাউনলোড করা যায়নি।'});
    }
  });

  app.delete('/api/messages/:id', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const messageId = String(req.params.id ?? '').trim();
    if (!MESSAGE_ID_PATTERN.test(messageId)) {
      res.status(400).json({error: 'অবৈধ মেসেজ আইডি।'});
      return;
    }
    try {
      await deleteUpstreamMessage(session, messageId);
      session.messages = session.messages.filter((m) => m.id !== messageId);
      session.detailCache.delete(messageId);
      session.knownIds.delete(messageId);
      session.readIds.delete(messageId);
      broadcastEvent(session, 'message:deleted', {id: messageId});
      res.json({ok: true, id: messageId});
    } catch {
      res.status(502).json({error: 'মেইলটি মুছে ফেলা যায়নি।'});
    }
  });

  app.delete('/api/inbox', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    destroySession(session.token);
    res.json({ok: true});
  });

  // Ephemeral BYO Gmail OAuth account endpoints (passwords never accepted or stored)
  app.post('/api/gmail/accounts', requireInboxSession, async (req: AuthedRequest, res) => {
    if (!getBooleanSetting('enable_gmail_oauth', true)) {
      res.status(403).json({error: 'Gmail সংযোগ বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
      return;
    }
    const session = req.inboxSession!;
    const ip = getClientIp(req);
    if (!checkRateLimit(`gmail:${ip}`, 25, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }
    if (session.gmailAccounts.size >= 50) {
      res.status(400).json({error: 'একটি সেশনে সর্বোচ্চ ৫০টি Gmail অ্যাকাউন্ট যোগ করা যাবে।'});
      return;
    }

    const email = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
    const refreshToken =
      typeof req.body?.refreshToken === 'string' ? req.body.refreshToken.trim() : '';
    const clientId = typeof req.body?.clientId === 'string' ? req.body.clientId.trim() : '';
    const clientSecret =
      typeof req.body?.clientSecret === 'string' ? req.body.clientSecret.trim() : '';

    if (!EMAIL_BASIC_RE.test(email)) {
      res.status(400).json({error: 'সঠিক Gmail ইমেইল ঠিকানা দিন।'});
      return;
    }
    if (!clientId || clientId.length < 10 || clientId.length > 256 || /[\r\n\0]/.test(clientId)) {
      res.status(400).json({error: 'সঠিক Google OAuth Client ID দিন।'});
      return;
    }
    if (refreshToken.length < 20 || refreshToken.length > 4096 || /[\r\n\0]/.test(refreshToken)) {
      res.status(400).json({error: 'সঠিক Google OAuth Refresh Token দিন।'});
      return;
    }

    const atIdx = email.indexOf('@');
    const baseUser = email.slice(0, atIdx).split('+')[0];
    const domain = email.slice(atIdx + 1);
    const id = crypto.createHash('sha1').update(`gmail:${email}`).digest('hex').slice(0, 16);

    const candidate: GmailAccount = {
      id,
      email,
      baseUser,
      domain,
      refreshToken,
      clientId,
      clientSecret,
      accessToken: '',
      accessTokenExpiresAt: 0,
      mode: null,
      addedAt: Date.now(),
    };

    try {
      const details = await verifyAndSyncGmailAccount(candidate, {
        sanitizeEmailBody,
        htmlToPlainText,
        extractVerificationCodes,
        buildEmlContent,
      });

      await cleanupUpstreamMailbox(session);
      session.gmailAccounts.set(id, candidate);
      session.activeGmailId = id;
      session.activeOutlookId = null;
      session.providerId = 'gmail';
      const aliasTag = generateOutlookAliasTag();
      session.emailUser = `${candidate.baseUser}+${aliasTag}`;
      session.domain = candidate.domain;
      session.alias = aliasTag;
      session.lastGmailPollAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();

      for (const d of details) {
        session.detailCache.set(d.id, d);
        session.knownIds.add(d.id);
      }
      session.messages = details
        .map(({rawSource: _r, sanitizedHtml: _h, plainText: _p, replyTo: _rt, ...summary}) => summary)
        .sort((a, b) => b.timestamp - a.timestamp);

      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.status(201).json(snapshot);
    } catch (err) {
      res.status(401).json({
        error: err instanceof Error ? err.message : 'Gmail অ্যাকাউন্টে সংযোগ করা যায়নি।',
      });
    }
  });

  app.post('/api/gmail/accounts/:id/select', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    const acc = session.gmailAccounts.get(accId);
    if (!acc) {
      res.status(404).json({error: 'Gmail অ্যাকাউন্টটি পাওয়া যায়নি।'});
      return;
    }

    try {
      if (session.providerId !== 'gmail') {
        await cleanupUpstreamMailbox(session);
      }
      session.providerId = 'gmail';
      session.activeGmailId = acc.id;
      session.activeOutlookId = null;
      const aliasTag = generateOutlookAliasTag();
      session.emailUser = `${acc.baseUser}+${aliasTag}`;
      session.domain = acc.domain;
      session.alias = aliasTag;
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();
      session.lastGmailPollAt = Date.now();
      session.expiresAt = Date.now() + SESSION_TTL_MS;

      await syncSessionMessages(session);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
    } catch (err) {
      res.status(502).json({
        error: err instanceof Error ? err.message : 'Gmail ইনবক্স লোড করা যায়নি।',
      });
    }
  });

  app.post('/api/gmail/accounts/:id/rotate', requireInboxSession, (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    const acc = session.gmailAccounts.get(accId);
    if (!acc) {
      res.status(404).json({error: 'Gmail অ্যাকাউন্টটি পাওয়া যায়নি।'});
      return;
    }
    const aliasTag = generateOutlookAliasTag();
    session.providerId = 'gmail';
    session.activeGmailId = acc.id;
    session.activeOutlookId = null;
    session.emailUser = `${acc.baseUser}+${aliasTag}`;
    session.domain = acc.domain;
    session.alias = aliasTag;
    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);
    res.json(snapshot);
  });

  app.delete('/api/gmail/accounts/:id', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const accId = String(req.params.id ?? '').trim();
    if (!session.gmailAccounts.has(accId)) {
      res.status(404).json({error: 'Gmail অ্যাকাউন্টটি পাওয়া যায়নি।'});
      return;
    }
    session.gmailAccounts.delete(accId);

    if (session.activeGmailId === accId) {
      const nextGmail = Array.from(session.gmailAccounts.values())[0];
      if (nextGmail) {
        const aliasTag = generateOutlookAliasTag();
        session.activeGmailId = nextGmail.id;
        session.providerId = 'gmail';
        session.emailUser = `${nextGmail.baseUser}+${aliasTag}`;
        session.domain = nextGmail.domain;
        session.alias = aliasTag;
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        await syncSessionMessages(session).catch(() => undefined);
      } else {
        const catalog = await getDomainCatalog();
        const fallback = pickFreshDomain(catalog);
        session.activeGmailId = null;
        session.providerId = fallback.providerId;
        session.emailUser = generateRealisticUsername();
        session.domain = fallback.domain;
        session.alias = '';
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        await syncSessionMessages(session).catch(() => undefined);
      }
    }

    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);
    res.json(snapshot);
  });

  // Regular username/password signup & login with 3-strike multi-account protection, IP lock & VPN guard
  app.post('/api/auth/signup', async (req, res) => {
    const ip = getClientIp(req);
    const clientId = getClientIdFromHeader(req) ?? '';
    if (!checkRateLimit(`signup:${ip}`, 15, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }

    const lock = isIpOrDeviceLocked(ip, clientId);
    if (lock) {
      res.status(403).json({
        error: 'আপনার আইপি ও অ্যাকাউন্ট স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত নতুন অ্যাকাউন্ট খুলতে পারবেন না।',
        code: 'IP_LOCKED',
      });
      return;
    }

    const features = getAppFeatures();
    if (features.blockVpnProxy) {
      const vpnCheck = await detectVpnOrProxy(req, ip);
      if (vpnCheck.isVpnOrProxy) {
        if (checkRateLimit(`vpnalert:${ip}`, 1, 5 * 60_000)) {
          createSecurityAlert({
            type: 'vpn_blocked',
            severity: 'warning',
            message: `VPN/প্রক্সি ব্যবহার করে সাইনআপের চেষ্টা ব্লক করা হয়েছে (${vpnCheck.provider || 'Unknown'})।`,
            ip,
            deviceId: clientId,
          });
        }
        res.status(403).json({
          error: 'VPN বা প্রক্সি দিয়ে অ্যাকাউন্ট তৈরি করা যাবে না। অনুগ্রহ করে VPN বন্ধ করে চেষ্টা করুন।',
          code: 'VPN_BLOCKED',
        });
        return;
      }
    }

    if (!features.allowSignup) {
      res.status(403).json({error: 'নতুন অ্যাকাউন্ট তৈরি বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
      return;
    }
    const username =
      typeof req.body?.username === 'string' ? req.body.username.trim().toLowerCase() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    if (!/^[a-z0-9][a-z0-9._-]{2,29}$/i.test(username)) {
      res.status(400).json({error: 'ইউজারনেম ৩ থেকে ৩০ অক্ষরের হতে হবে (ইংরেজি অক্ষর, সংখ্যা, ডট বা আন্ডারস্কোর)।'});
      return;
    }
    if (password.length < 6 || password.length > 128) {
      res.status(400).json({error: 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে।'});
      return;
    }

    // Check existing account from the same IP or Device (anti-multi-account 3-strike ban)
    if (features.enforceSingleAccount) {
      const existingOwner = findExistingUserByIpOrDevice(ip, clientId);
      if (existingOwner) {
        const maxStrikes = Math.min(10, Math.max(1, getIntSetting('max_multi_account_strikes', 3)));
        const strikeCount = recordMultiAccountStrike({
          ip,
          deviceId: clientId,
          existingUserId: existingOwner.id,
          existingUsername: existingOwner.username,
          attemptedUsername: username,
        });

        if (strikeCount >= maxStrikes) {
          const banReason = `একাধিক অ্যাকাউন্ট তৈরির চেষ্টা (${strikeCount}/${maxStrikes} স্ট্রাইক): "${existingOwner.username}" এবং "${username}"`;
          // 1. Permanently ban the existing account
          banUserPermanently(existingOwner.id, banReason);

          // 2. Record & permanently ban the attempted second account too (if username not already taken)
          let duplicateUser: UserRow | null = findUserByUsername(username);
          if (!duplicateUser) {
            duplicateUser = createUser(username, password);
            setUserSignupMeta(duplicateUser.id, ip, clientId);
          }
          if (duplicateUser.id !== existingOwner.id) {
            banUserPermanently(duplicateUser.id, banReason);
          }

          // 3. Permanently lock IP + device
          lockIpAddress({
            ip,
            deviceId: clientId,
            reason: banReason,
            relatedUserId: existingOwner.id,
            relatedUsername: existingOwner.username,
          });

          // 4. Send high-priority alert directly to Admin Panel
          createSecurityAlert({
            type: 'multi_account_ban',
            severity: 'critical',
            message: `অটো-ব্যান! "${existingOwner.username}" ও "${username}" — একই আইপি/ডিভাইস থেকে ${maxStrikes} বার অ্যাকাউন্ট খোলার চেষ্টায় উভয় আইডি ও আইপি স্থায়ীভাবে লক করা হয়েছে।`,
            userId: existingOwner.id,
            username: existingOwner.username,
            relatedUserId: duplicateUser.id,
            relatedUsername: duplicateUser.username,
            ip,
            deviceId: clientId,
          });

          clearUserAuthCookie(res);
          res.status(403).json({
            error: `সতর্কতা অতিক্রম (${strikeCount}/${maxStrikes})! আপনার আগের অ্যাকাউন্ট "${existingOwner.username}" ও নতুন অ্যাকাউন্ট "${username}" উভয়টি এবং আপনার আইপি স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত প্রবেশ করতে পারবেন না।`,
            code: 'MULTI_ACCOUNT_BANNED',
            strikeCount,
            maxStrikes,
          });
          return;
        }

        const remaining = maxStrikes - strikeCount;
        createSecurityAlert({
          type: 'multi_account_strike',
          severity: 'warning',
          message: `একাধিক অ্যাকাউন্ট তৈরির সতর্কতা (${strikeCount}/${maxStrikes}): "${existingOwner.username}" থাকা অবস্থায় "${username}" খোলার চেষ্টা।`,
          userId: existingOwner.id,
          username: existingOwner.username,
          relatedUsername: username,
          ip,
          deviceId: clientId,
        });

        res.status(409).json({
          error: `সতর্কতা (${strikeCount}/${maxStrikes}): এই ডিভাইস/আইপি থেকে ইতিমধ্যেই একটি অ্যাকাউন্ট ("${existingOwner.username}") খোলা আছে। একই ইউজার একাধিক অ্যাকাউন্ট করতে পারবেন না। আর ${remaining} বার চেষ্টা করলে উভয় আইডি ও আইপি স্থায়ীভাবে ব্যান হবে!`,
          code: 'MULTI_ACCOUNT_WARNING',
          strikeCount,
          maxStrikes,
        });
        return;
      }
    }

    if (findUserByUsername(username)) {
      res.status(409).json({error: 'এই ইউজারনেমটি ইতিমধ্যেই ব্যবহৃত হচ্ছে। অন্য নাম দিন।'});
      return;
    }
    const user = createUser(username, password);
    setUserSignupMeta(user.id, ip, clientId);
    if (clientId) {
      adoptGuestOutlookAccountsForUser(clientId, user.id);
      adoptGuestSubdomainsForUser(clientId, user.id);
    }
    const userToken = createUserSession(user.id, AUTH_SESSION_TTL_MS);
    setUserAuthCookie(res, userToken);
    res.status(201).json({
      token: userToken,
      user: toPublicUser(user),
    });
  });

  app.post('/api/auth/login', async (req, res) => {
    const ip = getClientIp(req);
    const clientId = getClientIdFromHeader(req) ?? '';
    if (!checkRateLimit(`login:${ip}`, 20, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }

    const lock = isIpOrDeviceLocked(ip, clientId);
    if (lock) {
      clearUserAuthCookie(res);
      res.status(403).json({
        error: 'আপনার আইপি ও অ্যাকাউন্ট স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত লগইন করতে পারবেন না।',
        code: 'IP_LOCKED',
      });
      return;
    }

    const features = getAppFeatures();
    if (features.blockVpnProxy) {
      const vpnCheck = await detectVpnOrProxy(req, ip);
      if (vpnCheck.isVpnOrProxy) {
        if (checkRateLimit(`vpnalert:${ip}`, 1, 5 * 60_000)) {
          createSecurityAlert({
            type: 'vpn_blocked',
            severity: 'warning',
            message: `VPN/প্রক্সি ব্যবহার করে লগইনের চেষ্টা ব্লক করা হয়েছে (${vpnCheck.provider || 'Unknown'})।`,
            ip,
            deviceId: clientId,
          });
        }
        res.status(403).json({
          error: 'VPN বা প্রক্সি দিয়ে লগইন করা যাবে না। অনুগ্রহ করে VPN বন্ধ করে চেষ্টা করুন।',
          code: 'VPN_BLOCKED',
        });
        return;
      }
    }

    const username =
      typeof req.body?.username === 'string' ? req.body.username.trim().toLowerCase() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    const cooldownKeys = [`user:${username || 'unknown'}:${ip}`, `user-ip:${ip}`];
    const activeCooldown = checkLoginCooldown(cooldownKeys);
    if (activeCooldown.blocked) {
      res.setHeader('Retry-After', String(activeCooldown.retryAfterSeconds));
      res.status(429).json({
        error: `বারবার ভুল পাসওয়ার্ড দেওয়ার কারণে লগইন সাময়িকভাবে লক করা হয়েছে। ${activeCooldown.retryAfterSeconds} সেকেন্ড পর আবার চেষ্টা করুন।`,
        code: 'LOGIN_COOLDOWN',
        retryAfterSeconds: activeCooldown.retryAfterSeconds,
        failedCount: activeCooldown.failedCount,
        lockedUntil: activeCooldown.lockedUntil,
      });
      return;
    }

    const user = findUserByUsername(username);
    if (!user || !verifyPassword(password, user.password_hash)) {
      const userState = recordFailedLoginAttempt({
        key: `user:${username || 'unknown'}:${ip}`,
        scope: 'user',
        username: username || 'unknown',
        ip,
      });
      const ipState = recordFailedLoginAttempt({
        key: `user-ip:${ip}`,
        scope: 'user',
        username: username || 'unknown',
        ip,
      });
      const retryAfterSeconds = Math.max(userState.retryAfterSeconds, ipState.retryAfterSeconds);
      const failedCount = Math.max(userState.failedCount, ipState.failedCount);
      const lockedUntil = Math.max(userState.lockedUntil, ipState.lockedUntil);
      if (retryAfterSeconds > 0) {
        res.setHeader('Retry-After', String(retryAfterSeconds));
        res.status(429).json({
          error: `পাসওয়ার্ড সঠিক নয়। নিরাপত্তার জন্য ${retryAfterSeconds} সেকেন্ড পর আবার চেষ্টা করুন।`,
          code: 'LOGIN_COOLDOWN',
          retryAfterSeconds,
          failedCount,
          lockedUntil,
        });
        return;
      }
      res.status(401).json({
        error: 'ইউজারনেম বা পাসওয়ার্ড সঠিক নয়। পরেরবার ভুল করলে অপেক্ষার সময় (টাইমার) চালু হবে।',
        code: 'INVALID_CREDENTIALS',
        failedCount,
      });
      return;
    }
    resetLoginCooldown(cooldownKeys);
    if (user.banned === 1) {
      clearUserAuthCookie(res);
      res.status(403).json({
        error: `এই অ্যাকাউন্টটি স্থায়ীভাবে ব্যান করা হয়েছে।${user.ban_reason ? ` কারণ: ${user.ban_reason}` : ''}`,
        code: 'ACCOUNT_BANNED',
      });
      return;
    }
    if (user.disabled === 1) {
      clearUserAuthCookie(res);
      res.status(403).json({error: 'এই অ্যাকাউন্টটি অ্যাডমিন দ্বারা স্থগিত করা হয়েছে।'});
      return;
    }

    updateUserLastSeenNetwork(user.id, ip, clientId);
    if (clientId) {
      adoptGuestOutlookAccountsForUser(clientId, user.id);
      adoptGuestSubdomainsForUser(clientId, user.id);
    }
    const userToken = createUserSession(user.id, AUTH_SESSION_TTL_MS);
    setUserAuthCookie(res, userToken);
    res.json({
      token: userToken,
      user: toPublicUser(user),
    });
  });

  app.post('/api/auth/logout', (req, res) => {
    const userCtx = getUserFromHeader(req);
    if (userCtx) deleteUserSessionByToken(userCtx.token);
    clearUserAuthCookie(res);
    res.json({ok: true});
  });

  app.get('/api/auth/me', async (req, res) => {
    const ip = getClientIp(req);
    const clientId = getClientIdFromHeader(req) ?? '';
    const lock = isIpOrDeviceLocked(ip, clientId);
    if (lock) {
      clearUserAuthCookie(res);
      res.status(403).json({
        error: 'আপনার আইপি ও অ্যাকাউন্ট স্থায়ীভাবে ব্যান করা হয়েছে।',
        code: 'IP_LOCKED',
      });
      return;
    }
    const features = getAppFeatures();
    if (features.blockVpnProxy) {
      const vpnCheck = await detectVpnOrProxy(req, ip);
      if (vpnCheck.isVpnOrProxy) {
        res.status(403).json({
          error: 'VPN বা প্রক্সি দিয়ে প্রবেশ করা যাবে না। অনুগ্রহ করে VPN বন্ধ করুন।',
          code: 'VPN_BLOCKED',
        });
        return;
      }
    }
    const userCtx = getUserFromHeader(req);
    if (!userCtx) {
      res.status(401).json({error: 'লগইন করা নেই।'});
      return;
    }
    if (userCtx.user.banned === 1 || userCtx.user.disabled === 1) {
      deleteUserSessionByToken(userCtx.token);
      clearUserAuthCookie(res);
      res.status(403).json({
        error:
          userCtx.user.banned === 1
            ? 'আপনার অ্যাকাউন্টটি স্থায়ীভাবে ব্যান করা হয়েছে।'
            : 'এই অ্যাকাউন্টটি স্থগিত করা হয়েছে।',
        code: 'ACCOUNT_BANNED',
      });
      return;
    }
    res.json({
      token: userCtx.token,
      user: toPublicUser(userCtx.user),
    });
  });

  // Activation Key status & user redemption endpoints
  app.get('/api/activation/status', (req, res) => {
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    res.json(getActivationStatusForViewer(userCtx?.user ?? null, clientId));
  });

  app.post('/api/activation/redeem', (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`actredeem:${ip}`, 20, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    const features = getAppFeatures();
    if (!features.enableActivationKeys && !(userCtx && userCtx.user.activation_required === 1)) {
      res.status(403).json({error: 'অ্যাক্টিভেশন কি সিস্টেম বর্তমানে বন্ধ আছে।'});
      return;
    }
    const code = typeof req.body?.code === 'string' ? req.body.code.trim().toUpperCase() : '';
    if (!code || code.length < 4 || code.length > 64) {
      res.status(400).json({error: 'সঠিক অ্যাক্টিভেশন কি দিন।'});
      return;
    }
    const result = redeemActivationKey({
      code,
      user: userCtx?.user ?? null,
      clientId,
    });
    if (!result.ok) {
      res.status(400).json({error: result.error});
      return;
    }
    const freshUser = userCtx ? findUserById(userCtx.user.id) : null;
    res.json({
      ok: true,
      code: result.code,
      durationDays: result.durationDays,
      validUntil: result.validUntil,
      status: getActivationStatusForViewer(freshUser, clientId),
    });
  });

  // MailGen-style direct inbox fetcher for serial bulk reading (never stores or logs credentials)
  app.post('/api/get-inbox/fetch', async (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`getinbox:${ip}`, 90, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত অনুরোধ পাঠানো হয়েছে। কয়েক সেকেন্ড পর আবার চেষ্টা করুন।'});
      return;
    }
    const rawMode = typeof req.body?.mode === 'string' ? req.body.mode.trim() : 'graph';
    const mode: DirectInboxMode =
      rawMode === 'oauth2_imap' || rawMode === 'roundcube' ? rawMode : 'graph';
    const email = typeof req.body?.email === 'string' ? req.body.email.trim().toLowerCase() : '';
    const refreshToken = typeof req.body?.refreshToken === 'string' ? req.body.refreshToken.trim() : '';
    const clientId = typeof req.body?.clientId === 'string' ? req.body.clientId.trim() : '';
    const clientSecret = typeof req.body?.clientSecret === 'string' ? req.body.clientSecret.trim() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    const host = typeof req.body?.host === 'string' ? req.body.host.trim() : '';
    const rawPort = Number(req.body?.port);
    const port = Number.isInteger(rawPort) && rawPort >= 1 && rawPort <= 65535 ? rawPort : undefined;

    if (!EMAIL_BASIC_RE.test(email)) {
      res.status(400).json({error: 'সঠিক ইমেইল ঠিকানা দিন।'});
      return;
    }

    try {
      const result = await fetchInboxDirect(
        {
          mode,
          email,
          refreshToken,
          clientId,
          clientSecret: clientSecret || undefined,
          password,
          host: host || undefined,
          port,
        },
        {
          sanitizeEmailBody,
          htmlToPlainText,
          extractVerificationCodes,
          buildEmlContent,
        },
      );
      const messages = result.messages.map((m) => ({
        id: m.id,
        from: m.from,
        subject: m.subject,
        excerpt: m.excerpt,
        date: m.date,
        timestamp: m.timestamp,
        read: m.read,
        recipient: m.recipient,
        hasAttachments: m.hasAttachments,
        contentType: m.contentType,
        sanitizedHtml: m.sanitizedHtml,
        plainText: m.plainText,
        detectedCodes: m.detectedCodes,
      }));
      res.json({
        ok: true,
        email,
        modeUsed: result.modeUsed,
        count: messages.length,
        latestCode: messages.find((m) => m.detectedCodes.length > 0)?.detectedCodes[0] ?? null,
        messages,
      });
    } catch (err) {
      res.status(400).json({
        error: err instanceof Error ? err.message : 'ইনবক্স পড়া যায়নি।',
      });
    }
  });

  // Sync visible Outlook accounts into an existing session (called after login/logout)
  app.post('/api/outlook/sync-viewer', requireInboxSession, (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    hydrateSessionOutlookAccounts(session, userCtx?.user.id ?? null, clientId);
    const snapshot = toSnapshot(session);
    broadcastEvent(session, 'session:updated', snapshot);
    res.json(snapshot);
  });

  // Logged-in user Cloudflare custom domain management
  const getWebhookUrl = (req: Request) => {
    const appUrl = (process.env.APP_URL || process.env.RENDER_EXTERNAL_URL || '')
      .trim()
      .replace(/\/+$/, '');
    if (appUrl && /^https?:\/\//i.test(appUrl)) return `${appUrl}/api/webhooks/cloudflare`;
    const proto = String(req.headers['x-forwarded-proto'] ?? req.protocol ?? 'https').split(',')[0].trim();
    const host = String(req.headers['x-forwarded-host'] ?? req.headers.host ?? 'localhost:3000').split(',')[0].trim();
    return `${proto}://${host}/api/webhooks/cloudflare`;
  };

  app.get('/api/user/domains', (req, res) => {
    const userCtx = getUserFromHeader(req);
    if (!userCtx) {
      res.status(401).json({error: 'কাস্টম ডোমেন দেখতে লগইন করুন।'});
      return;
    }
    const webhookUrl = getWebhookUrl(req);
    const domains = listDomainsForUser(userCtx.user.id).map((d) => ({
      id: d.id,
      domain: d.domain,
      enabled: d.enabled === 1,
      webhookSecret: d.webhook_secret,
      webhookUrl,
      createdAt: d.created_at,
    }));
    res.json({domains, webhookUrl});
  });

  // Automatic Cloudflare custom domain registration + optional API auto-provisioning + instant email generation
  app.post('/api/public/domains', async (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`pubdom:${ip}`, 15, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত অনুরোধ পাঠানো হয়েছে। কিছুক্ষণ পর চেষ্টা করুন।'});
      return;
    }
    if (!getBooleanSetting('enable_cloudflare_user_domains', true)) {
      res.status(403).json({error: 'নতুন Cloudflare ডোমেন যুক্ত করা বর্তমানে অ্যাডমিন দ্বারা বন্ধ আছে।'});
      return;
    }
    const rawDomain =
      typeof req.body?.domain === 'string'
        ? req.body.domain
            .trim()
            .toLowerCase()
            .replace(/^https?:\/\//, '')
            .replace(/\/.*$/, '')
            .replace(/^.*@/, '')
        : '';
    if (!DOMAIN_HOSTNAME_RE.test(rawDomain) || rawDomain.length > 120) {
      res.status(400).json({error: 'সঠিক ডোমেন নাম দিন (যেমন: mail.example.com)।'});
      return;
    }
    if (RESERVED_CUSTOM_DOMAINS.has(rawDomain)) {
      res.status(400).json({
        error: 'gmail.com বা outlook.com এর মতো পাবলিক ডোমেন Cloudflare হিসেবে যোগ করা যাবে না। আপনার নিজের ডোমেন দিন।',
      });
      return;
    }
    const cfApiToken =
      typeof req.body?.cfApiToken === 'string' ? req.body.cfApiToken.trim() : '';
    const cfAccountId =
      typeof req.body?.cfAccountId === 'string' ? req.body.cfAccountId.trim() : '';
    const webhookUrl = getWebhookUrl(req);
    const userCtx = getUserFromHeader(req);

    let domainRow = findCustomDomainByName(rawDomain);
    let alreadyRegistered = false;

    if (domainRow) {
      alreadyRegistered = true;
      if (domainRow.enabled !== 1) {
        res.status(403).json({error: 'এই ডোমেনটি অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
        return;
      }
    } else {
      domainRow = createCustomDomain({
        domain: rawDomain,
        ownerUserId: userCtx?.user.id ?? null,
        isGlobal: true,
        cfAutoStatus: cfApiToken ? 'provisioning' : 'ready',
      });
    }

    const resolvedCf = resolveCloudflareConfig();
    const effectiveCfToken = cfApiToken || resolvedCf.apiToken;
    const effectiveCfAccountId = cfAccountId || resolvedCf.accountId;

    // Optional real Cloudflare API auto-setup (never logs tokens; uses saved vault token automatically if available)
    let autoSetup = null;
    if (effectiveCfToken) {
      const canProvision = !alreadyRegistered || (userCtx && domainRow.owner_user_id === userCtx.user.id);
      if (canProvision) {
        autoSetup = await autoProvisionCloudflareDomain({
          domain: domainRow.domain,
          apiToken: effectiveCfToken,
          accountId: effectiveCfAccountId || undefined,
          webhookUrl,
          webhookSecret: domainRow.webhook_secret,
        });
        updateCustomDomainCfMeta(domainRow.id, {
          cfZoneId: autoSetup.zoneId,
          cfWorkerName: autoSetup.workerName,
          cfAutoStatus: autoSetup.ok ? 'auto_connected' : 'partial',
        });
      }
    }

    // Automatically generate & activate a fresh email address on this domain in the caller's inbox session
    let autoSessionSnapshot = null;
    const bearerToken = extractBearerToken(req);
    const activeSession = bearerToken ? sessions.get(bearerToken) : undefined;
    if (activeSession && Date.now() < activeSession.expiresAt) {
      await cleanupUpstreamMailbox(activeSession);
      activeSession.providerId = 'cloudflare';
      activeSession.activeOutlookId = null;
      activeSession.activeGmailId = null;
      activeSession.emailUser = generateRealisticUsername();
      activeSession.domain = domainRow.domain;
      activeSession.upstreamToken = '';
      activeSession.alias = '';
      activeSession.messages = [];
      activeSession.detailCache.clear();
      activeSession.knownIds.clear();
      activeSession.readIds.clear();
      activeSession.expiresAt = Date.now() + SESSION_TTL_MS;
      await syncSessionMessages(activeSession).catch(() => undefined);
      autoSessionSnapshot = toSnapshot(activeSession);
      broadcastEvent(activeSession, 'session:updated', autoSessionSnapshot);
    }

    const canRevealSecret = !alreadyRegistered || (userCtx && domainRow.owner_user_id === userCtx.user.id);
    res.status(alreadyRegistered ? 200 : 201).json({
      alreadyRegistered,
      domain: {
        id: domainRow.id,
        domain: domainRow.domain,
        enabled: true,
        webhookSecret: canRevealSecret ? domainRow.webhook_secret : '',
        webhookUrl,
        cfAutoStatus: autoSetup ? (autoSetup.ok ? 'auto_connected' : 'partial') : domainRow.cf_auto_status,
        workerName: autoSetup?.workerName ?? domainRow.cf_worker_name ?? null,
        createdAt: domainRow.created_at,
      },
      autoSetup,
      workerCode: canRevealSecret ? buildCloudflareWorkerCode(webhookUrl, domainRow.webhook_secret) : '',
      session: autoSessionSnapshot,
    });
  });

  // Temporary auto-expiring Cloudflare subdomains (1h default TTL, manual delete, unlimited or admin-limited)
  app.get('/api/cloudflare/subdomains', (req, res) => {
    purgeExpiredCloudflareSubdomains();
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    const limit = Math.max(0, getIntSetting('max_subdomains_per_user', 0));
    const ttlMinutes = Math.min(1440, Math.max(5, getIntSetting('subdomain_ttl_minutes', 60)));

    const globalDomains = listGlobalEnabledDomains().map((d) => d.domain);
    const userDomains = userCtx
      ? listDomainsForUser(userCtx.user.id)
          .filter((d) => d.enabled === 1)
          .map((d) => d.domain)
      : [];
    const parentDomains = Array.from(new Set([...globalDomains, ...userDomains])).sort();

    const rows = listCloudflareSubdomainsForViewer({
      userId: userCtx?.user.id ?? null,
      clientId,
    });
    res.json({
      subdomains: rows.map((r) => ({
        id: r.id,
        subdomain: r.subdomain,
        parentDomain: r.parent_domain,
        createdAt: r.created_at,
        expiresAt: r.expires_at,
      })),
      limit,
      activeCount: rows.length,
      ttlMinutes,
      parentDomains,
    });
  });

  app.post('/api/cloudflare/subdomains', async (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`cfsub:${ip}`, 40, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হচ্ছে। একটু পর আবার চেষ্টা করুন।'});
      return;
    }
    const features = getAppFeatures();
    if (!features.enableCloudflareUserDomains) {
      res.status(403).json({error: 'Cloudflare সাবডোমেন তৈরি বর্তমানে অ্যাডমিন দ্বারা বন্ধ আছে।'});
      return;
    }
    purgeExpiredCloudflareSubdomains();
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    if (!userCtx && !clientId) {
      res.status(400).json({error: 'ব্রাউজার সেশন শনাক্ত করা যায়নি। পেজটি রিলোড করে আবার চেষ্টা করুন।'});
      return;
    }

    const limit = Math.max(0, getIntSetting('max_subdomains_per_user', 0));
    const activeCount = countActiveCloudflareSubdomainsForViewer({
      userId: userCtx?.user.id ?? null,
      clientId,
    });
    if (limit > 0 && activeCount >= limit) {
      res.status(403).json({
        error: `আপনি সর্বোচ্চ ${limit}টি সক্রিয় সাবডোমেন তৈরি করতে পারবেন। নতুন বানাতে আগের একটি ডিলিট করুন বা মেয়াদ শেষ হওয়া পর্যন্ত অপেক্ষা করুন।`,
      });
      return;
    }

    const requestedParent =
      typeof req.body?.parentDomain === 'string'
        ? req.body.parentDomain.trim().toLowerCase().replace(/^https?:\/\//, '').replace(/\/.*$/, '')
        : '';

    let parentRow: CustomDomainRow | null = requestedParent
      ? findCustomDomainByName(requestedParent)
      : null;
    if (!parentRow && !requestedParent) {
      const globals = listGlobalEnabledDomains();
      if (globals.length > 0) parentRow = globals[0];
      else if (userCtx) {
        const owned = listDomainsForUser(userCtx.user.id).filter((d) => d.enabled === 1);
        if (owned.length > 0) parentRow = owned[0];
      }
    }

    if (!parentRow || parentRow.enabled !== 1) {
      res.status(404).json({
        error: 'কোনো সক্রিয় Cloudflare রুট ডোমেন পাওয়া যায়নি। আগে একটি Cloudflare ডোমেন যুক্ত করুন।',
      });
      return;
    }
    const canUseParent =
      parentRow.is_global === 1 || (userCtx && parentRow.owner_user_id === userCtx.user.id);
    if (!canUseParent) {
      res.status(403).json({error: 'এই রুট ডোমেনটি ব্যবহারের অনুমতি নেই।'});
      return;
    }

    const prefixRaw = typeof req.body?.prefix === 'string' ? req.body.prefix : '';
    const customPrefix = sanitizeSubdomainPrefix(prefixRaw);
    let candidate = '';
    for (let attempt = 0; attempt < 6; attempt += 1) {
      const label =
        customPrefix && attempt === 0
          ? customPrefix
          : customPrefix
            ? `${customPrefix}-${generateSubdomainLabel().slice(0, 4)}`
            : generateSubdomainLabel();
      const full = `${label}.${parentRow.domain}`.toLowerCase();
      if (DOMAIN_HOSTNAME_RE.test(full) && !findCustomDomainByName(full) && !findCloudflareSubdomainByName(full)) {
        candidate = full;
        break;
      }
    }
    if (!candidate) {
      res.status(409).json({error: 'এই নামের সাবডোমেন ইতিমধ্যেই চালু আছে। অন্য প্রিফিক্স দিন বা আবার চেষ্টা করুন।'});
      return;
    }

    const ttlMinutes = Math.min(1440, Math.max(5, getIntSetting('subdomain_ttl_minutes', 60)));
    const created = createCloudflareSubdomain({
      subdomain: candidate,
      parentDomainId: parentRow.id,
      parentDomain: parentRow.domain,
      ownerUserId: userCtx?.user.id ?? null,
      ownerClientId: clientId,
      ttlMs: ttlMinutes * 60_000,
    });

    // Activate fresh email on this generated subdomain immediately if caller has an inbox session
    let autoSessionSnapshot = null;
    const bearerToken = extractBearerToken(req);
    const activeSession = bearerToken ? sessions.get(bearerToken) : undefined;
    if (activeSession && Date.now() < activeSession.expiresAt) {
      await cleanupUpstreamMailbox(activeSession);
      activeSession.providerId = 'cloudflare';
      activeSession.activeOutlookId = null;
      activeSession.activeGmailId = null;
      activeSession.emailUser = generateRealisticUsername();
      activeSession.domain = created.subdomain;
      activeSession.upstreamToken = '';
      activeSession.alias = '';
      activeSession.messages = [];
      activeSession.detailCache.clear();
      activeSession.knownIds.clear();
      activeSession.readIds.clear();
      activeSession.expiresAt = Math.min(Date.now() + SESSION_TTL_MS, created.expires_at);
      await syncSessionMessages(activeSession).catch(() => undefined);
      autoSessionSnapshot = toSnapshot(activeSession);
      broadcastEvent(activeSession, 'session:updated', autoSessionSnapshot);
    }

    res.status(201).json({
      subdomain: {
        id: created.id,
        subdomain: created.subdomain,
        parentDomain: created.parent_domain,
        createdAt: created.created_at,
        expiresAt: created.expires_at,
      },
      limit,
      activeCount: activeCount + 1,
      ttlMinutes,
      session: autoSessionSnapshot,
    });
  });

  app.delete('/api/cloudflare/subdomains/:id', (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const existing = findCloudflareSubdomainById(id);
    if (!existing) {
      res.status(404).json({error: 'সাবডোমেন পাওয়া যায়নি।'});
      return;
    }
    const userCtx = getUserFromHeader(req);
    const clientId = getClientIdFromHeader(req);
    const isOwner =
      (existing.owner_user_id && userCtx && existing.owner_user_id === userCtx.user.id) ||
      (!existing.owner_user_id && clientId && existing.owner_client_id === clientId) ||
      (existing.owner_client_id && clientId && existing.owner_client_id === clientId && userCtx && existing.owner_user_id === userCtx.user.id);
    if (!isOwner) {
      res.status(403).json({error: 'এই সাবডোমেনটি মুছে ফেলার অনুমতি নেই।'});
      return;
    }
    deleteCloudflareSubdomainById(existing.id);
    expireSessionsForSubdomain(
      existing.subdomain,
      'সাবডোমেনটি আপনি মুছে ফেলায় এই ইনবক্সটি বন্ধ করা হয়েছে।',
    );
    res.json({ok: true, deletedSubdomain: existing.subdomain});
  });

  // Open any registered Cloudflare domain or supported public relay domain/email instantly (zero signup)
  app.post('/api/inbox/open', requireInboxSession, async (req: AuthedRequest, res) => {
    const session = req.inboxSession!;
    const rawInput = typeof req.body?.input === 'string' ? req.body.input.trim().toLowerCase() : '';
    if (!rawInput) {
      res.status(400).json({error: 'একটি ডোমেন বা ইমেইল ঠিকানা দিন।'});
      return;
    }

    const cleaned = rawInput.replace(/^https?:\/\//, '').replace(/\/.*$/, '');
    let desiredUser = '';
    let targetDomain = '';
    if (cleaned.includes('@')) {
      const parts = cleaned.split('@');
      desiredUser = parts[0].trim();
      targetDomain = parts.slice(1).join('@').trim();
    } else {
      targetDomain = cleaned;
    }

    if (!DOMAIN_HOSTNAME_RE.test(targetDomain)) {
      res.status(400).json({error: 'সঠিক ডোমেন বা ইমেইল ঠিকানা দিন (যেমন: mail.example.com)।'});
      return;
    }

    if (targetDomain === 'gmail.com' || targetDomain === 'googlemail.com') {
      res.status(400).json({
        error:
          'নিরাপত্তার কারণে টোকেন ছাড়া @gmail.com ইনবক্স পড়া সম্ভব নয়। মেইল এখানে পড়তে OAuth টোকেন যুক্ত করুন অথবা আপনার নিজের Cloudflare ডোমেনে ফরওয়ার্ড করুন।',
      });
      return;
    }

    const safeUser =
      desiredUser && /^[a-z0-9][a-z0-9._+-]{1,40}$/i.test(desiredUser)
        ? desiredUser
        : session.providerId === 'outlook' || session.providerId === 'gmail'
          ? generateRealisticUsername()
          : session.emailUser;

    // 1. Registered & enabled Cloudflare custom domain or active temp subdomain (zero login required!)
    const resolvedCf = resolveCustomDomainOrSubdomain(targetDomain);
    const cfRow = resolvedCf?.cfRow ?? null;
    if (cfRow) {
      if (cfRow.enabled !== 1) {
        res.status(403).json({error: 'এই ডোমেনটি বর্তমানে বন্ধ রাখা হয়েছে।'});
        return;
      }
      await cleanupUpstreamMailbox(session);
      session.providerId = 'cloudflare';
      session.activeOutlookId = null;
      session.activeGmailId = null;
      session.emailUser = safeUser;
      session.domain = resolvedCf!.domain;
      session.upstreamToken = '';
      session.alias = '';
      session.messages = [];
      session.detailCache.clear();
      session.knownIds.clear();
      session.readIds.clear();
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      await syncSessionMessages(session).catch(() => undefined);
      const snapshot = toSnapshot(session);
      broadcastEvent(session, 'session:updated', snapshot);
      res.json(snapshot);
      return;
    }

    // 2. Known verified public catch-all relay domains (even if not in default fresh list)
    let publicProvider: ProviderId | null = null;
    if (TEMPMAIL_PLUS_DOMAINS.includes(targetDomain)) publicProvider = 'tempmail_plus';
    else if (MAILDROP_DOMAINS.includes(targetDomain)) publicProvider = 'maildrop';
    else if (GUERRILLA_DOMAINS.includes(targetDomain)) publicProvider = 'guerrilla';
    else if (FALLBACK_INBOXES_DOMAINS.includes(targetDomain)) publicProvider = 'inboxes';
    else {
      await getDomainCatalog();
      const found = domainMap.get(targetDomain);
      if (found) publicProvider = found.providerId;
    }

    if (publicProvider) {
      if (!getBooleanSetting('enable_public_domains', true)) {
        res.status(403).json({error: 'পাবলিক ডোমেন বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।'});
        return;
      }
      try {
        await cleanupUpstreamMailbox(session);
        const provisioned = await provisionUpstreamMailbox(publicProvider, safeUser, targetDomain);
        session.providerId = publicProvider;
        session.activeOutlookId = null;
        session.activeGmailId = null;
        session.emailUser = provisioned.emailUser;
        session.domain = provisioned.domain;
        session.upstreamToken = provisioned.upstreamToken;
        session.alias = provisioned.alias;
        session.messages = [];
        session.detailCache.clear();
        session.knownIds.clear();
        session.readIds.clear();
        session.expiresAt = Date.now() + SESSION_TTL_MS;
        await syncSessionMessages(session).catch(() => undefined);
        const snapshot = toSnapshot(session);
        broadcastEvent(session, 'session:updated', snapshot);
        res.json(snapshot);
        return;
      } catch {
        res.status(502).json({error: 'এই ডোমেনের ইনবক্স লোড করা যায়নি। আবার চেষ্টা করুন।'});
        return;
      }
    }

    res.status(404).json({
      error: `“${targetDomain}” ডোমেনটি এখনো যুক্ত করা হয়নি। Cloudflare ডোমেন ট্যাব থেকে এক ক্লিকেই যুক্ত করে Worker কোড বসান।`,
      code: 'DOMAIN_NOT_REGISTERED',
      domain: targetDomain,
    });
  });

  app.post('/api/user/domains', (req, res) => {
    if (!getBooleanSetting('enable_cloudflare_user_domains', true)) {
      res.status(403).json({error: 'নতুন Cloudflare ডোমেন যুক্ত করা বর্তমানে অ্যাডমিন দ্বারা বন্ধ আছে।'});
      return;
    }
    const userCtx = getUserFromHeader(req);
    if (!userCtx) {
      res.status(401).json({error: 'নিজস্ব Cloudflare ডোমেন যোগ করতে আগে লগইন করুন।'});
      return;
    }
    const rawDomain =
      typeof req.body?.domain === 'string' ? req.body.domain.trim().toLowerCase() : '';
    if (!DOMAIN_HOSTNAME_RE.test(rawDomain) || rawDomain.length > 120) {
      res.status(400).json({error: 'সঠিক ডোমেন নাম দিন (যেমন: mail.example.com)।'});
      return;
    }
    if (RESERVED_CUSTOM_DOMAINS.has(rawDomain)) {
      res.status(400).json({error: 'এই পাবলিক মেইল ডোমেনটি কাস্টম হিসেবে যোগ করা যাবে না।'});
      return;
    }
    const maxDomains = getIntSetting('max_domains_per_user', 5);
    if (countDomainsOwnedByUser(userCtx.user.id) >= maxDomains) {
      res.status(400).json({error: `একজন ইউজার সর্বোচ্চ ${maxDomains}টি কাস্টম ডোমেন যোগ করতে পারবেন।`});
      return;
    }
    if (findCustomDomainByName(rawDomain)) {
      res.status(409).json({error: 'এই ডোমেনটি ইতিমধ্যেই যুক্ত করা হয়েছে।'});
      return;
    }
    const created = createCustomDomain({
      domain: rawDomain,
      ownerUserId: userCtx.user.id,
      isGlobal: false,
    });
    res.status(201).json({
      domain: {
        id: created.id,
        domain: created.domain,
        enabled: created.enabled === 1,
        webhookSecret: created.webhook_secret,
        webhookUrl: getWebhookUrl(req),
        createdAt: created.created_at,
      },
    });
  });

  app.post('/api/user/domains/:id/rotate-secret', (req, res) => {
    const userCtx = getUserFromHeader(req);
    if (!userCtx) {
      res.status(401).json({error: 'লগইন প্রয়োজন।'});
      return;
    }
    const row = findCustomDomainById(String(req.params.id ?? '').trim());
    if (!row || row.owner_user_id !== userCtx.user.id) {
      res.status(404).json({error: 'ডোমেন পাওয়া যায়নি।'});
      return;
    }
    const nextSecret = rotateCustomDomainSecret(row.id);
    res.json({ok: true, webhookSecret: nextSecret});
  });

  app.delete('/api/user/domains/:id', (req, res) => {
    const userCtx = getUserFromHeader(req);
    if (!userCtx) {
      res.status(401).json({error: 'লগইন প্রয়োজন।'});
      return;
    }
    const row = findCustomDomainById(String(req.params.id ?? '').trim());
    if (!row || row.owner_user_id !== userCtx.user.id) {
      res.status(404).json({error: 'ডোমেন পাওয়া যায়নি।'});
      return;
    }
    deleteCustomDomain(row.id);
    res.json({ok: true});
  });

  // Cloudflare Email Routing inbound webhook (verified via per-domain timing-safe secret)
  app.post(
    '/api/webhooks/cloudflare',
    express.json({limit: '2mb'}),
    async (req, res) => {
      try {
        if (!getBooleanSetting('enable_cloudflare_webhook', true)) {
          res.status(503).json({error: 'Cloudflare webhook disabled by admin'});
          return;
        }
        const providedSecret = String(req.headers['x-webhook-secret'] ?? '').trim();
        const toRaw = String(req.body?.to ?? '').trim().toLowerCase();
        const fromRaw = String(req.body?.from ?? 'unknown@sender').trim();
        const rawMime = typeof req.body?.raw === 'string' ? req.body.raw : '';
        const subjectInput = typeof req.body?.subject === 'string' ? req.body.subject : '';
        const textInput = typeof req.body?.text === 'string' ? req.body.text : '';
        const htmlInput = typeof req.body?.html === 'string' ? req.body.html : '';

        if (!EMAIL_BASIC_RE.test(toRaw) || !providedSecret) {
          res.status(400).json({error: 'Invalid webhook payload'});
          return;
        }
        const domain = toRaw.split('@')[1];
        const resolvedCf = resolveCustomDomainOrSubdomain(domain);
        const cfDomain = resolvedCf?.cfRow ?? null;
        if (!cfDomain || cfDomain.enabled !== 1) {
          res.status(404).json({error: 'Domain not registered or disabled'});
          return;
        }
        if (!verifySecretSafe(providedSecret, cfDomain.webhook_secret)) {
          res.status(401).json({error: 'Unauthorized webhook secret'});
          return;
        }

        let from = fromRaw;
        let subject = subjectInput.trim() || '(বিষয় নেই)';
        let rawHtml = htmlInput;
        let plainText = textInput;
        let rawSource = rawMime;

        if (rawMime) {
          const parsed = await simpleParser(rawMime);
          from = parsed.from?.text || fromRaw;
          subject = (parsed.subject ?? subjectInput).trim() || '(বিষয় নেই)';
          if (typeof parsed.html === 'string') rawHtml = parsed.html;
          if (parsed.text) plainText = parsed.text;
        }

        const sanitizedHtml = sanitizeEmailBody(rawHtml || plainText || '');
        const finalPlain = plainText || htmlToPlainText(rawHtml || '');
        const excerpt = finalPlain.replace(/\s+/g, ' ').trim().slice(0, 140);
        const detectedCodes = extractVerificationCodes(`${subject}\n${finalPlain}`, subject);
        const receivedAt = Date.now();
        const retentionHours = Math.min(168, Math.max(1, getIntSetting('message_retention_hours', 24)));
        const id = `cf_${crypto.randomBytes(10).toString('hex')}`;

        if (!rawSource) {
          rawSource = buildEmlContent({
            from,
            to: toRaw,
            subject,
            date: new Date(receivedAt).toUTCString(),
            replyTo: '',
            plainText: finalPlain,
            htmlBody: sanitizedHtml,
          });
        }

        saveCloudflareMessage({
          id,
          domain,
          recipient: toRaw,
          from_addr: from,
          subject,
          excerpt,
          sanitized_html: sanitizedHtml,
          plain_text: finalPlain,
          raw_source: rawSource,
          detected_codes_json: JSON.stringify(detectedCodes),
          received_at: receivedAt,
          expires_at: receivedAt + retentionHours * 60 * 60 * 1000,
        });

        const summary: EmailSummary = {
          id,
          from,
          subject,
          excerpt,
          date: new Date(receivedAt).toUTCString(),
          timestamp: receivedAt,
          read: false,
          recipient: toRaw,
          hasAttachments: false,
          contentType: 'html',
          detectedCodes,
        };

        // Push immediately via SSE to any active session listening on this exact recipient
        for (const sess of sessions.values()) {
          if (
            sess.providerId === 'cloudflare' &&
            buildEmailAddress(sess.emailUser, sess.domain).toLowerCase() === toRaw
          ) {
            sess.knownIds.add(id);
            sess.messages = [summary, ...sess.messages];
            broadcastEvent(sess, 'message:new', summary);
          }
        }

        res.status(200).json({ok: true, id});
      } catch {
        res.status(500).json({error: 'Webhook processing failed'});
      }
    },
  );

  // Hidden /niloy Admin Panel APIs (never linked in main UI)
  app.get('/api/admin/status', (req, res) => {
    const claimedHash = getSetting('admin_password_hash', '');
    const envConfigured = Boolean(ENV_ADMIN_PASSWORD);
    const needsClaim = !envConfigured && !claimedHash;
    const authenticated = Boolean(getAdminTokenFromHeader(req));
    res.json({
      configured: envConfigured || Boolean(claimedHash),
      envOverride: envConfigured,
      needsClaim,
      authenticated,
    });
  });

  app.post('/api/admin/claim', (req, res) => {
    if (ENV_ADMIN_PASSWORD || getSetting('admin_password_hash', '')) {
      res.status(403).json({error: 'অ্যাডমিন পাসওয়ার্ড ইতিমধ্যেই সেট করা আছে।'});
      return;
    }
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    if (password.length < 8 || password.length > 128) {
      res.status(400).json({error: 'অ্যাডমিন পাসওয়ার্ড কমপক্ষে ৮ অক্ষরের হতে হবে।'});
      return;
    }
    setSetting('admin_password_hash', hashPassword(password));
    const token = crypto.randomBytes(24).toString('hex');
    adminAuthSessions.set(token, {expiresAt: Date.now() + ADMIN_SESSION_TTL_MS});
    res.status(201).json({ok: true, token});
  });

  app.post('/api/admin/login', (req, res) => {
    const ip = getClientIp(req);
    if (!checkRateLimit(`adminlogin:${ip}`, 20, 60_000)) {
      res.status(429).json({error: 'অনেক দ্রুত চেষ্টা করা হয়েছে। কিছুক্ষণ পর আবার চেষ্টা করুন।'});
      return;
    }
    const cooldownKeys = [`admin:${ip}`];
    const activeCooldown = checkLoginCooldown(cooldownKeys);
    if (activeCooldown.blocked) {
      res.setHeader('Retry-After', String(activeCooldown.retryAfterSeconds));
      res.status(429).json({
        error: `বারবার ভুল পাসওয়ার্ড দেওয়ার কারণে অ্যাডমিন লগইন সাময়িকভাবে লক করা হয়েছে। ${activeCooldown.retryAfterSeconds} সেকেন্ড পর আবার চেষ্টা করুন।`,
        code: 'LOGIN_COOLDOWN',
        retryAfterSeconds: activeCooldown.retryAfterSeconds,
        failedCount: activeCooldown.failedCount,
        lockedUntil: activeCooldown.lockedUntil,
      });
      return;
    }

    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    let valid = false;
    if (ENV_ADMIN_PASSWORD) {
      valid = verifySecretSafe(password, ENV_ADMIN_PASSWORD);
    } else {
      const savedHash = getSetting('admin_password_hash', '');
      valid = savedHash ? verifyPassword(password, savedHash) : false;
    }
    if (!valid) {
      const state = recordFailedLoginAttempt({
        key: `admin:${ip}`,
        scope: 'admin',
        username: 'admin',
        ip,
      });
      if (state.retryAfterSeconds > 0) {
        res.setHeader('Retry-After', String(state.retryAfterSeconds));
        res.status(429).json({
          error: `অ্যাডমিন পাসওয়ার্ড সঠিক নয়। নিরাপত্তার জন্য ${state.retryAfterSeconds} সেকেন্ড পর আবার চেষ্টা করুন।`,
          code: 'LOGIN_COOLDOWN',
          retryAfterSeconds: state.retryAfterSeconds,
          failedCount: state.failedCount,
          lockedUntil: state.lockedUntil,
        });
        return;
      }
      res.status(401).json({
        error: 'অ্যাডমিন পাসওয়ার্ড সঠিক নয়। পরেরবার ভুল করলে অপেক্ষার সময় (টাইমার) চালু হবে।',
        code: 'INVALID_CREDENTIALS',
        failedCount: state.failedCount,
      });
      return;
    }
    resetLoginCooldown(cooldownKeys);
    const token = crypto.randomBytes(24).toString('hex');
    adminAuthSessions.set(token, {expiresAt: Date.now() + ADMIN_SESSION_TTL_MS});
    res.json({ok: true, token});
  });

  app.post('/api/admin/logout', (req, res) => {
    const token = getAdminTokenFromHeader(req);
    if (token) adminAuthSessions.delete(token);
    res.json({ok: true});
  });

  app.get('/api/admin/overview', requireAdmin, async (req, res) => {
    const rawCatalog = await getDomainCatalog();
    const disabledPublic = getDisabledPublicDomains();
    const webhookUrl = getWebhookUrl(req);
    const features = getAppFeatures();
    const allCustomDomains = listAllCustomDomains();
    const totalUsers = countUsers();
    const disabledUsers = countDisabledUsers();
    const onlineUserIds = getOnlineUserIds();
    let activeGmailConnections = 0;
    for (const sess of sessions.values()) {
      activeGmailConnections += sess.gmailAccounts.size;
    }
    const savedOutlookAccounts = listAllOutlookAccountsForAdmin();
    const publicDomains = rawCatalog.map((d) => ({
      domain: d.domain,
      blocklistHits: d.blocklistHits,
      blocklistTotal: d.blocklistTotal,
      enabled: features.enablePublicDomains && !disabledPublic.has(d.domain),
    }));

    res.json({
      stats: {
        totalUsers,
        activeUsers: Math.max(0, totalUsers - disabledUsers),
        disabledUsers,
        activeLoggedInSessions: onlineUserIds.size,
        activeSessions: sessions.size,
        customDomains: countCustomDomains(),
        enabledCustomDomains: allCustomDomains.filter((d) => d.enabled === 1).length,
        activeSubdomains: countAllActiveCloudflareSubdomains(),
        publicDomainsTotal: rawCatalog.length,
        publicDomainsEnabled: rawCatalog.filter((d) => !disabledPublic.has(d.domain)).length,
        activeCloudflareMessages: countActiveCloudflareMessages(),
        activeGmailConnections,
        activeOutlookConnections: countSavedOutlookAccounts(),
        bannedUsers: countBannedUsers(),
        lockedIps: listIpLocks().length,
        unresolvedAlerts: countUnresolvedSecurityAlerts(),
      },
      users: listAllUsers().map((u) => ({
        ...u,
        online: onlineUserIds.has(u.id),
      })),
      customDomains: allCustomDomains.map((d) => ({
        id: d.id,
        domain: d.domain,
        ownerUsername: d.owner_username ?? 'Global (Admin)',
        isGlobal: d.is_global === 1,
        enabled: d.enabled === 1,
        cfAutoStatus: d.cf_auto_status ?? 'ready',
        workerName: d.cf_worker_name ?? null,
        webhookSecret: d.webhook_secret,
        webhookUrl,
        createdAt: d.created_at,
      })),
      subdomains: listAllCloudflareSubdomainsForAdmin(),
      outlookAccounts: savedOutlookAccounts,
      activationKeys: listAllActivationKeys(),
      activationRedemptions: listRecentActivationRedemptions(),
      ipLocks: listIpLocks(),
      securityAlerts: listSecurityAlerts(),
      multiAccountStrikes: listRecentMultiAccountStrikes(),
      publicDomains,
      settings: {
        ...features,
        maxDomainsPerUser: getIntSetting('max_domains_per_user', 5),
        maxSubdomainsPerUser: Math.max(0, getIntSetting('max_subdomains_per_user', 0)),
        subdomainTtlMinutes: Math.min(1440, Math.max(5, getIntSetting('subdomain_ttl_minutes', 60))),
        messageRetentionHours: getIntSetting('message_retention_hours', 24),
        maxMultiAccountStrikes: Math.min(10, Math.max(1, getIntSetting('max_multi_account_strikes', 3))),
        envPasswordActive: Boolean(ENV_ADMIN_PASSWORD),
      },
    });
  });

  app.post('/api/admin/users/:id/logout', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    deleteAllSessionsForUser(id);
    res.json({ok: true});
  });

  app.post('/api/admin/messages/purge', requireAdmin, (req, res) => {
    const mode = req.body?.mode === 'expired' ? 'expired' : 'all';
    if (mode === 'expired') {
      purgeExpiredCloudflareMessages();
    } else {
      db.prepare('DELETE FROM cloudflare_messages').run();
    }
    res.json({ok: true});
  });

  app.post('/api/admin/sessions/clear', requireAdmin, (_req, res) => {
    for (const tok of Array.from(sessions.keys())) {
      destroySession(tok);
    }
    res.json({ok: true});
  });

  app.patch('/api/admin/users/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const disabled = Boolean(req.body?.disabled);
    if (!setUserDisabled(id, disabled)) {
      res.status(404).json({error: 'ইউজার পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.patch('/api/admin/users/:id/activation', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const user = findUserById(id);
    if (!user) {
      res.status(404).json({error: 'ইউজার পাওয়া যায়নি।'});
      return;
    }
    if (typeof req.body?.activationRequired === 'boolean') {
      setUserActivationRequired(id, req.body.activationRequired);
    }
    if (req.body?.clearActivation === true) {
      setUserActivatedUntil(id, null, null);
    } else if (req.body?.lifetime === true) {
      setUserActivatedUntil(id, -1, null);
    } else if (typeof req.body?.extendDays === 'number' && req.body.extendDays > 0) {
      const days = Math.min(3650, Math.floor(req.body.extendDays));
      const baseMs =
        user.activated_until && user.activated_until > Date.now()
          ? user.activated_until
          : Date.now();
      setUserActivatedUntil(id, baseMs + days * 24 * 60 * 60 * 1000, user.activated_key_id);
    }
    res.json({ok: true});
  });

  app.post('/api/admin/users/:id/ban', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const user = findUserById(id);
    if (!user) {
      res.status(404).json({error: 'ইউজার পাওয়া যায়নি।'});
      return;
    }
    const reason =
      typeof req.body?.reason === 'string' && req.body.reason.trim()
        ? req.body.reason.trim()
        : 'অ্যাডমিন দ্বারা স্থায়ীভাবে ব্যান';
    const lockIp = req.body?.lockIp !== false;
    banUserPermanently(id, reason);
    if (lockIp) {
      const targetIp = user.last_ip || user.signup_ip || '';
      if (targetIp || user.device_id) {
        lockIpAddress({
          ip: targetIp,
          deviceId: user.device_id ?? '',
          reason,
          relatedUserId: user.id,
          relatedUsername: user.username,
        });
      }
    }
    createSecurityAlert({
      type: 'admin_ban',
      severity: 'critical',
      message: `অ্যাডমিন "${user.username}" অ্যাকাউন্টটি${lockIp ? ' ও আইপি সহ' : ''} ব্যান করেছেন।`,
      userId: user.id,
      username: user.username,
      ip: user.last_ip || user.signup_ip || '',
      deviceId: user.device_id ?? '',
    });
    res.json({ok: true});
  });

  app.post('/api/admin/users/:id/unban', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    if (!unbanUserAndUnlockIp(id)) {
      res.status(404).json({error: 'ইউজার পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.post('/api/admin/security/ip-locks', requireAdmin, (req, res) => {
    const ip = typeof req.body?.ip === 'string' ? req.body.ip.trim() : '';
    const reason =
      typeof req.body?.reason === 'string' && req.body.reason.trim()
        ? req.body.reason.trim()
        : 'অ্যাডমিন দ্বারা ম্যানুয়াল আইপি লক';
    if (!ip || ip.length > 80 || /[\s/\\]/.test(ip)) {
      res.status(400).json({error: 'সঠিক IP ঠিকানা দিন।'});
      return;
    }
    lockIpAddress({ip, reason});
    res.status(201).json({ok: true});
  });

  app.delete('/api/admin/security/ip-locks/:ip', requireAdmin, (req, res) => {
    const ip = decodeURIComponent(String(req.params.ip ?? '')).trim();
    if (!unlockIpAddress(ip)) {
      res.status(404).json({error: 'লক করা আইপি পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.patch('/api/admin/security/alerts/:id/resolve', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    resolveSecurityAlert(id);
    res.json({ok: true});
  });

  app.delete('/api/admin/security/alerts/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    deleteSecurityAlert(id);
    res.json({ok: true});
  });

  app.delete('/api/admin/users/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    if (!deleteUser(id)) {
      res.status(404).json({error: 'ইউজার পাওয়া যায়নি।'});
      return;
    }
    deleteAllSessionsForUser(id);
    res.json({ok: true});
  });

  // Admin Outlook account management (add, bulk-add, scope to all / specific users / admin-only, delete)
  app.post('/api/admin/outlook', requireAdmin, async (req, res) => {
    const rawEntries = Array.isArray(req.body?.entries) ? req.body.entries : [];
    const visibilityRaw = String(req.body?.visibility ?? 'all');
    const visibility: 'all' | 'selected' | 'admin' =
      visibilityRaw === 'selected' || visibilityRaw === 'admin' ? visibilityRaw : 'all';
    const assignedUserIds = Array.isArray(req.body?.assignedUserIds)
      ? req.body.assignedUserIds.map(String)
      : [];
    const skipVerify = Boolean(req.body?.skipVerify);

    if (rawEntries.length === 0 || rawEntries.length > 500) {
      res.status(400).json({error: 'প্রতি ব্যাচে ১ থেকে ৫০০টি Outlook অ্যাকাউন্ট দিন।'});
      return;
    }

    const added: string[] = [];
    const failed: Array<{email: string; error: string}> = [];

    for (const item of rawEntries) {
      const email = typeof item?.email === 'string' ? item.email.trim().toLowerCase() : '';
      const refreshToken = typeof item?.refreshToken === 'string' ? item.refreshToken.trim() : '';
      const clientId = typeof item?.clientId === 'string' ? item.clientId.trim() : '';
      if (!EMAIL_BASIC_RE.test(email) || !UUID_RE.test(clientId) || refreshToken.length < 20) {
        failed.push({email: email || '(invalid)', error: 'ফরম্যাট সঠিক নয়'});
        continue;
      }
      const atIdx = email.indexOf('@');
      const baseUser = email.slice(0, atIdx).split('+')[0];
      const domain = email.slice(atIdx + 1);
      const id = makeOutlookRecordId('admin', email);
      const candidate: OutlookAccount = {
        id,
        email,
        baseUser,
        domain,
        refreshToken,
        clientId,
        accessToken: '',
        accessTokenExpiresAt: 0,
        mode: null,
        addedAt: Date.now(),
        isAdminManaged: true,
        visibility,
      };
      try {
        if (!skipVerify) {
          await verifyAndSyncOutlookAccount(candidate, {
            sanitizeEmailBody,
            htmlToPlainText,
            extractVerificationCodes,
            buildEmlContent,
          });
        }
        saveOutlookAccount({
          id: candidate.id,
          email: candidate.email,
          baseUser: candidate.baseUser,
          domain: candidate.domain,
          refreshToken: candidate.refreshToken,
          clientId: candidate.clientId,
          accessToken: candidate.accessToken,
          accessTokenExpiresAt: candidate.accessTokenExpiresAt,
          mode: candidate.mode,
          ownerUserId: null,
          ownerClientId: null,
          isAdminManaged: true,
          visibility,
          assignedUserIds: visibility === 'selected' ? assignedUserIds : [],
        });
        added.push(email);
      } catch (err) {
        failed.push({
          email,
          error: err instanceof Error ? err.message : 'টোকেন যাচাই করা যায়নি',
        });
      }
    }

    if (added.length === 0) {
      res.status(400).json({
        error: failed[0]?.error || 'কোনো Outlook অ্যাকাউন্ট যুক্ত করা যায়নি।',
        failed,
      });
      return;
    }

    res.status(201).json({ok: true, added, failed});
  });

  app.patch('/api/admin/outlook/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const row = findOutlookAccountById(id);
    if (!row) {
      res.status(404).json({error: 'Outlook অ্যাকাউন্ট পাওয়া যায়নি।'});
      return;
    }
    const visibilityRaw = String(req.body?.visibility ?? row.visibility);
    const visibility: 'owner' | 'all' | 'selected' | 'admin' =
      visibilityRaw === 'all' ||
      visibilityRaw === 'selected' ||
      visibilityRaw === 'admin' ||
      visibilityRaw === 'owner'
        ? visibilityRaw
        : row.visibility;
    setOutlookVisibility(id, visibility);
    if (Array.isArray(req.body?.assignedUserIds)) {
      setOutlookAssignedUsers(id, req.body.assignedUserIds.map(String));
    }
    res.json({ok: true});
  });

  app.delete('/api/admin/outlook/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    if (!deleteOutlookAccountById(id)) {
      res.status(404).json({error: 'Outlook অ্যাকাউন্ট পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  // Admin Activation Key management
  app.post('/api/admin/activation/keys', requireAdmin, (req, res) => {
    const count = Math.min(50, Math.max(1, Number.parseInt(String(req.body?.count ?? '1'), 10) || 1));
    const prefix = typeof req.body?.prefix === 'string' ? req.body.prefix : 'BDROP';
    const customCode =
      count === 1 && typeof req.body?.customCode === 'string'
        ? req.body.customCode.trim().toUpperCase()
        : '';
    const label = typeof req.body?.label === 'string' ? req.body.label : '';
    const note = typeof req.body?.note === 'string' ? req.body.note : '';
    const durationDays = Math.max(0, Number.parseInt(String(req.body?.durationDays ?? '30'), 10) || 0);
    const maxUses = Math.max(0, Number.parseInt(String(req.body?.maxUses ?? '1'), 10) || 0);
    const assignedUserId =
      typeof req.body?.assignedUserId === 'string' && req.body.assignedUserId.trim()
        ? req.body.assignedUserId.trim()
        : null;
    let expiresAt: number | null = null;
    if (typeof req.body?.expiresAt === 'string' && req.body.expiresAt.trim()) {
      const parsed = Date.parse(req.body.expiresAt.trim());
      if (Number.isFinite(parsed) && parsed > Date.now()) {
        expiresAt = parsed;
      }
    } else if (typeof req.body?.expiresAt === 'number' && req.body.expiresAt > Date.now()) {
      expiresAt = Math.floor(req.body.expiresAt);
    }

    const created: Array<{id: string; code: string}> = [];
    for (let i = 0; i < count; i += 1) {
      const row = createActivationKey({
        code: customCode || undefined,
        prefix,
        label,
        durationDays,
        expiresAt,
        maxUses,
        assignedUserId,
        note,
      });
      created.push({id: row.id, code: row.code});
    }
    res.status(201).json({ok: true, keys: created});
  });

  app.patch('/api/admin/activation/keys/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const existing = findActivationKeyById(id);
    if (!existing) {
      res.status(404).json({error: 'অ্যাক্টিভেশন কি পাওয়া যায়নি।'});
      return;
    }
    const status = req.body?.status === 'revoked' ? 'revoked' : 'active';
    setActivationKeyStatus(id, status);
    res.json({ok: true});
  });

  app.delete('/api/admin/activation/keys/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    if (!deleteActivationKeyById(id)) {
      res.status(404).json({error: 'অ্যাক্টিভেশন কি পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.post('/api/admin/domains', requireAdmin, async (req, res) => {
    const rawDomain =
      typeof req.body?.domain === 'string'
        ? req.body.domain
            .trim()
            .toLowerCase()
            .replace(/^https?:\/\//, '')
            .replace(/\/.*$/, '')
            .replace(/^.*@/, '')
        : '';
    if (!DOMAIN_HOSTNAME_RE.test(rawDomain) || rawDomain.length > 120) {
      res.status(400).json({error: 'সঠিক ডোমেন নাম দিন (যেমন: mail.example.com)।'});
      return;
    }
    if (findCustomDomainByName(rawDomain)) {
      res.status(409).json({error: 'এই ডোমেনটি ইতিমধ্যেই যুক্ত আছে।'});
      return;
    }
    const cfApiTokenInput =
      typeof req.body?.cfApiToken === 'string' ? req.body.cfApiToken.trim() : '';
    const cfAccountIdInput =
      typeof req.body?.cfAccountId === 'string' ? req.body.cfAccountId.trim() : '';
    const resolvedCf = resolveCloudflareConfig();
    const cfApiToken = cfApiTokenInput || resolvedCf.apiToken;
    const cfAccountId = cfAccountIdInput || resolvedCf.accountId;
    const webhookUrl = getWebhookUrl(req);
    const created = createCustomDomain({
      domain: rawDomain,
      ownerUserId: null,
      isGlobal: true,
      cfAutoStatus: cfApiToken ? 'provisioning' : 'ready',
    });

    let autoSetup = null;
    let hostSync = null;
    if (cfApiToken) {
      autoSetup = await autoProvisionCloudflareDomain({
        domain: created.domain,
        apiToken: cfApiToken,
        accountId: cfAccountId || undefined,
        webhookUrl,
        webhookSecret: created.webhook_secret,
      });
      updateCustomDomainCfMeta(created.id, {
        cfZoneId: autoSetup.zoneId,
        cfWorkerName: autoSetup.workerName,
        cfAutoStatus: autoSetup.ok ? 'auto_connected' : 'partial',
      });
      // Automatically persist newly supplied admin token in encrypted vault & sync to Render/Railway
      if (cfApiTokenInput && (autoSetup.zoneId || autoSetup.ok)) {
        hostSync = await persistCloudflareCredentials(
          cfApiTokenInput,
          autoSetup.accountId || cfAccountIdInput || '',
          created.webhook_secret,
        );
      }
    }

    res.status(201).json({
      domain: {
        id: created.id,
        domain: created.domain,
        ownerUsername: 'Global (Admin)',
        isGlobal: true,
        enabled: true,
        cfAutoStatus: autoSetup ? (autoSetup.ok ? 'auto_connected' : 'partial') : created.cf_auto_status,
        workerName: autoSetup?.workerName ?? null,
        webhookSecret: created.webhook_secret,
        webhookUrl,
        createdAt: created.created_at,
      },
      autoSetup,
      hostSync,
    });
  });

  // Admin Cloudflare Auto-Vault & Render/Railway Environment Sync endpoints
  app.get('/api/admin/cloudflare/config', requireAdmin, (req, res) => {
    const cfg = resolveCloudflareConfig();
    const hostPlatform = detectHostPlatform();
    const savedZonesRaw = getSetting('cf_detected_zones', '');
    const zones = savedZonesRaw ? savedZonesRaw.split(',').filter(Boolean) : [];
    res.json({
      configured: Boolean(cfg.apiToken),
      source: cfg.source,
      maskedToken: cfg.maskedToken,
      accountId: cfg.accountId,
      webhookSecretConfigured: Boolean(cfg.webhookSecret),
      hostPlatform,
      autoSyncSupported: hostPlatform !== 'none',
      zones,
      webhookUrl: getWebhookUrl(req),
      lastSyncedTo: getSetting('cf_last_sync_platform', ''),
      lastSyncedAt: Number(getSetting('cf_last_sync_at', '0')) || 0,
    });
  });

  app.post('/api/admin/cloudflare/config', requireAdmin, async (req, res) => {
    const apiToken = typeof req.body?.apiToken === 'string' ? req.body.apiToken.trim() : '';
    const accountIdInput = typeof req.body?.accountId === 'string' ? req.body.accountId.trim() : '';
    if (!apiToken || apiToken.length < 20) {
      res.status(400).json({error: 'সঠিক Cloudflare API Token দিন।'});
      return;
    }

    const check = await verifyCloudflareToken(apiToken, accountIdInput || undefined);
    if (!check.ok) {
      res.status(400).json({error: check.error || 'Cloudflare API Token যাচাই ব্যর্থ হয়েছে।'});
      return;
    }

    const effectiveAccountId = accountIdInput || check.accountId || '';
    const webhookSecret =
      resolveCloudflareConfig().webhookSecret || crypto.randomBytes(24).toString('hex');
    setSetting('cf_detected_zones', check.zones.join(','));

    const hostSync = await persistCloudflareCredentials(
      apiToken,
      effectiveAccountId,
      webhookSecret,
    );

    const cfg = resolveCloudflareConfig();
    res.json({
      ok: true,
      configured: true,
      source: cfg.source,
      maskedToken: cfg.maskedToken,
      accountId: effectiveAccountId,
      zones: check.zones,
      hostSync,
      webhookUrl: getWebhookUrl(req),
    });
  });

  app.delete('/api/admin/cloudflare/config', requireAdmin, (_req, res) => {
    deleteSetting('cf_api_token_enc');
    deleteSetting('cf_account_id');
    deleteSetting('cf_webhook_secret_enc');
    deleteSetting('cf_detected_zones');
    deleteSetting('cf_last_sync_platform');
    deleteSetting('cf_last_sync_at');
    res.json({ok: true});
  });

  app.get('/api/admin/cloudflare/env-export', requireAdmin, (_req, res) => {
    const cfg = resolveCloudflareConfig();
    const lines = [
      `CLOUDFLARE_API_TOKEN=${cfg.apiToken}`,
      `CLOUDFLARE_ACCOUNT_ID=${cfg.accountId}`,
      `CLOUDFLARE_WEBHOOK_SECRET=${cfg.webhookSecret}`,
    ];
    res.json({
      filename: '.env.cloudflare',
      content: lines.join('\n') + '\n',
      configured: Boolean(cfg.apiToken),
    });
  });

  app.patch('/api/admin/domains/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const enabled = Boolean(req.body?.enabled);
    if (!setCustomDomainEnabled(id, enabled)) {
      res.status(404).json({error: 'ডোমেন পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.post('/api/admin/domains/:id/rotate-secret', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const secret = rotateCustomDomainSecret(id);
    if (!secret) {
      res.status(404).json({error: 'ডোমেন পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true, webhookSecret: secret});
  });

  app.delete('/api/admin/domains/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    if (!deleteCustomDomain(id)) {
      res.status(404).json({error: 'ডোমেন পাওয়া যায়নি।'});
      return;
    }
    res.json({ok: true});
  });

  app.delete('/api/admin/subdomains/:id', requireAdmin, (req, res) => {
    const id = String(req.params.id ?? '').trim();
    const deleted = deleteCloudflareSubdomainById(id);
    if (!deleted) {
      res.status(404).json({error: 'সাবডোমেন পাওয়া যায়নি।'});
      return;
    }
    expireSessionsForSubdomain(
      deleted.subdomain,
      'অ্যাডমিন সাবডোমেনটি মুছে ফেলায় এই ইনবক্সটি বন্ধ করা হয়েছে।',
    );
    res.json({ok: true});
  });

  app.patch('/api/admin/settings', requireAdmin, (req, res) => {
    const boolMap: ReadonlyArray<[string, string]> = [
      ['allowSignup', 'allow_signup'],
      ['enablePublicDomains', 'enable_public_domains'],
      ['enableGmailOAuth', 'enable_gmail_oauth'],
      ['enableOutlookOAuth', 'enable_outlook_oauth'],
      ['enableCloudflareUserDomains', 'enable_cloudflare_user_domains'],
      ['enableCloudflareWebhook', 'enable_cloudflare_webhook'],
      ['enableCustomAddress', 'enable_custom_address'],
      ['enableActivationKeys', 'enable_activation_keys'],
      ['requireActivationGlobally', 'require_activation_globally'],
      ['maintenanceMode', 'maintenance_mode'],
      ['requireLoginGate', 'require_login_gate'],
      ['enforceSingleAccount', 'enforce_single_account'],
      ['blockVpnProxy', 'block_vpn_proxy'],
    ];
    for (const [bodyKey, settingKey] of boolMap) {
      if (typeof req.body?.[bodyKey] === 'boolean') {
        setSetting(settingKey, String(req.body[bodyKey]));
      }
    }
    if (typeof req.body?.maxMultiAccountStrikes === 'number') {
      const clamped = Math.min(10, Math.max(1, Math.floor(req.body.maxMultiAccountStrikes)));
      setSetting('max_multi_account_strikes', String(clamped));
    }
    if (typeof req.body?.maxDomainsPerUser === 'number') {
      const clamped = Math.min(50, Math.max(1, Math.floor(req.body.maxDomainsPerUser)));
      setSetting('max_domains_per_user', String(clamped));
    }
    if (typeof req.body?.maxSubdomainsPerUser === 'number') {
      const clamped = Math.min(500, Math.max(0, Math.floor(req.body.maxSubdomainsPerUser)));
      setSetting('max_subdomains_per_user', String(clamped));
    }
    if (typeof req.body?.subdomainTtlMinutes === 'number') {
      const clamped = Math.min(1440, Math.max(5, Math.floor(req.body.subdomainTtlMinutes)));
      setSetting('subdomain_ttl_minutes', String(clamped));
    }
    if (typeof req.body?.messageRetentionHours === 'number') {
      const clamped = Math.min(168, Math.max(1, Math.floor(req.body.messageRetentionHours)));
      setSetting('message_retention_hours', String(clamped));
    }
    if (Array.isArray(req.body?.disabledPublicDomains)) {
      setDisabledPublicDomains(req.body.disabledPublicDomains.map(String));
    }
    if (typeof req.body?.newAdminPassword === 'string' && req.body.newAdminPassword.length > 0) {
      if (ENV_ADMIN_PASSWORD) {
        res.status(400).json({error: 'সার্ভারের ADMIN_PASSWORD সিক্রেট চালু থাকায় এখান থেকে পরিবর্তন করা যাবে না।'});
        return;
      }
      if (req.body.newAdminPassword.length < 8) {
        res.status(400).json({error: 'নতুন পাসওয়ার্ড কমপক্ষে ৮ অক্ষরের হতে হবে।'});
        return;
      }
      setSetting('admin_password_hash', hashPassword(req.body.newAdminPassword));
    }
    res.json({ok: true});
  });

  app.use('/api', (_req, res) => {
    res.status(404).json({error: 'API রুট পাওয়া যায়নি।'});
  });

  if (!IS_PRODUCTION) {
    const vite = await createViteServer({
      server: {middlewareMode: true},
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.get('*', (_req, res) => {
        res.sendFile(path.join(distDir, 'index.html'));
      });
    }
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`BartaDrop server listening on http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Fatal server startup error:', err);
  process.exit(1);
});
