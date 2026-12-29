import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import {DatabaseSync} from 'node:sqlite';

const DB_PATH = process.env.DATABASE_PATH?.trim()
  ? path.resolve(process.env.DATABASE_PATH.trim())
  : path.resolve(process.cwd(), 'data', 'bartadrop.sqlite');
const DATA_DIR = path.dirname(DB_PATH);

if (!fs.existsSync(DATA_DIR)) {
  fs.mkdirSync(DATA_DIR, {recursive: true});
}

export const db = new DatabaseSync(DB_PATH);

db.exec(`
  PRAGMA journal_mode = WAL;
  PRAGMA foreign_keys = ON;

  CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY,
    username TEXT NOT NULL UNIQUE COLLATE NOCASE,
    password_hash TEXT NOT NULL,
    role TEXT NOT NULL DEFAULT 'user',
    disabled INTEGER NOT NULL DEFAULT 0,
    activation_required INTEGER NOT NULL DEFAULT 0,
    activated_until INTEGER,
    activated_key_id TEXT,
    created_at INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS user_sessions (
    token_hash TEXT PRIMARY KEY,
    user_id TEXT NOT NULL,
    expires_at INTEGER NOT NULL,
    created_at INTEGER NOT NULL,
    FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_user_sessions_user
    ON user_sessions(user_id);

  CREATE TABLE IF NOT EXISTS custom_domains (
    id TEXT PRIMARY KEY,
    domain TEXT NOT NULL UNIQUE COLLATE NOCASE,
    owner_user_id TEXT,
    webhook_secret TEXT NOT NULL,
    is_global INTEGER NOT NULL DEFAULT 0,
    enabled INTEGER NOT NULL DEFAULT 1,
    cf_zone_id TEXT,
    cf_worker_name TEXT,
    cf_auto_status TEXT NOT NULL DEFAULT 'ready',
    created_at INTEGER NOT NULL,
    FOREIGN KEY (owner_user_id) REFERENCES users(id) ON DELETE CASCADE
  );

  CREATE TABLE IF NOT EXISTS cloudflare_messages (
    id TEXT PRIMARY KEY,
    domain TEXT NOT NULL COLLATE NOCASE,
    recipient TEXT NOT NULL COLLATE NOCASE,
    from_addr TEXT NOT NULL,
    subject TEXT NOT NULL,
    excerpt TEXT NOT NULL,
    sanitized_html TEXT NOT NULL,
    plain_text TEXT NOT NULL,
    raw_source TEXT NOT NULL,
    detected_codes_json TEXT NOT NULL DEFAULT '[]',
    received_at INTEGER NOT NULL,
    expires_at INTEGER NOT NULL
  );

  CREATE INDEX IF NOT EXISTS idx_cf_messages_recipient
    ON cloudflare_messages(recipient, received_at DESC);

  CREATE INDEX IF NOT EXISTS idx_cf_messages_expires
    ON cloudflare_messages(expires_at);

  CREATE TABLE IF NOT EXISTS outlook_accounts (
    id TEXT PRIMARY KEY,
    email TEXT NOT NULL COLLATE NOCASE,
    base_user TEXT NOT NULL,
    domain TEXT NOT NULL,
    refresh_token_enc TEXT NOT NULL,
    client_id TEXT NOT NULL,
    access_token_enc TEXT NOT NULL DEFAULT '',
    access_token_expires_at INTEGER NOT NULL DEFAULT 0,
    mode TEXT,
    owner_user_id TEXT,
    owner_client_id TEXT,
    is_admin_managed INTEGER NOT NULL DEFAULT 0,
    visibility TEXT NOT NULL DEFAULT 'owner',
    created_at INTEGER NOT NULL,
    FOREIGN KEY (owner_user_id) REFERENCES users(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_outlook_owner_user
    ON outlook_accounts(owner_user_id);

  CREATE INDEX IF NOT EXISTS idx_outlook_owner_client
    ON outlook_accounts(owner_client_id);

  CREATE TABLE IF NOT EXISTS outlook_account_users (
    account_id TEXT NOT NULL,
    user_id TEXT NOT NULL,
    created_at INTEGER NOT NULL,
    PRIMARY KEY (account_id, user_id),
    FOREIGN KEY (account_id) REFERENCES outlook_accounts(id) ON DELETE CASCADE,
    FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
  );

  CREATE TABLE IF NOT EXISTS activation_keys (
    id TEXT PRIMARY KEY,
    code TEXT NOT NULL UNIQUE COLLATE NOCASE,
    label TEXT NOT NULL DEFAULT '',
    duration_days INTEGER NOT NULL DEFAULT 30,
    expires_at INTEGER,
    max_uses INTEGER NOT NULL DEFAULT 1,
    used_count INTEGER NOT NULL DEFAULT 0,
    assigned_user_id TEXT,
    status TEXT NOT NULL DEFAULT 'active',
    note TEXT NOT NULL DEFAULT '',
    created_at INTEGER NOT NULL,
    FOREIGN KEY (assigned_user_id) REFERENCES users(id) ON DELETE SET NULL
  );

  CREATE TABLE IF NOT EXISTS activation_redemptions (
    id TEXT PRIMARY KEY,
    key_id TEXT NOT NULL,
    key_code TEXT NOT NULL,
    user_id TEXT,
    client_id TEXT,
    redeemed_at INTEGER NOT NULL,
    valid_until INTEGER NOT NULL,
    FOREIGN KEY (key_id) REFERENCES activation_keys(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_act_redemptions_client
    ON activation_redemptions(client_id, valid_until DESC);

  CREATE INDEX IF NOT EXISTS idx_act_redemptions_user
    ON activation_redemptions(user_id, valid_until DESC);

  CREATE TABLE IF NOT EXISTS cf_subdomains (
    id TEXT PRIMARY KEY,
    subdomain TEXT NOT NULL UNIQUE COLLATE NOCASE,
    parent_domain_id TEXT NOT NULL,
    parent_domain TEXT NOT NULL COLLATE NOCASE,
    owner_user_id TEXT,
    owner_client_id TEXT,
    created_at INTEGER NOT NULL,
    expires_at INTEGER NOT NULL,
    FOREIGN KEY (parent_domain_id) REFERENCES custom_domains(id) ON DELETE CASCADE,
    FOREIGN KEY (owner_user_id) REFERENCES users(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_cf_subdomains_expires
    ON cf_subdomains(expires_at);

  CREATE INDEX IF NOT EXISTS idx_cf_subdomains_owner_user
    ON cf_subdomains(owner_user_id);

  CREATE INDEX IF NOT EXISTS idx_cf_subdomains_owner_client
    ON cf_subdomains(owner_client_id);

  CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS ip_locks (
    ip TEXT PRIMARY KEY,
    reason TEXT NOT NULL DEFAULT '',
    device_id TEXT NOT NULL DEFAULT '',
    related_user_id TEXT,
    related_username TEXT NOT NULL DEFAULT '',
    permanent INTEGER NOT NULL DEFAULT 1,
    created_at INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS multi_account_strikes (
    id TEXT PRIMARY KEY,
    ip TEXT NOT NULL DEFAULT '',
    device_id TEXT NOT NULL DEFAULT '',
    existing_user_id TEXT,
    existing_username TEXT NOT NULL DEFAULT '',
    attempted_username TEXT NOT NULL DEFAULT '',
    strike_number INTEGER NOT NULL DEFAULT 1,
    created_at INTEGER NOT NULL
  );

  CREATE INDEX IF NOT EXISTS idx_strikes_ip ON multi_account_strikes(ip);
  CREATE INDEX IF NOT EXISTS idx_strikes_device ON multi_account_strikes(device_id);

  CREATE TABLE IF NOT EXISTS security_alerts (
    id TEXT PRIMARY KEY,
    type TEXT NOT NULL,
    severity TEXT NOT NULL DEFAULT 'warning',
    message TEXT NOT NULL,
    user_id TEXT,
    username TEXT NOT NULL DEFAULT '',
    related_user_id TEXT,
    related_username TEXT NOT NULL DEFAULT '',
    ip TEXT NOT NULL DEFAULT '',
    device_id TEXT NOT NULL DEFAULT '',
    resolved INTEGER NOT NULL DEFAULT 0,
    created_at INTEGER NOT NULL
  );

  CREATE INDEX IF NOT EXISTS idx_security_alerts_created
    ON security_alerts(created_at DESC);
`);

// Safe incremental migrations for pre-existing SQLite databases
function ensureColumn(table: string, column: string, definition: string): void {
  const cols = db.prepare(`PRAGMA table_info(${table})`).all() as Array<{name: string}>;
  if (!cols.some((c) => c.name === column)) {
    db.exec(`ALTER TABLE ${table} ADD COLUMN ${column} ${definition}`);
  }
}

ensureColumn('users', 'activation_required', 'INTEGER NOT NULL DEFAULT 0');
ensureColumn('users', 'activated_until', 'INTEGER');
ensureColumn('users', 'activated_key_id', 'TEXT');
ensureColumn('users', 'signup_ip', "TEXT NOT NULL DEFAULT ''");
ensureColumn('users', 'last_ip', "TEXT NOT NULL DEFAULT ''");
ensureColumn('users', 'device_id', "TEXT NOT NULL DEFAULT ''");
ensureColumn('users', 'banned', 'INTEGER NOT NULL DEFAULT 0');
ensureColumn('users', 'ban_reason', "TEXT NOT NULL DEFAULT ''");
ensureColumn('users', 'banned_at', 'INTEGER');
ensureColumn('custom_domains', 'cf_zone_id', 'TEXT');
ensureColumn('custom_domains', 'cf_worker_name', 'TEXT');
ensureColumn('custom_domains', 'cf_auto_status', "TEXT NOT NULL DEFAULT 'ready'");

export interface UserRow {
  id: string;
  username: string;
  password_hash: string;
  role: 'user' | 'admin';
  disabled: number;
  activation_required: number;
  activated_until: number | null;
  activated_key_id: string | null;
  signup_ip?: string;
  last_ip?: string;
  device_id?: string;
  banned?: number;
  ban_reason?: string;
  banned_at?: number | null;
  created_at: number;
}

export interface CustomDomainRow {
  id: string;
  domain: string;
  owner_user_id: string | null;
  webhook_secret: string;
  is_global: number;
  enabled: number;
  cf_zone_id: string | null;
  cf_worker_name: string | null;
  cf_auto_status: string;
  created_at: number;
}

export interface CloudflareMessageRow {
  id: string;
  domain: string;
  recipient: string;
  from_addr: string;
  subject: string;
  excerpt: string;
  sanitized_html: string;
  plain_text: string;
  raw_source: string;
  detected_codes_json: string;
  received_at: number;
  expires_at: number;
}

export interface OutlookAccountRow {
  id: string;
  email: string;
  base_user: string;
  domain: string;
  refresh_token_enc: string;
  client_id: string;
  access_token_enc: string;
  access_token_expires_at: number;
  mode: 'graph' | 'imap' | null;
  owner_user_id: string | null;
  owner_client_id: string | null;
  is_admin_managed: number;
  visibility: 'owner' | 'all' | 'selected' | 'admin';
  created_at: number;
}

export interface ActivationKeyRow {
  id: string;
  code: string;
  label: string;
  duration_days: number;
  expires_at: number | null;
  max_uses: number;
  used_count: number;
  assigned_user_id: string | null;
  status: 'active' | 'revoked';
  note: string;
  created_at: number;
}

export interface ActivationRedemptionRow {
  id: string;
  key_id: string;
  key_code: string;
  user_id: string | null;
  client_id: string | null;
  redeemed_at: number;
  valid_until: number;
}

// -----------------------------------------------------------------------------
// Password hashing (scrypt + random salt + timingSafeEqual)
// -----------------------------------------------------------------------------

export function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, salt, 64).toString('hex');
  return `scrypt:${salt}:${derived}`;
}

export function verifyPassword(password: string, storedHash: string): boolean {
  if (!storedHash || !storedHash.startsWith('scrypt:')) return false;
  const parts = storedHash.split(':');
  if (parts.length !== 3) return false;
  const [, salt, expectedHex] = parts;
  if (!salt || !expectedHex) return false;
  const derived = crypto.scryptSync(password, salt, 64);
  const expected = Buffer.from(expectedHex, 'hex');
  if (derived.length !== expected.length) return false;
  return crypto.timingSafeEqual(derived, expected);
}

export function verifySecretSafe(provided: string, expected: string): boolean {
  const a = Buffer.from(provided, 'utf8');
  const b = Buffer.from(expected, 'utf8');
  if (a.length !== b.length || a.length === 0) return false;
  return crypto.timingSafeEqual(a, b);
}

export function hashToken(token: string): string {
  return crypto.createHash('sha256').update(token).digest('hex');
}

export function generateWebhookSecret(): string {
  return `cf_whsec_${crypto.randomBytes(24).toString('hex')}`;
}

// -----------------------------------------------------------------------------
// Settings helpers
// -----------------------------------------------------------------------------

const getSettingStmt = db.prepare('SELECT value FROM settings WHERE key = ?');
const setSettingStmt = db.prepare(
  'INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value',
);

export function getSetting(key: string, fallback = ''): string {
  const row = getSettingStmt.get(key) as {value: string} | undefined;
  return row ? row.value : fallback;
}

export function setSetting(key: string, value: string): void {
  setSettingStmt.run(key, value);
}

export function getBooleanSetting(key: string, fallback: boolean): boolean {
  const val = getSetting(key, '');
  if (val === 'true') return true;
  if (val === 'false') return false;
  return fallback;
}

export function getIntSetting(key: string, fallback: number): number {
  const parsed = Number.parseInt(getSetting(key, ''), 10);
  return Number.isFinite(parsed) ? parsed : fallback;
}

export function getDisabledPublicDomains(): Set<string> {
  try {
    const parsed = JSON.parse(getSetting('disabled_public_domains', '[]')) as unknown;
    if (Array.isArray(parsed)) {
      return new Set(parsed.map((x) => String(x).trim().toLowerCase()).filter(Boolean));
    }
  } catch {
    // ignore malformed json
  }
  return new Set<string>();
}

export function setDisabledPublicDomains(domains: string[]): void {
  const cleaned = Array.from(new Set(domains.map((d) => d.trim().toLowerCase()).filter(Boolean)));
  setSetting('disabled_public_domains', JSON.stringify(cleaned));
}

// -----------------------------------------------------------------------------
// AES-256-GCM Encryption for persisted OAuth tokens
// -----------------------------------------------------------------------------

function getEncryptionKey(): Buffer {
  const envKey = (process.env.TOKEN_ENCRYPTION_KEY ?? '').trim();
  if (envKey.length >= 16) {
    return crypto.createHash('sha256').update(envKey).digest();
  }
  let persisted = getSetting('token_enc_key', '');
  if (!/^[0-9a-f]{64}$/.test(persisted)) {
    persisted = crypto.randomBytes(32).toString('hex');
    setSetting('token_enc_key', persisted);
  }
  return Buffer.from(persisted, 'hex');
}

export function encryptSecret(plain: string): string {
  if (!plain) return '';
  const key = getEncryptionKey();
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const encrypted = Buffer.concat([cipher.update(plain, 'utf8'), cipher.final()]);
  const tag = cipher.getAuthTag();
  return `v1:${iv.toString('hex')}:${tag.toString('hex')}:${encrypted.toString('hex')}`;
}

export function decryptSecret(payload: string): string {
  if (!payload) return '';
  if (!payload.startsWith('v1:')) return payload;
  const parts = payload.split(':');
  if (parts.length !== 4) return '';
  try {
    const [, ivHex, tagHex, dataHex] = parts;
    const key = getEncryptionKey();
    const decipher = crypto.createDecipheriv('aes-256-gcm', key, Buffer.from(ivHex, 'hex'));
    decipher.setAuthTag(Buffer.from(tagHex, 'hex'));
    const decrypted = Buffer.concat([
      decipher.update(Buffer.from(dataHex, 'hex')),
      decipher.final(),
    ]);
    return decrypted.toString('utf8');
  } catch {
    return '';
  }
}

export function getEncryptedSetting(key: string): string {
  const raw = getSetting(key, '');
  if (!raw) return '';
  return decryptSecret(raw);
}

export function setEncryptedSetting(key: string, plainValue: string): void {
  const trimmed = plainValue.trim();
  if (!trimmed) {
    setSetting(key, '');
    return;
  }
  setSetting(key, encryptSecret(trimmed));
}

export function deleteSetting(key: string): void {
  db.prepare('DELETE FROM settings WHERE key = ?').run(key);
}

// -----------------------------------------------------------------------------
// Users & persistent user sessions helpers
// -----------------------------------------------------------------------------

const findUserByUsernameStmt = db.prepare('SELECT * FROM users WHERE username = ? LIMIT 1');
const findUserByIdStmt = db.prepare('SELECT * FROM users WHERE id = ? LIMIT 1');
const insertUserStmt = db.prepare(
  'INSERT INTO users (id, username, password_hash, role, disabled, activation_required, activated_until, activated_key_id, created_at) VALUES (?, ?, ?, ?, 0, 0, NULL, NULL, ?)',
);
const listUsersStmt = db.prepare(
  `SELECT u.id, u.username, u.role, u.disabled, u.banned, u.ban_reason, u.banned_at,
          u.signup_ip, u.last_ip, u.device_id,
          u.activation_required, u.activated_until, u.activated_key_id, u.created_at,
          COUNT(DISTINCT cd.id) as domain_count,
          COUNT(DISTINCT oa.id) as outlook_count
   FROM users u
   LEFT JOIN custom_domains cd ON cd.owner_user_id = u.id
   LEFT JOIN outlook_accounts oa ON oa.owner_user_id = u.id AND oa.is_admin_managed = 0
   GROUP BY u.id
   ORDER BY u.created_at DESC`,
);
const setUserDisabledStmt = db.prepare('UPDATE users SET disabled = ? WHERE id = ?');
const setUserActivationRequiredStmt = db.prepare(
  'UPDATE users SET activation_required = ? WHERE id = ?',
);
const setUserActivatedUntilStmt = db.prepare(
  'UPDATE users SET activated_until = ?, activated_key_id = ? WHERE id = ?',
);
const deleteUserStmt = db.prepare('DELETE FROM users WHERE id = ?');
const countUsersStmt = db.prepare('SELECT COUNT(*) as total FROM users');
const countDisabledUsersStmt = db.prepare('SELECT COUNT(*) as total FROM users WHERE disabled = 1');

const insertUserSessionStmt = db.prepare(
  'INSERT INTO user_sessions (token_hash, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)',
);
const findUserSessionStmt = db.prepare(
  'SELECT * FROM user_sessions WHERE token_hash = ? LIMIT 1',
);
const deleteUserSessionStmt = db.prepare('DELETE FROM user_sessions WHERE token_hash = ?');
const deleteAllSessionsForUserStmt = db.prepare('DELETE FROM user_sessions WHERE user_id = ?');
const purgeExpiredUserSessionsStmt = db.prepare('DELETE FROM user_sessions WHERE expires_at <= ?');
const listOnlineUserIdsStmt = db.prepare(
  'SELECT DISTINCT user_id FROM user_sessions WHERE expires_at > ?',
);

export function createUserSession(userId: string, ttlMs: number): string {
  const token = crypto.randomBytes(24).toString('hex');
  const now = Date.now();
  insertUserSessionStmt.run(hashToken(token), userId, now + ttlMs, now);
  return token;
}

export function findUserBySessionToken(token: string): UserRow | null {
  if (!/^[0-9a-f]{48}$/.test(token)) return null;
  const sess = findUserSessionStmt.get(hashToken(token)) as
    | {token_hash: string; user_id: string; expires_at: number}
    | undefined;
  if (!sess) return null;
  if (Date.now() >= sess.expires_at) {
    deleteUserSessionStmt.run(sess.token_hash);
    return null;
  }
  const user = findUserById(sess.user_id);
  if (!user || user.disabled === 1) {
    deleteUserSessionStmt.run(sess.token_hash);
    return null;
  }
  return user;
}

export function deleteUserSessionByToken(token: string): void {
  if (!/^[0-9a-f]{48}$/.test(token)) return;
  deleteUserSessionStmt.run(hashToken(token));
}

export function deleteAllSessionsForUser(userId: string): void {
  deleteAllSessionsForUserStmt.run(userId);
}

export function purgeExpiredUserSessions(): void {
  purgeExpiredUserSessionsStmt.run(Date.now());
}

export function getOnlineUserIds(): Set<string> {
  const rows = listOnlineUserIdsStmt.all(Date.now()) as Array<{user_id: string}>;
  return new Set(rows.map((r) => r.user_id));
}

export function findUserByUsername(username: string): UserRow | null {
  const row = findUserByUsernameStmt.get(username.trim().toLowerCase()) as UserRow | undefined;
  return row ?? null;
}

export function findUserById(id: string): UserRow | null {
  const row = findUserByIdStmt.get(id) as UserRow | undefined;
  return row ?? null;
}

export function createUser(username: string, password: string): UserRow {
  const cleanUser = username.trim().toLowerCase();
  const id = crypto.randomUUID();
  const now = Date.now();
  const passwordHash = hashPassword(password);
  insertUserStmt.run(id, cleanUser, passwordHash, 'user', now);
  return {
    id,
    username: cleanUser,
    password_hash: passwordHash,
    role: 'user',
    disabled: 0,
    activation_required: 0,
    activated_until: null,
    activated_key_id: null,
    created_at: now,
  };
}

export function isTimestampActivated(validUntil: number | null | undefined): boolean {
  if (validUntil === null || validUntil === undefined) return false;
  if (validUntil === -1) return true; // Lifetime
  return validUntil > Date.now();
}

export function listAllUsers(): Array<{
  id: string;
  username: string;
  role: string;
  disabled: boolean;
  banned: boolean;
  banReason: string;
  bannedAt: number | null;
  signupIp: string;
  lastIp: string;
  domainCount: number;
  outlookCount: number;
  activationRequired: boolean;
  activatedUntil: number | null;
  isActivated: boolean;
  createdAt: number;
}> {
  const rows = listUsersStmt.all() as unknown as Array<{
    id: string;
    username: string;
    role: string;
    disabled: number;
    banned?: number;
    ban_reason?: string;
    banned_at?: number | null;
    signup_ip?: string;
    last_ip?: string;
    activation_required: number;
    activated_until: number | null;
    activated_key_id: string | null;
    domain_count: number;
    outlook_count: number;
    created_at: number;
  }>;
  return rows.map((r) => ({
    id: r.id,
    username: r.username,
    role: r.role,
    disabled: r.disabled === 1,
    banned: r.banned === 1,
    banReason: r.ban_reason ?? '',
    bannedAt: r.banned_at ?? null,
    signupIp: r.signup_ip ?? '',
    lastIp: r.last_ip ?? '',
    domainCount: Number(r.domain_count ?? 0),
    outlookCount: Number(r.outlook_count ?? 0),
    activationRequired: r.activation_required === 1,
    activatedUntil: r.activated_until ?? null,
    isActivated: isTimestampActivated(r.activated_until),
    createdAt: r.created_at,
  }));
}

export function setUserDisabled(id: string, disabled: boolean): boolean {
  const info = setUserDisabledStmt.run(disabled ? 1 : 0, id);
  if (disabled && info.changes > 0) deleteAllSessionsForUser(id);
  return info.changes > 0;
}

export function setUserActivationRequired(id: string, required: boolean): boolean {
  const info = setUserActivationRequiredStmt.run(required ? 1 : 0, id);
  return info.changes > 0;
}

export function setUserActivatedUntil(
  id: string,
  validUntil: number | null,
  keyId: string | null = null,
): boolean {
  const info = setUserActivatedUntilStmt.run(validUntil, keyId, id);
  return info.changes > 0;
}

export function deleteUser(id: string): boolean {
  const info = deleteUserStmt.run(id);
  return info.changes > 0;
}

export function countUsers(): number {
  const row = countUsersStmt.get() as {total: number};
  return Number(row?.total ?? 0);
}

export function countDisabledUsers(): number {
  const row = countDisabledUsersStmt.get() as {total: number};
  return Number(row?.total ?? 0);
}

// -----------------------------------------------------------------------------
// Custom Cloudflare domains helpers
// -----------------------------------------------------------------------------

const findDomainByNameStmt = db.prepare('SELECT * FROM custom_domains WHERE domain = ? LIMIT 1');
const findDomainByIdStmt = db.prepare('SELECT * FROM custom_domains WHERE id = ? LIMIT 1');
const insertDomainStmt = db.prepare(
  'INSERT INTO custom_domains (id, domain, owner_user_id, webhook_secret, is_global, enabled, cf_zone_id, cf_worker_name, cf_auto_status, created_at) VALUES (?, ?, ?, ?, ?, 1, ?, ?, ?, ?)',
);
const updateDomainCfMetaStmt = db.prepare(
  'UPDATE custom_domains SET cf_zone_id = ?, cf_worker_name = ?, cf_auto_status = ? WHERE id = ?',
);
const listUserDomainsStmt = db.prepare(
  'SELECT * FROM custom_domains WHERE owner_user_id = ? ORDER BY created_at DESC',
);
const listGlobalEnabledDomainsStmt = db.prepare(
  'SELECT * FROM custom_domains WHERE is_global = 1 AND enabled = 1 ORDER BY domain ASC',
);
const listAllDomainsStmt = db.prepare(
  `SELECT cd.*, u.username as owner_username
   FROM custom_domains cd
   LEFT JOIN users u ON u.id = cd.owner_user_id
   ORDER BY cd.is_global DESC, cd.created_at DESC`,
);
const deleteDomainStmt = db.prepare('DELETE FROM custom_domains WHERE id = ?');
const toggleDomainEnabledStmt = db.prepare('UPDATE custom_domains SET enabled = ? WHERE id = ?');
const rotateDomainSecretStmt = db.prepare('UPDATE custom_domains SET webhook_secret = ? WHERE id = ?');
const countDomainsStmt = db.prepare('SELECT COUNT(*) as total FROM custom_domains');
const countUserDomainsStmt = db.prepare(
  'SELECT COUNT(*) as total FROM custom_domains WHERE owner_user_id = ?',
);

export function findCustomDomainByName(domain: string): CustomDomainRow | null {
  const row = findDomainByNameStmt.get(domain.trim().toLowerCase()) as CustomDomainRow | undefined;
  return row ?? null;
}

export function findCustomDomainById(id: string): CustomDomainRow | null {
  const row = findDomainByIdStmt.get(id) as CustomDomainRow | undefined;
  return row ?? null;
}

export function createCustomDomain(params: {
  domain: string;
  ownerUserId: string | null;
  isGlobal: boolean;
  cfZoneId?: string | null;
  cfWorkerName?: string | null;
  cfAutoStatus?: string;
}): CustomDomainRow {
  const cleanDomain = params.domain.trim().toLowerCase();
  const id = crypto.randomUUID();
  const secret = generateWebhookSecret();
  const now = Date.now();
  const autoStatus = params.cfAutoStatus ?? 'ready';
  insertDomainStmt.run(
    id,
    cleanDomain,
    params.ownerUserId,
    secret,
    params.isGlobal ? 1 : 0,
    params.cfZoneId ?? null,
    params.cfWorkerName ?? null,
    autoStatus,
    now,
  );
  return {
    id,
    domain: cleanDomain,
    owner_user_id: params.ownerUserId,
    webhook_secret: secret,
    is_global: params.isGlobal ? 1 : 0,
    enabled: 1,
    cf_zone_id: params.cfZoneId ?? null,
    cf_worker_name: params.cfWorkerName ?? null,
    cf_auto_status: autoStatus,
    created_at: now,
  };
}

export function updateCustomDomainCfMeta(
  id: string,
  meta: {cfZoneId: string | null; cfWorkerName: string | null; cfAutoStatus: string},
): void {
  updateDomainCfMetaStmt.run(meta.cfZoneId, meta.cfWorkerName, meta.cfAutoStatus, id);
}

export function listDomainsForUser(userId: string): CustomDomainRow[] {
  return listUserDomainsStmt.all(userId) as unknown as CustomDomainRow[];
}

export function listGlobalEnabledDomains(): CustomDomainRow[] {
  return listGlobalEnabledDomainsStmt.all() as unknown as CustomDomainRow[];
}

export function listAllCustomDomains(): Array<CustomDomainRow & {owner_username: string | null}> {
  return listAllDomainsStmt.all() as unknown as Array<
    CustomDomainRow & {owner_username: string | null}
  >;
}

export function deleteCustomDomain(id: string): boolean {
  const info = deleteDomainStmt.run(id);
  return info.changes > 0;
}

export function setCustomDomainEnabled(id: string, enabled: boolean): boolean {
  const info = toggleDomainEnabledStmt.run(enabled ? 1 : 0, id);
  return info.changes > 0;
}

export function rotateCustomDomainSecret(id: string): string | null {
  const secret = generateWebhookSecret();
  const info = rotateDomainSecretStmt.run(secret, id);
  return info.changes > 0 ? secret : null;
}

export function countCustomDomains(): number {
  const row = countDomainsStmt.get() as {total: number};
  return Number(row?.total ?? 0);
}

export function countDomainsOwnedByUser(userId: string): number {
  const row = countUserDomainsStmt.get(userId) as {total: number};
  return Number(row?.total ?? 0);
}

// -----------------------------------------------------------------------------
// Persistent Outlook accounts (user-owned, guest client-bound, & admin-managed)
// -----------------------------------------------------------------------------

const upsertOutlookStmt = db.prepare(`
  INSERT INTO outlook_accounts (
    id, email, base_user, domain, refresh_token_enc, client_id,
    access_token_enc, access_token_expires_at, mode,
    owner_user_id, owner_client_id, is_admin_managed, visibility, created_at
  ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  ON CONFLICT(id) DO UPDATE SET
    refresh_token_enc = excluded.refresh_token_enc,
    client_id = excluded.client_id,
    access_token_enc = excluded.access_token_enc,
    access_token_expires_at = excluded.access_token_expires_at,
    mode = excluded.mode,
    visibility = excluded.visibility,
    is_admin_managed = excluded.is_admin_managed
`);

const updateOutlookTokensStmt = db.prepare(`
  UPDATE outlook_accounts
  SET refresh_token_enc = ?, access_token_enc = ?, access_token_expires_at = ?, mode = ?
  WHERE id = ?
`);

const updateOutlookVisibilityStmt = db.prepare(`
  UPDATE outlook_accounts SET visibility = ? WHERE id = ?
`);

const findOutlookByIdStmt = db.prepare('SELECT * FROM outlook_accounts WHERE id = ? LIMIT 1');
const deleteOutlookStmt = db.prepare('DELETE FROM outlook_accounts WHERE id = ?');
const deleteOutlookAssignedUsersStmt = db.prepare(
  'DELETE FROM outlook_account_users WHERE account_id = ?',
);
const insertOutlookAssignedUserStmt = db.prepare(
  'INSERT OR IGNORE INTO outlook_account_users (account_id, user_id, created_at) VALUES (?, ?, ?)',
);
const listAssignedUsersForOutlookStmt = db.prepare(
  'SELECT user_id FROM outlook_account_users WHERE account_id = ?',
);
const listAllOutlookAdminStmt = db.prepare(`
  SELECT oa.*, u.username as owner_username
  FROM outlook_accounts oa
  LEFT JOIN users u ON u.id = oa.owner_user_id
  ORDER BY oa.is_admin_managed DESC, oa.created_at DESC
`);
const listAllOutlookAccountsStmt = db.prepare('SELECT * FROM outlook_accounts ORDER BY created_at DESC');
const adoptGuestOutlookStmt = db.prepare(`
  UPDATE outlook_accounts
  SET owner_user_id = ?
  WHERE owner_client_id = ? AND owner_user_id IS NULL AND is_admin_managed = 0
`);
const countOutlookAccountsStmt = db.prepare('SELECT COUNT(*) as total FROM outlook_accounts');

export function makeOutlookRecordId(scope: string, email: string): string {
  return crypto.createHash('sha1').update(`${scope}:${email.trim().toLowerCase()}`).digest('hex').slice(0, 20);
}

export function saveOutlookAccount(params: {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  refreshToken: string;
  clientId: string;
  accessToken: string;
  accessTokenExpiresAt: number;
  mode: 'graph' | 'imap' | null;
  ownerUserId: string | null;
  ownerClientId: string | null;
  isAdminManaged: boolean;
  visibility: 'owner' | 'all' | 'selected' | 'admin';
  assignedUserIds?: string[];
}): void {
  upsertOutlookStmt.run(
    params.id,
    params.email.trim().toLowerCase(),
    params.baseUser,
    params.domain.toLowerCase(),
    encryptSecret(params.refreshToken),
    params.clientId,
    encryptSecret(params.accessToken),
    params.accessTokenExpiresAt,
    params.mode,
    params.ownerUserId,
    params.ownerClientId,
    params.isAdminManaged ? 1 : 0,
    params.visibility,
    Date.now(),
  );
  if (Array.isArray(params.assignedUserIds)) {
    setOutlookAssignedUsers(params.id, params.assignedUserIds);
  }
}

export function updateOutlookAccountTokens(
  id: string,
  refreshToken: string,
  accessToken: string,
  accessTokenExpiresAt: number,
  mode: 'graph' | 'imap' | null,
): void {
  updateOutlookTokensStmt.run(
    encryptSecret(refreshToken),
    encryptSecret(accessToken),
    accessTokenExpiresAt,
    mode,
    id,
  );
}

export function findOutlookAccountById(id: string): OutlookAccountRow | null {
  const row = findOutlookByIdStmt.get(id) as OutlookAccountRow | undefined;
  return row ?? null;
}

export function deleteOutlookAccountById(id: string): boolean {
  const info = deleteOutlookStmt.run(id);
  return info.changes > 0;
}

export function setOutlookVisibility(
  id: string,
  visibility: 'owner' | 'all' | 'selected' | 'admin',
): boolean {
  const info = updateOutlookVisibilityStmt.run(visibility, id);
  return info.changes > 0;
}

export function setOutlookAssignedUsers(accountId: string, userIds: string[]): void {
  deleteOutlookAssignedUsersStmt.run(accountId);
  const uniqueIds = Array.from(new Set(userIds.map((u) => u.trim()).filter(Boolean)));
  const now = Date.now();
  for (const uid of uniqueIds) {
    if (findUserById(uid)) {
      insertOutlookAssignedUserStmt.run(accountId, uid, now);
    }
  }
}

export function getOutlookAssignedUserIds(accountId: string): string[] {
  const rows = listAssignedUsersForOutlookStmt.all(accountId) as Array<{user_id: string}>;
  return rows.map((r) => r.user_id);
}

export function adoptGuestOutlookAccountsForUser(clientId: string, userId: string): void {
  if (!clientId || !userId) return;
  adoptGuestOutlookStmt.run(userId, clientId);
}

export function listVisibleOutlookAccountsForViewer(params: {
  userId: string | null;
  clientId: string | null;
}): OutlookAccountRow[] {
  const all = listAllOutlookAccountsStmt.all() as unknown as OutlookAccountRow[];
  const result: OutlookAccountRow[] = [];
  for (const row of all) {
    if (row.is_admin_managed === 1) {
      if (row.visibility === 'all') {
        result.push(row);
      } else if (row.visibility === 'selected' && params.userId) {
        const assigned = getOutlookAssignedUserIds(row.id);
        if (assigned.includes(params.userId)) result.push(row);
      }
      continue;
    }
    if (params.userId && row.owner_user_id === params.userId) {
      result.push(row);
      continue;
    }
    if (params.clientId && row.owner_client_id === params.clientId) {
      result.push(row);
    }
  }
  return result;
}

export function listAllOutlookAccountsForAdmin(): Array<{
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  mode: 'graph' | 'imap' | null;
  isAdminManaged: boolean;
  ownerUsername: string;
  visibility: 'owner' | 'all' | 'selected' | 'admin';
  assignedUserIds: string[];
  createdAt: number;
}> {
  const rows = listAllOutlookAdminStmt.all() as unknown as Array<
    OutlookAccountRow & {owner_username: string | null}
  >;
  return rows.map((r) => ({
    id: r.id,
    email: r.email,
    baseUser: r.base_user,
    domain: r.domain,
    mode: r.mode,
    isAdminManaged: r.is_admin_managed === 1,
    ownerUsername: r.is_admin_managed === 1 ? 'Admin' : (r.owner_username ?? 'Guest'),
    visibility: r.visibility,
    assignedUserIds: getOutlookAssignedUserIds(r.id),
    createdAt: r.created_at,
  }));
}

export function countSavedOutlookAccounts(): number {
  const row = countOutlookAccountsStmt.get() as {total: number};
  return Number(row?.total ?? 0);
}

// -----------------------------------------------------------------------------
// Activation Key System (validity, single/multi-use, user assignment, redemptions)
// -----------------------------------------------------------------------------

const insertActivationKeyStmt = db.prepare(`
  INSERT INTO activation_keys (
    id, code, label, duration_days, expires_at, max_uses, used_count,
    assigned_user_id, status, note, created_at
  ) VALUES (?, ?, ?, ?, ?, ?, 0, ?, 'active', ?, ?)
`);
const findActivationKeyByCodeStmt = db.prepare(
  'SELECT * FROM activation_keys WHERE code = ? LIMIT 1',
);
const findActivationKeyByIdStmt = db.prepare(
  'SELECT * FROM activation_keys WHERE id = ? LIMIT 1',
);
const listActivationKeysStmt = db.prepare(`
  SELECT ak.*, u.username as assigned_username
  FROM activation_keys ak
  LEFT JOIN users u ON u.id = ak.assigned_user_id
  ORDER BY ak.created_at DESC
`);
const incrementKeyUsedStmt = db.prepare(
  'UPDATE activation_keys SET used_count = used_count + 1 WHERE id = ?',
);
const updateKeyStatusStmt = db.prepare('UPDATE activation_keys SET status = ? WHERE id = ?');
const deleteKeyStmt = db.prepare('DELETE FROM activation_keys WHERE id = ?');
const insertRedemptionStmt = db.prepare(`
  INSERT INTO activation_redemptions (
    id, key_id, key_code, user_id, client_id, redeemed_at, valid_until
  ) VALUES (?, ?, ?, ?, ?, ?, ?)
`);
const findLatestClientRedemptionStmt = db.prepare(
  'SELECT * FROM activation_redemptions WHERE client_id = ? ORDER BY redeemed_at DESC LIMIT 1',
);
const findLatestUserRedemptionStmt = db.prepare(
  'SELECT * FROM activation_redemptions WHERE user_id = ? ORDER BY redeemed_at DESC LIMIT 1',
);
const listRecentRedemptionsStmt = db.prepare(`
  SELECT ar.*, u.username as username
  FROM activation_redemptions ar
  LEFT JOIN users u ON u.id = ar.user_id
  ORDER BY ar.redeemed_at DESC
  LIMIT 60
`);

export function generateActivationCode(prefix = 'BDROP'): string {
  const cleanPrefix = prefix
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '')
    .slice(0, 10) || 'BDROP';
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const chunk = (len: number) => {
    let out = '';
    for (let i = 0; i < len; i += 1) out += chars[crypto.randomInt(0, chars.length)];
    return out;
  };
  return `${cleanPrefix}-${chunk(4)}-${chunk(4)}-${chunk(4)}`;
}

export function createActivationKey(params: {
  code?: string;
  prefix?: string;
  label?: string;
  durationDays: number;
  expiresAt: number | null;
  maxUses: number;
  assignedUserId?: string | null;
  note?: string;
}): ActivationKeyRow {
  const id = crypto.randomUUID();
  const code = (params.code?.trim().toUpperCase() || generateActivationCode(params.prefix)).slice(
    0,
    64,
  );
  const now = Date.now();
  const safeDuration = Math.max(0, Math.min(3650, Math.floor(params.durationDays)));
  const safeMaxUses = Math.max(0, Math.min(10000, Math.floor(params.maxUses)));
  insertActivationKeyStmt.run(
    id,
    code,
    (params.label ?? '').trim().slice(0, 80),
    safeDuration,
    params.expiresAt,
    safeMaxUses,
    params.assignedUserId ?? null,
    (params.note ?? '').trim().slice(0, 200),
    now,
  );
  return {
    id,
    code,
    label: (params.label ?? '').trim().slice(0, 80),
    duration_days: safeDuration,
    expires_at: params.expiresAt,
    max_uses: safeMaxUses,
    used_count: 0,
    assigned_user_id: params.assignedUserId ?? null,
    status: 'active',
    note: (params.note ?? '').trim().slice(0, 200),
    created_at: now,
  };
}

export function findActivationKeyByCode(code: string): ActivationKeyRow | null {
  const row = findActivationKeyByCodeStmt.get(code.trim().toUpperCase()) as
    | ActivationKeyRow
    | undefined;
  return row ?? null;
}

export function findActivationKeyById(id: string): ActivationKeyRow | null {
  const row = findActivationKeyByIdStmt.get(id) as ActivationKeyRow | undefined;
  return row ?? null;
}

export function listAllActivationKeys(): Array<{
  id: string;
  code: string;
  label: string;
  durationDays: number;
  expiresAt: number | null;
  maxUses: number;
  usedCount: number;
  assignedUserId: string | null;
  assignedUsername: string | null;
  status: 'active' | 'revoked';
  effectiveState: 'active' | 'used' | 'expired' | 'revoked';
  note: string;
  createdAt: number;
}> {
  const now = Date.now();
  const rows = listActivationKeysStmt.all() as unknown as Array<
    ActivationKeyRow & {assigned_username: string | null}
  >;
  return rows.map((r) => {
    let effectiveState: 'active' | 'used' | 'expired' | 'revoked' = 'active';
    if (r.status === 'revoked') effectiveState = 'revoked';
    else if (r.expires_at !== null && r.expires_at <= now) effectiveState = 'expired';
    else if (r.max_uses > 0 && r.used_count >= r.max_uses) effectiveState = 'used';
    return {
      id: r.id,
      code: r.code,
      label: r.label,
      durationDays: r.duration_days,
      expiresAt: r.expires_at,
      maxUses: r.max_uses,
      usedCount: r.used_count,
      assignedUserId: r.assigned_user_id,
      assignedUsername: r.assigned_username ?? null,
      status: r.status,
      effectiveState,
      note: r.note,
      createdAt: r.created_at,
    };
  });
}

export function setActivationKeyStatus(id: string, status: 'active' | 'revoked'): boolean {
  const info = updateKeyStatusStmt.run(status, id);
  return info.changes > 0;
}

export function deleteActivationKeyById(id: string): boolean {
  const info = deleteKeyStmt.run(id);
  return info.changes > 0;
}

export function getLatestRedemptionForClient(clientId: string): ActivationRedemptionRow | null {
  if (!clientId) return null;
  const row = findLatestClientRedemptionStmt.get(clientId) as ActivationRedemptionRow | undefined;
  return row ?? null;
}

export function getLatestRedemptionForUser(userId: string): ActivationRedemptionRow | null {
  if (!userId) return null;
  const row = findLatestUserRedemptionStmt.get(userId) as ActivationRedemptionRow | undefined;
  return row ?? null;
}

export function listRecentActivationRedemptions(): Array<{
  id: string;
  keyCode: string;
  username: string;
  redeemedAt: number;
  validUntil: number;
}> {
  const rows = listRecentRedemptionsStmt.all() as unknown as Array<
    ActivationRedemptionRow & {username: string | null}
  >;
  return rows.map((r) => ({
    id: r.id,
    keyCode: r.key_code,
    username: r.username ?? (r.client_id ? `Guest (${r.client_id.slice(0, 6)})` : 'Unknown'),
    redeemedAt: r.redeemed_at,
    validUntil: r.valid_until,
  }));
}

export function redeemActivationKey(params: {
  code: string;
  user: UserRow | null;
  clientId: string | null;
}): {ok: true; validUntil: number; durationDays: number; code: string} | {ok: false; error: string} {
  const key = findActivationKeyByCode(params.code);
  if (!key) {
    return {ok: false, error: 'অ্যাক্টিভেশন কি-টি সঠিক নয়।'};
  }
  if (key.status !== 'active') {
    return {ok: false, error: 'এই অ্যাক্টিভেশন কি-টি বাতিল (Revoked) করা হয়েছে।'};
  }
  const now = Date.now();
  if (key.expires_at !== null && key.expires_at <= now) {
    return {ok: false, error: 'এই অ্যাক্টিভেশন কি-টির মেয়াদ শেষ হয়ে গেছে।'};
  }
  if (key.max_uses > 0 && key.used_count >= key.max_uses) {
    return {ok: false, error: 'এই অ্যাক্টিভেশন কি-টি ইতিমধ্যেই সর্বোচ্চ সংখ্যকবার ব্যবহৃত হয়েছে।'};
  }
  if (key.assigned_user_id) {
    if (!params.user || params.user.id !== key.assigned_user_id) {
      return {ok: false, error: 'এই কি-টি অন্য একটি নির্দিষ্ট অ্যাকাউন্টের জন্য নির্ধারিত।'};
    }
  }

  let validUntil = -1; // Lifetime
  if (key.duration_days > 0) {
    const baseMs =
      params.user && params.user.activated_until && params.user.activated_until > now
        ? params.user.activated_until
        : now;
    if (params.user && params.user.activated_until === -1) {
      validUntil = -1;
    } else {
      validUntil = baseMs + key.duration_days * 24 * 60 * 60 * 1000;
    }
  }

  incrementKeyUsedStmt.run(key.id);
  insertRedemptionStmt.run(
    crypto.randomUUID(),
    key.id,
    key.code,
    params.user?.id ?? null,
    params.clientId,
    now,
    validUntil,
  );
  if (params.user) {
    setUserActivatedUntil(params.user.id, validUntil, key.id);
  }
  return {
    ok: true,
    validUntil,
    durationDays: key.duration_days,
    code: key.code,
  };
}

// -----------------------------------------------------------------------------
// Cloudflare inbound messages helpers
// -----------------------------------------------------------------------------

const insertCfMessageStmt = db.prepare(`
  INSERT INTO cloudflare_messages (
    id, domain, recipient, from_addr, subject, excerpt,
    sanitized_html, plain_text, raw_source, detected_codes_json,
    received_at, expires_at
  ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
`);

const listCfMessagesForRecipientStmt = db.prepare(
  'SELECT * FROM cloudflare_messages WHERE recipient = ? AND expires_at > ? ORDER BY received_at DESC LIMIT 50',
);
const findCfMessageByIdStmt = db.prepare(
  'SELECT * FROM cloudflare_messages WHERE id = ? AND recipient = ? LIMIT 1',
);
const deleteCfMessageStmt = db.prepare(
  'DELETE FROM cloudflare_messages WHERE id = ? AND recipient = ?',
);
const purgeExpiredCfMessagesStmt = db.prepare(
  'DELETE FROM cloudflare_messages WHERE expires_at <= ?',
);
const countCfMessagesStmt = db.prepare(
  'SELECT COUNT(*) as total FROM cloudflare_messages WHERE expires_at > ?',
);

export function saveCloudflareMessage(msg: CloudflareMessageRow): void {
  insertCfMessageStmt.run(
    msg.id,
    msg.domain.toLowerCase(),
    msg.recipient.toLowerCase(),
    msg.from_addr,
    msg.subject,
    msg.excerpt,
    msg.sanitized_html,
    msg.plain_text,
    msg.raw_source,
    msg.detected_codes_json,
    msg.received_at,
    msg.expires_at,
  );
}

export function listCloudflareMessages(recipient: string): CloudflareMessageRow[] {
  return listCfMessagesForRecipientStmt.all(
    recipient.trim().toLowerCase(),
    Date.now(),
  ) as unknown as CloudflareMessageRow[];
}

export function findCloudflareMessage(id: string, recipient: string): CloudflareMessageRow | null {
  const row = findCfMessageByIdStmt.get(id, recipient.trim().toLowerCase()) as
    | CloudflareMessageRow
    | undefined;
  return row ?? null;
}

export function deleteCloudflareMessage(id: string, recipient: string): boolean {
  const info = deleteCfMessageStmt.run(id, recipient.trim().toLowerCase());
  return info.changes > 0;
}

export function purgeExpiredCloudflareMessages(): void {
  purgeExpiredCfMessagesStmt.run(Date.now());
}

export function countActiveCloudflareMessages(): number {
  const row = countCfMessagesStmt.get(Date.now()) as {total: number};
  return Number(row?.total ?? 0);
}

const deleteCfMessagesForDomainStmt = db.prepare(
  'DELETE FROM cloudflare_messages WHERE domain = ?',
);

export function deleteCloudflareMessagesForDomain(domain: string): number {
  const info = deleteCfMessagesForDomainStmt.run(domain.trim().toLowerCase());
  return Number(info.changes);
}

// ---------- Temporary Auto-Expiring Cloudflare Subdomains ----------

export interface CloudflareSubdomainRow {
  id: string;
  subdomain: string;
  parent_domain_id: string;
  parent_domain: string;
  owner_user_id: string | null;
  owner_client_id: string | null;
  created_at: number;
  expires_at: number;
}

const insertSubdomainStmt = db.prepare(
  `INSERT INTO cf_subdomains (id, subdomain, parent_domain_id, parent_domain, owner_user_id, owner_client_id, created_at, expires_at)
   VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
);
const findSubdomainByNameStmt = db.prepare(
  'SELECT * FROM cf_subdomains WHERE subdomain = ? AND expires_at > ? LIMIT 1',
);
const findSubdomainByIdStmt = db.prepare('SELECT * FROM cf_subdomains WHERE id = ? LIMIT 1');
const listSubdomainsForUserStmt = db.prepare(
  `SELECT * FROM cf_subdomains
   WHERE expires_at > ? AND (owner_user_id = ? OR (owner_client_id IS NOT NULL AND owner_client_id = ?))
   ORDER BY created_at DESC`,
);
const listSubdomainsForUserOnlyStmt = db.prepare(
  'SELECT * FROM cf_subdomains WHERE expires_at > ? AND owner_user_id = ? ORDER BY created_at DESC',
);
const listSubdomainsForClientOnlyStmt = db.prepare(
  'SELECT * FROM cf_subdomains WHERE expires_at > ? AND owner_client_id = ? ORDER BY created_at DESC',
);
const listAllSubdomainsAdminStmt = db.prepare(
  `SELECT s.*, u.username AS owner_username
   FROM cf_subdomains s
   LEFT JOIN users u ON u.id = s.owner_user_id
   WHERE s.expires_at > ?
   ORDER BY s.created_at DESC`,
);
const countAllActiveSubdomainsStmt = db.prepare(
  'SELECT COUNT(*) as total FROM cf_subdomains WHERE expires_at > ?',
);
const countSubdomainsForUserStmt = db.prepare(
  `SELECT COUNT(*) as total FROM cf_subdomains
   WHERE expires_at > ? AND (owner_user_id = ? OR (owner_client_id IS NOT NULL AND owner_client_id = ?))`,
);
const countSubdomainsForUserOnlyStmt = db.prepare(
  'SELECT COUNT(*) as total FROM cf_subdomains WHERE expires_at > ? AND owner_user_id = ?',
);
const countSubdomainsForClientOnlyStmt = db.prepare(
  'SELECT COUNT(*) as total FROM cf_subdomains WHERE expires_at > ? AND owner_client_id = ?',
);
const deleteSubdomainByIdStmt = db.prepare('DELETE FROM cf_subdomains WHERE id = ?');
const findExpiredSubdomainsStmt = db.prepare(
  'SELECT id, subdomain FROM cf_subdomains WHERE expires_at <= ?',
);
const adoptGuestSubdomainsStmt = db.prepare(
  'UPDATE cf_subdomains SET owner_user_id = ? WHERE owner_client_id = ? AND owner_user_id IS NULL',
);

export function createCloudflareSubdomain(params: {
  subdomain: string;
  parentDomainId: string;
  parentDomain: string;
  ownerUserId?: string | null;
  ownerClientId?: string | null;
  ttlMs: number;
}): CloudflareSubdomainRow {
  const now = Date.now();
  const expiresAt = now + Math.max(60_000, params.ttlMs);
  const id = `sub_${crypto.randomBytes(10).toString('hex')}`;
  const cleanSub = params.subdomain.trim().toLowerCase();
  const cleanParent = params.parentDomain.trim().toLowerCase();
  insertSubdomainStmt.run(
    id,
    cleanSub,
    params.parentDomainId,
    cleanParent,
    params.ownerUserId ?? null,
    params.ownerClientId ?? null,
    now,
    expiresAt,
  );
  return {
    id,
    subdomain: cleanSub,
    parent_domain_id: params.parentDomainId,
    parent_domain: cleanParent,
    owner_user_id: params.ownerUserId ?? null,
    owner_client_id: params.ownerClientId ?? null,
    created_at: now,
    expires_at: expiresAt,
  };
}

export function findCloudflareSubdomainByName(subdomain: string): CloudflareSubdomainRow | null {
  const row = findSubdomainByNameStmt.get(
    subdomain.trim().toLowerCase(),
    Date.now(),
  ) as unknown as CloudflareSubdomainRow | undefined;
  return row ?? null;
}

export function findCloudflareSubdomainById(id: string): CloudflareSubdomainRow | null {
  const row = findSubdomainByIdStmt.get(id.trim()) as unknown as CloudflareSubdomainRow | undefined;
  return row ?? null;
}

export function listCloudflareSubdomainsForViewer(params: {
  userId?: string | null;
  clientId?: string | null;
}): CloudflareSubdomainRow[] {
  const now = Date.now();
  const userId = params.userId?.trim() || null;
  const clientId = params.clientId?.trim() || null;
  if (userId && clientId) {
    return listSubdomainsForUserStmt.all(now, userId, clientId) as unknown as CloudflareSubdomainRow[];
  }
  if (userId) {
    return listSubdomainsForUserOnlyStmt.all(now, userId) as unknown as CloudflareSubdomainRow[];
  }
  if (clientId) {
    return listSubdomainsForClientOnlyStmt.all(now, clientId) as unknown as CloudflareSubdomainRow[];
  }
  return [];
}

export function countActiveCloudflareSubdomainsForViewer(params: {
  userId?: string | null;
  clientId?: string | null;
}): number {
  const now = Date.now();
  const userId = params.userId?.trim() || null;
  const clientId = params.clientId?.trim() || null;
  let row: {total: number} | undefined;
  if (userId && clientId) {
    row = countSubdomainsForUserStmt.get(now, userId, clientId) as {total: number};
  } else if (userId) {
    row = countSubdomainsForUserOnlyStmt.get(now, userId) as {total: number};
  } else if (clientId) {
    row = countSubdomainsForClientOnlyStmt.get(now, clientId) as {total: number};
  }
  return Number(row?.total ?? 0);
}

export function countAllActiveCloudflareSubdomains(): number {
  const row = countAllActiveSubdomainsStmt.get(Date.now()) as {total: number};
  return Number(row?.total ?? 0);
}

export function listAllCloudflareSubdomainsForAdmin(): Array<{
  id: string;
  subdomain: string;
  parentDomain: string;
  ownerUsername: string;
  createdAt: number;
  expiresAt: number;
}> {
  const rows = listAllSubdomainsAdminStmt.all(Date.now()) as unknown as Array<
    CloudflareSubdomainRow & {owner_username: string | null}
  >;
  return rows.map((r) => ({
    id: r.id,
    subdomain: r.subdomain,
    parentDomain: r.parent_domain,
    ownerUsername: r.owner_username ?? (r.owner_client_id ? `Guest (${r.owner_client_id.slice(0, 6)})` : 'Guest'),
    createdAt: r.created_at,
    expiresAt: r.expires_at,
  }));
}

export function deleteCloudflareSubdomainById(id: string): CloudflareSubdomainRow | null {
  const existing = findCloudflareSubdomainById(id);
  if (!existing) return null;
  deleteCfMessagesForDomainStmt.run(existing.subdomain.toLowerCase());
  deleteSubdomainByIdStmt.run(existing.id);
  return existing;
}

export function purgeExpiredCloudflareSubdomains(): string[] {
  const expired = findExpiredSubdomainsStmt.all(Date.now()) as unknown as Array<{
    id: string;
    subdomain: string;
  }>;
  if (expired.length === 0) return [];
  const deletedDomains: string[] = [];
  for (const row of expired) {
    deleteCfMessagesForDomainStmt.run(row.subdomain.toLowerCase());
    deleteSubdomainByIdStmt.run(row.id);
    deletedDomains.push(row.subdomain.toLowerCase());
  }
  return deletedDomains;
}

export function adoptGuestSubdomainsForUser(clientId: string, userId: string): void {
  if (!clientId || !userId) return;
  adoptGuestSubdomainsStmt.run(userId, clientId);
}

// -----------------------------------------------------------------------------
// Anti-Multi-Account Strikes, Permanent Bans, IP Locks & Security Alerts
// -----------------------------------------------------------------------------

export interface IpLockRow {
  ip: string;
  reason: string;
  device_id: string;
  related_user_id: string | null;
  related_username: string;
  permanent: number;
  created_at: number;
}

export interface SecurityAlertRow {
  id: string;
  type: string;
  severity: string;
  message: string;
  user_id: string | null;
  username: string;
  related_user_id: string | null;
  related_username: string;
  ip: string;
  device_id: string;
  resolved: number;
  created_at: number;
}

function normalizeTrackIp(rawIp: string): string {
  const clean = (rawIp ?? '').trim().replace(/^::ffff:/i, '');
  if (!clean || clean === 'unknown') return '';
  return clean;
}

export function setUserSignupMeta(userId: string, ip: string, deviceId: string): void {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  db.prepare('UPDATE users SET signup_ip = ?, last_ip = ?, device_id = ? WHERE id = ?').run(
    cleanIp,
    cleanIp,
    cleanDev,
    userId,
  );
}

export function updateUserLastSeenNetwork(userId: string, ip: string, deviceId: string): void {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  if (cleanIp && cleanDev) {
    db.prepare('UPDATE users SET last_ip = ?, device_id = CASE WHEN device_id = \'\' THEN ? ELSE device_id END WHERE id = ?').run(
      cleanIp,
      cleanDev,
      userId,
    );
  } else if (cleanIp) {
    db.prepare('UPDATE users SET last_ip = ? WHERE id = ?').run(cleanIp, userId);
  } else if (cleanDev) {
    db.prepare('UPDATE users SET device_id = CASE WHEN device_id = \'\' THEN ? ELSE device_id END WHERE id = ?').run(
      cleanDev,
      userId,
    );
  }
}

export function findExistingUserByIpOrDevice(ip: string, deviceId: string): UserRow | null {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  if (cleanDev) {
    const byDev = db
      .prepare('SELECT * FROM users WHERE device_id = ? ORDER BY created_at ASC LIMIT 1')
      .get(cleanDev) as UserRow | undefined;
    if (byDev) return byDev;
  }
  if (cleanIp) {
    const byIp = db
      .prepare('SELECT * FROM users WHERE signup_ip = ? OR last_ip = ? ORDER BY created_at ASC LIMIT 1')
      .get(cleanIp, cleanIp) as UserRow | undefined;
    if (byIp) return byIp;
  }
  return null;
}

export function isIpOrDeviceLocked(ip: string, deviceId: string): IpLockRow | null {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  if (cleanIp) {
    const byIp = db.prepare('SELECT * FROM ip_locks WHERE ip = ? LIMIT 1').get(cleanIp) as
      | IpLockRow
      | undefined;
    if (byIp) return byIp;
  }
  if (cleanDev) {
    const byDev = db
      .prepare('SELECT * FROM ip_locks WHERE device_id = ? AND device_id != \'\' LIMIT 1')
      .get(cleanDev) as IpLockRow | undefined;
    if (byDev) return byDev;
  }
  return null;
}

export function lockIpAddress(params: {
  ip: string;
  reason: string;
  deviceId?: string;
  relatedUserId?: string | null;
  relatedUsername?: string;
}): void {
  const cleanIp = normalizeTrackIp(params.ip);
  if (!cleanIp && !params.deviceId?.trim()) return;
  const keyIp = cleanIp || `dev:${params.deviceId!.trim()}`;
  db.prepare(
    `INSERT INTO ip_locks (ip, reason, device_id, related_user_id, related_username, permanent, created_at)
     VALUES (?, ?, ?, ?, ?, 1, ?)
     ON CONFLICT(ip) DO UPDATE SET
       reason = excluded.reason,
       device_id = CASE WHEN excluded.device_id != '' THEN excluded.device_id ELSE ip_locks.device_id END,
       related_user_id = COALESCE(excluded.related_user_id, ip_locks.related_user_id),
       related_username = CASE WHEN excluded.related_username != '' THEN excluded.related_username ELSE ip_locks.related_username END,
       created_at = excluded.created_at`,
  ).run(
    keyIp,
    params.reason.slice(0, 300),
    (params.deviceId ?? '').trim(),
    params.relatedUserId ?? null,
    (params.relatedUsername ?? '').trim(),
    Date.now(),
  );
}

export function unlockIpAddress(ip: string): boolean {
  const info = db.prepare('DELETE FROM ip_locks WHERE ip = ?').run(ip.trim());
  return Number(info.changes) > 0;
}

export function listIpLocks(): Array<{
  ip: string;
  reason: string;
  deviceId: string;
  relatedUserId: string | null;
  relatedUsername: string;
  permanent: boolean;
  createdAt: number;
}> {
  const rows = db
    .prepare('SELECT * FROM ip_locks ORDER BY created_at DESC LIMIT 300')
    .all() as unknown as IpLockRow[];
  return rows.map((r) => ({
    ip: r.ip,
    reason: r.reason,
    deviceId: r.device_id,
    relatedUserId: r.related_user_id,
    relatedUsername: r.related_username,
    permanent: r.permanent === 1,
    createdAt: r.created_at,
  }));
}

export function countMultiAccountStrikes(ip: string, deviceId: string): number {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  if (cleanIp && cleanDev) {
    const row = db
      .prepare('SELECT COUNT(*) as total FROM multi_account_strikes WHERE ip = ? OR device_id = ?')
      .get(cleanIp, cleanDev) as {total: number};
    return Number(row?.total ?? 0);
  }
  if (cleanIp) {
    const row = db
      .prepare('SELECT COUNT(*) as total FROM multi_account_strikes WHERE ip = ?')
      .get(cleanIp) as {total: number};
    return Number(row?.total ?? 0);
  }
  if (cleanDev) {
    const row = db
      .prepare('SELECT COUNT(*) as total FROM multi_account_strikes WHERE device_id = ?')
      .get(cleanDev) as {total: number};
    return Number(row?.total ?? 0);
  }
  return 0;
}

export function recordMultiAccountStrike(params: {
  ip: string;
  deviceId: string;
  existingUserId: string | null;
  existingUsername: string;
  attemptedUsername: string;
}): number {
  const cleanIp = normalizeTrackIp(params.ip);
  const cleanDev = (params.deviceId ?? '').trim();
  const nextCount = countMultiAccountStrikes(cleanIp, cleanDev) + 1;
  db.prepare(
    `INSERT INTO multi_account_strikes (id, ip, device_id, existing_user_id, existing_username, attempted_username, strike_number, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
  ).run(
    crypto.randomUUID(),
    cleanIp,
    cleanDev,
    params.existingUserId,
    params.existingUsername,
    params.attemptedUsername,
    nextCount,
    Date.now(),
  );
  return nextCount;
}

export function clearMultiAccountStrikes(ip: string, deviceId: string): void {
  const cleanIp = normalizeTrackIp(ip);
  const cleanDev = (deviceId ?? '').trim();
  if (cleanIp && cleanDev) {
    db.prepare('DELETE FROM multi_account_strikes WHERE ip = ? OR device_id = ?').run(cleanIp, cleanDev);
  } else if (cleanIp) {
    db.prepare('DELETE FROM multi_account_strikes WHERE ip = ?').run(cleanIp);
  } else if (cleanDev) {
    db.prepare('DELETE FROM multi_account_strikes WHERE device_id = ?').run(cleanDev);
  }
}

export function banUserPermanently(userId: string, reason: string): boolean {
  const info = db
    .prepare('UPDATE users SET disabled = 1, banned = 1, ban_reason = ?, banned_at = ? WHERE id = ?')
    .run(reason.slice(0, 300), Date.now(), userId);
  if (Number(info.changes) > 0) {
    deleteAllSessionsForUser(userId);
    return true;
  }
  return false;
}

export function unbanUserAndUnlockIp(userId: string): boolean {
  const user = findUserById(userId);
  if (!user) return false;
  db.prepare('UPDATE users SET disabled = 0, banned = 0, ban_reason = \'\', banned_at = NULL WHERE id = ?').run(
    userId,
  );
  const ip1 = normalizeTrackIp(user.signup_ip ?? '');
  const ip2 = normalizeTrackIp(user.last_ip ?? '');
  const dev = (user.device_id ?? '').trim();
  if (ip1) db.prepare('DELETE FROM ip_locks WHERE ip = ?').run(ip1);
  if (ip2) db.prepare('DELETE FROM ip_locks WHERE ip = ?').run(ip2);
  if (dev) {
    db.prepare('DELETE FROM ip_locks WHERE device_id = ?').run(dev);
    db.prepare('DELETE FROM ip_locks WHERE ip = ?').run(`dev:${dev}`);
  }
  db.prepare('DELETE FROM ip_locks WHERE related_user_id = ?').run(userId);
  if (ip1 || dev) clearMultiAccountStrikes(ip1, dev);
  if (ip2) clearMultiAccountStrikes(ip2, '');
  db.prepare('UPDATE security_alerts SET resolved = 1 WHERE user_id = ? OR related_user_id = ?').run(
    userId,
    userId,
  );
  return true;
}

export function createSecurityAlert(params: {
  type: string;
  severity: 'info' | 'warning' | 'critical';
  message: string;
  userId?: string | null;
  username?: string;
  relatedUserId?: string | null;
  relatedUsername?: string;
  ip?: string;
  deviceId?: string;
}): void {
  db.prepare(
    `INSERT INTO security_alerts (id, type, severity, message, user_id, username, related_user_id, related_username, ip, device_id, resolved, created_at)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)`,
  ).run(
    crypto.randomUUID(),
    params.type,
    params.severity,
    params.message.slice(0, 500),
    params.userId ?? null,
    params.username ?? '',
    params.relatedUserId ?? null,
    params.relatedUsername ?? '',
    normalizeTrackIp(params.ip ?? ''),
    (params.deviceId ?? '').trim(),
    Date.now(),
  );
}

export function listSecurityAlerts(): Array<{
  id: string;
  type: string;
  severity: string;
  message: string;
  userId: string | null;
  username: string;
  relatedUserId: string | null;
  relatedUsername: string;
  ip: string;
  deviceId: string;
  resolved: boolean;
  createdAt: number;
}> {
  const rows = db
    .prepare('SELECT * FROM security_alerts ORDER BY created_at DESC LIMIT 200')
    .all() as unknown as SecurityAlertRow[];
  return rows.map((r) => ({
    id: r.id,
    type: r.type,
    severity: r.severity,
    message: r.message,
    userId: r.user_id,
    username: r.username,
    relatedUserId: r.related_user_id,
    relatedUsername: r.related_username,
    ip: r.ip,
    deviceId: r.device_id,
    resolved: r.resolved === 1,
    createdAt: r.created_at,
  }));
}

export function countUnresolvedSecurityAlerts(): number {
  const row = db
    .prepare('SELECT COUNT(*) as total FROM security_alerts WHERE resolved = 0')
    .get() as {total: number};
  return Number(row?.total ?? 0);
}

export function resolveSecurityAlert(id: string): boolean {
  const info = db.prepare('UPDATE security_alerts SET resolved = 1 WHERE id = ?').run(id);
  return Number(info.changes) > 0;
}

export function deleteSecurityAlert(id: string): boolean {
  const info = db.prepare('DELETE FROM security_alerts WHERE id = ?').run(id);
  return Number(info.changes) > 0;
}

export function countBannedUsers(): number {
  const row = db.prepare('SELECT COUNT(*) as total FROM users WHERE banned = 1').get() as {
    total: number;
  };
  return Number(row?.total ?? 0);
}

export function listRecentMultiAccountStrikes(): Array<{
  id: string;
  ip: string;
  deviceId: string;
  existingUsername: string;
  attemptedUsername: string;
  strikeNumber: number;
  createdAt: number;
}> {
  const rows = db
    .prepare('SELECT * FROM multi_account_strikes ORDER BY created_at DESC LIMIT 100')
    .all() as unknown as Array<{
    id: string;
    ip: string;
    device_id: string;
    existing_username: string;
    attempted_username: string;
    strike_number: number;
    created_at: number;
  }>;
  return rows.map((r) => ({
    id: r.id,
    ip: r.ip,
    deviceId: r.device_id,
    existingUsername: r.existing_username,
    attemptedUsername: r.attempted_username,
    strikeNumber: r.strike_number,
    createdAt: r.created_at,
  }));
}

// -----------------------------------------------------------------------------
// Progressive Login Brute-Force Cooldown (User & Admin)
// -----------------------------------------------------------------------------

db.exec(`
  CREATE TABLE IF NOT EXISTS login_attempts (
    attempt_key TEXT PRIMARY KEY,
    scope TEXT NOT NULL DEFAULT 'user',
    username TEXT NOT NULL DEFAULT '',
    ip TEXT NOT NULL DEFAULT '',
    failed_count INTEGER NOT NULL DEFAULT 0,
    locked_until INTEGER NOT NULL DEFAULT 0,
    updated_at INTEGER NOT NULL
  );
`);

export interface LoginCooldownState {
  blocked: boolean;
  retryAfterSeconds: number;
  failedCount: number;
  lockedUntil: number;
}

function computeProgressiveCooldownSeconds(failedCount: number): number {
  if (failedCount <= 1) return 0;
  if (failedCount === 2) return 10;
  if (failedCount === 3) return 30;
  if (failedCount === 4) return 60;
  if (failedCount === 5) return 120;
  if (failedCount === 6) return 300;
  if (failedCount === 7) return 600;
  return Math.min(3600, 600 * 2 ** (failedCount - 7));
}

export function checkLoginCooldown(keys: string[]): LoginCooldownState {
  const now = Date.now();
  let worst: LoginCooldownState = {
    blocked: false,
    retryAfterSeconds: 0,
    failedCount: 0,
    lockedUntil: 0,
  };
  for (const key of keys) {
    const row = db
      .prepare('SELECT failed_count, locked_until FROM login_attempts WHERE attempt_key = ? LIMIT 1')
      .get(key) as {failed_count: number; locked_until: number} | undefined;
    if (!row) continue;
    if (row.locked_until > now) {
      const secs = Math.max(1, Math.ceil((row.locked_until - now) / 1000));
      if (secs > worst.retryAfterSeconds) {
        worst = {
          blocked: true,
          retryAfterSeconds: secs,
          failedCount: Number(row.failed_count ?? 0),
          lockedUntil: row.locked_until,
        };
      }
    } else if (Number(row.failed_count ?? 0) > worst.failedCount) {
      worst.failedCount = Number(row.failed_count ?? 0);
    }
  }
  return worst;
}

export function recordFailedLoginAttempt(params: {
  key: string;
  scope: 'user' | 'admin';
  username: string;
  ip: string;
}): LoginCooldownState {
  const now = Date.now();
  const cleanIp = normalizeTrackIp(params.ip);
  const existing = db
    .prepare('SELECT failed_count FROM login_attempts WHERE attempt_key = ? LIMIT 1')
    .get(params.key) as {failed_count: number} | undefined;
  const nextCount = Number(existing?.failed_count ?? 0) + 1;
  const cooldownSec = computeProgressiveCooldownSeconds(nextCount);
  const lockedUntil = cooldownSec > 0 ? now + cooldownSec * 1000 : 0;

  db.prepare(
    `INSERT INTO login_attempts (attempt_key, scope, username, ip, failed_count, locked_until, updated_at)
     VALUES (?, ?, ?, ?, ?, ?, ?)
     ON CONFLICT(attempt_key) DO UPDATE SET
       failed_count = excluded.failed_count,
       locked_until = excluded.locked_until,
       updated_at = excluded.updated_at`,
  ).run(params.key, params.scope, params.username, cleanIp, nextCount, lockedUntil, now);

  return {
    blocked: cooldownSec > 0,
    retryAfterSeconds: cooldownSec,
    failedCount: nextCount,
    lockedUntil,
  };
}

export function resetLoginCooldown(keys: string[]): void {
  const stmt = db.prepare('DELETE FROM login_attempts WHERE attempt_key = ?');
  for (const key of keys) {
    stmt.run(key);
  }
}
