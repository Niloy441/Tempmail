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
    created_at INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS custom_domains (
    id TEXT PRIMARY KEY,
    domain TEXT NOT NULL UNIQUE COLLATE NOCASE,
    owner_user_id TEXT,
    webhook_secret TEXT NOT NULL,
    is_global INTEGER NOT NULL DEFAULT 0,
    enabled INTEGER NOT NULL DEFAULT 1,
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

  CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
  );
`);

export interface UserRow {
  id: string;
  username: string;
  password_hash: string;
  role: 'user' | 'admin';
  disabled: number;
  created_at: number;
}

export interface CustomDomainRow {
  id: string;
  domain: string;
  owner_user_id: string | null;
  webhook_secret: string;
  is_global: number;
  enabled: number;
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
// Users helpers
// -----------------------------------------------------------------------------

const findUserByUsernameStmt = db.prepare('SELECT * FROM users WHERE username = ? LIMIT 1');
const findUserByIdStmt = db.prepare('SELECT * FROM users WHERE id = ? LIMIT 1');
const insertUserStmt = db.prepare(
  'INSERT INTO users (id, username, password_hash, role, disabled, created_at) VALUES (?, ?, ?, ?, 0, ?)',
);
const listUsersStmt = db.prepare(
  `SELECT u.id, u.username, u.role, u.disabled, u.created_at,
          COUNT(cd.id) as domain_count
   FROM users u
   LEFT JOIN custom_domains cd ON cd.owner_user_id = u.id
   GROUP BY u.id
   ORDER BY u.created_at DESC`,
);
const setUserDisabledStmt = db.prepare('UPDATE users SET disabled = ? WHERE id = ?');
const deleteUserStmt = db.prepare('DELETE FROM users WHERE id = ?');
const countUsersStmt = db.prepare('SELECT COUNT(*) as total FROM users');
const countDisabledUsersStmt = db.prepare('SELECT COUNT(*) as total FROM users WHERE disabled = 1');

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
    created_at: now,
  };
}

export function listAllUsers(): Array<{
  id: string;
  username: string;
  role: string;
  disabled: boolean;
  domainCount: number;
  createdAt: number;
}> {
  const rows = listUsersStmt.all() as Array<{
    id: string;
    username: string;
    role: string;
    disabled: number;
    domain_count: number;
    created_at: number;
  }>;
  return rows.map((r) => ({
    id: r.id,
    username: r.username,
    role: r.role,
    disabled: r.disabled === 1,
    domainCount: Number(r.domain_count ?? 0),
    createdAt: r.created_at,
  }));
}

export function setUserDisabled(id: string, disabled: boolean): boolean {
  const info = setUserDisabledStmt.run(disabled ? 1 : 0, id);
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
  'INSERT INTO custom_domains (id, domain, owner_user_id, webhook_secret, is_global, enabled, created_at) VALUES (?, ?, ?, ?, ?, 1, ?)',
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
}): CustomDomainRow {
  const cleanDomain = params.domain.trim().toLowerCase();
  const id = crypto.randomUUID();
  const secret = generateWebhookSecret();
  const now = Date.now();
  insertDomainStmt.run(id, cleanDomain, params.ownerUserId, secret, params.isGlobal ? 1 : 0, now);
  return {
    id,
    domain: cleanDomain,
    owner_user_id: params.ownerUserId,
    webhook_secret: secret,
    is_global: params.isGlobal ? 1 : 0,
    enabled: 1,
    created_at: now,
  };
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
