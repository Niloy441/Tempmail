export interface DomainOption {
  domain: string;
  label: string;
  provider: string;
  tier?: 'fresh' | 'standard' | 'classic';
  blocklistHits?: number;
  blocklistTotal?: number;
  flaggedBy?: string[];
}

export interface EmailSummary {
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

export interface EmailDetail extends EmailSummary {
  replyTo: string;
  sanitizedHtml: string;
  plainText: string;
  rawSource: string;
  detectedCodes: string[];
}

export interface OutlookAccountSummary {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  mode: 'graph' | 'imap' | null;
  isAdminManaged?: boolean;
  visibility?: 'owner' | 'all' | 'selected' | 'admin';
}

export interface GmailAccountSummary {
  id: string;
  email: string;
  baseUser: string;
  domain: string;
  mode: 'rest' | 'imap' | null;
}

export interface AuthUser {
  id: string;
  username: string;
  role: 'user' | 'admin';
  activationRequired?: boolean;
  activatedUntil?: number | null;
  isActivated?: boolean;
  createdAt: number;
}

export interface ActivationStatus {
  enabled: boolean;
  globalEnabled: boolean;
  requiredGlobally: boolean;
  userRequired: boolean;
  mustActivate: boolean;
  isActivated: boolean;
  isLifetime: boolean;
  validUntil: number | null;
  blocked: boolean;
}

export interface CloudflareAutoStep {
  step: string;
  label: string;
  ok: boolean;
  detail: string;
}

export interface CloudflareAutoSetupResult {
  ok: boolean;
  zoneId: string | null;
  zoneName: string | null;
  accountId: string | null;
  workerName: string | null;
  steps: CloudflareAutoStep[];
  error?: string;
}

export interface UserCustomDomain {
  id: string;
  domain: string;
  enabled: boolean;
  webhookSecret: string;
  webhookUrl: string;
  cfAutoStatus?: string;
  workerName?: string | null;
  createdAt: number;
}

export interface CloudflareSubdomain {
  id: string;
  subdomain: string;
  parentDomain: string;
  createdAt: number;
  expiresAt: number;
}

export interface AdminCloudflareSubdomain extends CloudflareSubdomain {
  ownerUsername: string;
}

export interface AdminStatus {
  configured: boolean;
  envOverride: boolean;
  needsClaim: boolean;
  authenticated: boolean;
}

export interface AppFeatures {
  allowSignup: boolean;
  enablePublicDomains: boolean;
  enableGmailOAuth: boolean;
  enableOutlookOAuth: boolean;
  enableCloudflareUserDomains: boolean;
  enableCloudflareWebhook: boolean;
  enableCustomAddress: boolean;
  enableActivationKeys: boolean;
  requireActivationGlobally: boolean;
  maintenanceMode: boolean;
  requireLoginGate?: boolean;
  enforceSingleAccount?: boolean;
  blockVpnProxy?: boolean;
}

export interface AuthPolicy {
  requireLoginGate: boolean;
  allowSignup: boolean;
  enforceSingleAccount: boolean;
  blockVpnProxy: boolean;
  maxStrikes: number;
  ipLocked: boolean;
  lockReason: string;
  vpnBlocked: boolean;
  vpnReason: string;
}

export interface AdminIpLock {
  ip: string;
  reason: string;
  deviceId: string;
  relatedUserId: string | null;
  relatedUsername: string;
  permanent: boolean;
  createdAt: number;
}

export interface AdminSecurityAlert {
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
}

export interface AdminStrikeRecord {
  id: string;
  ip: string;
  deviceId: string;
  existingUsername: string;
  attemptedUsername: string;
  strikeNumber: number;
  createdAt: number;
}

export interface AdminOutlookAccount {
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
}

export interface AdminActivationKey {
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
}

export interface AdminActivationRedemption {
  id: string;
  keyCode: string;
  username: string;
  redeemedAt: number;
  validUntil: number;
}

export interface AdminOverview {
  stats: {
    totalUsers: number;
    activeUsers: number;
    disabledUsers: number;
    activeLoggedInSessions: number;
    activeSessions: number;
    customDomains: number;
    enabledCustomDomains: number;
    activeSubdomains: number;
    publicDomainsTotal: number;
    publicDomainsEnabled: number;
    activeCloudflareMessages: number;
    activeGmailConnections: number;
    activeOutlookConnections: number;
    bannedUsers?: number;
    lockedIps?: number;
    unresolvedAlerts?: number;
  };
  users: Array<{
    id: string;
    username: string;
    role: string;
    disabled: boolean;
    banned?: boolean;
    banReason?: string;
    bannedAt?: number | null;
    signupIp?: string;
    lastIp?: string;
    domainCount: number;
    outlookCount: number;
    activationRequired: boolean;
    activatedUntil: number | null;
    isActivated: boolean;
    online: boolean;
    createdAt: number;
  }>;
  customDomains: Array<{
    id: string;
    domain: string;
    ownerUsername: string;
    isGlobal: boolean;
    enabled: boolean;
    cfAutoStatus?: string;
    workerName?: string | null;
    webhookSecret: string;
    webhookUrl: string;
    createdAt: number;
  }>;
  subdomains: AdminCloudflareSubdomain[];
  outlookAccounts: AdminOutlookAccount[];
  activationKeys: AdminActivationKey[];
  activationRedemptions: AdminActivationRedemption[];
  ipLocks?: AdminIpLock[];
  securityAlerts?: AdminSecurityAlert[];
  multiAccountStrikes?: AdminStrikeRecord[];
  publicDomains: Array<{
    domain: string;
    blocklistHits: number;
    blocklistTotal: number;
    enabled: boolean;
  }>;
  settings: AppFeatures & {
    maxDomainsPerUser: number;
    maxSubdomainsPerUser: number;
    subdomainTtlMinutes: number;
    messageRetentionHours: number;
    maxMultiAccountStrikes?: number;
    envPasswordActive: boolean;
  };
}

export interface InboxSessionInfo {
  token: string;
  emailAddress: string;
  emailUser: string;
  domain: string;
  alias: string;
  createdAt: number;
  expiresAt: number;
  messages: EmailSummary[];
  activeOutlookId?: string | null;
  outlookAccounts?: OutlookAccountSummary[];
  activeGmailId?: string | null;
  gmailAccounts?: GmailAccountSummary[];
  providerId?: string;
}

export interface InboxSnapshot {
  emailAddress: string;
  emailUser: string;
  domain: string;
  alias: string;
  createdAt: number;
  expiresAt: number;
  messages: EmailSummary[];
  activeOutlookId?: string | null;
  outlookAccounts?: OutlookAccountSummary[];
  activeGmailId?: string | null;
  gmailAccounts?: GmailAccountSummary[];
  providerId?: string;
}

export type StreamConnectionState =
  | 'connecting'
  | 'connected'
  | 'reconnecting'
  | 'disconnected';

export type ServerStreamEvent =
  | {type: 'init'; payload: InboxSnapshot}
  | {type: 'message:new'; payload: EmailSummary}
  | {
      type: 'inbox:synced';
      payload: {messages: EmailSummary[]; expiresAt: number; syncedAt: number};
    }
  | {type: 'message:deleted'; payload: {id: string}}
  | {type: 'session:updated'; payload: InboxSnapshot}
  | {type: 'session:expired'; payload: {reason: string}}
  | {type: 'error'; payload: {message: string}};

export type DirectInboxMode = 'graph' | 'oauth2_imap' | 'roundcube';

export interface DirectInboxMessage {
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
  sanitizedHtml: string;
  plainText: string;
  detectedCodes: string[];
}

export interface HostEnvSyncResult {
  platform: 'render' | 'railway' | 'vault';
  synced: boolean;
  detail: string;
}

export interface CloudflareVaultConfig {
  configured: boolean;
  source: 'env' | 'vault' | 'none';
  maskedToken: string;
  accountId: string;
  webhookSecretConfigured: boolean;
  hostPlatform: 'render' | 'railway' | 'none';
  autoSyncSupported: boolean;
  zones: string[];
  webhookUrl: string;
  lastSyncedTo: string;
  lastSyncedAt: number;
}
