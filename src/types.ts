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
  createdAt: number;
}

export interface UserCustomDomain {
  id: string;
  domain: string;
  enabled: boolean;
  webhookSecret: string;
  webhookUrl: string;
  createdAt: number;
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
  maintenanceMode: boolean;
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
    publicDomainsTotal: number;
    publicDomainsEnabled: number;
    activeCloudflareMessages: number;
    activeGmailConnections: number;
    activeOutlookConnections: number;
  };
  users: Array<{
    id: string;
    username: string;
    role: string;
    disabled: boolean;
    domainCount: number;
    online: boolean;
    createdAt: number;
  }>;
  customDomains: Array<{
    id: string;
    domain: string;
    ownerUsername: string;
    isGlobal: boolean;
    enabled: boolean;
    webhookSecret: string;
    webhookUrl: string;
    createdAt: number;
  }>;
  publicDomains: Array<{
    domain: string;
    blocklistHits: number;
    blocklistTotal: number;
    enabled: boolean;
  }>;
  settings: AppFeatures & {
    maxDomainsPerUser: number;
    messageRetentionHours: number;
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
