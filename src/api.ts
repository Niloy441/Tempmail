import type {
  ActivationStatus,
  AdminOverview,
  AdminStatus,
  AppFeatures,
  AuthPolicy,
  AuthUser,
  CloudflareAutoSetupResult,
  CloudflareSubdomain,
  CloudflareVaultConfig,
  DirectInboxMessage,
  DirectInboxMode,
  DomainOption,
  EmailDetail,
  HostEnvSyncResult,
  InboxSessionInfo,
  InboxSnapshot,
  ServerStreamEvent,
  StreamConnectionState,
  UserCustomDomain,
} from './types.ts';

const CLIENT_ID_STORAGE_KEY = 'bartadrop_client_id';

export function getPersistentClientId(): string {
  if (typeof window === 'undefined') return '';
  try {
    const existing = window.localStorage.getItem(CLIENT_ID_STORAGE_KEY);
    if (existing && /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(existing)) {
      return existing;
    }
    const created =
      typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
        ? crypto.randomUUID()
        : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
            const r = (Math.random() * 16) | 0;
            return (c === 'x' ? r : (r & 0x3) | 0x8).toString(16);
          });
    window.localStorage.setItem(CLIENT_ID_STORAGE_KEY, created);
    return created;
  } catch {
    return '';
  }
}

function buildClientHeaders(
  extra: Record<string, string> = {},
  userToken?: string | null,
): Record<string, string> {
  const headers: Record<string, string> = {Accept: 'application/json', ...extra};
  const clientId = getPersistentClientId();
  if (clientId) headers['X-Client-Id'] = clientId;
  if (userToken) headers['X-User-Token'] = userToken;
  return headers;
}

async function parseError(res: Response): Promise<string> {
  try {
    const data = (await res.json()) as {error?: string};
    if (typeof data.error === 'string' && data.error.trim().length > 0) {
      return data.error;
    }
  } catch {
    // Fallback below
  }
  return `সার্ভার ত্রুটি (${res.status})`;
}

async function parseAuthError(res: Response): Promise<AuthApiError> {
  let message = `সার্ভার ত্রুটি (${res.status})`;
  let code: string | undefined;
  let retryAfterSeconds: number | undefined;
  let strikeCount: number | undefined;
  let maxStrikes: number | undefined;
  try {
    const data = (await res.json()) as {
      error?: string;
      code?: string;
      retryAfterSeconds?: number;
      strikeCount?: number;
      maxStrikes?: number;
    };
    if (typeof data.error === 'string' && data.error.trim().length > 0) {
      message = data.error;
    }
    if (typeof data.code === 'string') code = data.code;
    if (typeof data.retryAfterSeconds === 'number') retryAfterSeconds = data.retryAfterSeconds;
    if (typeof data.strikeCount === 'number') strikeCount = data.strikeCount;
    if (typeof data.maxStrikes === 'number') maxStrikes = data.maxStrikes;
  } catch {
    // fallback message
  }
  const err = new Error(message) as AuthApiError;
  err.status = res.status;
  if (code) err.code = code;
  if (retryAfterSeconds !== undefined) err.retryAfterSeconds = retryAfterSeconds;
  if (strikeCount !== undefined) err.strikeCount = strikeCount;
  if (maxStrikes !== undefined) err.maxStrikes = maxStrikes;
  return err;
}

export async function fetchDomains(userToken?: string | null): Promise<{
  domains: DomainOption[];
  defaultDomain: string;
  apiKeyConfigured?: boolean;
  apiKeyProvider?: string | null;
  allowSignup?: boolean;
  features?: AppFeatures;
  googleDomainNotice: string;
}> {
  const res = await fetch('/api/domains', {
    headers: buildClientHeaders({}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    domains: DomainOption[];
    defaultDomain: string;
    apiKeyConfigured?: boolean;
    apiKeyProvider?: string | null;
    allowSignup?: boolean;
    features?: AppFeatures;
    googleDomainNotice: string;
  };
}

export async function createInbox(
  options?: {domain?: string; avoidDomain?: string},
  userToken?: string | null,
): Promise<InboxSessionInfo> {
  const res = await fetch('/api/inbox', {
    method: 'POST',
    headers: buildClientHeaders({'Content-Type': 'application/json'}, userToken),
    credentials: 'include',
    body: JSON.stringify(options ?? {}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSessionInfo;
}

export async function refreshInbox(token: string, userToken?: string | null): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox', {
    headers: buildClientHeaders({Authorization: `Bearer ${token}`}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function updateUsername(
  token: string,
  username: string,
  domain: string,
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox/username', {
    method: 'POST',
    headers: buildClientHeaders(
      {Authorization: `Bearer ${token}`, 'Content-Type': 'application/json'},
      userToken,
    ),
    credentials: 'include',
    body: JSON.stringify({username, domain}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function updateDomain(
  token: string,
  domain: string,
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox/domain', {
    method: 'PATCH',
    headers: buildClientHeaders(
      {Authorization: `Bearer ${token}`, 'Content-Type': 'application/json'},
      userToken,
    ),
    credentials: 'include',
    body: JSON.stringify({domain}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function fetchMessageDetail(token: string, id: string): Promise<EmailDetail> {
  const res = await fetch(`/api/messages/${encodeURIComponent(id)}`, {
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as EmailDetail;
}

export async function downloadMessageEml(token: string, id: string): Promise<void> {
  const res = await fetch(`/api/messages/${encodeURIComponent(id)}/raw`, {
    headers: {Authorization: `Bearer ${token}`},
  });
  if (!res.ok) throw new Error(await parseError(res));
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = `bartadrop-${id}.eml`;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

export async function deleteMessage(token: string, id: string): Promise<void> {
  const res = await fetch(`/api/messages/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function deleteInbox(token: string): Promise<void> {
  const res = await fetch('/api/inbox', {
    method: 'DELETE',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function addOutlookAccount(
  token: string,
  payload: {email: string; refreshToken: string; clientId: string; skipVerify?: boolean},
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/outlook/accounts', {
    method: 'POST',
    headers: buildClientHeaders(
      {Authorization: `Bearer ${token}`, 'Content-Type': 'application/json'},
      userToken,
    ),
    credentials: 'include',
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function addOutlookAccountsBulk(
  token: string,
  entries: Array<{email: string; refreshToken: string; clientId: string}>,
  options?: {skipVerify?: boolean; userToken?: string | null},
): Promise<{
  ok: boolean;
  added: string[];
  failed: Array<{email: string; error: string}>;
  snapshot: InboxSnapshot;
}> {
  const res = await fetch('/api/outlook/accounts/bulk', {
    method: 'POST',
    headers: buildClientHeaders(
      {Authorization: `Bearer ${token}`, 'Content-Type': 'application/json'},
      options?.userToken,
    ),
    credentials: 'include',
    body: JSON.stringify({entries, skipVerify: Boolean(options?.skipVerify)}),
  });
  const data = (await res.json()) as {
    ok?: boolean;
    added?: string[];
    failed?: Array<{email: string; error: string}>;
    snapshot?: InboxSnapshot;
    error?: string;
  };
  if (!res.ok) {
    const err = new Error(data.error || `সার্ভার ত্রুটি (${res.status})`) as Error & {
      added?: string[];
      failed?: Array<{email: string; error: string}>;
    };
    err.added = data.added ?? [];
    err.failed = data.failed ?? [];
    throw err;
  }
  return {
    ok: true,
    added: data.added ?? [],
    failed: data.failed ?? [],
    snapshot: data.snapshot!,
  };
}

export async function syncViewerOutlookAccounts(
  token: string,
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/outlook/sync-viewer', {
    method: 'POST',
    headers: buildClientHeaders({Authorization: `Bearer ${token}`}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function selectOutlookAccount(
  token: string,
  accountId: string,
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/outlook/accounts/${encodeURIComponent(accountId)}/select`, {
    method: 'POST',
    headers: buildClientHeaders({Authorization: `Bearer ${token}`}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function rotateOutlookAlias(
  token: string,
  accountId: string,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/outlook/accounts/${encodeURIComponent(accountId)}/rotate`, {
    method: 'POST',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function removeOutlookAccount(
  token: string,
  accountId: string,
  userToken?: string | null,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/outlook/accounts/${encodeURIComponent(accountId)}`, {
    method: 'DELETE',
    headers: buildClientHeaders({Authorization: `Bearer ${token}`}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

// Gmail OAuth accounts
export async function addGmailAccount(
  token: string,
  payload: {email: string; refreshToken: string; clientId: string; clientSecret?: string},
): Promise<InboxSnapshot> {
  const res = await fetch('/api/gmail/accounts', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function selectGmailAccount(
  token: string,
  accountId: string,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/gmail/accounts/${encodeURIComponent(accountId)}/select`, {
    method: 'POST',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function rotateGmailAlias(
  token: string,
  accountId: string,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/gmail/accounts/${encodeURIComponent(accountId)}/rotate`, {
    method: 'POST',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

export async function removeGmailAccount(
  token: string,
  accountId: string,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/gmail/accounts/${encodeURIComponent(accountId)}`, {
    method: 'DELETE',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSnapshot;
}

// Regular username/password auth (persistent via SQLite session + cookie)
export async function fetchCurrentUser(): Promise<{token: string; user: AuthUser} | null> {
  try {
    const res = await fetch('/api/auth/me', {
      headers: buildClientHeaders(),
      credentials: 'include',
    });
    if (!res.ok) return null;
    return (await res.json()) as {token: string; user: AuthUser};
  } catch {
    return null;
  }
}

export async function signupUser(
  username: string,
  password: string,
): Promise<{token: string; user: AuthUser}> {
  const res = await fetch('/api/auth/signup', {
    method: 'POST',
    headers: buildClientHeaders({'Content-Type': 'application/json'}),
    credentials: 'include',
    body: JSON.stringify({username, password}),
  });
  if (!res.ok) throw await parseAuthError(res);
  return (await res.json()) as {token: string; user: AuthUser};
}

export async function loginUser(
  username: string,
  password: string,
): Promise<{token: string; user: AuthUser}> {
  const res = await fetch('/api/auth/login', {
    method: 'POST',
    headers: buildClientHeaders({'Content-Type': 'application/json'}),
    credentials: 'include',
    body: JSON.stringify({username, password}),
  });
  if (!res.ok) throw await parseAuthError(res);
  return (await res.json()) as {token: string; user: AuthUser};
}

export async function logoutUser(userToken?: string | null): Promise<void> {
  await fetch('/api/auth/logout', {
    method: 'POST',
    headers: buildClientHeaders({}, userToken),
    credentials: 'include',
  }).catch(() => undefined);
}

// Activation Key status & redemption
export async function fetchActivationStatus(userToken?: string | null): Promise<ActivationStatus> {
  const res = await fetch('/api/activation/status', {
    headers: buildClientHeaders({}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as ActivationStatus;
}

export async function redeemActivationKeyApi(
  code: string,
  userToken?: string | null,
): Promise<{
  ok: boolean;
  code: string;
  durationDays: number;
  validUntil: number;
  status: ActivationStatus;
}> {
  const res = await fetch('/api/activation/redeem', {
    method: 'POST',
    headers: buildClientHeaders({'Content-Type': 'application/json'}, userToken),
    credentials: 'include',
    body: JSON.stringify({code}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    ok: boolean;
    code: string;
    durationDays: number;
    validUntil: number;
    status: ActivationStatus;
  };
}

// Automatic Cloudflare custom domain registration + optional one-shot API provisioning
export async function addPublicCloudflareDomain(
  domain: string,
  options?: {
    inboxToken?: string | null;
    userToken?: string | null;
    cfApiToken?: string;
    cfAccountId?: string;
  },
): Promise<{
  alreadyRegistered: boolean;
  domain: UserCustomDomain;
  autoSetup: CloudflareAutoSetupResult | null;
  workerCode: string;
  session: InboxSnapshot | null;
}> {
  const extra: Record<string, string> = {'Content-Type': 'application/json'};
  if (options?.inboxToken) extra.Authorization = `Bearer ${options.inboxToken}`;
  const res = await fetch('/api/public/domains', {
    method: 'POST',
    headers: buildClientHeaders(extra, options?.userToken),
    credentials: 'include',
    body: JSON.stringify({
      domain,
      ...(options?.cfApiToken ? {cfApiToken: options.cfApiToken} : {}),
      ...(options?.cfAccountId ? {cfAccountId: options.cfAccountId} : {}),
    }),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    alreadyRegistered: boolean;
    domain: UserCustomDomain;
    autoSetup: CloudflareAutoSetupResult | null;
    workerCode: string;
    session: InboxSnapshot | null;
  };
}

// Temporary auto-expiring Cloudflare subdomains (default 1h TTL, unlimited or admin-limited)
export async function fetchCloudflareSubdomains(userToken?: string | null): Promise<{
  subdomains: CloudflareSubdomain[];
  limit: number;
  activeCount: number;
  ttlMinutes: number;
  parentDomains: string[];
}> {
  const res = await fetch('/api/cloudflare/subdomains', {
    headers: buildClientHeaders({}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    subdomains: CloudflareSubdomain[];
    limit: number;
    activeCount: number;
    ttlMinutes: number;
    parentDomains: string[];
  };
}

export async function createCloudflareSubdomainApi(
  payload: {parentDomain?: string; prefix?: string},
  options?: {inboxToken?: string | null; userToken?: string | null},
): Promise<{
  subdomain: CloudflareSubdomain;
  limit: number;
  activeCount: number;
  ttlMinutes: number;
  session: InboxSnapshot | null;
}> {
  const extra: Record<string, string> = {'Content-Type': 'application/json'};
  if (options?.inboxToken) extra.Authorization = `Bearer ${options.inboxToken}`;
  const res = await fetch('/api/cloudflare/subdomains', {
    method: 'POST',
    headers: buildClientHeaders(extra, options?.userToken),
    credentials: 'include',
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    subdomain: CloudflareSubdomain;
    limit: number;
    activeCount: number;
    ttlMinutes: number;
    session: InboxSnapshot | null;
  };
}

export async function deleteCloudflareSubdomainApi(
  id: string,
  userToken?: string | null,
): Promise<{ok: boolean; deletedSubdomain: string}> {
  const res = await fetch(`/api/cloudflare/subdomains/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: buildClientHeaders({}, userToken),
    credentials: 'include',
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {ok: boolean; deletedSubdomain: string};
}

// Instant open inbox by pasting any domain or email address (zero login required)
export async function openInboxByDomainOrEmail(
  token: string,
  input: string,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox/open', {
    method: 'POST',
    headers: buildClientHeaders({Authorization: `Bearer ${token}`, 'Content-Type': 'application/json'}),
    credentials: 'include',
    body: JSON.stringify({input}),
  });
  if (!res.ok) {
    let message = `সার্ভার ত্রুটি (${res.status})`;
    let code = '';
    let domain = '';
    try {
      const data = (await res.json()) as {error?: string; code?: string; domain?: string};
      if (data.error) message = data.error;
      if (data.code) code = data.code;
      if (data.domain) domain = data.domain;
    } catch {
      // fallback message
    }
    const err = new Error(message) as Error & {code?: string; domain?: string};
    if (code) err.code = code;
    if (domain) err.domain = domain;
    throw err;
  }
  return (await res.json()) as InboxSnapshot;
}

// Hidden /niloy admin panel APIs
export async function fetchAdminStatus(adminToken?: string | null): Promise<AdminStatus> {
  const headers: Record<string, string> = {Accept: 'application/json'};
  if (adminToken) headers['X-Admin-Token'] = adminToken;
  const res = await fetch('/api/admin/status', {headers});
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as AdminStatus;
}

export async function claimAdminPassword(password: string): Promise<{ok: boolean; token: string}> {
  const res = await fetch('/api/admin/claim', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify({password}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {ok: boolean; token: string};
}

export async function loginAdmin(password: string): Promise<{ok: boolean; token: string}> {
  const res = await fetch('/api/admin/login', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify({password}),
  });
  if (!res.ok) throw await parseAuthError(res);
  return (await res.json()) as {ok: boolean; token: string};
}

export async function logoutAdmin(adminToken: string): Promise<void> {
  await fetch('/api/admin/logout', {
    method: 'POST',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  }).catch(() => undefined);
}

export async function fetchAdminOverview(adminToken: string): Promise<AdminOverview> {
  const res = await fetch('/api/admin/overview', {
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as AdminOverview;
}

export async function adminSetUserDisabled(
  adminToken: string,
  userId: string,
  disabled: boolean,
): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}`, {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({disabled}),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminUpdateUserActivation(
  adminToken: string,
  userId: string,
  payload: {
    activationRequired?: boolean;
    extendDays?: number;
    lifetime?: boolean;
    clearActivation?: boolean;
  },
): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}/activation`, {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminDeleteUser(adminToken: string, userId: string): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminAddGlobalDomain(
  adminToken: string,
  domain: string,
  options?: {cfApiToken?: string; cfAccountId?: string},
): Promise<{
  domain: {id: string; domain: string; cfAutoStatus?: string; workerName?: string | null};
  autoSetup: CloudflareAutoSetupResult | null;
}> {
  const res = await fetch('/api/admin/domains', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({
      domain,
      ...(options?.cfApiToken ? {cfApiToken: options.cfApiToken} : {}),
      ...(options?.cfAccountId ? {cfAccountId: options.cfAccountId} : {}),
    }),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    domain: {id: string; domain: string; cfAutoStatus?: string; workerName?: string | null};
    autoSetup: CloudflareAutoSetupResult | null;
  };
}

export async function adminToggleDomain(
  adminToken: string,
  id: string,
  enabled: boolean,
): Promise<void> {
  const res = await fetch(`/api/admin/domains/${encodeURIComponent(id)}`, {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({enabled}),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminRotateDomainSecret(adminToken: string, id: string): Promise<string> {
  const res = await fetch(`/api/admin/domains/${encodeURIComponent(id)}/rotate-secret`, {
    method: 'POST',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  const data = (await res.json()) as {webhookSecret: string};
  return data.webhookSecret;
}

export async function adminDeleteDomain(adminToken: string, id: string): Promise<void> {
  const res = await fetch(`/api/admin/domains/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

// Admin Outlook management
export async function adminAddOutlookAccounts(
  adminToken: string,
  payload: {
    entries: Array<{email: string; refreshToken: string; clientId: string}>;
    visibility: 'all' | 'selected' | 'admin';
    assignedUserIds: string[];
    skipVerify?: boolean;
  },
): Promise<{ok: boolean; added: string[]; failed: Array<{email: string; error: string}>}> {
  const res = await fetch('/api/admin/outlook', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    ok: boolean;
    added: string[];
    failed: Array<{email: string; error: string}>;
  };
}

export async function adminUpdateOutlookAccess(
  adminToken: string,
  accountId: string,
  payload: {visibility: 'all' | 'selected' | 'admin'; assignedUserIds: string[]},
): Promise<void> {
  const res = await fetch(`/api/admin/outlook/${encodeURIComponent(accountId)}`, {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminDeleteOutlookAccount(adminToken: string, accountId: string): Promise<void> {
  const res = await fetch(`/api/admin/outlook/${encodeURIComponent(accountId)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

// Admin Activation Keys
export async function adminCreateActivationKeys(
  adminToken: string,
  payload: {
    count: number;
    prefix?: string;
    customCode?: string;
    label?: string;
    note?: string;
    durationDays: number;
    maxUses: number;
    assignedUserId?: string | null;
    expiresAt?: string | null;
  },
): Promise<{ok: boolean; keys: Array<{id: string; code: string}>}> {
  const res = await fetch('/api/admin/activation/keys', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {ok: boolean; keys: Array<{id: string; code: string}>};
}

export async function adminSetActivationKeyStatus(
  adminToken: string,
  id: string,
  status: 'active' | 'revoked',
): Promise<void> {
  const res = await fetch(`/api/admin/activation/keys/${encodeURIComponent(id)}`, {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({status}),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminDeleteActivationKey(adminToken: string, id: string): Promise<void> {
  const res = await fetch(`/api/admin/activation/keys/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminDeleteSubdomain(adminToken: string, id: string): Promise<void> {
  const res = await fetch(`/api/admin/subdomains/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminUpdateSettings(
  adminToken: string,
  payload: Partial<AppFeatures> & {
    maxDomainsPerUser?: number;
    maxSubdomainsPerUser?: number;
    subdomainTtlMinutes?: number;
    messageRetentionHours?: number;
    disabledPublicDomains?: string[];
    newAdminPassword?: string;
  },
): Promise<void> {
  const res = await fetch('/api/admin/settings', {
    method: 'PATCH',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminPurgeExpiredOrAllMessages(
  adminToken: string,
  mode: 'all' | 'expired' = 'all',
): Promise<void> {
  const res = await fetch('/api/admin/messages/purge', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({mode}),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminResetUserSessions(adminToken: string, userId: string): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}/logout`, {
    method: 'POST',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminClearInboxSessions(adminToken: string): Promise<void> {
  const res = await fetch('/api/admin/sessions/clear', {
    method: 'POST',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function fetchAuthPolicy(): Promise<AuthPolicy> {
  const res = await fetch('/api/auth/policy', {
    headers: buildClientHeaders({Accept: 'application/json'}),
    credentials: 'include',
  });
  if (!res.ok) {
    return {
      requireLoginGate: true,
      allowSignup: true,
      enforceSingleAccount: true,
      blockVpnProxy: false,
      maxStrikes: 3,
      ipLocked: false,
      lockReason: '',
      vpnBlocked: false,
      vpnReason: '',
    };
  }
  return (await res.json()) as AuthPolicy;
}

export interface AuthApiError extends Error {
  status?: number;
  code?: string;
  retryAfterSeconds?: number;
  strikeCount?: number;
  maxStrikes?: number;
}

export async function adminBanUser(
  adminToken: string,
  userId: string,
  payload: {reason?: string; lockIp?: boolean},
): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}/ban`, {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminUnbanUser(adminToken: string, userId: string): Promise<void> {
  const res = await fetch(`/api/admin/users/${encodeURIComponent(userId)}/unban`, {
    method: 'POST',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminLockIp(
  adminToken: string,
  payload: {ip: string; reason?: string},
): Promise<void> {
  const res = await fetch('/api/admin/security/ip-locks', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminUnlockIp(adminToken: string, ip: string): Promise<void> {
  const res = await fetch(`/api/admin/security/ip-locks/${encodeURIComponent(ip)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminResolveSecurityAlert(
  adminToken: string,
  id: string,
): Promise<void> {
  const res = await fetch(`/api/admin/security/alerts/${encodeURIComponent(id)}/resolve`, {
    method: 'PATCH',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminDeleteSecurityAlert(
  adminToken: string,
  id: string,
): Promise<void> {
  const res = await fetch(`/api/admin/security/alerts/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function fetchDirectInbox(payload: {
  mode: DirectInboxMode;
  email: string;
  refreshToken?: string;
  clientId?: string;
  clientSecret?: string;
  password?: string;
  host?: string;
  port?: number;
}): Promise<{
  ok: boolean;
  email: string;
  modeUsed: DirectInboxMode;
  count: number;
  latestCode: string | null;
  messages: DirectInboxMessage[];
}> {
  const res = await fetch('/api/get-inbox/fetch', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify(payload),
  });
  const data = (await res.json()) as {
    ok?: boolean;
    email?: string;
    modeUsed?: DirectInboxMode;
    count?: number;
    latestCode?: string | null;
    messages?: DirectInboxMessage[];
    error?: string;
  };
  if (!res.ok) {
    throw new Error(data.error || `সার্ভার ত্রুটি (${res.status})`);
  }
  return {
    ok: Boolean(data.ok),
    email: data.email ?? payload.email,
    modeUsed: data.modeUsed ?? payload.mode,
    count: data.count ?? 0,
    latestCode: data.latestCode ?? null,
    messages: Array.isArray(data.messages) ? data.messages : [],
  };
}

export async function adminFetchCloudflareConfig(
  adminToken: string,
): Promise<CloudflareVaultConfig> {
  const res = await fetch('/api/admin/cloudflare/config', {
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as CloudflareVaultConfig;
}

export async function adminSaveCloudflareConfig(
  adminToken: string,
  payload: {apiToken: string; accountId?: string},
): Promise<{
  ok: boolean;
  configured: boolean;
  source: 'env' | 'vault' | 'none';
  maskedToken: string;
  accountId: string;
  zones: string[];
  hostSync: HostEnvSyncResult;
  webhookUrl: string;
}> {
  const res = await fetch('/api/admin/cloudflare/config', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    ok: boolean;
    configured: boolean;
    source: 'env' | 'vault' | 'none';
    maskedToken: string;
    accountId: string;
    zones: string[];
    hostSync: HostEnvSyncResult;
    webhookUrl: string;
  };
}

export async function adminDeleteCloudflareConfig(adminToken: string): Promise<void> {
  const res = await fetch('/api/admin/cloudflare/config', {
    method: 'DELETE',
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

export async function adminExportCloudflareEnv(adminToken: string): Promise<{
  filename: string;
  content: string;
  configured: boolean;
}> {
  const res = await fetch('/api/admin/cloudflare/env-export', {
    headers: {'X-Admin-Token': adminToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {
    filename: string;
    content: string;
    configured: boolean;
  };
}

interface StreamHandlers {
  onEvent: (event: ServerStreamEvent) => void;
  onStateChange: (state: StreamConnectionState) => void;
}

export function connectInboxStream(token: string, handlers: StreamHandlers): () => void {
  let cancelled = false;
  let retryAttempt = 0;
  let activeController: AbortController | null = null;
  let retryTimer: ReturnType<typeof setTimeout> | null = null;

  const start = async () => {
    if (cancelled) return;
    activeController = new AbortController();
    handlers.onStateChange(retryAttempt === 0 ? 'connecting' : 'reconnecting');

    try {
      const response = await fetch('/api/inbox/stream', {
        method: 'GET',
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: 'text/event-stream',
        },
        signal: activeController.signal,
      });

      if (response.status === 401 || response.status === 404) {
        handlers.onStateChange('disconnected');
        handlers.onEvent({
          type: 'session:expired',
          payload: {reason: '১ ঘণ্টার মেয়াদ শেষ হয়েছে। নতুন ইমেইল ঠিকানা তৈরি করুন।'},
        });
        return;
      }

      if (!response.ok || !response.body) {
        throw new Error(`Stream HTTP ${response.status}`);
      }

      retryAttempt = 0;
      handlers.onStateChange('connected');

      const reader = response.body.getReader();
      const decoder = new TextDecoder();
      let buffer = '';

      while (!cancelled) {
        const {value, done} = await reader.read();
        if (done) break;
        buffer += decoder.decode(value, {stream: true});

        const chunks = buffer.split('\n\n');
        buffer = chunks.pop() ?? '';

        for (const chunk of chunks) {
          const lines = chunk.split('\n');
          const dataLines: string[] = [];
          for (const line of lines) {
            if (line.startsWith('data:')) {
              dataLines.push(line.slice(5).trim());
            }
          }
          if (dataLines.length === 0) continue;
          try {
            const parsed = JSON.parse(dataLines.join('\n')) as ServerStreamEvent;
            if (parsed && typeof parsed.type === 'string') {
              handlers.onEvent(parsed);
            }
          } catch {
            // Ignore malformed keepalive fragments
          }
        }
      }

      if (!cancelled) {
        throw new Error('SSE stream closed');
      }
    } catch (err) {
      if (cancelled || (err instanceof Error && err.name === 'AbortError')) {
        return;
      }
      handlers.onStateChange('reconnecting');
      const delay = Math.min(1000 * 2 ** Math.min(retryAttempt, 4), 12000);
      retryAttempt += 1;
      retryTimer = setTimeout(() => {
        void start();
      }, delay);
    }
  };

  void start();

  return () => {
    cancelled = true;
    if (retryTimer) clearTimeout(retryTimer);
    if (activeController) activeController.abort();
    handlers.onStateChange('disconnected');
  };
}
