import type {
  AdminOverview,
  AdminStatus,
  AppFeatures,
  AuthUser,
  DomainOption,
  EmailDetail,
  InboxSessionInfo,
  InboxSnapshot,
  ServerStreamEvent,
  StreamConnectionState,
  UserCustomDomain,
} from './types.ts';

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

export async function fetchDomains(userToken?: string | null): Promise<{
  domains: DomainOption[];
  defaultDomain: string;
  apiKeyConfigured?: boolean;
  apiKeyProvider?: string | null;
  allowSignup?: boolean;
  features?: AppFeatures;
  googleDomainNotice: string;
}> {
  const headers: Record<string, string> = {Accept: 'application/json'};
  if (userToken) headers['X-User-Token'] = userToken;
  const res = await fetch('/api/domains', {headers});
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
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    Accept: 'application/json',
  };
  if (userToken) headers['X-User-Token'] = userToken;
  const res = await fetch('/api/inbox', {
    method: 'POST',
    headers,
    body: JSON.stringify(options ?? {}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as InboxSessionInfo;
}

export async function refreshInbox(token: string): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox', {
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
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
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    'Content-Type': 'application/json',
    Accept: 'application/json',
  };
  if (userToken) headers['X-User-Token'] = userToken;
  const res = await fetch('/api/inbox/username', {
    method: 'POST',
    headers,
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
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    'Content-Type': 'application/json',
    Accept: 'application/json',
  };
  if (userToken) headers['X-User-Token'] = userToken;
  const res = await fetch('/api/inbox/domain', {
    method: 'PATCH',
    headers,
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
  payload: {email: string; refreshToken: string; clientId: string},
): Promise<InboxSnapshot> {
  const res = await fetch('/api/outlook/accounts', {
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

export async function selectOutlookAccount(
  token: string,
  accountId: string,
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/outlook/accounts/${encodeURIComponent(accountId)}/select`, {
    method: 'POST',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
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
): Promise<InboxSnapshot> {
  const res = await fetch(`/api/outlook/accounts/${encodeURIComponent(accountId)}`, {
    method: 'DELETE',
    headers: {Authorization: `Bearer ${token}`, Accept: 'application/json'},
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

// Regular username/password auth (no Gmail)
export async function signupUser(
  username: string,
  password: string,
): Promise<{token: string; user: AuthUser}> {
  const res = await fetch('/api/auth/signup', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify({username, password}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {token: string; user: AuthUser};
}

export async function loginUser(
  username: string,
  password: string,
): Promise<{token: string; user: AuthUser}> {
  const res = await fetch('/api/auth/login', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify({username, password}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {token: string; user: AuthUser};
}

export async function logoutUser(userToken: string): Promise<void> {
  await fetch('/api/auth/logout', {
    method: 'POST',
    headers: {'X-User-Token': userToken, Accept: 'application/json'},
  }).catch(() => undefined);
}

// Logged-in user Cloudflare custom domains
export async function fetchUserDomains(userToken: string): Promise<{
  domains: UserCustomDomain[];
  webhookUrl: string;
}> {
  const res = await fetch('/api/user/domains', {
    headers: {'X-User-Token': userToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {domains: UserCustomDomain[]; webhookUrl: string};
}

export async function addUserDomain(
  userToken: string,
  domain: string,
): Promise<{domain: UserCustomDomain}> {
  const res = await fetch('/api/user/domains', {
    method: 'POST',
    headers: {
      'X-User-Token': userToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({domain}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {domain: UserCustomDomain};
}

export async function rotateUserDomainSecret(
  userToken: string,
  id: string,
): Promise<{ok: boolean; webhookSecret: string}> {
  const res = await fetch(`/api/user/domains/${encodeURIComponent(id)}/rotate-secret`, {
    method: 'POST',
    headers: {'X-User-Token': userToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {ok: boolean; webhookSecret: string};
}

export async function deleteUserDomain(userToken: string, id: string): Promise<void> {
  const res = await fetch(`/api/user/domains/${encodeURIComponent(id)}`, {
    method: 'DELETE',
    headers: {'X-User-Token': userToken, Accept: 'application/json'},
  });
  if (!res.ok) throw new Error(await parseError(res));
}

// Zero-signup Cloudflare custom domain registration
export async function addPublicCloudflareDomain(domain: string): Promise<{
  alreadyRegistered: boolean;
  domain: UserCustomDomain;
}> {
  const res = await fetch('/api/public/domains', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', Accept: 'application/json'},
    body: JSON.stringify({domain}),
  });
  if (!res.ok) throw new Error(await parseError(res));
  return (await res.json()) as {alreadyRegistered: boolean; domain: UserCustomDomain};
}

// Instant open inbox by pasting any domain or email address (no login required)
export async function openInboxByDomainOrEmail(
  token: string,
  input: string,
): Promise<InboxSnapshot> {
  const res = await fetch('/api/inbox/open', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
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
  if (!res.ok) throw new Error(await parseError(res));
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
): Promise<void> {
  const res = await fetch('/api/admin/domains', {
    method: 'POST',
    headers: {
      'X-Admin-Token': adminToken,
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({domain}),
  });
  if (!res.ok) throw new Error(await parseError(res));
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

export async function adminRotateDomainSecret(
  adminToken: string,
  id: string,
): Promise<string> {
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

export async function adminUpdateSettings(
  adminToken: string,
  payload: Partial<AppFeatures> & {
    maxDomainsPerUser?: number;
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
