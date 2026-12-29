import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {AlertCircle, CheckCircle2, Info, X} from 'lucide-react';
import {
  addGmailAccount,
  addOutlookAccount,
  connectInboxStream,
  createInbox,
  deleteInbox,
  deleteMessage,
  downloadMessageEml,
  fetchActivationStatus,
  fetchAuthPolicy,
  fetchCurrentUser,
  fetchDomains,
  fetchMessageDetail,
  logoutUser,
  openInboxByDomainOrEmail,
  refreshInbox,
  removeGmailAccount,
  removeOutlookAccount,
  rotateGmailAlias,
  rotateOutlookAlias,
  selectGmailAccount,
  selectOutlookAccount,
  syncViewerOutlookAccounts,
  updateDomain,
  updateUsername,
} from './api.ts';
import {ActivationKeyModal} from './components/ActivationKeyModal.tsx';
import {AddressCommandBar} from './components/AddressCommandBar.tsx';
import {AdminPanel} from './components/AdminPanel.tsx';
import {AuthGatePage} from './components/AuthGatePage.tsx';
import {AuthModal} from './components/AuthModal.tsx';
import {ConnectionsModal} from './components/ConnectionsModal.tsx';
import {CustomAddressModal} from './components/CustomAddressModal.tsx';
import {GetInboxPage} from './components/GetInboxPage.tsx';
import {Header} from './components/Header.tsx';
import {InfoSection} from './components/InfoSection.tsx';
import {MessageList} from './components/MessageList.tsx';
import {MessageReader} from './components/MessageReader.tsx';
import type {
  ActivationStatus,
  AppFeatures,
  AuthPolicy,
  AuthUser,
  DomainOption,
  EmailDetail,
  EmailSummary,
  GmailAccountSummary,
  InboxSnapshot,
  OutlookAccountSummary,
  ServerStreamEvent,
  StreamConnectionState,
} from './types.ts';

interface ToastNotice {
  id: number;
  kind: 'success' | 'info' | 'error';
  text: string;
}

const FALLBACK_DOMAINS: DomainOption[] = [
  {domain: 'any.pink', label: 'any.pink', provider: 'Direct Relay C', tier: 'fresh'},
  {domain: 'fextemp.com', label: 'fextemp.com', provider: 'Direct Relay C', tier: 'fresh'},
];

const DEFAULT_FEATURES: AppFeatures = {
  allowSignup: true,
  enablePublicDomains: true,
  enableGmailOAuth: true,
  enableOutlookOAuth: true,
  enableCloudflareUserDomains: true,
  enableCloudflareWebhook: true,
  enableCustomAddress: true,
  enableActivationKeys: false,
  requireActivationGlobally: false,
  maintenanceMode: false,
};

async function copyToClipboardSafe(value: string): Promise<boolean> {
  if (!value) return false;
  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    try {
      await navigator.clipboard.writeText(value);
      return true;
    } catch {
      // Fallback for iframe clipboard permissions
    }
  }
  try {
    const textarea = document.createElement('textarea');
    textarea.value = value;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    const ok = document.execCommand('copy');
    textarea.remove();
    return ok;
  } catch {
    return false;
  }
}

export default function App() {
  const [pathname, setPathname] = useState(() =>
    typeof window !== 'undefined' ? window.location.pathname : '/',
  );

  useEffect(() => {
    const onPopState = () => setPathname(window.location.pathname);
    window.addEventListener('popstate', onPopState);
    return () => window.removeEventListener('popstate', onPopState);
  }, []);

  const navigate = useCallback((nextPath: string) => {
    if (typeof window !== 'undefined' && window.location.pathname !== nextPath) {
      window.history.pushState({}, '', nextPath);
    }
    setPathname(nextPath);
  }, []);

  const isAdminRoute = pathname === '/niloy' || pathname === '/niloy/';
  const isGetInboxRoute = pathname === '/get-inbox' || pathname === '/get-inbox/';

  const [authChecking, setAuthChecking] = useState(!isAdminRoute);
  const [authPolicy, setAuthPolicy] = useState<AuthPolicy | null>(null);
  const [sessionToken, setSessionToken] = useState<string | null>(null);
  const [sessionUser, setSessionUser] = useState<AuthUser | null>(null);
  const [gateNotice, setGateNotice] = useState<string | null>(null);

  useEffect(() => {
    if (isAdminRoute) {
      setAuthChecking(false);
      return;
    }
    let cancelled = false;
    void (async () => {
      const [policyRes, userRes] = await Promise.all([
        fetchAuthPolicy(),
        fetchCurrentUser(),
      ]);
      if (cancelled) return;
      setAuthPolicy(policyRes);
      if (userRes && !policyRes.ipLocked && !policyRes.vpnBlocked) {
        setSessionToken(userRes.token);
        setSessionUser(userRes.user);
      } else {
        setSessionToken(null);
        setSessionUser(null);
      }
      setAuthChecking(false);
    })();
    return () => {
      cancelled = true;
    };
  }, [isAdminRoute]);

  const handleGateAuthenticated = useCallback((nextToken: string, nextUser: AuthUser) => {
    setGateNotice(null);
    setSessionToken(nextToken);
    setSessionUser(nextUser);
  }, []);

  const handleSessionEnded = useCallback((notice?: string) => {
    setSessionToken(null);
    setSessionUser(null);
    if (notice) setGateNotice(notice);
    void fetchAuthPolicy().then((p) => setAuthPolicy(p));
  }, []);

  if (isAdminRoute) {
    return <AdminPanel />;
  }

  if (authChecking) {
    return (
      <div className="flex min-h-screen flex-col items-center justify-center gap-3 bg-[#040712] text-sm text-slate-300">
        <div className="h-8 w-8 animate-spin rounded-full border-2 border-cyan-400/25 border-t-cyan-400" />
        <p className="font-display text-xs tracking-wide text-slate-400">
          সুরক্ষিত সংযোগ যাচাই হচ্ছে...
        </p>
      </div>
    );
  }

  const gateRequired = authPolicy ? authPolicy.requireLoginGate !== false : true;
  const hardBlocked = Boolean(authPolicy?.ipLocked || authPolicy?.vpnBlocked);

  if (hardBlocked || (gateRequired && !sessionUser)) {
    return (
      <AuthGatePage
        initialPolicy={authPolicy}
        externalNotice={gateNotice}
        onAuthenticated={handleGateAuthenticated}
      />
    );
  }

  if (isGetInboxRoute) {
    return <GetInboxPage onBack={() => navigate('/')} />;
  }

  return (
    <MainInboxApp
      initialUserToken={sessionToken}
      initialAuthUser={sessionUser}
      requireLoginGate={gateRequired}
      onOpenGetInbox={() => navigate('/get-inbox')}
      onAuthSync={(tok, usr) => {
        setSessionToken(tok);
        setSessionUser(usr);
      }}
      onSessionEnded={handleSessionEnded}
    />
  );
}

function MainInboxApp({
  initialUserToken,
  initialAuthUser,
  requireLoginGate,
  onOpenGetInbox,
  onAuthSync,
  onSessionEnded,
}: {
  initialUserToken: string | null;
  initialAuthUser: AuthUser | null;
  requireLoginGate: boolean;
  onOpenGetInbox: () => void;
  onAuthSync: (tok: string | null, usr: AuthUser | null) => void;
  onSessionEnded: (notice?: string) => void;
}) {
  const [domains, setDomains] = useState<DomainOption[]>(FALLBACK_DOMAINS);
  const [googleDomainNotice, setGoogleDomainNotice] = useState('');
  const [apiKeyProvider, setApiKeyProvider] = useState<string | null>(null);
  const [features, setFeatures] = useState<AppFeatures>(DEFAULT_FEATURES);

  // User auth state restored from App gate + kept in JS memory
  const [userToken, setUserToken] = useState<string | null>(initialUserToken);
  const [authUser, setAuthUser] = useState<AuthUser | null>(initialAuthUser);
  const [authModalOpen, setAuthModalOpen] = useState(false);
  const [authInitialMode, setAuthInitialMode] = useState<'login' | 'signup'>('login');

  // Activation Key state controlled by admin global switch & per-user requirement
  const [activationStatus, setActivationStatus] = useState<ActivationStatus | null>(null);
  const [activationModalOpen, setActivationModalOpen] = useState(false);

  const [token, setToken] = useState<string | null>(null);
  const [providerId, setProviderId] = useState<string>('');
  const [emailAddress, setEmailAddress] = useState('');
  const [emailUser, setEmailUser] = useState('');
  const [domain, setDomain] = useState('any.pink');
  const [expiresAt, setExpiresAt] = useState<number>(0);
  const [remainingSeconds, setRemainingSeconds] = useState(3600);

  const [messages, setMessages] = useState<EmailSummary[]>([]);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [selectedDetail, setSelectedDetail] = useState<EmailDetail | null>(null);
  const [detailLoading, setDetailLoading] = useState(false);
  const [detailError, setDetailError] = useState<string | null>(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'unread'>('all');

  const [loadingInit, setLoadingInit] = useState(true);
  const [creating, setCreating] = useState(false);
  const [refreshing, setRefreshing] = useState(false);
  const [switchingDomain, setSwitchingDomain] = useState(false);
  const [deletingInbox, setDeletingInbox] = useState(false);
  const [deletingMessageId, setDeletingMessageId] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [connectionState, setConnectionState] = useState<StreamConnectionState>('connecting');
  const [fatalError, setFatalError] = useState<string | null>(null);

  const [customModalOpen, setCustomModalOpen] = useState(false);
  const [customSaving, setCustomSaving] = useState(false);
  const [customError, setCustomError] = useState<string | null>(null);

  const [outlookAccounts, setOutlookAccounts] = useState<OutlookAccountSummary[]>([]);
  const [activeOutlookId, setActiveOutlookId] = useState<string | null>(null);
  const [gmailAccounts, setGmailAccounts] = useState<GmailAccountSummary[]>([]);
  const [activeGmailId, setActiveGmailId] = useState<string | null>(null);
  const [connectionsOpen, setConnectionsOpen] = useState(false);
  const [connectionsTab, setConnectionsTab] = useState<'cloudflare' | 'gmail' | 'outlook'>('cloudflare');
  const [prefillDomain, setPrefillDomain] = useState('');
  const [connectionsSaving, setConnectionsSaving] = useState(false);
  const [connectionsError, setConnectionsError] = useState<string | null>(null);

  const [toast, setToast] = useState<ToastNotice | null>(null);
  const toastTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const copiedTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const selectedIdRef = useRef<string | null>(null);
  const initialBootRef = useRef(false);

  const [isDark, setIsDark] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    try {
      return window.localStorage.getItem('bartadrop_theme') === 'dark';
    } catch {
      return false;
    }
  });

  useEffect(() => {
    selectedIdRef.current = selectedId;
  }, [selectedId]);

  useEffect(() => {
    const root = document.documentElement;
    if (isDark) root.classList.add('dark');
    else root.classList.remove('dark');
    try {
      window.localStorage.setItem('bartadrop_theme', isDark ? 'dark' : 'light');
    } catch {
      // ignore
    }
  }, [isDark]);

  const showToast = useCallback((kind: ToastNotice['kind'], text: string) => {
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    setToast({id: Date.now(), kind, text});
    toastTimerRef.current = setTimeout(() => setToast(null), 3400);
  }, []);

  const applySnapshot = useCallback((snapshot: InboxSnapshot) => {
    setEmailAddress(snapshot.emailAddress);
    setEmailUser(snapshot.emailUser);
    setDomain(snapshot.domain);
    setExpiresAt(snapshot.expiresAt);
    setMessages(snapshot.messages);
    if (snapshot.providerId !== undefined) {
      setProviderId(snapshot.providerId ?? '');
    }
    if (Array.isArray(snapshot.outlookAccounts)) {
      setOutlookAccounts(snapshot.outlookAccounts);
    }
    if (snapshot.activeOutlookId !== undefined) {
      setActiveOutlookId(snapshot.activeOutlookId ?? null);
    }
    if (Array.isArray(snapshot.gmailAccounts)) {
      setGmailAccounts(snapshot.gmailAccounts);
    }
    if (snapshot.activeGmailId !== undefined) {
      setActiveGmailId(snapshot.activeGmailId ?? null);
    }
  }, []);

  const refreshDomainCatalog = useCallback(async (tok?: string | null) => {
    try {
      const info = await fetchDomains(tok);
      setDomains(Array.isArray(info.domains) ? info.domains : []);
      if (info.googleDomainNotice) setGoogleDomainNotice(info.googleDomainNotice);
      setApiKeyProvider(info.apiKeyConfigured ? (info.apiKeyProvider ?? 'API') : null);
      if (info.features) setFeatures(info.features);
      return info;
    } catch {
      return null;
    }
  }, []);

  const refreshActivation = useCallback(async (tok?: string | null) => {
    try {
      const status = await fetchActivationStatus(tok);
      setActivationStatus(status);
      return status;
    } catch {
      return null;
    }
  }, []);

  const applyNewInbox = useCallback(
    async (options?: {domain?: string; avoidDomain?: string}, tokOverride?: string | null) => {
      setFatalError(null);
      setCreating(true);
      setSelectedId(null);
      setSelectedDetail(null);
      setDetailError(null);
      setCopied(false);
      try {
        const session = await createInbox(options, tokOverride !== undefined ? tokOverride : userToken);
        setToken(session.token);
        applySnapshot(session);
      } catch (err) {
        const msg =
          err instanceof Error ? err.message : 'নতুন ইমেইল ঠিকানা তৈরি করা যায়নি।';
        setFatalError(msg);
        showToast('error', msg);
      } finally {
        setCreating(false);
        setLoadingInit(false);
      }
    },
    [applySnapshot, showToast, userToken],
  );

  // Load domains, activation status, and inbox session (auth already verified by App gate)
  useEffect(() => {
    if (initialBootRef.current) return;
    initialBootRef.current = true;
    void (async () => {
      const bootUserToken = initialUserToken;
      const [info] = await Promise.all([
        refreshDomainCatalog(bootUserToken),
        refreshActivation(bootUserToken),
      ]);
      if (info?.features?.maintenanceMode) {
        setFatalError('সাইটটি বর্তমানে মেইনটেন্যান্সে আছে। কিছুক্ষণ পর আবার চেষ্টা করুন।');
        setLoadingInit(false);
        return;
      }
      await applyNewInbox(undefined, bootUserToken);
    })();
  }, [applyNewInbox, initialUserToken, refreshActivation, refreshDomainCatalog]);

  useEffect(() => {
    if (!expiresAt) return;
    const tick = () => {
      setRemainingSeconds(Math.max(0, Math.floor((expiresAt - Date.now()) / 1000)));
    };
    tick();
    const timer = setInterval(tick, 1000);
    return () => clearInterval(timer);
  }, [expiresAt]);

  useEffect(() => {
    if (!token) return;
    const disconnect = connectInboxStream(token, {
      onStateChange: setConnectionState,
      onEvent: (event: ServerStreamEvent) => {
        switch (event.type) {
          case 'init':
          case 'session:updated':
            applySnapshot(event.payload);
            break;
          case 'inbox:synced':
            setExpiresAt(event.payload.expiresAt);
            setMessages(event.payload.messages);
            break;
          case 'message:new': {
            const incoming = event.payload;
            setMessages((prev) => {
              if (prev.some((m) => m.id === incoming.id)) return prev;
              return [incoming, ...prev];
            });
            const codePreview =
              incoming.detectedCodes && incoming.detectedCodes.length > 0
                ? ` (OTP: ${incoming.detectedCodes[0]})`
                : '';
            showToast('info', `নতুন মেইল এসেছে${codePreview}: ${incoming.subject}`);
            if (!selectedIdRef.current) {
              setSelectedId(incoming.id);
              setDetailLoading(true);
              setDetailError(null);
              void fetchMessageDetail(token, incoming.id)
                .then((detail) => {
                  setSelectedDetail(detail);
                  setMessages((prev) =>
                    prev.map((m) => (m.id === incoming.id ? {...m, read: true} : m)),
                  );
                })
                .catch(() => {
                  setDetailError('মেইলটি লোড করা যায়নি।');
                })
                .finally(() => {
                  setDetailLoading(false);
                });
            }
            break;
          }
          case 'message:deleted':
            setMessages((prev) => prev.filter((m) => m.id !== event.payload.id));
            if (selectedIdRef.current === event.payload.id) {
              setSelectedId(null);
              setSelectedDetail(null);
            }
            break;
          case 'session:expired':
            showToast('info', event.payload.reason);
            setToken(null);
            setConnectionState('disconnected');
            void applyNewInbox({avoidDomain: domain});
            break;
          case 'error':
            break;
        }
      },
    });
    return disconnect;
  }, [token, showToast, applyNewInbox, applySnapshot, domain]);

  const handleCopyAddress = useCallback(async () => {
    if (!emailAddress) return;
    const ok = await copyToClipboardSafe(emailAddress);
    if (ok) {
      setCopied(true);
      if (copiedTimerRef.current) clearTimeout(copiedTimerRef.current);
      copiedTimerRef.current = setTimeout(() => setCopied(false), 1800);
      showToast('success', 'ইমেইল ঠিকানা কপি করা হয়েছে।');
    } else {
      showToast('error', 'কপি করা যায়নি। ঠিকানাটি সিলেক্ট করে কপি করুন।');
    }
  }, [emailAddress, showToast]);

  const handleCopyText = useCallback(
    async (value: string, label: string) => {
      const ok = await copyToClipboardSafe(value);
      if (ok) showToast('success', `${label} কপি করা হয়েছে।`);
      else showToast('error', 'কপি করা যায়নি।');
    },
    [showToast],
  );

  const handleRefresh = useCallback(async () => {
    if (!token || refreshing) return;
    setRefreshing(true);
    try {
      const snapshot = await refreshInbox(token, userToken);
      applySnapshot(snapshot);
      showToast('success', 'ইনবক্স আপডেট করা হয়েছে।');
    } catch (err) {
      showToast('error', err instanceof Error ? err.message : 'ইনবক্স আপডেট করা যায়নি।');
    } finally {
      setRefreshing(false);
    }
  }, [token, userToken, refreshing, applySnapshot, showToast]);

  const handleNewInbox = useCallback(() => {
    if (creating) return;
    if (token && activeGmailId) {
      setCreating(true);
      void rotateGmailAlias(token, activeGmailId)
        .then((snapshot) => {
          applySnapshot(snapshot);
          setCopied(false);
          showToast('success', `নতুন Gmail +এলিয়াস তৈরি হয়েছে: ${snapshot.emailAddress}`);
        })
        .catch((err) => {
          showToast('error', err instanceof Error ? err.message : 'এলিয়াস পরিবর্তন করা যায়নি।');
        })
        .finally(() => setCreating(false));
      return;
    }
    if (token && activeOutlookId) {
      setCreating(true);
      void rotateOutlookAlias(token, activeOutlookId)
        .then((snapshot) => {
          applySnapshot(snapshot);
          setCopied(false);
          showToast('success', `নতুন Outlook +এলিয়াস তৈরি হয়েছে: ${snapshot.emailAddress}`);
        })
        .catch((err) => {
          showToast('error', err instanceof Error ? err.message : 'এলিয়াস পরিবর্তন করা যায়নি।');
        })
        .finally(() => setCreating(false));
      return;
    }
    void applyNewInbox({avoidDomain: domain}).then(() => {
      showToast('success', 'নতুন ফ্রেশ ইমেইল ঠিকানা তৈরি হয়েছে।');
    });
  }, [creating, token, activeGmailId, activeOutlookId, domain, applySnapshot, applyNewInbox, showToast]);

  const handleDeleteInbox = useCallback(async () => {
    if (deletingInbox) return;
    setDeletingInbox(true);
    try {
      if (token) await deleteInbox(token).catch(() => undefined);
      await applyNewInbox({avoidDomain: domain});
      showToast('info', 'পূর্বের ইনবক্স মুছে নতুন ঠিকানা তৈরি হয়েছে।');
    } finally {
      setDeletingInbox(false);
    }
  }, [deletingInbox, token, domain, applyNewInbox, showToast]);

  const handleOpenByInput = useCallback(
    async (rawInput: string) => {
      if (!token) return;
      setSwitchingDomain(true);
      setSelectedId(null);
      setSelectedDetail(null);
      setCopied(false);
      try {
        const snapshot = await openInboxByDomainOrEmail(token, rawInput);
        applySnapshot(snapshot);
        showToast('success', `ইনবক্স চালু: ${snapshot.emailAddress}`);
      } catch (err) {
        const typedErr = err as Error & {code?: string; domain?: string};
        if (typedErr.code === 'DOMAIN_NOT_REGISTERED' && typedErr.domain) {
          setPrefillDomain(typedErr.domain);
          setConnectionsError(null);
          setConnectionsTab('cloudflare');
          setConnectionsOpen(true);
          showToast('info', `“${typedErr.domain}” Cloudflare ট্যাবে যুক্ত করুন।`);
        } else {
          showToast('error', typedErr.message || 'ডোমেনটি খোলা যায়নি।');
        }
      } finally {
        setSwitchingDomain(false);
      }
    },
    [token, applySnapshot, showToast],
  );

  const handleDomainChange = useCallback(
    async (nextValue: string) => {
      if (!token) return;
      if (nextValue.startsWith('gmail:')) {
        const targetId = nextValue.slice('gmail:'.length);
        if (targetId === activeGmailId) return;
        setSwitchingDomain(true);
        setSelectedId(null);
        setSelectedDetail(null);
        setCopied(false);
        try {
          const snapshot = await selectGmailAccount(token, targetId);
          applySnapshot(snapshot);
          setActiveOutlookId(null);
          showToast('success', `Gmail +এলিয়াস চালু: ${snapshot.emailAddress}`);
        } catch (err) {
          showToast('error', err instanceof Error ? err.message : 'Gmail অ্যাকাউন্ট লোড করা যায়নি।');
        } finally {
          setSwitchingDomain(false);
        }
        return;
      }

      if (nextValue.startsWith('outlook:')) {
        const targetId = nextValue.slice('outlook:'.length);
        if (targetId === activeOutlookId) return;
        setSwitchingDomain(true);
        setSelectedId(null);
        setSelectedDetail(null);
        setCopied(false);
        try {
          const snapshot = await selectOutlookAccount(token, targetId, userToken);
          applySnapshot(snapshot);
          setActiveGmailId(null);
          showToast('success', `Outlook +এলিয়াস চালু: ${snapshot.emailAddress}`);
        } catch (err) {
          showToast('error', err instanceof Error ? err.message : 'Outlook অ্যাকাউন্ট লোড করা যায়নি।');
        } finally {
          setSwitchingDomain(false);
        }
        return;
      }

      if (nextValue === domain && !activeOutlookId && !activeGmailId) return;
      setSwitchingDomain(true);
      setSelectedId(null);
      setSelectedDetail(null);
      setCopied(false);
      try {
        const snapshot = await updateDomain(token, nextValue, userToken);
        applySnapshot(snapshot);
        showToast('success', `নতুন ঠিকানা চালু: ${snapshot.emailAddress}`);
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'ডোমেন পরিবর্তন করা যায়নি।');
      } finally {
        setSwitchingDomain(false);
      }
    },
    [token, domain, activeOutlookId, activeGmailId, userToken, applySnapshot, showToast],
  );

  const handleAddOutlookEntries = useCallback(
    async (entries: Array<{email: string; refreshToken: string; clientId: string}>) => {
      if (!token || entries.length === 0) return;
      setConnectionsSaving(true);
      setConnectionsError(null);
      let addedCount = 0;
      let lastError: string | null = null;
      for (const entry of entries) {
        try {
          const snapshot = await addOutlookAccount(token, entry, userToken);
          applySnapshot(snapshot);
          setActiveGmailId(null);
          setSelectedId(null);
          setSelectedDetail(null);
          setCopied(false);
          addedCount += 1;
        } catch (err) {
          lastError = err instanceof Error ? err.message : `${entry.email} যুক্ত করা যায়নি।`;
        }
      }
      setConnectionsSaving(false);
      if (addedCount > 0) {
        showToast('success', `${addedCount}টি Outlook অ্যাকাউন্ট স্থায়ীভাবে সংরক্ষিত হয়েছে।`);
        if (!lastError) setConnectionsOpen(false);
      }
      if (lastError) setConnectionsError(lastError);
    },
    [token, userToken, applySnapshot, showToast],
  );

  const handleAddGmailEntries = useCallback(
    async (
      entries: Array<{
        email: string;
        refreshToken: string;
        clientId: string;
        clientSecret?: string;
      }>,
    ) => {
      if (!token || entries.length === 0) return;
      setConnectionsSaving(true);
      setConnectionsError(null);
      let addedCount = 0;
      let lastError: string | null = null;
      for (const entry of entries) {
        try {
          const snapshot = await addGmailAccount(token, entry);
          applySnapshot(snapshot);
          setActiveOutlookId(null);
          setSelectedId(null);
          setSelectedDetail(null);
          setCopied(false);
          addedCount += 1;
        } catch (err) {
          lastError = err instanceof Error ? err.message : `${entry.email} যুক্ত করা যায়নি।`;
        }
      }
      setConnectionsSaving(false);
      if (addedCount > 0) {
        showToast('success', `${addedCount}টি Gmail অ্যাকাউন্ট যুক্ত হয়েছে।`);
        if (!lastError) setConnectionsOpen(false);
      }
      if (lastError) setConnectionsError(lastError);
    },
    [token, applySnapshot, showToast],
  );

  const handleRemoveOutlook = useCallback(
    async (accountId: string) => {
      if (!token) return;
      try {
        const snapshot = await removeOutlookAccount(token, accountId, userToken);
        applySnapshot(snapshot);
        setSelectedId(null);
        setSelectedDetail(null);
        showToast('info', 'Outlook অ্যাকাউন্টটি স্থায়ীভাবে মুছে ফেলা হয়েছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'অ্যাকাউন্ট সরানো যায়নি।');
      }
    },
    [token, userToken, applySnapshot, showToast],
  );

  const handleRemoveGmail = useCallback(
    async (accountId: string) => {
      if (!token) return;
      try {
        const snapshot = await removeGmailAccount(token, accountId);
        applySnapshot(snapshot);
        setSelectedId(null);
        setSelectedDetail(null);
        showToast('info', 'Gmail অ্যাকাউন্টটি সেশন থেকে সরানো হয়েছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'অ্যাকাউন্ট সরানো যায়নি।');
      }
    },
    [token, applySnapshot, showToast],
  );

  const handleSaveCustomAddress = useCallback(
    async (username: string, nextDomain: string) => {
      if (!token) return;
      setCustomSaving(true);
      setCustomError(null);
      try {
        const snapshot = await updateUsername(token, username, nextDomain, userToken);
        applySnapshot(snapshot);
        setSelectedId(null);
        setSelectedDetail(null);
        setCopied(false);
        setCustomModalOpen(false);
        showToast('success', `নতুন ঠিকানা চালু: ${snapshot.emailAddress}`);
      } catch (err) {
        setCustomError(
          err instanceof Error ? err.message : 'কাস্টম ঠিকানা সেট করা যায়নি।',
        );
      } finally {
        setCustomSaving(false);
      }
    },
    [token, userToken, applySnapshot, showToast],
  );

  const handleSelectMessage = useCallback(
    async (id: string) => {
      if (!token) return;
      setSelectedId(id);
      setDetailLoading(true);
      setDetailError(null);
      try {
        const detail = await fetchMessageDetail(token, id);
        setSelectedDetail(detail);
        setMessages((prev) =>
          prev.map((m) => (m.id === id ? {...m, read: true} : m)),
        );
      } catch (err) {
        setDetailError(
          err instanceof Error ? err.message : 'মেইলটি লোড করা যায়নি।',
        );
      } finally {
        setDetailLoading(false);
      }
    },
    [token],
  );

  const handleDeleteMessage = useCallback(
    async (id: string) => {
      if (!token || deletingMessageId) return;
      setDeletingMessageId(id);
      try {
        await deleteMessage(token, id);
        setMessages((prev) => prev.filter((m) => m.id !== id));
        if (selectedId === id) {
          setSelectedId(null);
          setSelectedDetail(null);
        }
        showToast('info', 'মেইলটি মুছে ফেলা হয়েছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'মেইলটি মুছে ফেলা যায়নি।');
      } finally {
        setDeletingMessageId(null);
      }
    },
    [token, deletingMessageId, selectedId, showToast],
  );

  const handleDownloadMessage = useCallback(
    async (id: string) => {
      if (!token) return;
      try {
        await downloadMessageEml(token, id);
        showToast('success', 'মেইলটি .eml ফাইল হিসেবে ডাউনলোড হচ্ছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'ডাউনলোড করা যায়নি।');
      }
    },
    [token, showToast],
  );

  const handleOpenAuth = useCallback((mode: 'login' | 'signup') => {
    setAuthInitialMode(mode);
    setAuthModalOpen(true);
  }, []);

  const handleAuthenticated = useCallback(
    (nextToken: string, nextUser: AuthUser) => {
      setUserToken(nextToken);
      setAuthUser(nextUser);
      onAuthSync(nextToken, nextUser);
      showToast('success', `স্বাগতম, ${nextUser.username}!`);
      void refreshDomainCatalog(nextToken);
      void refreshActivation(nextToken);
      if (token) {
        void syncViewerOutlookAccounts(token, nextToken)
          .then((snapshot) => applySnapshot(snapshot))
          .catch(() => undefined);
      }
    },
    [token, applySnapshot, onAuthSync, refreshActivation, refreshDomainCatalog, showToast],
  );

  const handleUserLogout = useCallback(() => {
    if (userToken) void logoutUser(userToken);
    setUserToken(null);
    setAuthUser(null);
    if (requireLoginGate || features.requireLoginGate !== false) {
      onSessionEnded('আপনি সফলভাবে লগআউট হয়েছেন। আবার প্রবেশ করতে লগইন করুন।');
      return;
    }
    onAuthSync(null, null);
    showToast('info', 'আপনি লগআউট হয়েছেন।');
    void refreshDomainCatalog(null);
    void refreshActivation(null);
    if (token) {
      void syncViewerOutlookAccounts(token, null)
        .then((snapshot) => applySnapshot(snapshot))
        .catch(() => undefined);
    }
  }, [
    userToken,
    token,
    requireLoginGate,
    features.requireLoginGate,
    applySnapshot,
    onAuthSync,
    onSessionEnded,
    refreshActivation,
    refreshDomainCatalog,
    showToast,
  ]);

  const handleSessionSnapshot = useCallback(
    (snapshot: InboxSnapshot) => {
      applySnapshot(snapshot);
      setSelectedId(null);
      setSelectedDetail(null);
      setCopied(false);
      showToast('success', `Cloudflare ইমেইল অটো চালু হয়েছে: ${snapshot.emailAddress}`);
    },
    [applySnapshot, showToast],
  );

  const filteredMessages = useMemo(() => {
    const query = searchQuery.trim().toLowerCase();
    return messages.filter((msg) => {
      if (filterMode === 'unread' && msg.read) return false;
      if (!query) return true;
      return (
        msg.from.toLowerCase().includes(query) ||
        msg.subject.toLowerCase().includes(query) ||
        msg.excerpt.toLowerCase().includes(query)
      );
    });
  }, [messages, filterMode, searchQuery]);

  const unreadCount = useMemo(
    () => messages.filter((m) => !m.read).length,
    [messages],
  );

  const hasAnyConnectionFeature =
    features.enableOutlookOAuth ||
    features.enableGmailOAuth ||
    features.enableCloudflareUserDomains;

  const showActivationOption = Boolean(
    activationStatus?.enabled || features.enableActivationKeys || authUser?.activationRequired,
  );
  const activationLocked = Boolean(activationStatus?.blocked);

  const openConnectionsTab = (tabName: 'cloudflare' | 'gmail' | 'outlook', domainHint = '') => {
    setConnectionsError(null);
    setPrefillDomain(domainHint);
    setConnectionsTab(tabName);
    setConnectionsOpen(true);
  };

  const showingMobileReader = Boolean(selectedId);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      <Header
        creating={creating}
        authUser={authUser}
        allowSignup={features.allowSignup}
        enableCustomAddress={features.enableCustomAddress}
        hasAnyConnectionFeature={hasAnyConnectionFeature}
        showActivationKey={showActivationOption}
        isActivated={Boolean(activationStatus?.isActivated)}
        onNewInbox={handleNewInbox}
        onOpenCustom={() => {
          setCustomError(null);
          setCustomModalOpen(true);
        }}
        onOpenConnections={() => openConnectionsTab('cloudflare')}
        onOpenGetInbox={onOpenGetInbox}
        onOpenActivation={() => {
          void refreshActivation(userToken);
          setActivationModalOpen(true);
        }}
        onOpenAuth={handleOpenAuth}
        onLogout={handleUserLogout}
      />

      <main>
        <AddressCommandBar
          emailAddress={emailAddress}
          emailUser={emailUser}
          domain={domain}
          domains={domains}
          loading={loadingInit}
          refreshing={refreshing}
          creating={creating}
          deletingInbox={deletingInbox}
          switchingDomain={switchingDomain}
          copied={copied}
          messageCount={messages.length}
          unreadCount={unreadCount}
          remainingSeconds={remainingSeconds}
          connectionState={connectionState}
          apiKeyProvider={apiKeyProvider}
          providerId={providerId}
          outlookAccounts={outlookAccounts}
          activeOutlookId={activeOutlookId}
          gmailAccounts={gmailAccounts}
          activeGmailId={activeGmailId}
          enableCustomAddress={features.enableCustomAddress}
          hasAnyConnectionFeature={hasAnyConnectionFeature}
          onCopy={handleCopyAddress}
          onDomainChange={handleDomainChange}
          onOpenByInput={(raw) => {
            void handleOpenByInput(raw);
          }}
          onOpenCustom={() => {
            setCustomError(null);
            setCustomModalOpen(true);
          }}
          onOpenConnections={() => openConnectionsTab('cloudflare')}
          onNewInbox={handleNewInbox}
          onRefresh={handleRefresh}
          onDeleteInbox={handleDeleteInbox}
        />

        {fatalError && (
          <div className="mx-auto max-w-7xl px-4 pb-4 sm:px-6 lg:px-8">
            <div className="flex flex-col items-start justify-between gap-3 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 sm:flex-row sm:items-center dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300">
              <span>{fatalError}</span>
              <button
                type="button"
                onClick={handleNewInbox}
                className="rounded-lg bg-red-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-red-800 whitespace-nowrap"
              >
                আবার চেষ্টা করুন
              </button>
            </div>
          </div>
        )}

        <section
          id="inbox"
          aria-label="রিয়েল-টাইম ইনবক্স"
          className="mx-auto max-w-7xl px-4 pb-6 sm:px-6 lg:px-8"
        >
          <div className="overflow-hidden rounded-xl border border-slate-200 bg-white lg:grid lg:h-[600px] lg:grid-cols-[380px_1fr] dark:border-slate-800 dark:bg-slate-900">
            <div className={showingMobileReader ? 'hidden lg:block lg:h-full' : 'block h-full'}>
              <MessageList
                messages={filteredMessages}
                selectedId={selectedId}
                searchQuery={searchQuery}
                filterMode={filterMode}
                loading={loadingInit || switchingDomain}
                deletingId={deletingMessageId}
                onSearchChange={setSearchQuery}
                onFilterChange={setFilterMode}
                onSelect={handleSelectMessage}
                onDelete={handleDeleteMessage}
                onCopyAddress={handleCopyAddress}
                onCopyText={handleCopyText}
              />
            </div>

            <div className={showingMobileReader ? 'block h-full' : 'hidden lg:block lg:h-full'}>
              <MessageReader
                message={selectedDetail}
                loading={detailLoading}
                error={detailError}
                activeAddress={emailAddress}
                deleting={deletingMessageId === selectedId}
                onBack={() => {
                  setSelectedId(null);
                  setSelectedDetail(null);
                  setDetailError(null);
                }}
                onDelete={handleDeleteMessage}
                onDownload={handleDownloadMessage}
                onCopyText={handleCopyText}
              />
            </div>
          </div>
        </section>

        <InfoSection
          googleDomainNotice={googleDomainNotice}
          isDark={isDark}
          onToggleTheme={() => setIsDark((prev) => !prev)}
        />
      </main>

      <CustomAddressModal
        open={customModalOpen}
        currentUser={emailUser}
        currentDomain={domain}
        domains={domains}
        saving={customSaving}
        error={customError}
        onClose={() => setCustomModalOpen(false)}
        onSave={handleSaveCustomAddress}
      />

      <ConnectionsModal
        open={connectionsOpen}
        initialTab={connectionsTab}
        prefillDomain={prefillDomain}
        inboxToken={token}
        userToken={userToken}
        outlookAccounts={outlookAccounts}
        activeOutlookId={activeOutlookId}
        gmailAccounts={gmailAccounts}
        activeGmailId={activeGmailId}
        enableOutlookOAuth={features.enableOutlookOAuth}
        enableGmailOAuth={features.enableGmailOAuth}
        enableCloudflareUserDomains={features.enableCloudflareUserDomains}
        saving={connectionsSaving}
        error={connectionsError}
        onClose={() => setConnectionsOpen(false)}
        onAddOutlookEntries={(entries) => {
          void handleAddOutlookEntries(entries);
        }}
        onSelectOutlook={(id) => {
          void handleDomainChange(`outlook:${id}`);
        }}
        onRemoveOutlook={(id) => {
          void handleRemoveOutlook(id);
        }}
        onAddGmailEntries={(entries) => {
          void handleAddGmailEntries(entries);
        }}
        onSelectGmail={(id) => {
          void handleDomainChange(`gmail:${id}`);
        }}
        onRemoveGmail={(id) => {
          void handleRemoveGmail(id);
        }}
        onUseCloudflareDomain={(dom) => {
          void handleDomainChange(dom);
        }}
        onSessionSnapshot={handleSessionSnapshot}
        onDomainsChanged={() => {
          void refreshDomainCatalog(userToken);
        }}
        onCopyText={handleCopyText}
      />

      <AuthModal
        open={authModalOpen}
        allowSignup={features.allowSignup}
        initialMode={authInitialMode}
        onClose={() => setAuthModalOpen(false)}
        onAuthenticated={handleAuthenticated}
      />

      <ActivationKeyModal
        open={activationModalOpen || activationLocked}
        locked={activationLocked}
        status={activationStatus}
        userToken={userToken}
        onClose={() => setActivationModalOpen(false)}
        onRedeemed={(nextStatus, code) => {
          setActivationStatus(nextStatus);
          showToast('success', `অ্যাক্টিভেশন কি (${code}) সফলভাবে যুক্ত হয়েছে!`);
          void refreshActivation(userToken);
        }}
      />

      {toast && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 left-1/2 z-50 -translate-x-1/2 animate-inbox-in"
        >
          <div className="flex items-center gap-2.5 rounded-lg border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-900 shadow-lg dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100">
            {toast.kind === 'success' && (
              <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
            )}
            {toast.kind === 'info' && (
              <Info className="h-4 w-4 shrink-0 text-blue-600 dark:text-blue-400" />
            )}
            {toast.kind === 'error' && (
              <AlertCircle className="h-4 w-4 shrink-0 text-red-600 dark:text-red-400" />
            )}
            <span className="max-w-xs truncate sm:max-w-sm">{toast.text}</span>
            <button
              type="button"
              onClick={() => setToast(null)}
              aria-label="নোটিশ বন্ধ করুন"
              className="ml-1 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
