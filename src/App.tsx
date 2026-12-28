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
  updateDomain,
  updateUsername,
} from './api.ts';
import {AddressCommandBar} from './components/AddressCommandBar.tsx';
import {AdminPanel} from './components/AdminPanel.tsx';
import {AuthModal} from './components/AuthModal.tsx';
import {ConnectionsModal} from './components/ConnectionsModal.tsx';
import {CustomAddressModal} from './components/CustomAddressModal.tsx';
import {Header} from './components/Header.tsx';
import {InfoSection} from './components/InfoSection.tsx';
import {MessageList} from './components/MessageList.tsx';
import {MessageReader} from './components/MessageReader.tsx';
import type {
  AppFeatures,
  AuthUser,
  DomainOption,
  EmailDetail,
  EmailSummary,
  GmailAccountSummary,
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
  const isAdminRoute =
    typeof window !== 'undefined' &&
    (window.location.pathname === '/niloy' || window.location.pathname === '/niloy/');

  if (isAdminRoute) {
    return <AdminPanel />;
  }

  return <MainInboxApp />;
}

function MainInboxApp() {
  const [domains, setDomains] = useState<DomainOption[]>(FALLBACK_DOMAINS);
  const [googleDomainNotice, setGoogleDomainNotice] = useState('');
  const [apiKeyProvider, setApiKeyProvider] = useState<string | null>(null);
  const [features, setFeatures] = useState<AppFeatures>(DEFAULT_FEATURES);

  // Ephemeral auth & inbox session tokens kept strictly in JS memory
  const [userToken, setUserToken] = useState<string | null>(null);
  const [authUser, setAuthUser] = useState<AuthUser | null>(null);
  const [authModalOpen, setAuthModalOpen] = useState(false);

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

  const applyNewInbox = useCallback(
    async (options?: {domain?: string; avoidDomain?: string}, tokOverride?: string | null) => {
      setFatalError(null);
      setCreating(true);
      setSelectedId(null);
      setSelectedDetail(null);
      setDetailError(null);
      setCopied(false);
      try {
        const session = await createInbox(options, tokOverride ?? userToken);
        setToken(session.token);
        setProviderId(session.providerId ?? '');
        setEmailAddress(session.emailAddress);
        setEmailUser(session.emailUser);
        setDomain(session.domain);
        setExpiresAt(session.expiresAt);
        setMessages(session.messages);
        setOutlookAccounts(session.outlookAccounts ?? []);
        setActiveOutlookId(session.activeOutlookId ?? null);
        setGmailAccounts(session.gmailAccounts ?? []);
        setActiveGmailId(session.activeGmailId ?? null);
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
    [showToast, userToken],
  );

  useEffect(() => {
    if (initialBootRef.current) return;
    initialBootRef.current = true;
    void (async () => {
      const info = await refreshDomainCatalog(null);
      if (info?.features?.maintenanceMode) {
        setFatalError('সাইটটি বর্তমানে মেইনটেন্যান্সে আছে। কিছুক্ষণ পর আবার চেষ্টা করুন।');
        setLoadingInit(false);
        return;
      }
      await applyNewInbox(undefined, null);
    })();
  }, [applyNewInbox, refreshDomainCatalog]);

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
            setEmailAddress(event.payload.emailAddress);
            setEmailUser(event.payload.emailUser);
            setDomain(event.payload.domain);
            setExpiresAt(event.payload.expiresAt);
            setMessages(event.payload.messages);
            if (event.payload.providerId !== undefined) {
              setProviderId(event.payload.providerId ?? '');
            }
            if (Array.isArray(event.payload.outlookAccounts)) {
              setOutlookAccounts(event.payload.outlookAccounts);
            }
            if (event.payload.activeOutlookId !== undefined) {
              setActiveOutlookId(event.payload.activeOutlookId ?? null);
            }
            if (Array.isArray(event.payload.gmailAccounts)) {
              setGmailAccounts(event.payload.gmailAccounts);
            }
            if (event.payload.activeGmailId !== undefined) {
              setActiveGmailId(event.payload.activeGmailId ?? null);
            }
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
  }, [token, showToast, applyNewInbox, domain]);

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
      const snapshot = await refreshInbox(token);
      setEmailAddress(snapshot.emailAddress);
      setEmailUser(snapshot.emailUser);
      setDomain(snapshot.domain);
      setExpiresAt(snapshot.expiresAt);
      setMessages(snapshot.messages);
      if (snapshot.providerId) setProviderId(snapshot.providerId);
      showToast('success', 'ইনবক্স আপডেট করা হয়েছে।');
    } catch (err) {
      showToast('error', err instanceof Error ? err.message : 'ইনবক্স আপডেট করা যায়নি।');
    } finally {
      setRefreshing(false);
    }
  }, [token, refreshing, showToast]);

  const handleNewInbox = useCallback(() => {
    if (creating) return;
    if (token && activeGmailId) {
      setCreating(true);
      void rotateGmailAlias(token, activeGmailId)
        .then((snapshot) => {
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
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
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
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
  }, [creating, token, activeGmailId, activeOutlookId, domain, applyNewInbox, showToast]);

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
        setEmailAddress(snapshot.emailAddress);
        setEmailUser(snapshot.emailUser);
        setDomain(snapshot.domain);
        setExpiresAt(snapshot.expiresAt);
        setMessages(snapshot.messages);
        setProviderId(snapshot.providerId ?? '');
        setActiveOutlookId(snapshot.activeOutlookId ?? null);
        setActiveGmailId(snapshot.activeGmailId ?? null);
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
    [token, showToast],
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
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
          setMessages(snapshot.messages);
          setProviderId(snapshot.providerId ?? 'gmail');
          setGmailAccounts(snapshot.gmailAccounts ?? []);
          setActiveGmailId(snapshot.activeGmailId ?? targetId);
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
          const snapshot = await selectOutlookAccount(token, targetId);
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
          setMessages(snapshot.messages);
          setProviderId(snapshot.providerId ?? 'outlook');
          setOutlookAccounts(snapshot.outlookAccounts ?? []);
          setActiveOutlookId(snapshot.activeOutlookId ?? targetId);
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
        setEmailAddress(snapshot.emailAddress);
        setEmailUser(snapshot.emailUser);
        setDomain(snapshot.domain);
        setExpiresAt(snapshot.expiresAt);
        setMessages(snapshot.messages);
        setProviderId(snapshot.providerId ?? '');
        setActiveOutlookId(snapshot.activeOutlookId ?? null);
        setActiveGmailId(snapshot.activeGmailId ?? null);
        if (snapshot.outlookAccounts) setOutlookAccounts(snapshot.outlookAccounts);
        if (snapshot.gmailAccounts) setGmailAccounts(snapshot.gmailAccounts);
        showToast('success', `নতুন ঠিকানা চালু: ${snapshot.emailAddress}`);
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'ডোমেন পরিবর্তন করা যায়নি।');
      } finally {
        setSwitchingDomain(false);
      }
    },
    [token, domain, activeOutlookId, activeGmailId, userToken, showToast],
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
          const snapshot = await addOutlookAccount(token, entry);
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
          setMessages(snapshot.messages);
          setProviderId(snapshot.providerId ?? 'outlook');
          setOutlookAccounts(snapshot.outlookAccounts ?? []);
          setActiveOutlookId(snapshot.activeOutlookId ?? null);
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
        showToast('success', `${addedCount}টি Outlook অ্যাকাউন্ট যুক্ত হয়েছে।`);
        if (!lastError) setConnectionsOpen(false);
      }
      if (lastError) setConnectionsError(lastError);
    },
    [token, showToast],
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
          setEmailAddress(snapshot.emailAddress);
          setEmailUser(snapshot.emailUser);
          setDomain(snapshot.domain);
          setExpiresAt(snapshot.expiresAt);
          setMessages(snapshot.messages);
          setProviderId(snapshot.providerId ?? 'gmail');
          setGmailAccounts(snapshot.gmailAccounts ?? []);
          setActiveGmailId(snapshot.activeGmailId ?? null);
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
    [token, showToast],
  );

  const handleRemoveOutlook = useCallback(
    async (accountId: string) => {
      if (!token) return;
      try {
        const snapshot = await removeOutlookAccount(token, accountId);
        setEmailAddress(snapshot.emailAddress);
        setEmailUser(snapshot.emailUser);
        setDomain(snapshot.domain);
        setExpiresAt(snapshot.expiresAt);
        setMessages(snapshot.messages);
        setProviderId(snapshot.providerId ?? '');
        setOutlookAccounts(snapshot.outlookAccounts ?? []);
        setActiveOutlookId(snapshot.activeOutlookId ?? null);
        setSelectedId(null);
        setSelectedDetail(null);
        showToast('info', 'Outlook অ্যাকাউন্টটি সেশন থেকে সরানো হয়েছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'অ্যাকাউন্ট সরানো যায়নি।');
      }
    },
    [token, showToast],
  );

  const handleRemoveGmail = useCallback(
    async (accountId: string) => {
      if (!token) return;
      try {
        const snapshot = await removeGmailAccount(token, accountId);
        setEmailAddress(snapshot.emailAddress);
        setEmailUser(snapshot.emailUser);
        setDomain(snapshot.domain);
        setExpiresAt(snapshot.expiresAt);
        setMessages(snapshot.messages);
        setProviderId(snapshot.providerId ?? '');
        setGmailAccounts(snapshot.gmailAccounts ?? []);
        setActiveGmailId(snapshot.activeGmailId ?? null);
        setSelectedId(null);
        setSelectedDetail(null);
        showToast('info', 'Gmail অ্যাকাউন্টটি সেশন থেকে সরানো হয়েছে।');
      } catch (err) {
        showToast('error', err instanceof Error ? err.message : 'অ্যাকাউন্ট সরানো যায়নি।');
      }
    },
    [token, showToast],
  );

  const handleSaveCustomAddress = useCallback(
    async (username: string, nextDomain: string) => {
      if (!token) return;
      setCustomSaving(true);
      setCustomError(null);
      try {
        const snapshot = await updateUsername(token, username, nextDomain, userToken);
        setEmailAddress(snapshot.emailAddress);
        setEmailUser(snapshot.emailUser);
        setDomain(snapshot.domain);
        setExpiresAt(snapshot.expiresAt);
        setMessages(snapshot.messages);
        setProviderId(snapshot.providerId ?? '');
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
    [token, userToken, showToast],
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

  const handleAuthenticated = useCallback(
    (nextToken: string, nextUser: AuthUser) => {
      setUserToken(nextToken);
      setAuthUser(nextUser);
      showToast('success', `স্বাগতম, ${nextUser.username}!`);
      void refreshDomainCatalog(nextToken);
    },
    [refreshDomainCatalog, showToast],
  );

  const handleUserLogout = useCallback(() => {
    if (userToken) void logoutUser(userToken);
    setUserToken(null);
    setAuthUser(null);
    showToast('info', 'আপনি লগআউট হয়েছেন।');
    void refreshDomainCatalog(null);
  }, [userToken, refreshDomainCatalog, showToast]);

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
        enableCustomAddress={features.enableCustomAddress}
        hasAnyConnectionFeature={hasAnyConnectionFeature}
        onNewInbox={handleNewInbox}
        onOpenCustom={() => {
          setCustomError(null);
          setCustomModalOpen(true);
        }}
        onOpenConnections={() => openConnectionsTab('cloudflare')}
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
        onDomainsChanged={() => {
          void refreshDomainCatalog(userToken);
        }}
        onCopyText={handleCopyText}
      />

      <AuthModal
        open={authModalOpen}
        allowSignup={features.allowSignup}
        onClose={() => setAuthModalOpen(false)}
        onAuthenticated={handleAuthenticated}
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
