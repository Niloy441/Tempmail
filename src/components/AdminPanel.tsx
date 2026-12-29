import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {
  Ban,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Copy,
  KeyRound,
  Lock,
  LogOut,
  Mail,
  Plus,
  RefreshCw,
  Search,
  Shield,
  ShieldAlert,
  Trash2,
  Unlock,
  Upload,
  UserX,
  XCircle,
} from 'lucide-react';
import {
  adminAddGlobalDomain,
  adminAddOutlookAccounts,
  adminBanUser,
  adminClearInboxSessions,
  adminCreateActivationKeys,
  adminDeleteActivationKey,
  adminDeleteCloudflareConfig,
  adminDeleteDomain,
  adminDeleteOutlookAccount,
  adminDeleteSecurityAlert,
  adminDeleteSubdomain,
  adminDeleteUser,
  adminExportCloudflareEnv,
  adminFetchCloudflareConfig,
  adminLockIp,
  adminPurgeExpiredOrAllMessages,
  adminResetUserSessions,
  adminResolveSecurityAlert,
  adminRotateDomainSecret,
  adminSaveCloudflareConfig,
  adminSetActivationKeyStatus,
  adminSetUserDisabled,
  adminToggleDomain,
  adminUnbanUser,
  adminUnlockIp,
  adminUpdateOutlookAccess,
  adminUpdateSettings,
  adminUpdateUserActivation,
  claimAdminPassword,
  fetchAdminOverview,
  fetchAdminStatus,
  loginAdmin,
  logoutAdmin,
} from '../api.ts';
import type {AuthApiError} from '../api.ts';
import type {
  AdminOutlookAccount,
  AdminOverview,
  AdminStatus,
  AppFeatures,
  CloudflareAutoSetupResult,
  CloudflareVaultConfig,
} from '../types.ts';
import {formatValidityRemaining} from './ActivationKeyModal.tsx';
import {formatCooldownDuration} from './AuthGatePage.tsx';
import {
  OUTLOOK_UPLOAD_ACCEPT,
  parseOutlookBulk,
  readOutlookUploadFile,
} from '../utils/parseOutlook.ts';

const BULK_UPLOAD_CHUNK_SIZE = 50;
const MAX_UPLOAD_BYTES = 5 * 1024 * 1024;

type AdminTab = 'overview' | 'security' | 'users' | 'outlook' | 'activation' | 'domains' | 'settings';
type OutlookVisibility = 'all' | 'selected' | 'admin';



const VISIBILITY_LABELS: Record<AdminOutlookAccount['visibility'], string> = {
  all: 'সকল ইউজার',
  selected: 'নির্দিষ্ট ইউজার',
  admin: 'শুধু অ্যাডমিন',
  owner: 'ইউজার নিজস্ব',
};

const KEY_STATE_META: Record<
  'active' | 'used' | 'expired' | 'revoked',
  {label: string; className: string}
> = {
  active: {label: 'সক্রিয়', className: 'text-emerald-700 dark:text-emerald-400'},
  used: {label: 'ব্যবহৃত', className: 'text-slate-600 dark:text-slate-400'},
  expired: {label: 'মেয়াদোত্তীর্ণ', className: 'text-amber-700 dark:text-amber-400'},
  revoked: {label: 'বাতিল', className: 'text-red-600 dark:text-red-400'},
};

const DURATION_PRESETS = [
  {days: 1, label: '১ দিন'},
  {days: 7, label: '৭ দিন'},
  {days: 30, label: '৩০ দিন'},
  {days: 90, label: '৯০ দিন'},
  {days: 365, label: '১ বছর'},
  {days: 0, label: 'লাইফটাইম'},
];

interface ToggleItem {
  key: keyof AppFeatures;
  title: string;
  description: string;
  dangerWhenOn?: boolean;
}

const FEATURE_TOGGLES: ToggleItem[] = [
  {
    key: 'allowSignup',
    title: 'নতুন ইউজার সাইনআপ',
    description: 'বন্ধ করলে কেউ নতুন অ্যাকাউন্ট খুলতে পারবে না (পুরনো ইউজাররা লগইন করতে পারবে)।',
  },
  {
    key: 'enablePublicDomains',
    title: 'ফ্রি পাবলিক ডোমেন',
    description: 'any.pink, fextemp.com এর মতো ফ্রি পাবলিক ডোমেন চালু বা বন্ধ করুন।',
  },
  {
    key: 'enableGmailOAuth',
    title: 'Gmail OAuth (+এলিয়াস)',
    description: 'ব্যবহারকারীদের নিজস্ব Gmail OAuth টোকেন যুক্ত করার অপশন।',
  },
  {
    key: 'enableOutlookOAuth',
    title: 'Outlook OAuth (+এলিয়াস)',
    description: 'ব্যবহারকারীদের নিজস্ব Outlook OAuth টোকেন যুক্ত করার অপশন।',
  },
  {
    key: 'enableCloudflareUserDomains',
    title: 'ইউজার Cloudflare ডোমেন',
    description: 'সাধারণ ইউজারদের নিজস্ব Cloudflare ডোমেন যুক্ত ও ব্যবহারের অনুমতি।',
  },
  {
    key: 'enableCloudflareWebhook',
    title: 'Cloudflare ইনকামিং Webhook',
    description: 'বন্ধ করলে Cloudflare Email Worker থেকে আসা নতুন মেইল গ্রহণ সাময়িকভাবে থামবে।',
  },
  {
    key: 'enableCustomAddress',
    title: 'কাস্টম নাম / +এলিয়াস এডিট',
    description: 'ব্যবহারকারীদের নিজের পছন্দমতো ইউজারনেম বা +এলিয়াস ট্যাগ বসানোর অপশন।',
  },
  {
    key: 'enableActivationKeys',
    title: 'অ্যাক্টিভেশন কি সিস্টেম',
    description: 'বন্ধ থাকলে ইউজারদের কাছে অ্যাক্টিভেশন কি অপশন লুকানো থাকবে। চালু করলে আলাদা অপশন দেখাবে।',
  },
  {
    key: 'requireActivationGlobally',
    title: 'সবার জন্য অ্যাক্টিভেশন বাধ্যতামূলক',
    description: 'চালু করলে সকল ইউজারকে বৈধ অ্যাক্টিভেশন কি ছাড়া ইনবক্স ব্যবহারে বাধা দেওয়া হবে।',
  },
  {
    key: 'requireLoginGate',
    title: 'কঠোর লগইন গেট',
    description: 'চালু থাকলে লগইন ছাড়া কোনো ইউজার সাইটের কোনো ফিচার বা ডেটা দেখতে পাবে না।',
  },
  {
    key: 'enforceSingleAccount',
    title: '১ ডিভাইস · ১ অ্যাকাউন্ট নীতি',
    description: 'একই ডিভাইস/আইপি থেকে একাধিক অ্যাকাউন্টের চেষ্টায় নোটিশ এবং সীমা পার হলে উভয় অ্যাকাউন্ট ও আইপি ব্যান।',
  },
  {
    key: 'blockVpnProxy',
    title: 'VPN / প্রক্সি ব্লক করুন',
    description: 'চালু থাকলে VPN বা প্রক্সি ব্যবহারকারীরা প্রবেশ করতে পারবে না। বন্ধ করলে সবাই প্রবেশ করতে পারবে।',
    dangerWhenOn: true,
  },
  {
    key: 'maintenanceMode',
    title: 'মেইনটেন্যান্স মোড',
    description: 'চালু করলে সাধারণ ইউজারদের নতুন ইনবক্স তৈরি বন্ধ থাকবে; শুধু এই অ্যাডমিন প্যানেল খোলা থাকবে।',
    dangerWhenOn: true,
  },
];

function Switch({
  checked,
  disabled,
  dangerWhenOn,
  label,
  onClick,
}: {
  checked: boolean;
  disabled?: boolean;
  dangerWhenOn?: boolean;
  label: string;
  onClick: () => void;
}) {
  const activeColor = dangerWhenOn ? 'bg-red-600' : 'bg-emerald-600';
  return (
    <button
      type="button"
      role="switch"
      aria-checked={checked}
      aria-label={label}
      disabled={disabled}
      onClick={onClick}
      className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer items-center rounded-full transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 disabled:opacity-50 ${
        checked ? activeColor : 'bg-slate-300 dark:bg-slate-700'
      }`}
    >
      <span
        className={`inline-block h-4 w-4 transform rounded-full bg-white shadow-xs transition-transform ${
          checked ? 'translate-x-6' : 'translate-x-1'
        }`}
      />
    </button>
  );
}

export function AdminPanel() {
  const [status, setStatus] = useState<AdminStatus | null>(null);
  const [adminToken, setAdminToken] = useState<string | null>(null);
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);
  const [authBusy, setAuthBusy] = useState(false);
  const [adminCooldownSeconds, setAdminCooldownSeconds] = useState(0);

  const [tab, setTab] = useState<AdminTab>('overview');
  const [overview, setOverview] = useState<AdminOverview | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);

  const [userSearch, setUserSearch] = useState('');
  const [userFilter, setUserFilter] = useState<'all' | 'active' | 'disabled' | 'banned' | 'online'>('all');

  const [manualLockIp, setManualLockIp] = useState('');
  const [manualLockReason, setManualLockReason] = useState('');
  const [maxStrikesInput, setMaxStrikesInput] = useState('3');
  const [securityBusy, setSecurityBusy] = useState(false);

  const [newDomain, setNewDomain] = useState('');
  const [domainCfOpen, setDomainCfOpen] = useState(false);
  const [domainCfToken, setDomainCfToken] = useState('');
  const [domainCfAccountId, setDomainCfAccountId] = useState('');
  const [domainAutoSetup, setDomainAutoSetup] = useState<CloudflareAutoSetupResult | null>(null);

  const [cfVault, setCfVault] = useState<CloudflareVaultConfig | null>(null);
  const [vaultTokenInput, setVaultTokenInput] = useState('');
  const [vaultAccountIdInput, setVaultAccountIdInput] = useState('');
  const [vaultBusy, setVaultBusy] = useState(false);

  const [outlookBulkText, setOutlookBulkText] = useState('');
  const [outlookVisibility, setOutlookVisibility] = useState<OutlookVisibility>('all');
  const [outlookAssignedIds, setOutlookAssignedIds] = useState<string[]>([]);
  const [outlookSkipVerify, setOutlookSkipVerify] = useState(false);
  const [outlookBusy, setOutlookBusy] = useState(false);
  const [outlookProgress, setOutlookProgress] = useState<{done: number; total: number} | null>(null);
  const [outlookReport, setOutlookReport] = useState<{
    added: string[];
    failed: Array<{email: string; error: string}>;
  } | null>(null);
  const adminOutlookFileRef = useRef<HTMLInputElement | null>(null);
  const adminOutlookPreview = useMemo(
    () => (outlookBulkText.trim() ? parseOutlookBulk(outlookBulkText) : null),
    [outlookBulkText],
  );
  const [editingOutlookId, setEditingOutlookId] = useState<string | null>(null);
  const [editOutlookVis, setEditOutlookVis] = useState<OutlookVisibility>('all');
  const [editOutlookUsers, setEditOutlookUsers] = useState<string[]>([]);

  const [keyCount, setKeyCount] = useState('1');
  const [keyPrefix, setKeyPrefix] = useState('BDROP');
  const [keyCustomCode, setKeyCustomCode] = useState('');
  const [keyLabel, setKeyLabel] = useState('');
  const [keyNote, setKeyNote] = useState('');
  const [keyDurationDays, setKeyDurationDays] = useState('30');
  const [keyMaxUses, setKeyMaxUses] = useState('1');
  const [keyExpiresAt, setKeyExpiresAt] = useState('');
  const [keyAssignedUserId, setKeyAssignedUserId] = useState('');
  const [keyBusy, setKeyBusy] = useState(false);
  const [lastCreatedKeys, setLastCreatedKeys] = useState<string[]>([]);

  const [maxDomainsInput, setMaxDomainsInput] = useState('5');
  const [maxSubdomainsInput, setMaxSubdomainsInput] = useState('0');
  const [subdomainTtlInput, setSubdomainTtlInput] = useState('60');
  const [retentionInput, setRetentionInput] = useState('24');
  const [newAdminPass, setNewAdminPass] = useState('');
  const [busy, setBusy] = useState(false);
  const [togglingKey, setTogglingKey] = useState<string | null>(null);

  const loadStatus = useCallback(async (tok?: string | null) => {
    try {
      const s = await fetchAdminStatus(tok);
      setStatus(s);
    } catch {
      setStatus({configured: false, envOverride: false, needsClaim: false, authenticated: false});
    }
  }, []);

  const loadOverview = useCallback(async (tok: string) => {
    const [data, vault] = await Promise.all([
      fetchAdminOverview(tok),
      adminFetchCloudflareConfig(tok).catch(() => null),
    ]);
    setOverview(data);
    if (vault) setCfVault(vault);
    setMaxDomainsInput(String(data.settings.maxDomainsPerUser));
    setMaxSubdomainsInput(String(data.settings.maxSubdomainsPerUser ?? 0));
    setSubdomainTtlInput(String(data.settings.subdomainTtlMinutes ?? 60));
    setRetentionInput(String(data.settings.messageRetentionHours));
    setMaxStrikesInput(String(data.settings.maxMultiAccountStrikes ?? 3));
  }, []);

  useEffect(() => {
    void loadStatus(null);
  }, [loadStatus]);

  useEffect(() => {
    if (!adminToken) return;
    void loadOverview(adminToken).catch(() => {
      setAdminToken(null);
      void loadStatus(null);
    });
  }, [adminToken, loadOverview, loadStatus]);

  const showNotice = (text: string) => {
    setErrorBanner(null);
    setNotice(text);
    setTimeout(() => setNotice((curr) => (curr === text ? null : curr)), 3200);
  };

  const showError = (text: string) => {
    setNotice(null);
    setErrorBanner(text);
    setTimeout(() => setErrorBanner((curr) => (curr === text ? null : curr)), 4000);
  };

  useEffect(() => {
    if (adminCooldownSeconds <= 0) return;
    const timer = window.setInterval(() => {
      setAdminCooldownSeconds((prev) => (prev <= 1 ? 0 : prev - 1));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [adminCooldownSeconds]);

  const handleAuthSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (authBusy || (!status?.needsClaim && adminCooldownSeconds > 0)) return;
    setAuthError(null);
    if (status?.needsClaim && password !== confirmPassword) {
      setAuthError('দুটি পাসওয়ার্ড এক হতে হবে।');
      return;
    }
    setAuthBusy(true);
    try {
      const res = status?.needsClaim
        ? await claimAdminPassword(password)
        : await loginAdmin(password);
      setAdminCooldownSeconds(0);
      setAdminToken(res.token);
      setPassword('');
      setConfirmPassword('');
      await loadStatus(res.token);
    } catch (err) {
      const authErr = err as AuthApiError;
      if (authErr.code === 'LOGIN_COOLDOWN' && authErr.retryAfterSeconds && authErr.retryAfterSeconds > 0) {
        setAdminCooldownSeconds(Math.ceil(authErr.retryAfterSeconds));
      }
      setAuthError(authErr.message || 'লগইন ব্যর্থ হয়েছে।');
    } finally {
      setAuthBusy(false);
    }
  };

  const handleLogout = async () => {
    if (adminToken) await logoutAdmin(adminToken);
    setAdminToken(null);
    setOverview(null);
    void loadStatus(null);
  };

  const handleToggleFeature = async (key: keyof AppFeatures, label: string) => {
    if (!adminToken || !overview || togglingKey) return;
    const nextVal = !overview.settings[key];
    setTogglingKey(key);
    try {
      await adminUpdateSettings(adminToken, {[key]: nextVal});
      await loadOverview(adminToken);
      showNotice(`${label}: ${nextVal ? 'চালু' : 'বন্ধ'} করা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'পরিবর্তন সংরক্ষণ করা যায়নি।');
    } finally {
      setTogglingKey(null);
    }
  };

  const handleToggleUser = async (id: string, currentlyDisabled: boolean) => {
    if (!adminToken) return;
    try {
      await adminSetUserDisabled(adminToken, id, !currentlyDisabled);
      await loadOverview(adminToken);
      showNotice(!currentlyDisabled ? 'ইউজার স্থগিত করা হয়েছে।' : 'ইউজার পুনরায় সক্রিয় হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'আপডেট করা যায়নি।');
    }
  };

  const handleForceLogoutUser = async (id: string, username: string) => {
    if (!adminToken) return;
    try {
      await adminResetUserSessions(adminToken, id);
      await loadOverview(adminToken);
      showNotice(`${username} কে লগআউট করানো হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'লগআউট করানো যায়নি।');
    }
  };

  const handleDeleteUser = async (id: string) => {
    if (!adminToken) return;
    try {
      await adminDeleteUser(adminToken, id);
      await loadOverview(adminToken);
      showNotice('ইউজার মুছে ফেলা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'ইউজার মুছে ফেলা যায়নি।');
    }
  };

  const handleUserActivationUpdate = async (
    userId: string,
    payload: {
      activationRequired?: boolean;
      extendDays?: number;
      lifetime?: boolean;
      clearActivation?: boolean;
    },
    successText: string,
  ) => {
    if (!adminToken) return;
    try {
      await adminUpdateUserActivation(adminToken, userId, payload);
      await loadOverview(adminToken);
      showNotice(successText);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'অ্যাক্টিভেশন আপডেট করা যায়নি।');
    }
  };

  const handleAdminOutlookFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (file.size > MAX_UPLOAD_BYTES) {
      showError('ফাইলটি ৫ MB-এর চেয়ে ছোট হতে হবে।');
      return;
    }
    try {
      const content = await readOutlookUploadFile(file);
      if (!content.trim()) {
        showError('ফাইলটিতে কোনো ডেটা পাওয়া যায়নি।');
        return;
      }
      setOutlookReport(null);
      setOutlookBulkText((prev) => (prev.trim() ? `${prev.trim()}\n${content}` : content));
      showNotice(`${file.name} লোড হয়েছে।`);
    } catch {
      showError('ফাইলটি পড়া যায়নি। সঠিক .xlsx, .xls, .ods, .csv, .tsv, .txt বা .json ফাইল দিন।');
    }
  };

  const handleAddOutlookAccounts = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken) return;
    const parsed = parseOutlookBulk(outlookBulkText);
    if (parsed.entries.length === 0) {
      showError(
        'কোনো বৈধ Outlook/Outmail অ্যাকাউন্ট পাওয়া যায়নি। Email, Refresh Token ও Client ID (UUID) থাকলে যেকোনো ফরম্যাট কাজ করবে।',
      );
      return;
    }
    if (outlookVisibility === 'selected' && outlookAssignedIds.length === 0) {
      showError('নির্দিষ্ট ইউজার অপশনে অন্তত ১ জন ইউজার নির্বাচন করুন।');
      return;
    }
    setOutlookBusy(true);
    setOutlookReport(null);
    setOutlookProgress({done: 0, total: parsed.entries.length});
    const addedAll: string[] = [];
    const failedAll: Array<{email: string; error: string}> = [];
    try {
      for (let i = 0; i < parsed.entries.length; i += BULK_UPLOAD_CHUNK_SIZE) {
        const chunk = parsed.entries.slice(i, i + BULK_UPLOAD_CHUNK_SIZE);
        try {
          const res = await adminAddOutlookAccounts(adminToken, {
            entries: chunk,
            visibility: outlookVisibility,
            assignedUserIds: outlookVisibility === 'selected' ? outlookAssignedIds : [],
            skipVerify: outlookSkipVerify,
          });
          addedAll.push(...res.added);
          failedAll.push(...res.failed);
        } catch (err) {
          const msg = err instanceof Error ? err.message : 'আপলোড ব্যর্থ হয়েছে';
          failedAll.push(...chunk.map((c) => ({email: c.email, error: msg})));
        }
        setOutlookProgress({
          done: Math.min(i + chunk.length, parsed.entries.length),
          total: parsed.entries.length,
        });
      }
      setOutlookReport({added: addedAll, failed: failedAll});
      if (addedAll.length > 0) setOutlookBulkText('');
      await loadOverview(adminToken);
      const invalidNote =
        parsed.invalidLines.length > 0 ? ` (${parsed.invalidLines.length}টি অসম্পূর্ণ লাইন বাদ)` : '';
      showNotice(`${addedAll.length}টি Outlook/Outmail অ্যাকাউন্ট স্থায়ীভাবে যুক্ত হয়েছে।${invalidNote}`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'Outlook অ্যাকাউন্ট যুক্ত করা যায়নি।');
    } finally {
      setOutlookBusy(false);
      setOutlookProgress(null);
    }
  };

  const startEditOutlook = (acc: AdminOutlookAccount) => {
    setEditingOutlookId(acc.id);
    setEditOutlookVis(
      acc.visibility === 'selected' || acc.visibility === 'admin' ? acc.visibility : 'all',
    );
    setEditOutlookUsers([...acc.assignedUserIds]);
  };

  const handleSaveOutlookAccess = async (accountId: string) => {
    if (!adminToken) return;
    if (editOutlookVis === 'selected' && editOutlookUsers.length === 0) {
      showError('অন্তত ১ জন ইউজার নির্বাচন করুন।');
      return;
    }
    try {
      await adminUpdateOutlookAccess(adminToken, accountId, {
        visibility: editOutlookVis,
        assignedUserIds: editOutlookVis === 'selected' ? editOutlookUsers : [],
      });
      setEditingOutlookId(null);
      await loadOverview(adminToken);
      showNotice('Outlook অ্যাক্সেস আপডেট করা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'অ্যাক্সেস আপডেট করা যায়নি।');
    }
  };

  const handleDeleteOutlook = async (accountId: string, email: string) => {
    if (!adminToken) return;
    try {
      await adminDeleteOutlookAccount(adminToken, accountId);
      if (editingOutlookId === accountId) setEditingOutlookId(null);
      await loadOverview(adminToken);
      showNotice(`${email} মুছে ফেলা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'Outlook অ্যাকাউন্ট মুছে ফেলা যায়নি।');
    }
  };

  const handleCreateActivationKeys = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken) return;
    const count = Math.min(50, Math.max(1, Number.parseInt(keyCount, 10) || 1));
    const durationDays = Math.max(0, Number.parseInt(keyDurationDays, 10) || 0);
    const maxUses = Math.max(0, Number.parseInt(keyMaxUses, 10) || 0);
    setKeyBusy(true);
    try {
      const res = await adminCreateActivationKeys(adminToken, {
        count,
        prefix: keyPrefix.trim().toUpperCase() || 'BDROP',
        customCode: count === 1 && keyCustomCode.trim() ? keyCustomCode.trim().toUpperCase() : undefined,
        label: keyLabel.trim(),
        note: keyNote.trim(),
        durationDays,
        maxUses,
        assignedUserId: keyAssignedUserId || null,
        expiresAt: keyExpiresAt ? new Date(keyExpiresAt).toISOString() : null,
      });
      setLastCreatedKeys(res.keys.map((k) => k.code));
      setKeyCustomCode('');
      setKeyLabel('');
      setKeyNote('');
      await loadOverview(adminToken);
      showNotice(`${res.keys.length}টি অ্যাক্টিভেশন কি তৈরি হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'অ্যাক্টিভেশন কি তৈরি করা যায়নি।');
    } finally {
      setKeyBusy(false);
    }
  };

  const handleToggleKeyStatus = async (id: string, current: 'active' | 'revoked') => {
    if (!adminToken) return;
    const next = current === 'active' ? 'revoked' : 'active';
    try {
      await adminSetActivationKeyStatus(adminToken, id, next);
      await loadOverview(adminToken);
      showNotice(next === 'revoked' ? 'অ্যাক্টিভেশন কি বাতিল করা হয়েছে।' : 'অ্যাক্টিভেশন কি পুনরায় চালু হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'কি স্ট্যাটাস পরিবর্তন করা যায়নি।');
    }
  };

  const handleDeleteActivationKey = async (id: string, code: string) => {
    if (!adminToken) return;
    try {
      await adminDeleteActivationKey(adminToken, id);
      await loadOverview(adminToken);
      showNotice(`${code} মুছে ফেলা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'অ্যাক্টিভেশন কি মুছে ফেলা যায়নি।');
    }
  };

  const handleAddGlobalDomain = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken) return;
    const cleanToken = domainCfToken.trim();
    const cleanAccountId = domainCfAccountId.trim();
    setBusy(true);
    setDomainAutoSetup(null);
    try {
      const res = await adminAddGlobalDomain(adminToken, newDomain.trim().toLowerCase(), {
        ...(cleanToken ? {cfApiToken: cleanToken} : {}),
        ...(cleanAccountId ? {cfAccountId: cleanAccountId} : {}),
      });
      setNewDomain('');
      setDomainCfToken('');
      setDomainCfAccountId('');
      if (res.autoSetup) setDomainAutoSetup(res.autoSetup);
      await loadOverview(adminToken);
      showNotice(
        res.autoSetup?.ok
          ? 'গ্লোবাল Cloudflare ডোমেন ও অটোমেটিক সেটআপ সম্পন্ন হয়েছে।'
          : 'গ্লোবাল Cloudflare ডোমেন যুক্ত হয়েছে।',
      );
    } catch (err) {
      showError(err instanceof Error ? err.message : 'ডোমেন যোগ করা যায়নি।');
    } finally {
      setBusy(false);
    }
  };

  const handleSaveCloudflareVault = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken) return;
    if (!vaultTokenInput.trim()) {
      showError('Cloudflare API Token দিন।');
      return;
    }
    setVaultBusy(true);
    try {
      const saved = await adminSaveCloudflareConfig(adminToken, {
        apiToken: vaultTokenInput.trim(),
        accountId: vaultAccountIdInput.trim() || undefined,
      });
      setVaultTokenInput('');
      setVaultAccountIdInput('');
      const refreshed = await adminFetchCloudflareConfig(adminToken).catch(() => null);
      if (refreshed) setCfVault(refreshed);
      showNotice(saved.hostSync.detail || 'Cloudflare Token স্বয়ংক্রিয়ভাবে সংরক্ষিত হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'Cloudflare Token সংরক্ষণ করা যায়নি।');
    } finally {
      setVaultBusy(false);
    }
  };

  const handleDeleteCloudflareVault = async () => {
    if (!adminToken) return;
    setVaultBusy(true);
    try {
      await adminDeleteCloudflareConfig(adminToken);
      const refreshed = await adminFetchCloudflareConfig(adminToken).catch(() => null);
      if (refreshed) setCfVault(refreshed);
      showNotice('সংরক্ষিত Cloudflare Token মুছে ফেলা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'টোকেন মুছে ফেলা যায়নি।');
    } finally {
      setVaultBusy(false);
    }
  };

  const handleExportCloudflareEnv = async (mode: 'copy' | 'download') => {
    if (!adminToken) return;
    try {
      const res = await adminExportCloudflareEnv(adminToken);
      if (!res.configured) {
        showError('আগে একটি Cloudflare Token সেভ করুন।');
        return;
      }
      if (mode === 'copy') {
        await navigator.clipboard?.writeText(res.content);
        showNotice('.env ভ্যারিয়েবল ক্লিপবোর্ডে কপি হয়েছে (Render/Railway-এ সরাসরি পেস্ট করুন)।');
      } else {
        const blob = new Blob([res.content], {type: 'text/plain;charset=utf-8'});
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = res.filename || '.env.cloudflare';
        a.click();
        URL.revokeObjectURL(url);
        showNotice(`${res.filename} ডাউনলোড হয়েছে।`);
      }
    } catch (err) {
      showError(err instanceof Error ? err.message : '.env এক্সপোর্ট করা যায়নি।');
    }
  };

  const handleTogglePublicDomain = async (domainName: string, currentlyEnabled: boolean) => {
    if (!adminToken || !overview) return;
    const disabledList = overview.publicDomains
      .filter((d) => (d.domain === domainName ? currentlyEnabled : !d.enabled))
      .map((d) => d.domain);
    try {
      await adminUpdateSettings(adminToken, {disabledPublicDomains: disabledList});
      await loadOverview(adminToken);
      showNotice(`${domainName} ${currentlyEnabled ? 'বন্ধ' : 'চালু'} করা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'ডোমেন আপডেট ব্যর্থ হয়েছে।');
    }
  };

  const handleSaveSettings = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken || !overview) return;
    setBusy(true);
    try {
      await adminUpdateSettings(adminToken, {
        maxDomainsPerUser: Number.parseInt(maxDomainsInput, 10) || 5,
        maxSubdomainsPerUser: Math.max(0, Number.parseInt(maxSubdomainsInput, 10) || 0),
        subdomainTtlMinutes: Math.max(5, Number.parseInt(subdomainTtlInput, 10) || 60),
        messageRetentionHours: Number.parseInt(retentionInput, 10) || 24,
        ...(newAdminPass ? {newAdminPassword: newAdminPass} : {}),
      });
      setNewAdminPass('');
      await loadOverview(adminToken);
      showNotice('সেটিংস সংরক্ষণ করা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'সেটিংস আপডেট ব্যর্থ হয়েছে।');
    } finally {
      setBusy(false);
    }
  };

  const handleSaveSubdomainPolicy = async (limitVal: number, ttlVal?: number) => {
    if (!adminToken) return;
    setBusy(true);
    try {
      const nextLimit = Math.max(0, Math.min(500, Math.floor(limitVal)));
      const nextTtl =
        typeof ttlVal === 'number'
          ? Math.max(5, Math.min(1440, Math.floor(ttlVal)))
          : Math.max(5, Number.parseInt(subdomainTtlInput, 10) || 60);
      await adminUpdateSettings(adminToken, {
        maxSubdomainsPerUser: nextLimit,
        subdomainTtlMinutes: nextTtl,
      });
      await loadOverview(adminToken);
      showNotice(
        nextLimit === 0
          ? `সাবডোমেন লিমিট আনলিমিটেড করা হয়েছে (${nextTtl} মিনিট পর অটো ডিলিট)।`
          : `প্রতি ইউজার সর্বোচ্চ ${nextLimit}টি সাবডোমেন সেট করা হয়েছে (${nextTtl} মিনিট পর অটো ডিলিট)।`,
      );
    } catch (err) {
      showError(err instanceof Error ? err.message : 'সাবডোমেন লিমিট সংরক্ষণ করা যায়নি।');
    } finally {
      setBusy(false);
    }
  };

  const handleDeleteAdminSubdomain = async (id: string, subdomain: string) => {
    if (!adminToken) return;
    try {
      await adminDeleteSubdomain(adminToken, id);
      await loadOverview(adminToken);
      showNotice(`${subdomain} মুছে ফেলা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'সাবডোমেন মুছে ফেলা যায়নি।');
    }
  };

  const handleBanUser = async (userId: string, username: string) => {
    if (!adminToken) return;
    try {
      await adminBanUser(adminToken, userId, {
        reason: 'অ্যাডমিন দ্বারা স্থায়ীভাবে ব্যান করা হয়েছে।',
        lockIp: true,
      });
      await loadOverview(adminToken);
      showNotice(`${username} কে স্থায়ীভাবে ব্যান ও আইপি লক করা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'ব্যান করা যায়নি।');
    }
  };

  const handleUnbanUser = async (userId: string, username: string) => {
    if (!adminToken) return;
    try {
      await adminUnbanUser(adminToken, userId);
      await loadOverview(adminToken);
      showNotice(`${username} এর ব্যান ও আইপি লক খুলে দেওয়া হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'আনব্যান করা যায়নি।');
    }
  };

  const handleManualLockIp = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken || !manualLockIp.trim()) return;
    setSecurityBusy(true);
    try {
      await adminLockIp(adminToken, {
        ip: manualLockIp.trim(),
        reason: manualLockReason.trim() || 'অ্যাডমিন দ্বারা ম্যানুয়াল আইপি লক।',
      });
      setManualLockIp('');
      setManualLockReason('');
      await loadOverview(adminToken);
      showNotice('আইপি স্থায়ীভাবে লক করা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'আইপি লক করা যায়নি।');
    } finally {
      setSecurityBusy(false);
    }
  };

  const handleUnlockIp = async (ip: string) => {
    if (!adminToken) return;
    try {
      await adminUnlockIp(adminToken, ip);
      await loadOverview(adminToken);
      showNotice(`${ip} আনলক করা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'আইপি আনলক করা যায়নি।');
    }
  };

  const handleResolveAlert = async (id: string) => {
    if (!adminToken) return;
    try {
      await adminResolveSecurityAlert(adminToken, id);
      await loadOverview(adminToken);
      showNotice('সিকিউরিটি অ্যালার্ট সমাধান হিসেবে চিহ্নিত হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'আপডেট করা যায়নি।');
    }
  };

  const handleDeleteAlert = async (id: string) => {
    if (!adminToken) return;
    try {
      await adminDeleteSecurityAlert(adminToken, id);
      await loadOverview(adminToken);
      showNotice('সিকিউরিটি অ্যালার্ট মুছে ফেলা হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'মুছে ফেলা যায়নি।');
    }
  };

  const handleSaveMaxStrikes = async () => {
    if (!adminToken) return;
    const nextStrikes = Math.max(1, Math.min(10, Number.parseInt(maxStrikesInput, 10) || 3));
    setSecurityBusy(true);
    try {
      await adminUpdateSettings(adminToken, {
        maxMultiAccountStrikes: nextStrikes,
      } as Partial<AppFeatures> & {maxMultiAccountStrikes: number});
      await loadOverview(adminToken);
      showNotice(`মাল্টি-অ্যাকাউন্ট স্ট্রাইক সীমা ${nextStrikes} নির্ধারণ করা হয়েছে।`);
    } catch (err) {
      showError(err instanceof Error ? err.message : 'স্ট্রাইক সীমা সংরক্ষণ করা যায়নি।');
    } finally {
      setSecurityBusy(false);
    }
  };

  const filteredUsers = useMemo(() => {
    if (!overview) return [];
    const q = userSearch.trim().toLowerCase();
    return overview.users.filter((u) => {
      if (userFilter === 'active' && (u.disabled || u.banned)) return false;
      if (userFilter === 'disabled' && !u.disabled) return false;
      if (userFilter === 'banned' && !u.banned) return false;
      if (userFilter === 'online' && !u.online) return false;
      if (!q) return true;
      return (
        u.username.toLowerCase().includes(q) ||
        (u.signupIp ?? '').toLowerCase().includes(q) ||
        (u.lastIp ?? '').toLowerCase().includes(q)
      );
    });
  }, [overview, userSearch, userFilter]);

  if (!status) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm text-slate-600 dark:bg-slate-950 dark:text-slate-400">
        অ্যাডমিন প্যানেল লোড হচ্ছে...
      </div>
    );
  }

  if (!adminToken || !overview) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 px-4 dark:bg-slate-950">
        <div className="w-full max-w-sm rounded-xl border border-slate-200 bg-white p-6 shadow-sm dark:border-slate-800 dark:bg-slate-900">
          <div className="flex items-center gap-2.5">
            <Shield className="h-5 w-5 text-blue-700 dark:text-blue-400" />
            <h1 className="font-display text-lg font-bold text-slate-900 dark:text-slate-100">
              {status.needsClaim ? 'অ্যাডমিন পাসওয়ার্ড সেটআপ' : 'অ্যাডমিন লগইন'}
            </h1>
          </div>
          <p className="mt-1.5 text-sm text-slate-600 dark:text-slate-400">
            {status.needsClaim
              ? 'প্রথমবার প্রবেশের জন্য একটি শক্তিশালী অ্যাডমিন পাসওয়ার্ড (কমপক্ষে ৮ অক্ষর) সেট করুন।'
              : 'কন্ট্রোল প্যানেলে প্রবেশ করতে অ্যাডমিন পাসওয়ার্ড দিন।'}
          </p>

          <form onSubmit={handleAuthSubmit} className="mt-5 space-y-3.5">
            <div>
              <label
                htmlFor="admin-pass"
                className="block text-sm font-medium text-slate-700 dark:text-slate-300"
              >
                পাসওয়ার্ড
              </label>
              <input
                id="admin-pass"
                type="password"
                required
                minLength={status.needsClaim ? 8 : 1}
                autoComplete={status.needsClaim ? 'new-password' : 'current-password'}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                className="mt-1 h-11 w-full rounded-lg border border-slate-300 bg-white px-3.5 text-sm text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
            </div>

            {status.needsClaim && (
              <div>
                <label
                  htmlFor="admin-pass-confirm"
                  className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                >
                  পাসওয়ার্ড নিশ্চিত করুন
                </label>
                <input
                  id="admin-pass-confirm"
                  type="password"
                  required
                  minLength={8}
                  autoComplete="new-password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  className="mt-1 h-11 w-full rounded-lg border border-slate-300 bg-white px-3.5 text-sm text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                />
              </div>
            )}

            {!status.needsClaim && adminCooldownSeconds > 0 && (
              <div
                role="alert"
                className="flex items-start gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-900 dark:border-amber-800/70 dark:bg-amber-950/50 dark:text-amber-200"
              >
                <Clock className="mt-0.5 h-4 w-4 shrink-0 text-amber-600 dark:text-amber-400" />
                <span>
                  নিরাপত্তা লক চালু: <strong>{formatCooldownDuration(adminCooldownSeconds)}</strong> পর আবার চেষ্টা করতে পারবেন।
                </span>
              </div>
            )}

            {authError && <p className="text-sm text-red-600 dark:text-red-400">{authError}</p>}

            <button
              type="submit"
              disabled={authBusy || (!status.needsClaim && adminCooldownSeconds > 0)}
              className="h-11 w-full rounded-lg bg-blue-700 text-sm font-semibold text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-60"
            >
              {authBusy
                ? 'যাচাই হচ্ছে...'
                : !status.needsClaim && adminCooldownSeconds > 0
                  ? `${formatCooldownDuration(adminCooldownSeconds)} অপেক্ষা করুন`
                  : status.needsClaim
                    ? 'পাসওয়ার্ড সেট করে প্রবেশ করুন'
                    : 'লগইন করুন'}
            </button>
          </form>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white/95 backdrop-blur-sm dark:border-slate-800 dark:bg-slate-950/95">
        <div className="mx-auto flex h-14 max-w-6xl items-center justify-between gap-4 px-4 sm:px-6">
          <div className="flex items-center gap-2.5">
            <Shield className="h-4 w-4 text-blue-700 dark:text-blue-400" />
            <span className="font-display text-base font-bold">BartaDrop Admin</span>
            {overview.settings.maintenanceMode && (
              <span className="text-xs font-semibold text-red-600 dark:text-red-400">
                · মেইনটেন্যান্স চালু
              </span>
            )}
          </div>
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={() => void loadOverview(adminToken)}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100"
            >
              <RefreshCw className="h-3.5 w-3.5" /> রিফ্রেশ
            </button>
            <button
              type="button"
              onClick={() => void handleLogout()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <LogOut className="h-3.5 w-3.5" /> লগআউট
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-6xl px-4 py-6 sm:px-6">
        {notice && (
          <div className="mb-4 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-sm text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-300">
            {notice}
          </div>
        )}
        {errorBanner && (
          <div className="mb-4 rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-800 dark:border-red-900/60 dark:bg-red-950/50 dark:text-red-300">
            {errorBanner}
          </div>
        )}

        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap gap-1 rounded-lg bg-slate-200/70 p-1 dark:bg-slate-800">
            {(
              [
                {id: 'overview', label: 'ওভারভিউ'},
                {
                  id: 'security',
                  label: `সিকিউরিটি${
                    (overview.stats.unresolvedAlerts ?? 0) > 0
                      ? ` (${overview.stats.unresolvedAlerts})`
                      : ''
                  }`,
                },
                {id: 'users', label: `ইউজার (${overview.stats.totalUsers})`},
                {id: 'outlook', label: `Outlook (${overview.outlookAccounts.length})`},
                {id: 'activation', label: `অ্যাক্টিভেশন কি (${overview.activationKeys.length})`},
                {id: 'domains', label: `ডোমেন (${overview.customDomains.length + overview.publicDomains.length})`},
                {id: 'settings', label: 'সকল সেটিংস'},
              ] as const
            ).map((item) => (
              <button
                key={item.id}
                type="button"
                onClick={() => setTab(item.id)}
                className={`whitespace-nowrap rounded-md px-3 py-1.5 text-xs font-semibold transition-colors sm:px-3.5 sm:text-sm ${
                  tab === item.id
                    ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                {item.label}
              </button>
            ))}
          </div>
        </div>

        {tab === 'overview' && (
          <div className="mt-6 space-y-6">
            {/* Live metrics grid */}
            <div className="grid grid-cols-2 gap-3 sm:gap-4 lg:grid-cols-4">
              {[
                {
                  label: 'মোট ইউজার',
                  value: overview.stats.totalUsers,
                  sub: `সক্রিয় ${overview.stats.activeUsers} · স্থগিত ${overview.stats.disabledUsers}`,
                },
                {
                  label: 'অনলাইন লগইন ইউজার',
                  value: overview.stats.activeLoggedInSessions,
                  sub: `লাইভ ইনবক্স সেশন ${overview.stats.activeSessions}`,
                },
                {
                  label: 'কাস্টম Cloudflare ডোমেন',
                  value: overview.stats.customDomains,
                  sub: `চালু ${overview.stats.enabledCustomDomains} · সাবডোমেন ${overview.stats.activeSubdomains}`,
                },
                {
                  label: 'সক্রিয় CF মেসেজ',
                  value: overview.stats.activeCloudflareMessages,
                  sub: `Gmail ${overview.stats.activeGmailConnections} · Outlook ${overview.stats.activeOutlookConnections}`,
                },
              ].map((stat) => (
                <div
                  key={stat.label}
                  className="rounded-xl border border-slate-200 bg-white p-4 sm:p-5 dark:border-slate-800 dark:bg-slate-900"
                >
                  <p className="text-xs font-medium text-slate-500 dark:text-slate-400">
                    {stat.label}
                  </p>
                  <p className="font-mono-addr mt-1.5 text-2xl font-bold text-slate-900 dark:text-slate-100">
                    {stat.value}
                  </p>
                  <p className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">
                    {stat.sub}
                  </p>
                </div>
              ))}
            </div>

            {/* Master ON/OFF Control Panel */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
                    সব ফিচার অন / অফ কন্ট্রোল
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    যে কোনো সুইচ চাপলেই সঙ্গে সঙ্গে পুরো সাইটে কার্যকর হবে।
                  </p>
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                {FEATURE_TOGGLES.map((item) => {
                  const isOn = Boolean(overview.settings[item.key]);
                  return (
                    <div
                      key={item.key}
                      className={`flex items-start justify-between gap-4 rounded-lg border p-3.5 transition-colors ${
                        item.dangerWhenOn && isOn
                          ? 'border-red-300 bg-red-50/70 dark:border-red-900/70 dark:bg-red-950/30'
                          : 'border-slate-200 bg-slate-50/50 dark:border-slate-800 dark:bg-slate-950/40'
                      }`}
                    >
                      <div className="min-w-0">
                        <p className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                          {item.title}{' '}
                          <span
                            className={`ml-1 text-[11px] font-medium ${
                              isOn
                                ? item.dangerWhenOn
                                  ? 'text-red-600 dark:text-red-400'
                                  : 'text-emerald-700 dark:text-emerald-400'
                                : 'text-slate-500'
                            }`}
                          >
                            ({isOn ? 'চালু' : 'বন্ধ'})
                          </span>
                        </p>
                        <p className="mt-0.5 text-xs leading-relaxed text-slate-600 dark:text-slate-400">
                          {item.description}
                        </p>
                      </div>
                      <Switch
                        checked={isOn}
                        dangerWhenOn={item.dangerWhenOn}
                        disabled={togglingKey === item.key}
                        label={item.title}
                        onClick={() => void handleToggleFeature(item.key, item.title)}
                      />
                    </div>
                  );
                })}
              </div>
            </section>
          </div>
        )}

        {tab === 'security' && (
          <div className="mt-6 space-y-6">
            {/* Security policy switches */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <ShieldAlert className="h-5 w-5 text-blue-700 dark:text-blue-400" />
                  <div>
                    <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                      নিরাপত্তা নীতি, লগইন গেট ও VPN নিয়ন্ত্রণ
                    </h2>
                    <p className="text-xs text-slate-500 dark:text-slate-400">
                      সবকিছুর নিয়ন্ত্রণ আপনার হাতে — যেকোনো সময় চালু বা বন্ধ করুন।
                    </p>
                  </div>
                </div>
                <div className="font-mono-addr text-xs text-slate-500 dark:text-slate-400">
                  ব্যানড {overview.stats.bannedUsers ?? 0} · লকড IP {overview.stats.lockedIps ?? 0} · অ্যালার্ট{' '}
                  {overview.stats.unresolvedAlerts ?? 0}
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
                {(
                  [
                    {
                      key: 'requireLoginGate',
                      title: 'কঠোর লগইন গেট',
                      desc: 'চালু থাকলে লগইন ছাড়া কেউ কিছু দেখতে পাবে না।',
                      dangerWhenOn: false,
                    },
                    {
                      key: 'enforceSingleAccount',
                      title: '১ ডিভাইস · ১ অ্যাকাউন্ট',
                      desc: 'ডুপ্লিকেট একাউন্টে স্ট্রাইক ও অটো-ব্যান চালু থাকে।',
                      dangerWhenOn: false,
                    },
                    {
                      key: 'blockVpnProxy',
                      title: 'VPN / প্রক্সি ব্লক',
                      desc: 'চালু থাকলে VPN/প্রক্সি দিয়ে প্রবেশ বন্ধ থাকবে।',
                      dangerWhenOn: true,
                    },
                  ] as const
                ).map((item) => {
                  const isOn = Boolean(overview.settings[item.key]);
                  return (
                    <div
                      key={item.key}
                      className={`flex items-start justify-between gap-3 rounded-lg border p-3.5 ${
                        item.dangerWhenOn && isOn
                          ? 'border-red-300 bg-red-50/70 dark:border-red-900/70 dark:bg-red-950/30'
                          : 'border-slate-200 bg-slate-50/60 dark:border-slate-800 dark:bg-slate-950/40'
                      }`}
                    >
                      <div className="min-w-0">
                        <p className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                          {item.title}
                        </p>
                        <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                          {item.desc}
                        </p>
                      </div>
                      <Switch
                        checked={isOn}
                        dangerWhenOn={item.dangerWhenOn}
                        disabled={togglingKey === item.key}
                        label={item.title}
                        onClick={() => void handleToggleFeature(item.key, item.title)}
                      />
                    </div>
                  );
                })}
              </div>

              <div className="mt-4 flex flex-wrap items-end gap-3 border-t border-slate-100 pt-4 dark:border-slate-800">
                <div>
                  <label
                    htmlFor="max-strikes-input"
                    className="block text-xs font-medium text-slate-700 dark:text-slate-300"
                  >
                    মাল্টি-অ্যাকাউন্ট স্ট্রাইক সীমা (কতবার পর উভয় আইডি ব্যান)
                  </label>
                  <input
                    id="max-strikes-input"
                    type="number"
                    min={1}
                    max={10}
                    value={maxStrikesInput}
                    onChange={(e) => setMaxStrikesInput(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-28 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <button
                  type="button"
                  disabled={securityBusy}
                  onClick={() => void handleSaveMaxStrikes()}
                  className="h-9 rounded-lg bg-blue-700 px-4 text-xs font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  স্ট্রাইক সীমা সংরক্ষণ
                </button>
              </div>
            </section>

            {/* Security alerts feed */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h2 className="mb-3 text-sm font-semibold text-slate-900 dark:text-slate-100">
                সিকিউরিটি অ্যালার্ট ({(overview.securityAlerts ?? []).length})
              </h2>
              {(overview.securityAlerts ?? []).length === 0 ? (
                <p className="py-6 text-center text-xs text-slate-500">
                  কোনো সিকিউরিটি অ্যালার্ট নেই।
                </p>
              ) : (
                <ul className="divide-y divide-slate-100 dark:divide-slate-800">
                  {(overview.securityAlerts ?? []).map((alert) => (
                    <li
                      key={alert.id}
                      className={`flex flex-wrap items-start justify-between gap-3 py-3 text-xs ${
                        alert.resolved ? 'opacity-60' : ''
                      }`}
                    >
                      <div className="min-w-0 flex-1 space-y-1">
                        <p className="font-semibold text-slate-900 dark:text-slate-100">
                          <span
                            className={
                              alert.severity === 'critical'
                                ? 'text-red-600 dark:text-red-400'
                                : 'text-amber-700 dark:text-amber-400'
                            }
                          >
                            {alert.severity === 'critical' ? 'জরুরি' : 'সতর্কতা'}
                          </span>
                          {' · '}
                          <span>{alert.message}</span>
                        </p>
                        <p className="font-mono-addr text-[11px] text-slate-500 dark:text-slate-400">
                          {new Date(alert.createdAt).toLocaleString('en-GB')}
                          {alert.ip ? ` · IP: ${alert.ip}` : ''}
                          {alert.username ? ` · ইউজার: ${alert.username}` : ''}
                          {alert.relatedUsername ? ` · পূর্ববর্তী: ${alert.relatedUsername}` : ''}
                        </p>
                      </div>
                      <div className="flex flex-wrap items-center gap-1.5">
                        {alert.relatedUserId && !alert.resolved && (
                          <button
                            type="button"
                            onClick={() =>
                              void handleUnbanUser(
                                alert.relatedUserId!,
                                alert.relatedUsername || 'ইউজার',
                              )
                            }
                            className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-100 dark:border-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-300"
                          >
                            <Unlock className="h-3 w-3" /> আনব্যান
                          </button>
                        )}
                        {!alert.resolved && (
                          <button
                            type="button"
                            onClick={() => void handleResolveAlert(alert.id)}
                            className="rounded-md border border-slate-200 px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                          >
                            সমাধান হয়েছে
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => void handleDeleteAlert(alert.id)}
                          aria-label="অ্যালার্ট মুছুন"
                          className="flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </li>
                  ))}
                </ul>
              )}
            </section>

            {/* Locked IPs + manual lock */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h2 className="mb-3 text-sm font-semibold text-slate-900 dark:text-slate-100">
                লক করা আইপি / ডিভাইস ({(overview.ipLocks ?? []).length})
              </h2>
              <form
                onSubmit={handleManualLockIp}
                className="mb-4 grid grid-cols-1 gap-2 sm:grid-cols-[200px_1fr_auto]"
              >
                <input
                  type="text"
                  required
                  value={manualLockIp}
                  onChange={(e) => setManualLockIp(e.target.value)}
                  placeholder="IP ঠিকানা (যেমন 203.0.113.5)"
                  className="font-mono-addr h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-950"
                />
                <input
                  type="text"
                  value={manualLockReason}
                  onChange={(e) => setManualLockReason(e.target.value)}
                  placeholder="কারণ (ঐচ্ছিক)"
                  className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-950"
                />
                <button
                  type="submit"
                  disabled={securityBusy}
                  className="inline-flex h-9 items-center justify-center gap-1.5 rounded-lg bg-red-700 px-3.5 text-xs font-semibold text-white hover:bg-red-800 disabled:opacity-60"
                >
                  <Lock className="h-3.5 w-3.5" /> IP লক করুন
                </button>
              </form>

              {(overview.ipLocks ?? []).length === 0 ? (
                <p className="py-5 text-center text-xs text-slate-500">
                  বর্তমানে কোনো আইপি লক করা নেই।
                </p>
              ) : (
                <ul className="divide-y divide-slate-100 dark:divide-slate-800">
                  {(overview.ipLocks ?? []).map((lock) => (
                    <li
                      key={lock.ip}
                      className="flex flex-wrap items-center justify-between gap-2 py-2.5 text-xs"
                    >
                      <div className="min-w-0">
                        <span className="font-mono-addr font-semibold text-red-700 dark:text-red-400">
                          {lock.ip}
                        </span>
                        <span className="ml-2 text-slate-600 dark:text-slate-400">
                          · {lock.reason || 'ব্যানড'}
                          {lock.relatedUsername ? ` · (${lock.relatedUsername})` : ''}
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => void handleUnlockIp(lock.ip)}
                        className="inline-flex items-center gap-1 rounded-md border border-emerald-300 px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50 dark:border-emerald-800 dark:text-emerald-300 dark:hover:bg-emerald-950/40"
                      >
                        <Unlock className="h-3 w-3" /> আনলক
                      </button>
                    </li>
                  ))}
                </ul>
              )}
            </section>

            {/* Recent strikes */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h2 className="mb-3 text-sm font-semibold text-slate-900 dark:text-slate-100">
                সাম্প্রতিক মাল্টি-অ্যাকাউন্ট স্ট্রাইক লগ ({(overview.multiAccountStrikes ?? []).length})
              </h2>
              {(overview.multiAccountStrikes ?? []).length === 0 ? (
                <p className="py-5 text-center text-xs text-slate-500">
                  কোনো ডুপ্লিকেট অ্যাকাউন্ট চেষ্টার রেকর্ড নেই।
                </p>
              ) : (
                <ul className="divide-y divide-slate-100 text-xs dark:divide-slate-800">
                  {(overview.multiAccountStrikes ?? []).map((st) => (
                    <li key={st.id} className="flex flex-wrap items-center justify-between gap-2 py-2.5">
                      <div>
                        <span className="font-mono-addr font-semibold text-amber-700 dark:text-amber-400">
                          স্ট্রাইক #{st.strikeNumber}
                        </span>
                        <span className="mx-2 text-slate-400">·</span>
                        <span>
                          বিদ্যমান <strong className="font-mono-addr">{st.existingUsername || '-'}</strong> → চেষ্টা{' '}
                          <strong className="font-mono-addr">{st.attemptedUsername || '-'}</strong>
                        </span>
                      </div>
                      <span className="font-mono-addr text-[11px] text-slate-500">
                        IP: {st.ip || '-'} · {new Date(st.createdAt).toLocaleString('en-GB')}
                      </span>
                    </li>
                  ))}
                </ul>
              )}
            </section>
          </div>
        )}

        {tab === 'users' && (
          <div className="mt-6 space-y-4">
            <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <div className="relative flex-1 sm:max-w-xs">
                <Search className="pointer-events-none absolute top-1/2 left-3 h-4 w-4 -translate-y-1/2 text-slate-400" />
                <input
                  type="search"
                  value={userSearch}
                  onChange={(e) => setUserSearch(e.target.value)}
                  placeholder="ইউজারনেম খুঁজুন..."
                  className="h-9 w-full rounded-lg border border-slate-200 bg-white pr-3 pl-9 text-sm focus:border-blue-600 focus:outline-none dark:border-slate-700 dark:bg-slate-900"
                />
              </div>

              <div className="flex flex-wrap items-center gap-1.5 text-xs">
                {(
                  [
                    {id: 'all', label: `সব (${overview.stats.totalUsers})`},
                    {id: 'active', label: `সক্রিয় (${overview.stats.activeUsers})`},
                    {id: 'online', label: `অনলাইন (${overview.stats.activeLoggedInSessions})`},
                    {id: 'banned', label: `ব্যানড (${overview.stats.bannedUsers ?? 0})`},
                    {id: 'disabled', label: `স্থগিত (${overview.stats.disabledUsers})`},
                  ] as const
                ).map((f) => (
                  <button
                    key={f.id}
                    type="button"
                    onClick={() => setUserFilter(f.id)}
                    className={`rounded-md border px-2.5 py-1 font-medium transition-colors ${
                      userFilter === f.id
                        ? 'border-blue-600 bg-blue-50 text-blue-700 dark:border-blue-500 dark:bg-blue-950/60 dark:text-blue-300'
                        : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-400'
                    }`}
                  >
                    {f.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
              <table className="w-full min-w-[860px] text-left text-sm">
                <thead className="border-b border-slate-200 bg-slate-50 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950">
                  <tr>
                    <th className="px-4 py-3 font-medium">ইউজারনেম</th>
                    <th className="px-4 py-3 font-medium">অবস্থা</th>
                    <th className="px-4 py-3 font-medium">ডোমেন / Outlook</th>
                    <th className="px-4 py-3 font-medium">অ্যাক্টিভেশন চালু</th>
                    <th className="px-4 py-3 font-medium">মেয়াদ ও দ্রুত অ্যাকশন</th>
                    <th className="px-4 py-3 text-right font-medium">অ্যাকশন</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {filteredUsers.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="px-4 py-8 text-center text-sm text-slate-500">
                        কোনো ইউজার পাওয়া যায়নি।
                      </td>
                    </tr>
                  ) : (
                    filteredUsers.map((u) => (
                      <tr key={u.id}>
                        <td className="px-4 py-3">
                          <div className="flex items-center gap-2">
                            <span
                              className={`h-2 w-2 rounded-full ${
                                u.online ? 'bg-emerald-500' : 'bg-slate-300 dark:bg-slate-700'
                              }`}
                              title={u.online ? 'অনলাইনে আছেন' : 'অফলাইন'}
                            />
                            <div>
                              <span className="font-mono-addr font-medium">{u.username}</span>
                              <p className="font-mono-addr text-[11px] text-slate-500">
                                যোগদান {new Date(u.createdAt).toLocaleDateString('en-GB')}
                                {(u.lastIp || u.signupIp) ? ` · IP: ${u.lastIp || u.signupIp}` : ''}
                              </p>
                            </div>
                          </div>
                        </td>
                        <td className="px-4 py-3 text-xs">
                          {u.banned ? (
                            <div>
                              <span className="font-semibold text-red-600 dark:text-red-400">ব্যানড</span>
                              {u.banReason && (
                                <p className="max-w-[160px] truncate text-[10px] text-slate-500" title={u.banReason}>
                                  {u.banReason}
                                </p>
                              )}
                            </div>
                          ) : u.disabled ? (
                            <span className="text-amber-700 dark:text-amber-400">স্থগিত</span>
                          ) : (
                            <span className="text-emerald-700 dark:text-emerald-400">সক্রিয়</span>
                          )}
                        </td>
                        <td className="font-mono-addr px-4 py-3 text-xs text-slate-600 dark:text-slate-400">
                          {u.domainCount} ডোমেন · {u.outlookCount} Outlook
                        </td>
                        <td className="px-4 py-3">
                          <div className="flex items-center gap-2">
                            <Switch
                              checked={u.activationRequired}
                              label={`${u.username} অ্যাক্টিভেশন বাধ্যতামূলক`}
                              onClick={() =>
                                void handleUserActivationUpdate(
                                  u.id,
                                  {activationRequired: !u.activationRequired},
                                  `${u.username}: অ্যাক্টিভেশন ${!u.activationRequired ? 'চালু' : 'বন্ধ'} করা হয়েছে।`,
                                )
                              }
                            />
                            <span className="text-[11px] text-slate-500">
                              {u.activationRequired ? 'চালু' : 'বন্ধ'}
                            </span>
                          </div>
                        </td>
                        <td className="px-4 py-3">
                          <div className="space-y-1.5">
                            <p
                              className={`font-mono-addr text-xs font-medium ${
                                u.isActivated
                                  ? 'text-emerald-700 dark:text-emerald-400'
                                  : 'text-slate-500 dark:text-slate-400'
                              }`}
                            >
                              {formatValidityRemaining(u.activatedUntil)}
                            </p>
                            <div className="flex flex-wrap items-center gap-1">
                              <button
                                type="button"
                                onClick={() =>
                                  void handleUserActivationUpdate(
                                    u.id,
                                    {extendDays: 7},
                                    `${u.username} এর মেয়াদ +৭ দিন বাড়ানো হয়েছে।`,
                                  )
                                }
                                className="rounded border border-slate-200 px-1.5 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                +৭দ
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  void handleUserActivationUpdate(
                                    u.id,
                                    {extendDays: 30},
                                    `${u.username} এর মেয়াদ +৩০ দিন বাড়ানো হয়েছে।`,
                                  )
                                }
                                className="rounded border border-slate-200 px-1.5 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                +৩০দ
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  void handleUserActivationUpdate(
                                    u.id,
                                    {lifetime: true},
                                    `${u.username} কে লাইফটাইম অ্যাক্টিভেশন দেওয়া হয়েছে।`,
                                  )
                                }
                                className="rounded border border-slate-200 px-1.5 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                লাইফটাইম
                              </button>
                              {u.activatedUntil !== null && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    void handleUserActivationUpdate(
                                      u.id,
                                      {clearActivation: true},
                                      `${u.username} এর অ্যাক্টিভেশন রিসেট করা হয়েছে।`,
                                    )
                                  }
                                  className="rounded border border-red-200 px-1.5 py-0.5 text-[11px] font-medium text-red-600 hover:bg-red-50 dark:border-red-900/60 dark:text-red-400 dark:hover:bg-red-950/40"
                                >
                                  রিসেট
                                </button>
                              )}
                            </div>
                          </div>
                        </td>
                        <td className="px-4 py-3 text-right">
                          <div className="inline-flex items-center gap-2">
                            {u.banned ? (
                              <button
                                type="button"
                                onClick={() => void handleUnbanUser(u.id, u.username)}
                                title="ব্যান ও আইপি লক খুলুন"
                                className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-2 py-1 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 dark:border-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-300"
                              >
                                <Unlock className="h-3 w-3" /> আনব্যান
                              </button>
                            ) : (
                              <button
                                type="button"
                                onClick={() => void handleBanUser(u.id, u.username)}
                                title="স্থায়ী ব্যান ও আইপি লক"
                                className="inline-flex items-center gap-1 rounded-md border border-red-200 px-2 py-1 text-xs font-medium text-red-700 hover:bg-red-50 dark:border-red-900/60 dark:text-red-400 dark:hover:bg-red-950/40"
                              >
                                <Ban className="h-3 w-3" /> ব্যান
                              </button>
                            )}
                            {u.online && (
                              <button
                                type="button"
                                onClick={() => void handleForceLogoutUser(u.id, u.username)}
                                title="ফোর্স লগআউট করান"
                                className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                <UserX className="h-3 w-3" /> লগআউট
                              </button>
                            )}
                            <Switch
                              checked={!u.disabled}
                              label={`${u.username} সক্রিয়/স্থগিত`}
                              onClick={() => void handleToggleUser(u.id, u.disabled)}
                            />
                            <button
                              type="button"
                              onClick={() => void handleDeleteUser(u.id)}
                              aria-label={`${u.username} মুছুন`}
                              className="flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {tab === 'outlook' && (
          <div className="mt-6 space-y-6">
            <form
              onSubmit={handleAddOutlookAccounts}
              className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
            >
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div className="flex items-start gap-2.5">
                  <Mail className="mt-0.5 h-5 w-5 shrink-0 text-blue-700 dark:text-blue-400" />
                  <div>
                    <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                      Outmail / Outlook বাল্ক আপলোড (সব ফরম্যাট সাপোর্টেড)
                    </h2>
                    <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                      <span className="font-mono-addr">XLSX XLS ODS TSV CSV JSON | : :: ; , Tab ---- Space</span> — Google Sheet / Excel ফাইল আপলোড বা সরাসরি কপি-পেস্ট করুন। যেকোনো অর্ডারে দিলেই অটোমেটিক শনাক্ত হয় এবং পাসওয়ার্ড ব্রাউজারেই বাদ পড়ে।
                    </p>
                  </div>
                </div>
                <div>
                  <input
                    ref={adminOutlookFileRef}
                    type="file"
                    accept={OUTLOOK_UPLOAD_ACCEPT}
                    onChange={handleAdminOutlookFileChange}
                    className="hidden"
                  />
                  <button
                    type="button"
                    onClick={() => adminOutlookFileRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    ফাইল আপলোড (.xlsx/.csv/.txt/.json)
                  </button>
                </div>
              </div>

              <textarea
                rows={5}
                required
                spellCheck={false}
                value={outlookBulkText}
                onChange={(e) => setOutlookBulkText(e.target.value)}
                placeholder={'যেকোনো ফরম্যাটে পেস্ট বা Excel / Google Sheet (.xlsx, .xls, .ods, .csv, .tsv) আপলোড করুন:\nuser1@outlook.com|M.C501_...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx\nuser2@hotmail.com:password:client_id:refresh_token\nuser3@live.com----password----token----client_id  অথবা  Google Sheet থেকে কপি-পেস্ট / JSON'}
                className="font-mono-addr w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />

              {adminOutlookPreview && (
                <p className="text-xs text-slate-600 dark:text-slate-400">
                  শনাক্ত হয়েছে:{' '}
                  <span className="font-mono-addr font-semibold text-emerald-700 dark:text-emerald-400">
                    {adminOutlookPreview.entries.length} টি অ্যাকাউন্ট
                  </span>
                  {adminOutlookPreview.duplicateCount > 0 && (
                    <span> · ডুপ্লিকেট {adminOutlookPreview.duplicateCount}</span>
                  )}
                  {adminOutlookPreview.invalidLines.length > 0 && (
                    <span className="text-amber-700 dark:text-amber-400">
                      {' '}
                      · অসম্পূর্ণ লাইন {adminOutlookPreview.invalidLines.length}
                    </span>
                  )}
                </p>
              )}

              <div className="space-y-3">
                <div>
                  <p className="mb-1.5 text-xs font-medium text-slate-700 dark:text-slate-300">
                    কে এই Outlook অ্যাকাউন্টগুলো দেখতে পাবে?
                  </p>
                  <div className="inline-flex flex-wrap gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-800">
                    {(
                      [
                        {id: 'all', label: 'সকল ইউজার'},
                        {id: 'selected', label: 'নির্দিষ্ট ইউজার'},
                        {id: 'admin', label: 'শুধু অ্যাডমিন'},
                      ] as const
                    ).map((opt) => (
                      <button
                        key={opt.id}
                        type="button"
                        onClick={() => setOutlookVisibility(opt.id)}
                        className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors ${
                          outlookVisibility === opt.id
                            ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                            : 'text-slate-600 hover:text-slate-900 dark:text-slate-400'
                        }`}
                      >
                        {opt.label}
                      </button>
                    ))}
                  </div>
                </div>

                {outlookVisibility === 'selected' && (
                  <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 dark:border-slate-800 dark:bg-slate-950">
                    <p className="mb-2 text-xs font-medium text-slate-700 dark:text-slate-300">
                      অনুমোদিত ইউজার নির্বাচন করুন ({outlookAssignedIds.length} জন নির্বাচিত)
                    </p>
                    {overview.users.length === 0 ? (
                      <p className="text-xs text-slate-500">এখনো কোনো রেজিস্টার্ড ইউজার নেই।</p>
                    ) : (
                      <div className="grid max-h-40 grid-cols-2 gap-1.5 overflow-y-auto sm:grid-cols-3 md:grid-cols-4">
                        {overview.users.map((u) => {
                          const checked = outlookAssignedIds.includes(u.id);
                          return (
                            <label
                              key={u.id}
                              className={`flex cursor-pointer items-center gap-2 rounded-md border px-2.5 py-1.5 text-xs transition-colors ${
                                checked
                                  ? 'border-blue-600 bg-blue-50 text-blue-800 dark:border-blue-500 dark:bg-blue-950/60 dark:text-blue-200'
                                  : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                              }`}
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={() =>
                                  setOutlookAssignedIds((prev) =>
                                    prev.includes(u.id)
                                      ? prev.filter((id) => id !== u.id)
                                      : [...prev, u.id],
                                  )
                                }
                                className="h-3.5 w-3.5 accent-blue-600"
                              />
                              <span className="font-mono-addr truncate">{u.username}</span>
                            </label>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}

                <div className="flex flex-wrap items-center justify-between gap-3">
                  <label className="inline-flex cursor-pointer items-center gap-2 text-xs text-slate-600 dark:text-slate-400">
                    <input
                      type="checkbox"
                      checked={outlookSkipVerify}
                      onChange={(e) => setOutlookSkipVerify(e.target.checked)}
                      className="h-3.5 w-3.5 accent-blue-600"
                    />
                    লাইভ ভেরিফিকেশন ছাড়াই দ্রুত সংরক্ষণ করুন
                  </label>
                  <button
                    type="submit"
                    disabled={outlookBusy || !outlookBulkText.trim()}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-blue-700 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                  >
                    <Plus className="h-4 w-4" />
                    {outlookBusy && outlookProgress
                      ? `আপলোড হচ্ছে... ${outlookProgress.done}/${outlookProgress.total}`
                      : 'বাল্ক আপলোড করুন'}
                  </button>
                </div>
              </div>

              {outlookReport && (
                <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs dark:border-slate-800 dark:bg-slate-950">
                  <p className="font-medium text-emerald-700 dark:text-emerald-400">
                    সফলভাবে যুক্ত: {outlookReport.added.length} টি
                  </p>
                  {outlookReport.failed.length > 0 && (
                    <ul className="mt-1.5 space-y-0.5 text-red-600 dark:text-red-400">
                      {outlookReport.failed.map((f, idx) => (
                        <li key={`${f.email}-${idx}`}>
                          <span className="font-mono-addr">{f.email}</span> — {f.error}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              )}
            </form>

            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="mb-3 flex items-center justify-between gap-2">
                <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                  সংরক্ষিত Outlook অ্যাকাউন্ট ({overview.outlookAccounts.length})
                </h2>
                <span className="text-xs text-slate-500">মুছে না ফেলা পর্যন্ত স্থায়ীভাবে থাকে</span>
              </div>

              {overview.outlookAccounts.length === 0 ? (
                <p className="py-8 text-center text-xs text-slate-500">
                  এখনো কোনো Outlook অ্যাকাউন্ট সংরক্ষিত নেই।
                </p>
              ) : (
                <ul className="divide-y divide-slate-100 dark:divide-slate-800">
                  {overview.outlookAccounts.map((acc) => {
                    const isEditing = editingOutlookId === acc.id;
                    const assignedNames = acc.assignedUserIds
                      .map((uid) => overview.users.find((u) => u.id === uid)?.username ?? uid.slice(0, 6))
                      .join(', ');
                    return (
                      <li key={acc.id} className="py-3.5">
                        <div className="flex flex-wrap items-start justify-between gap-3">
                          <div className="min-w-0">
                            <p className="font-mono-addr text-sm font-semibold text-slate-900 dark:text-slate-100">
                              {acc.email}
                            </p>
                            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                              {acc.isAdminManaged ? 'অ্যাডমিন প্রদত্ত' : `মালিক: ${acc.ownerUsername}`}
                              {acc.mode ? ` · ${acc.mode.toUpperCase()}` : ''}
                              {' · '}
                              <span className="font-medium text-slate-700 dark:text-slate-300">
                                {VISIBILITY_LABELS[acc.visibility]}
                              </span>
                              {acc.visibility === 'selected' && ` (${acc.assignedUserIds.length} জন)`}
                            </p>
                            {acc.visibility === 'selected' && assignedNames && (
                              <p className="font-mono-addr mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
                                অনুমোদিত: {assignedNames}
                              </p>
                            )}
                          </div>
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() =>
                                isEditing ? setEditingOutlookId(null) : startEditOutlook(acc)
                              }
                              className="rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                            >
                              {isEditing ? 'বাতিল' : 'অ্যাক্সেস পরিবর্তন'}
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleDeleteOutlook(acc.id, acc.email)}
                              aria-label={`${acc.email} মুছুন`}
                              className="flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </div>

                        {isEditing && (
                          <div className="mt-3 space-y-3 rounded-lg border border-slate-200 bg-slate-50 p-3 dark:border-slate-800 dark:bg-slate-950">
                            <div className="inline-flex flex-wrap gap-1 rounded-lg bg-slate-200/70 p-1 dark:bg-slate-800">
                              {(
                                [
                                  {id: 'all', label: 'সকল ইউজার'},
                                  {id: 'selected', label: 'নির্দিষ্ট ইউজার'},
                                  {id: 'admin', label: 'শুধু অ্যাডমিন'},
                                ] as const
                              ).map((opt) => (
                                <button
                                  key={opt.id}
                                  type="button"
                                  onClick={() => setEditOutlookVis(opt.id)}
                                  className={`rounded-md px-2.5 py-1 text-xs font-medium ${
                                    editOutlookVis === opt.id
                                      ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                                      : 'text-slate-600 dark:text-slate-400'
                                  }`}
                                >
                                  {opt.label}
                                </button>
                              ))}
                            </div>

                            {editOutlookVis === 'selected' && (
                              <div className="grid max-h-36 grid-cols-2 gap-1.5 overflow-y-auto sm:grid-cols-3 md:grid-cols-4">
                                {overview.users.map((u) => {
                                  const checked = editOutlookUsers.includes(u.id);
                                  return (
                                    <label
                                      key={u.id}
                                      className={`flex cursor-pointer items-center gap-1.5 rounded border px-2 py-1 text-xs ${
                                        checked
                                          ? 'border-blue-600 bg-blue-50 text-blue-800 dark:border-blue-500 dark:bg-blue-950/60 dark:text-blue-200'
                                          : 'border-slate-200 bg-white text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                                      }`}
                                    >
                                      <input
                                        type="checkbox"
                                        checked={checked}
                                        onChange={() =>
                                          setEditOutlookUsers((prev) =>
                                            prev.includes(u.id)
                                              ? prev.filter((id) => id !== u.id)
                                              : [...prev, u.id],
                                          )
                                        }
                                        className="h-3.5 w-3.5 accent-blue-600"
                                      />
                                      <span className="font-mono-addr truncate">{u.username}</span>
                                    </label>
                                  );
                                })}
                              </div>
                            )}

                            <div className="flex justify-end">
                              <button
                                type="button"
                                onClick={() => void handleSaveOutlookAccess(acc.id)}
                                className="rounded-lg bg-blue-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-blue-800"
                              >
                                সংরক্ষণ করুন
                              </button>
                            </div>
                          </div>
                        )}
                      </li>
                    );
                  })}
                </ul>
              )}
            </section>
          </div>
        )}

        {tab === 'activation' && (
          <div className="mt-6 space-y-6">
            {/* Master activation switches */}
            <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
              <div className="flex items-start justify-between gap-4 rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
                <div>
                  <p className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    অ্যাক্টিভেশন কি সিস্টেম ({overview.settings.enableActivationKeys ? 'চালু' : 'বন্ধ'})
                  </p>
                  <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                    চালু করলে ইউজারদের হেডারে আলাদা অ্যাক্টিভেশন কি অপশন দেখাবে। বন্ধ থাকলে লুকানো থাকবে।
                  </p>
                </div>
                <Switch
                  checked={overview.settings.enableActivationKeys}
                  disabled={togglingKey === 'enableActivationKeys'}
                  label="অ্যাক্টিভেশন কি সিস্টেম"
                  onClick={() =>
                    void handleToggleFeature('enableActivationKeys', 'অ্যাক্টিভেশন কি সিস্টেম')
                  }
                />
              </div>

              <div className="flex items-start justify-between gap-4 rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
                <div>
                  <p className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    সবার জন্য বাধ্যতামূলক ({overview.settings.requireActivationGlobally ? 'চালু' : 'বন্ধ'})
                  </p>
                  <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                    বন্ধ থাকলে ইউজার ট্যাবে নির্দিষ্ট ইউজারের জন্য আলাদাভাবে চালু বা বন্ধ করতে পারবেন।
                  </p>
                </div>
                <Switch
                  checked={overview.settings.requireActivationGlobally}
                  disabled={togglingKey === 'requireActivationGlobally'}
                  label="সবার জন্য অ্যাক্টিভেশন বাধ্যতামূলক"
                  onClick={() =>
                    void handleToggleFeature(
                      'requireActivationGlobally',
                      'সবার জন্য অ্যাক্টিভেশন বাধ্যতামূলক',
                    )
                  }
                />
              </div>
            </div>

            {/* Key generator form */}
            <form
              onSubmit={handleCreateActivationKeys}
              className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
            >
              <div className="flex items-start gap-2.5">
                <KeyRound className="mt-0.5 h-5 w-5 shrink-0 text-blue-700 dark:text-blue-400" />
                <div>
                  <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    নতুন অ্যাক্টিভেশন কি তৈরি করুন
                  </h2>
                  <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                    মেয়াদ (১ দিন থেকে লাইফটাইম), সর্বোচ্চ ব্যবহার, নির্দিষ্ট ইউজার এবং কি-এর শেষ তারিখ সেট করুন।
                  </p>
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
                <div>
                  <label htmlFor="key-count" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    সংখ্যা (১–৫০)
                  </label>
                  <input
                    id="key-count"
                    type="number"
                    min={1}
                    max={50}
                    value={keyCount}
                    onChange={(e) => setKeyCount(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label htmlFor="key-prefix" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    প্রিফিক্স
                  </label>
                  <input
                    id="key-prefix"
                    type="text"
                    maxLength={12}
                    value={keyPrefix}
                    onChange={(e) => setKeyPrefix(e.target.value.toUpperCase())}
                    className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm uppercase dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label htmlFor="key-max-uses" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    সর্বোচ্চ ব্যবহার (০ = সীমাহীন)
                  </label>
                  <input
                    id="key-max-uses"
                    type="number"
                    min={0}
                    value={keyMaxUses}
                    onChange={(e) => setKeyMaxUses(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label htmlFor="key-assigned-user" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    নির্দিষ্ট ইউজার (ঐচ্ছিক)
                  </label>
                  <select
                    id="key-assigned-user"
                    value={keyAssignedUserId}
                    onChange={(e) => setKeyAssignedUserId(e.target.value)}
                    className="mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-2.5 text-sm dark:border-slate-700 dark:bg-slate-950"
                  >
                    <option value="">সকল ইউজারের জন্য</option>
                    {overview.users.map((u) => (
                      <option key={u.id} value={u.id}>
                        {u.username}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <p className="mb-1.5 text-xs font-medium text-slate-700 dark:text-slate-300">
                  অ্যাক্টিভেশনের মেয়াদ (দিন, ০ = লাইফটাইম)
                </p>
                <div className="flex flex-wrap items-center gap-1.5">
                  {DURATION_PRESETS.map((p) => {
                    const active = keyDurationDays === String(p.days);
                    return (
                      <button
                        key={p.days}
                        type="button"
                        onClick={() => setKeyDurationDays(String(p.days))}
                        className={`rounded-md border px-2.5 py-1 text-xs font-medium transition-colors ${
                          active
                            ? 'border-blue-600 bg-blue-50 text-blue-700 dark:border-blue-500 dark:bg-blue-950/60 dark:text-blue-300'
                            : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-400'
                        }`}
                      >
                        {p.label}
                      </button>
                    );
                  })}
                  <input
                    type="number"
                    min={0}
                    max={3650}
                    aria-label="কাস্টম দিন"
                    value={keyDurationDays}
                    onChange={(e) => setKeyDurationDays(e.target.value)}
                    className="font-mono-addr h-7 w-20 rounded-md border border-slate-300 bg-white px-2 text-xs dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
                {Number.parseInt(keyCount, 10) === 1 && (
                  <div>
                    <label htmlFor="key-custom-code" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                      কাস্টম কোড (ঐচ্ছিক)
                    </label>
                    <input
                      id="key-custom-code"
                      type="text"
                      value={keyCustomCode}
                      onChange={(e) => setKeyCustomCode(e.target.value.toUpperCase())}
                      placeholder="BDROP-VIP-2026"
                      className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-xs uppercase dark:border-slate-700 dark:bg-slate-950"
                    />
                  </div>
                )}
                <div>
                  <label htmlFor="key-expires" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    কি মেয়াদোত্তীর্ণ তারিখ (ঐচ্ছিক)
                  </label>
                  <input
                    id="key-expires"
                    type="datetime-local"
                    value={keyExpiresAt}
                    onChange={(e) => setKeyExpiresAt(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-2.5 text-xs dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label htmlFor="key-label" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    লেবেল (ঐচ্ছিক)
                  </label>
                  <input
                    id="key-label"
                    type="text"
                    value={keyLabel}
                    onChange={(e) => setKeyLabel(e.target.value)}
                    placeholder="মাসিক প্যাকেজ"
                    className="mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label htmlFor="key-note" className="block text-xs font-medium text-slate-700 dark:text-slate-300">
                    নোট (ঐচ্ছিক)
                  </label>
                  <input
                    id="key-note"
                    type="text"
                    value={keyNote}
                    onChange={(e) => setKeyNote(e.target.value)}
                    placeholder="কাস্টমার নাম বা রেফারেন্স"
                    className="mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
              </div>

              <div className="flex justify-end">
                <button
                  type="submit"
                  disabled={keyBusy}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-blue-700 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  <Plus className="h-4 w-4" />
                  {keyBusy ? 'তৈরি হচ্ছে...' : 'কি তৈরি করুন'}
                </button>
              </div>

              {lastCreatedKeys.length > 0 && (
                <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 p-3 dark:border-emerald-900/60 dark:bg-emerald-950/40">
                  <div className="mb-2 flex items-center justify-between gap-2">
                    <span className="text-xs font-semibold text-emerald-800 dark:text-emerald-300">
                      নতুন তৈরি কি ({lastCreatedKeys.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        void navigator.clipboard?.writeText(lastCreatedKeys.join('\n'));
                        showNotice('সব নতুন কি কপি করা হয়েছে।');
                      }}
                      className="inline-flex items-center gap-1 rounded border border-emerald-300 bg-white px-2 py-0.5 text-[11px] font-medium text-emerald-800 dark:border-emerald-800 dark:bg-slate-900 dark:text-emerald-300"
                    >
                      <Copy className="h-3 w-3" /> সব কপি
                    </button>
                  </div>
                  <div className="font-mono-addr max-h-28 overflow-y-auto text-xs text-slate-900 dark:text-slate-100">
                    {lastCreatedKeys.join('\n').split('\n').map((c) => (
                      <div key={c} className="select-all py-0.5">
                        {c}
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </form>

            {/* Keys table */}
            <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
              <table className="w-full min-w-[780px] text-left text-sm">
                <thead className="border-b border-slate-200 bg-slate-50 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950">
                  <tr>
                    <th className="px-4 py-3 font-medium">কোড</th>
                    <th className="px-4 py-3 font-medium">অবস্থা</th>
                    <th className="px-4 py-3 font-medium">মেয়াদ</th>
                    <th className="px-4 py-3 font-medium">ব্যবহার</th>
                    <th className="px-4 py-3 font-medium">ইউজার</th>
                    <th className="px-4 py-3 text-right font-medium">অ্যাকশন</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {overview.activationKeys.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="px-4 py-8 text-center text-xs text-slate-500">
                        এখনো কোনো অ্যাক্টিভেশন কি তৈরি করা হয়নি।
                      </td>
                    </tr>
                  ) : (
                    overview.activationKeys.map((k) => {
                      const stateMeta = KEY_STATE_META[k.effectiveState];
                      return (
                        <tr key={k.id}>
                          <td className="px-4 py-3">
                            <div className="flex items-center gap-1.5">
                              <span className="font-mono-addr font-semibold text-slate-900 dark:text-slate-100">
                                {k.code}
                              </span>
                              <button
                                type="button"
                                aria-label={`${k.code} কপি`}
                                onClick={() => {
                                  void navigator.clipboard?.writeText(k.code);
                                  showNotice(`${k.code} কপি হয়েছে।`);
                                }}
                                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
                              >
                                <Copy className="h-3 w-3" />
                              </button>
                            </div>
                            {(k.label || k.note) && (
                              <p className="mt-0.5 text-[11px] text-slate-500">
                                {[k.label, k.note].filter(Boolean).join(' · ')}
                              </p>
                            )}
                          </td>
                          <td className={`px-4 py-3 text-xs font-medium ${stateMeta.className}`}>
                            {stateMeta.label}
                          </td>
                          <td className="px-4 py-3 text-xs text-slate-600 dark:text-slate-400">
                            <p className="font-medium text-slate-900 dark:text-slate-100">
                              {k.durationDays === 0 ? 'লাইফটাইম' : `${k.durationDays} দিন`}
                            </p>
                            {k.expiresAt && (
                              <p className="font-mono-addr text-[11px] text-slate-500">
                                শেষ: {new Date(k.expiresAt).toLocaleDateString('en-GB')}
                              </p>
                            )}
                          </td>
                          <td className="font-mono-addr px-4 py-3 text-xs text-slate-600 dark:text-slate-400">
                            {k.usedCount} / {k.maxUses === 0 ? '∞' : k.maxUses}
                          </td>
                          <td className="font-mono-addr px-4 py-3 text-xs text-slate-600 dark:text-slate-400">
                            {k.assignedUsername ?? 'সবার জন্য'}
                          </td>
                          <td className="px-4 py-3 text-right">
                            <div className="inline-flex items-center gap-2">
                              <button
                                type="button"
                                onClick={() => void handleToggleKeyStatus(k.id, k.status)}
                                className="rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                {k.status === 'active' ? 'বাতিল করুন' : 'চালু করুন'}
                              </button>
                              <button
                                type="button"
                                onClick={() => void handleDeleteActivationKey(k.id, k.code)}
                                aria-label={`${k.code} মুছুন`}
                                className="flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Recent redemptions */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h3 className="mb-3 text-sm font-semibold text-slate-900 dark:text-slate-100">
                সাম্প্রতিক রিডিম লগ ({overview.activationRedemptions.length})
              </h3>
              {overview.activationRedemptions.length === 0 ? (
                <p className="py-4 text-center text-xs text-slate-500">
                  এখনো কোনো অ্যাক্টিভেশন কি ব্যবহার করা হয়নি।
                </p>
              ) : (
                <ul className="divide-y divide-slate-100 text-xs dark:divide-slate-800">
                  {overview.activationRedemptions.map((r) => (
                    <li key={r.id} className="flex flex-wrap items-center justify-between gap-2 py-2.5">
                      <div>
                        <span className="font-mono-addr font-semibold text-slate-900 dark:text-slate-100">
                          {r.keyCode}
                        </span>
                        <span className="mx-2 text-slate-400">·</span>
                        <span className="font-mono-addr text-slate-700 dark:text-slate-300">
                          {r.username}
                        </span>
                      </div>
                      <div className="font-mono-addr text-slate-500 dark:text-slate-400">
                        {new Date(r.redeemedAt).toLocaleString('en-GB')} ·{' '}
                        {r.validUntil === -1
                          ? 'লাইফটাইম'
                          : `মেয়াদ ${new Date(r.validUntil).toLocaleDateString('en-GB')}`}
                      </div>
                    </li>
                  ))}
                </ul>
              )}
            </section>
          </div>
        )}

        {tab === 'domains' && (
          <div className="mt-6 space-y-6">
            {/* Automatic Cloudflare Token Vault & Render/Railway Env Sync */}
            <div className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    Cloudflare অটো-ভল্ট ও Render / Railway Auto-Env সিঙ্ক
                  </h2>
                  <p className="mt-0.5 text-xs text-slate-500">
                    টোকেন একবার দিলেই AES-256 এনক্রিপ্টেড ভল্টে সেভ হয়ে সব ডোমেনে অটোমেটিক কাজ করবে। Render/Railway Host API Key সেট থাকলে সরাসরি প্ল্যাটফর্মের Env-এ অটো-সিঙ্ক হবে।
                  </p>
                </div>
                <span
                  className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-semibold ${
                    cfVault?.configured
                      ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                      : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
                  }`}
                >
                  {cfVault?.configured
                    ? cfVault.source === 'env'
                      ? 'Env Active'
                      : 'Vault Active'
                    : 'সেট করা হয়নি'}
                </span>
              </div>

              {cfVault?.configured && (
                <div className="mt-3 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5 text-xs dark:border-emerald-900/60 dark:bg-emerald-950/30">
                  <div className="space-y-0.5">
                    <p className="font-mono-addr font-semibold text-emerald-900 dark:text-emerald-200">
                      Token: {cfVault.maskedToken}
                      {cfVault.accountId ? ` · Account: ${cfVault.accountId}` : ''}
                    </p>
                    <p className="text-[11px] text-emerald-800 dark:text-emerald-300">
                      {cfVault.zones.length > 0
                        ? `শনাক্তকৃত জোন: ${cfVault.zones.join(', ')}`
                        : 'স্বয়ংক্রিয় ডোমেন সেটআপের জন্য প্রস্তুত'}
                      {cfVault.autoSyncSupported
                        ? ` · Auto-Sync: ${cfVault.hostPlatform.toUpperCase()}`
                        : ' · Host API Key পেলে Render/Railway-এ অটো-সিঙ্ক হবে'}
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => void handleExportCloudflareEnv('copy')}
                      className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-xs font-medium text-emerald-800 hover:bg-emerald-50 dark:border-emerald-800 dark:bg-slate-900 dark:text-emerald-300"
                    >
                      <Copy className="h-3 w-3" /> .env কপি
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleExportCloudflareEnv('download')}
                      className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-xs font-medium text-emerald-800 hover:bg-emerald-50 dark:border-emerald-800 dark:bg-slate-900 dark:text-emerald-300"
                    >
                      .env ডাউনলোড
                    </button>
                    {cfVault.source === 'vault' && (
                      <button
                        type="button"
                        disabled={vaultBusy}
                        onClick={() => void handleDeleteCloudflareVault()}
                        className="inline-flex items-center gap-1 rounded-md border border-red-200 bg-white px-2.5 py-1 text-xs font-medium text-red-700 hover:bg-red-50 disabled:opacity-50 dark:border-red-900/60 dark:bg-slate-900 dark:text-red-400"
                      >
                        <Trash2 className="h-3 w-3" /> মুছুন
                      </button>
                    )}
                  </div>
                </div>
              )}

              <form onSubmit={handleSaveCloudflareVault} className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-[1fr_220px_auto]">
                <input
                  type="password"
                  required
                  autoComplete="off"
                  value={vaultTokenInput}
                  onChange={(e) => setVaultTokenInput(e.target.value)}
                  placeholder="Cloudflare API Token (একবার দিন, সব অটোমেটিক হবে)"
                  className="font-mono-addr h-10 rounded-lg border border-slate-300 bg-white px-3.5 text-xs dark:border-slate-700 dark:bg-slate-950"
                />
                <input
                  type="text"
                  autoComplete="off"
                  value={vaultAccountIdInput}
                  onChange={(e) => setVaultAccountIdInput(e.target.value)}
                  placeholder="Account ID (অটো-ডিটেক্ট হবে)"
                  className="font-mono-addr h-10 rounded-lg border border-slate-300 bg-white px-3.5 text-xs dark:border-slate-700 dark:bg-slate-950"
                />
                <button
                  type="submit"
                  disabled={vaultBusy}
                  className="inline-flex h-10 items-center justify-center rounded-lg bg-slate-900 px-4 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-60 dark:bg-blue-600 dark:hover:bg-blue-500"
                >
                  {vaultBusy ? 'সংরক্ষণ হচ্ছে...' : 'অটো সেভ ও সিঙ্ক'}
                </button>
              </form>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="text-sm font-semibold">গ্লোবাল ও ইউজার Cloudflare ডোমেন</h2>
                  <p className="text-xs text-slate-500">
                    এখানে নতুন গ্লোবাল ডোমেন যোগ করতে পারবেন অথবা যে কোনো ডোমেন চালু/বন্ধ করতে পারবেন।
                  </p>
                </div>
              </div>
              <form onSubmit={handleAddGlobalDomain} className="mt-3 space-y-3">
                <div className="flex flex-col gap-2 sm:flex-row">
                  <input
                    type="text"
                    required
                    value={newDomain}
                    onChange={(e) => setNewDomain(e.target.value)}
                    placeholder="mail.yourdomain.com"
                    className="font-mono-addr h-10 flex-1 rounded-lg border border-slate-300 bg-white px-3.5 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                  <button
                    type="submit"
                    disabled={busy}
                    className="inline-flex h-10 items-center justify-center gap-1.5 rounded-lg bg-blue-700 px-4 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                  >
                    <Plus className="h-4 w-4" /> গ্লোবাল যোগ করুন
                  </button>
                </div>

                <div>
                  <button
                    type="button"
                    onClick={() => setDomainCfOpen((v) => !v)}
                    className="inline-flex items-center gap-1 text-xs font-medium text-blue-700 hover:underline dark:text-blue-400"
                  >
                    {domainCfOpen ? (
                      <ChevronUp className="h-3.5 w-3.5" />
                    ) : (
                      <ChevronDown className="h-3.5 w-3.5" />
                    )}
                    স্বয়ংক্রিয় Cloudflare API সেটআপ (ঐচ্ছিক)
                  </button>

                  {domainCfOpen && (
                    <div className="mt-2 grid grid-cols-1 gap-2 rounded-lg border border-slate-200 bg-slate-50 p-3 sm:grid-cols-2 dark:border-slate-800 dark:bg-slate-950">
                      <input
                        type="password"
                        autoComplete="off"
                        value={domainCfToken}
                        onChange={(e) => setDomainCfToken(e.target.value)}
                        placeholder="Cloudflare API Token (অটো-ভল্ট ও Env-এ সেভ হবে)"
                        className="font-mono-addr h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-900"
                      />
                      <input
                        type="text"
                        autoComplete="off"
                        value={domainCfAccountId}
                        onChange={(e) => setDomainCfAccountId(e.target.value)}
                        placeholder="Cloudflare Account ID (ঐচ্ছিক)"
                        className="font-mono-addr h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs dark:border-slate-700 dark:bg-slate-900"
                      />
                      <p className="text-[11px] text-slate-500 sm:col-span-2">
                        ওপরের ভল্টে টোকেন সেভ থাকলে এখানে খালি রাখলেও স্বয়ংক্রিয়ভাবে সবকিছু সেটআপ হবে। নতুন টোকেন দিলে তা এনক্রিপ্টেড ভল্টে সেভ ও Render/Railway-এ অটো-সিঙ্ক হবে।
                      </p>
                    </div>
                  )}
                </div>

                {domainAutoSetup && (
                  <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs dark:border-slate-800 dark:bg-slate-950">
                    <p className="mb-1.5 font-semibold text-slate-900 dark:text-slate-100">
                      Cloudflare অটো-সেটআপ রিপোর্ট
                    </p>
                    <ul className="space-y-1">
                      {domainAutoSetup.steps.map((st) => (
                        <li key={st.step} className="flex items-start gap-1.5">
                          {st.ok ? (
                            <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" />
                          ) : (
                            <XCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-red-600 dark:text-red-400" />
                          )}
                          <span>
                            <strong className="font-medium">{st.label}:</strong> {st.detail}
                          </span>
                        </li>
                      ))}
                    </ul>
                  </div>
                )}
              </form>

              <ul className="mt-4 divide-y divide-slate-100 dark:divide-slate-800">
                {overview.customDomains.length === 0 ? (
                  <li className="py-6 text-center text-xs text-slate-500">
                    এখনো কোনো Cloudflare ডোমেন যুক্ত নেই।
                  </li>
                ) : (
                  overview.customDomains.map((d) => (
                    <li key={d.id} className="flex flex-wrap items-center justify-between gap-3 py-3 text-sm">
                      <div className="min-w-0">
                        <span className="font-mono-addr font-semibold">{d.domain}</span>
                        <span className="ml-2 text-xs text-slate-500">
                          · {d.ownerUsername} · {d.enabled ? 'চালু' : 'বন্ধ'}
                          {d.cfAutoStatus ? ` · ${d.cfAutoStatus}` : ''}
                          {d.workerName ? ` · ${d.workerName}` : ''}
                        </span>
                        <p className="font-mono-addr mt-0.5 break-all text-[11px] text-slate-500">
                          Secret: {d.webhookSecret}
                        </p>
                      </div>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            void navigator.clipboard?.writeText(d.webhookSecret);
                            showNotice('Webhook Secret কপি হয়েছে।');
                          }}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1 text-xs dark:border-slate-700"
                        >
                          <Copy className="h-3 w-3" /> কপি
                        </button>
                        <button
                          type="button"
                          onClick={async () => {
                            await adminRotateDomainSecret(adminToken, d.id);
                            await loadOverview(adminToken);
                            showNotice('নতুন Secret তৈরি হয়েছে।');
                          }}
                          className="rounded-md border border-slate-200 px-2.5 py-1 text-xs dark:border-slate-700"
                        >
                          রোটেশন
                        </button>
                        <Switch
                          checked={d.enabled}
                          label={`${d.domain} চালু/বন্ধ`}
                          onClick={async () => {
                            await adminToggleDomain(adminToken, d.id, !d.enabled);
                            await loadOverview(adminToken);
                            showNotice(`${d.domain} ${!d.enabled ? 'চালু' : 'বন্ধ'} করা হয়েছে।`);
                          }}
                        />
                        <button
                          type="button"
                          onClick={async () => {
                            await adminDeleteDomain(adminToken, d.id);
                            await loadOverview(adminToken);
                            showNotice(`${d.domain} মুছে ফেলা হয়েছে।`);
                          }}
                          className="flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </li>
                  ))
                )}
              </ul>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="flex items-center justify-between gap-3">
                <div>
                  <h2 className="text-sm font-semibold">পাবলিক ফ্রেশ ডোমেন নিয়ন্ত্রণ</h2>
                  <p className="text-xs text-slate-500">
                    পুরো পাবলিক ডোমেন সিস্টেম একসাথে অথবা প্রতিটি ডোমেন আলাদাভাবে চালু/বন্ধ করুন।
                  </p>
                </div>
                <Switch
                  checked={overview.settings.enablePublicDomains}
                  label="সব পাবলিক ডোমেন চালু/বন্ধ"
                  onClick={() => void handleToggleFeature('enablePublicDomains', 'ফ্রি পাবলিক ডোমেন')}
                />
              </div>
              <ul className="mt-3 divide-y divide-slate-100 dark:divide-slate-800">
                {overview.publicDomains.map((d) => (
                  <li key={d.domain} className="flex items-center justify-between py-2.5 text-sm">
                    <div>
                      <span className="font-mono-addr font-medium">{d.domain}</span>
                      <span className="ml-2 text-xs text-slate-500">
                        ব্লকলিস্ট: {d.blocklistHits}/{d.blocklistTotal}
                      </span>
                    </div>
                    <Switch
                      checked={d.enabled}
                      disabled={!overview.settings.enablePublicDomains}
                      label={`${d.domain} চালু/বন্ধ`}
                      onClick={() => void handleTogglePublicDomain(d.domain, d.enabled)}
                    />
                  </li>
                ))}
              </ul>
            </div>

            {/* Temporary Cloudflare Subdomain Limit & Auto-Delete Control */}
            <div className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div>
                  <h2 className="text-sm font-semibold">
                    অটো সাবডোমেন লিমিট ও অটো-ডিলিট ({overview.subdomains.length}টি সক্রিয়)
                  </h2>
                  <p className="text-xs text-slate-500">
                    ডিফল্টভাবে আনলিমিটেড (০) ও ১ ঘণ্টা (৬০ মিনিট) পর অটো ডিলিট হয়। চাইলে লিমিট বসান বা আবার আনলিমিটেড করুন।
                  </p>
                </div>
                <span className="font-mono-addr text-xs font-semibold text-blue-700 dark:text-blue-400">
                  {overview.settings.maxSubdomainsPerUser === 0
                    ? 'বর্তমানে: আনলিমিটেড'
                    : `বর্তমানে: সর্বোচ্চ ${overview.settings.maxSubdomainsPerUser}টি`}
                </span>
              </div>

              <div className="mt-4 flex flex-wrap items-end gap-3">
                <div>
                  <label
                    htmlFor="admin-sub-limit"
                    className="block text-xs font-medium text-slate-700 dark:text-slate-300"
                  >
                    প্রতি ইউজার লিমিট (০ = আনলিমিটেড)
                  </label>
                  <input
                    id="admin-sub-limit"
                    type="number"
                    min={0}
                    max={500}
                    value={maxSubdomainsInput}
                    onChange={(e) => setMaxSubdomainsInput(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-32 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <div>
                  <label
                    htmlFor="admin-sub-ttl"
                    className="block text-xs font-medium text-slate-700 dark:text-slate-300"
                  >
                    অটো ডিলিট সময় (মিনিট)
                  </label>
                  <input
                    id="admin-sub-ttl"
                    type="number"
                    min={5}
                    max={1440}
                    value={subdomainTtlInput}
                    onChange={(e) => setSubdomainTtlInput(e.target.value)}
                    className="font-mono-addr mt-1 h-9 w-32 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>
                <button
                  type="button"
                  disabled={busy}
                  onClick={() =>
                    void handleSaveSubdomainPolicy(
                      Number.parseInt(maxSubdomainsInput, 10) || 0,
                      Number.parseInt(subdomainTtlInput, 10) || 60,
                    )
                  }
                  className="h-9 rounded-lg bg-blue-700 px-4 text-xs font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  সংরক্ষণ করুন
                </button>
                <button
                  type="button"
                  disabled={busy}
                  onClick={() => {
                    setMaxSubdomainsInput('0');
                    void handleSaveSubdomainPolicy(0, Number.parseInt(subdomainTtlInput, 10) || 60);
                  }}
                  className="h-9 rounded-lg border border-emerald-300 bg-emerald-50 px-3.5 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 disabled:opacity-60 dark:border-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-300"
                >
                  আনলিমিটেড করুন
                </button>
              </div>

              <ul className="mt-4 divide-y divide-slate-100 dark:divide-slate-800">
                {overview.subdomains.length === 0 ? (
                  <li className="py-5 text-center text-xs text-slate-500">
                    এখনো কোনো সক্রিয় অস্থায়ী সাবডোমেন নেই।
                  </li>
                ) : (
                  overview.subdomains.map((s) => (
                    <li
                      key={s.id}
                      className="flex flex-wrap items-center justify-between gap-2 py-2.5 text-xs"
                    >
                      <div className="min-w-0">
                        <span className="font-mono-addr font-semibold text-slate-900 dark:text-slate-100">
                          {s.subdomain}
                        </span>
                        <span className="ml-2 text-slate-500">
                          · {s.ownerUsername} · শেষ: {new Date(s.expiresAt).toLocaleTimeString('en-GB', {hour: '2-digit', minute: '2-digit'})}
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => void handleDeleteAdminSubdomain(s.id, s.subdomain)}
                        aria-label={`${s.subdomain} ডিলিট করুন`}
                        className="inline-flex items-center gap-1 rounded-md border border-red-200 px-2.5 py-1 text-[11px] font-medium text-red-600 hover:bg-red-50 dark:border-red-900/60 dark:text-red-400 dark:hover:bg-red-950/40"
                      >
                        <Trash2 className="h-3 w-3" /> ডিলিট
                      </button>
                    </li>
                  ))
                )}
              </ul>
            </div>
          </div>
        )}

        {tab === 'settings' && (
          <div className="mt-6 grid grid-cols-1 gap-6 lg:grid-cols-2">
            <section className="space-y-3 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h2 className="text-sm font-semibold">সিস্টেম ফিচার সুইচ</h2>
              <div className="divide-y divide-slate-100 dark:divide-slate-800">
                {FEATURE_TOGGLES.map((item) => {
                  const isOn = Boolean(overview.settings[item.key]);
                  return (
                    <div key={item.key} className="flex items-center justify-between gap-4 py-3">
                      <div className="min-w-0">
                        <p className="text-sm font-medium">{item.title}</p>
                        <p className="text-xs text-slate-500 dark:text-slate-400">
                          {item.description}
                        </p>
                      </div>
                      <Switch
                        checked={isOn}
                        dangerWhenOn={item.dangerWhenOn}
                        disabled={togglingKey === item.key}
                        label={item.title}
                        onClick={() => void handleToggleFeature(item.key, item.title)}
                      />
                    </div>
                  );
                })}
              </div>
            </section>

            <div className="space-y-6">
              <form
                onSubmit={handleSaveSettings}
                className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
              >
                <h2 className="text-sm font-semibold">সীমা ও নিরাপত্তা সেটিংস</h2>

                <div>
                  <label
                    htmlFor="max-domains"
                    className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                  >
                    প্রতি ইউজারের সর্বোচ্চ কাস্টম ডোমেন (১–৫০)
                  </label>
                  <input
                    id="max-domains"
                    type="number"
                    min={1}
                    max={50}
                    value={maxDomainsInput}
                    onChange={(e) => setMaxDomainsInput(e.target.value)}
                    className="mt-1 h-10 w-36 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>

                <div>
                  <label
                    htmlFor="retention-hours"
                    className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                  >
                    Cloudflare মেইল সংরক্ষণের সময় (ঘণ্টা, ১–১৬৮)
                  </label>
                  <input
                    id="retention-hours"
                    type="number"
                    min={1}
                    max={168}
                    value={retentionInput}
                    onChange={(e) => setRetentionInput(e.target.value)}
                    className="mt-1 h-10 w-36 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                  />
                </div>

                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label
                      htmlFor="max-subdomains-settings"
                      className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                    >
                      সাবডোমেন লিমিট (০ = আনলিমিটেড)
                    </label>
                    <input
                      id="max-subdomains-settings"
                      type="number"
                      min={0}
                      max={500}
                      value={maxSubdomainsInput}
                      onChange={(e) => setMaxSubdomainsInput(e.target.value)}
                      className="mt-1 h-10 w-36 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                    />
                  </div>
                  <div>
                    <label
                      htmlFor="sub-ttl-settings"
                      className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                    >
                      সাবডোমেন অটো-ডিলিট (মিনিট)
                    </label>
                    <input
                      id="sub-ttl-settings"
                      type="number"
                      min={5}
                      max={1440}
                      value={subdomainTtlInput}
                      onChange={(e) => setSubdomainTtlInput(e.target.value)}
                      className="mt-1 h-10 w-36 rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                    />
                  </div>
                </div>

                {!overview.settings.envPasswordActive && (
                  <div>
                    <label
                      htmlFor="new-admin-pass"
                      className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                    >
                      নতুন অ্যাডমিন পাসওয়ার্ড (ঐচ্ছিক)
                    </label>
                    <input
                      id="new-admin-pass"
                      type="password"
                      minLength={8}
                      value={newAdminPass}
                      onChange={(e) => setNewAdminPass(e.target.value)}
                      placeholder="পরিবর্তন করতে চাইলে লিখুন"
                      className="mt-1 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm dark:border-slate-700 dark:bg-slate-950"
                    />
                  </div>
                )}

                <button
                  type="submit"
                  disabled={busy}
                  className="rounded-lg bg-blue-700 px-5 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  সংরক্ষণ করুন
                </button>
              </form>

              <section className="space-y-3 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
                <h2 className="text-sm font-semibold">ক্লিনআপ ও সেশন নিয়ন্ত্রণ</h2>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={async () => {
                      await adminPurgeExpiredOrAllMessages(adminToken, 'expired');
                      await loadOverview(adminToken);
                      showNotice('মেয়াদোত্তীর্ণ মেইল মুছে ফেলা হয়েছে।');
                    }}
                    className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium hover:bg-slate-50 dark:border-slate-700 dark:hover:bg-slate-800"
                  >
                    মেয়াদোত্তীর্ণ CF মেইল মুছুন
                  </button>
                  <button
                    type="button"
                    onClick={async () => {
                      await adminPurgeExpiredOrAllMessages(adminToken, 'all');
                      await loadOverview(adminToken);
                      showNotice('সকল Cloudflare মেইল মুছে ফেলা হয়েছে।');
                    }}
                    className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs font-medium text-red-700 hover:bg-red-100 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
                  >
                    সব CF মেইল মুছুন
                  </button>
                  <button
                    type="button"
                    onClick={async () => {
                      await adminClearInboxSessions(adminToken);
                      await loadOverview(adminToken);
                      showNotice('সব লাইভ ইনবক্স সেশন রিসেট করা হয়েছে।');
                    }}
                    className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs font-medium text-red-700 hover:bg-red-100 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
                  >
                    সব ইনবক্স সেশন বন্ধ করুন
                  </button>
                </div>
              </section>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
