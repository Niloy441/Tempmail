import {useCallback, useEffect, useMemo, useState} from 'react';
import {
  Copy,
  LogOut,
  Plus,
  RefreshCw,
  Search,
  Shield,
  Trash2,
  UserX,
} from 'lucide-react';
import {
  adminAddGlobalDomain,
  adminClearInboxSessions,
  adminDeleteDomain,
  adminDeleteUser,
  adminPurgeExpiredOrAllMessages,
  adminResetUserSessions,
  adminRotateDomainSecret,
  adminSetUserDisabled,
  adminToggleDomain,
  adminUpdateSettings,
  claimAdminPassword,
  fetchAdminOverview,
  fetchAdminStatus,
  loginAdmin,
  logoutAdmin,
} from '../api.ts';
import type {AdminOverview, AdminStatus, AppFeatures} from '../types.ts';

type AdminTab = 'overview' | 'users' | 'domains' | 'settings';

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

  const [tab, setTab] = useState<AdminTab>('overview');
  const [overview, setOverview] = useState<AdminOverview | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);

  const [userSearch, setUserSearch] = useState('');
  const [userFilter, setUserFilter] = useState<'all' | 'active' | 'disabled' | 'online'>('all');

  const [newDomain, setNewDomain] = useState('');
  const [maxDomainsInput, setMaxDomainsInput] = useState('5');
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
    const data = await fetchAdminOverview(tok);
    setOverview(data);
    setMaxDomainsInput(String(data.settings.maxDomainsPerUser));
    setRetentionInput(String(data.settings.messageRetentionHours));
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

  const handleAuthSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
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
      setAdminToken(res.token);
      setPassword('');
      setConfirmPassword('');
      await loadStatus(res.token);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : 'লগইন ব্যর্থ হয়েছে।');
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

  const handleAddGlobalDomain = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adminToken) return;
    setBusy(true);
    try {
      await adminAddGlobalDomain(adminToken, newDomain.trim().toLowerCase());
      setNewDomain('');
      await loadOverview(adminToken);
      showNotice('গ্লোবাল Cloudflare ডোমেন যুক্ত হয়েছে।');
    } catch (err) {
      showError(err instanceof Error ? err.message : 'ডোমেন যোগ করা যায়নি।');
    } finally {
      setBusy(false);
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

  const filteredUsers = useMemo(() => {
    if (!overview) return [];
    const q = userSearch.trim().toLowerCase();
    return overview.users.filter((u) => {
      if (userFilter === 'active' && u.disabled) return false;
      if (userFilter === 'disabled' && !u.disabled) return false;
      if (userFilter === 'online' && !u.online) return false;
      if (!q) return true;
      return u.username.toLowerCase().includes(q);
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

            {authError && <p className="text-sm text-red-600 dark:text-red-400">{authError}</p>}

            <button
              type="submit"
              disabled={authBusy}
              className="h-11 w-full rounded-lg bg-blue-700 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
            >
              {authBusy
                ? 'যাচাই হচ্ছে...'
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
          <div className="inline-flex rounded-lg bg-slate-200/70 p-1 dark:bg-slate-800">
            {(
              [
                {id: 'overview', label: 'ওভারভিউ ও কন্ট্রোল'},
                {id: 'users', label: `ইউজার (${overview.stats.totalUsers})`},
                {id: 'domains', label: `ডোমেন (${overview.customDomains.length + overview.publicDomains.length})`},
                {id: 'settings', label: 'সকল সেটিংস'},
              ] as const
            ).map((item) => (
              <button
                key={item.id}
                type="button"
                onClick={() => setTab(item.id)}
                className={`rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors sm:text-sm whitespace-nowrap ${
                  tab === item.id
                    ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400'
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
                  sub: `চালু ${overview.stats.enabledCustomDomains} · পাবলিক চালু ${overview.stats.publicDomainsEnabled}/${overview.stats.publicDomainsTotal}`,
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
                  const isOn = overview.settings[item.key];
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
              <table className="w-full min-w-[540px] text-left text-sm">
                <thead className="border-b border-slate-200 bg-slate-50 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950">
                  <tr>
                    <th className="px-4 py-3 font-medium">ইউজারনেম</th>
                    <th className="px-4 py-3 font-medium">অবস্থা</th>
                    <th className="px-4 py-3 font-medium">কাস্টম ডোমেন</th>
                    <th className="px-4 py-3 font-medium">যোগদান</th>
                    <th className="px-4 py-3 text-right font-medium">অ্যাকশন</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {filteredUsers.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="px-4 py-8 text-center text-sm text-slate-500">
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
                            <span className="font-mono-addr font-medium">{u.username}</span>
                          </div>
                        </td>
                        <td className="px-4 py-3 text-xs">
                          {u.disabled ? (
                            <span className="text-red-600 dark:text-red-400">স্থগিত</span>
                          ) : (
                            <span className="text-emerald-700 dark:text-emerald-400">সক্রিয়</span>
                          )}
                        </td>
                        <td className="font-mono-addr px-4 py-3 text-xs text-slate-600 dark:text-slate-400">
                          {u.domainCount} টি
                        </td>
                        <td className="font-mono-addr px-4 py-3 text-xs text-slate-500">
                          {new Date(u.createdAt).toLocaleDateString('en-GB')}
                        </td>
                        <td className="px-4 py-3 text-right">
                          <div className="inline-flex items-center gap-2">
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

        {tab === 'domains' && (
          <div className="mt-6 space-y-6">
            <div className="rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h2 className="text-sm font-semibold">গ্লোবাল ও ইউজার Cloudflare ডোমেন</h2>
                  <p className="text-xs text-slate-500">
                    এখানে নতুন গ্লোবাল ডোমেন যোগ করতে পারবেন অথবা যে কোনো ডোমেন চালু/বন্ধ করতে পারবেন।
                  </p>
                </div>
              </div>
              <form onSubmit={handleAddGlobalDomain} className="mt-3 flex flex-col gap-2 sm:flex-row">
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
                  className="inline-flex h-10 items-center justify-center gap-1.5 rounded-lg bg-blue-700 px-4 text-sm font-semibold text-white hover:bg-blue-800"
                >
                  <Plus className="h-4 w-4" /> গ্লোবাল যোগ করুন
                </button>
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
          </div>
        )}

        {tab === 'settings' && (
          <div className="mt-6 grid grid-cols-1 gap-6 lg:grid-cols-2">
            <section className="space-y-3 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
              <h2 className="text-sm font-semibold">সিস্টেম ফিচার সুইচ</h2>
              <div className="divide-y divide-slate-100 dark:divide-slate-800">
                {FEATURE_TOGGLES.map((item) => {
                  const isOn = overview.settings[item.key];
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
