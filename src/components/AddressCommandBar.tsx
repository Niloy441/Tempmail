import {useState} from 'react';
import {
  ArrowRight,
  Check,
  Copy,
  Edit3,
  MailPlus,
  RefreshCw,
  RotateCcw,
  Trash2,
} from 'lucide-react';
import type {
  DomainOption,
  GmailAccountSummary,
  OutlookAccountSummary,
  StreamConnectionState,
} from '../types.ts';

interface AddressCommandBarProps {
  emailAddress: string;
  emailUser: string;
  domain: string;
  domains: DomainOption[];
  loading: boolean;
  refreshing: boolean;
  creating: boolean;
  deletingInbox: boolean;
  switchingDomain: boolean;
  copied: boolean;
  messageCount: number;
  unreadCount: number;
  remainingSeconds: number;
  connectionState: StreamConnectionState;
  apiKeyProvider?: string | null;
  providerId?: string;
  outlookAccounts?: OutlookAccountSummary[];
  activeOutlookId?: string | null;
  gmailAccounts?: GmailAccountSummary[];
  activeGmailId?: string | null;
  enableCustomAddress?: boolean;
  hasAnyConnectionFeature?: boolean;
  onCopy: () => void;
  onDomainChange: (nextDomain: string) => void;
  onOpenByInput: (rawInput: string) => void;
  onOpenCustom: () => void;
  onOpenConnections: () => void;
  onNewInbox: () => void;
  onRefresh: () => void;
  onDeleteInbox: () => void;
}

function formatCountdown(totalSeconds: number): string {
  const safe = Math.max(0, totalSeconds);
  const mins = Math.floor(safe / 60);
  const secs = safe % 60;
  return `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

function connectionLabel(state: StreamConnectionState): {text: string; dotClass: string} {
  switch (state) {
    case 'connected':
      return {text: 'রিয়েল-টাইম সংযুক্ত', dotClass: 'bg-emerald-600'};
    case 'reconnecting':
      return {text: 'পুনরায় সংযোগ হচ্ছে', dotClass: 'bg-amber-500'};
    case 'connecting':
      return {text: 'সংযোগ হচ্ছে', dotClass: 'bg-slate-400'};
    default:
      return {text: 'সংযোগ বিচ্ছিন্ন', dotClass: 'bg-red-500'};
  }
}

export function AddressCommandBar({
  emailAddress,
  emailUser,
  domain,
  domains,
  loading,
  refreshing,
  creating,
  deletingInbox,
  switchingDomain,
  copied,
  messageCount,
  unreadCount,
  remainingSeconds,
  connectionState,
  apiKeyProvider,
  providerId,
  outlookAccounts = [],
  activeOutlookId = null,
  gmailAccounts = [],
  activeGmailId = null,
  enableCustomAddress = true,
  hasAnyConnectionFeature = true,
  onCopy,
  onDomainChange,
  onOpenByInput,
  onOpenCustom,
  onOpenConnections,
  onNewInbox,
  onRefresh,
  onDeleteInbox,
}: AddressCommandBarProps) {
  const [quickInput, setQuickInput] = useState('');
  const status = connectionLabel(connectionState);

  const handleQuickSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = quickInput.trim();
    if (!trimmed) return;
    onOpenByInput(trimmed);
    setQuickInput('');
  };

  const isAliasActive = Boolean(activeOutlookId || activeGmailId);
  const activeDomainMeta =
    isAliasActive || providerId === 'cloudflare'
      ? undefined
      : domains.find((d) => d.domain === domain);
  const leastFlaggedDomains = domains.filter((d) => d.tier === 'fresh' || !d.tier);
  const moderateDomains = domains.filter((d) => d.tier === 'standard');
  const heavyDomains = domains.filter((d) => d.tier === 'classic');
  const isCustomActiveDomain = !isAliasActive && Boolean(domain) && !activeDomainMeta;
  const selectValue = activeOutlookId
    ? `outlook:${activeOutlookId}`
    : activeGmailId
      ? `gmail:${activeGmailId}`
      : domain;

  return (
    <section
      id="top"
      aria-label="সাময়িক ইমেইল ঠিকানা"
      className="mx-auto max-w-7xl px-4 pt-6 pb-5 sm:px-6 sm:pt-8 lg:px-8"
    >
      <div className="max-w-3xl">
        <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900 text-balance sm:text-3xl dark:text-slate-100">
          ১ ঘণ্টার ফ্রেশ সাময়িক ইমেইল
        </h1>
        <p className="mt-1.5 text-[15px] leading-relaxed text-slate-600 dark:text-slate-400">
          কোনো ব্যক্তিগত Gmail বা সাইন-ইন ছাড়াই সম্পূর্ণ আলাদা র‍্যান্ডম ইমেইল তৈরি করুন। প্রতিটি ঠিকানা ১ ঘণ্টা পর স্বয়ংক্রিয়ভাবে মুছে যায় এবং নতুন মেইল ও OTP এখানে রিয়েল-টাইমে চলে আসে।
        </p>
      </div>

      {/* Primary single-elevation address bar */}
      <div className="mt-5 rounded-xl border border-slate-200 bg-white p-3 sm:p-4 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex flex-col gap-3 lg:flex-row lg:items-center">
          {/* Active email address + grouped real domain selector */}
          <div className="flex min-w-0 flex-1 flex-col gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2.5 sm:flex-row sm:items-center sm:justify-between dark:border-slate-700/80 dark:bg-slate-950">
            {loading || switchingDomain || !emailAddress ? (
              <div className="h-7 w-64 animate-pulse rounded bg-slate-200 dark:bg-slate-800" />
            ) : (
              <div className="flex min-w-0 flex-1 items-center gap-0.5">
                <button
                  type="button"
                  onClick={onCopy}
                  title="ক্লিক করে ইমেইল কপি করুন"
                  className="font-mono-addr min-w-0 truncate text-left text-base font-medium text-slate-900 transition-colors hover:text-blue-700 sm:text-lg dark:text-slate-100 dark:hover:text-blue-400"
                >
                  {emailUser}
                </button>
                <span
                  aria-hidden="true"
                  className="font-mono-addr shrink-0 text-base text-slate-400 sm:text-lg"
                >
                  @
                </span>
                <select
                  aria-label="ডোমেন বা Outlook অ্যাকাউন্ট পরিবর্তন করুন"
                  value={selectValue}
                  onChange={(e) => onDomainChange(e.target.value)}
                  className="font-mono-addr min-w-0 shrink cursor-pointer rounded bg-transparent pr-1 text-base font-medium text-blue-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-600/30 sm:text-lg dark:text-blue-400"
                >
                  {gmailAccounts.length > 0 && (
                    <optgroup label="আমার Gmail অ্যাকাউন্ট (+এলিয়াস)">
                      {gmailAccounts.map((acc) => (
                        <option
                          key={acc.id}
                          value={`gmail:${acc.id}`}
                          className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                        >
                          {acc.email}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {outlookAccounts.length > 0 && (
                    <optgroup label="আমার Outlook অ্যাকাউন্ট (+এলিয়াস)">
                      {outlookAccounts.map((acc) => (
                        <option
                          key={acc.id}
                          value={`outlook:${acc.id}`}
                          className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                        >
                          {acc.email}
                          {acc.isAdminManaged ? ' (অ্যাডমিন প্রদত্ত)' : ''}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {isCustomActiveDomain && (
                    <optgroup label={apiKeyProvider ? `সক্রিয় API (${apiKeyProvider})` : 'সক্রিয় ডোমেন'}>
                      <option
                        value={domain}
                        className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                      >
                        {domain}
                      </option>
                    </optgroup>
                  )}
                  {leastFlaggedDomains.length > 0 && (
                    <optgroup label="তুলনামূলক কম চিহ্নিত (১/৩ ব্লকলিস্ট)">
                      {leastFlaggedDomains.map((item) => (
                        <option
                          key={item.domain}
                          value={item.domain}
                          className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                        >
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {moderateDomains.length > 0 && (
                    <optgroup label="মাঝারিভাবে চিহ্নিত (২/৩ ব্লকলিস্ট)">
                      {moderateDomains.map((item) => (
                        <option
                          key={item.domain}
                          value={item.domain}
                          className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                        >
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {heavyDomains.length > 0 && (
                    <optgroup label="বেশি চিহ্নিত (৩/৩ ব্লকলিস্ট)">
                      {heavyDomains.map((item) => (
                        <option
                          key={item.domain}
                          value={item.domain}
                          className="bg-white text-slate-900 dark:bg-slate-900 dark:text-slate-100"
                        >
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                </select>
              </div>
            )}
          </div>

          {/* Primary Copy Action + clean secondary buttons */}
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onCopy}
              disabled={!emailAddress || loading || switchingDomain}
              className={`inline-flex h-11 min-w-[126px] items-center justify-center gap-2 rounded-lg px-5 text-sm font-semibold transition-all duration-150 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 disabled:opacity-60 whitespace-nowrap shrink-0 ${
                copied
                  ? 'bg-emerald-700 text-white hover:bg-emerald-800 dark:bg-emerald-600'
                  : 'bg-blue-700 text-white hover:bg-blue-800 dark:bg-blue-600 dark:hover:bg-blue-500'
              }`}
            >
              {copied ? (
                <>
                  <Check className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span>কপি হয়েছে</span>
                </>
              ) : (
                <>
                  <Copy className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span>কপি করুন</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={onRefresh}
              disabled={!emailAddress || refreshing || loading || switchingDomain}
              title="ইনবক্স রিফ্রেশ করুন"
              aria-label="ইনবক্স রিফ্রেশ করুন"
              className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <RefreshCw
                className={`h-4 w-4 shrink-0 ${refreshing ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              <span className="hidden sm:inline">রিফ্রেশ</span>
            </button>

            {enableCustomAddress && (
              <button
                type="button"
                onClick={onOpenCustom}
                disabled={!emailAddress || loading || switchingDomain}
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                <Edit3 className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span className="hidden sm:inline">{isAliasActive ? 'এলিয়াস' : 'কাস্টম নাম'}</span>
              </button>
            )}

            {hasAnyConnectionFeature && (
              <button
                type="button"
                onClick={onOpenConnections}
                disabled={loading}
                title="Outlook, Gmail অথবা Cloudflare Custom Domain যুক্ত করুন"
                aria-label="ডোমেন ও অ্যাকাউন্ট সংযোগ"
                className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                <MailPlus className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span className="hidden sm:inline">সংযোগ</span>
              </button>
            )}

            <button
              type="button"
              onClick={onNewInbox}
              disabled={creating}
              title="নতুন ফ্রেশ ডোমেন ও ঠিকানা নিন"
              aria-label="নতুন ফ্রেশ ডোমেন ও ঠিকানা নিন"
              className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              <RotateCcw className="h-4 w-4 shrink-0" aria-hidden="true" />
              <span className="hidden xl:inline">পরিবর্তন</span>
            </button>

            <button
              type="button"
              onClick={onDeleteInbox}
              disabled={!emailAddress || deletingInbox || loading}
              title="বর্তমান ইনবক্স মুছে নতুন তৈরি করুন"
              aria-label="বর্তমান ইনবক্স মুছে ফেলুন"
              className="inline-flex h-11 w-11 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 disabled:opacity-50 shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-400 dark:hover:border-red-900/60 dark:hover:bg-red-950/50 dark:hover:text-red-400"
            >
              <Trash2 className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
        </div>

        {/* Quick paste-domain / email instant reader (zero signup) */}
        <form
          onSubmit={handleQuickSubmit}
          className="mt-3 flex flex-col gap-2 border-t border-slate-100 pt-3 sm:flex-row sm:items-center dark:border-slate-800"
        >
          <input
            type="text"
            spellCheck={false}
            value={quickInput}
            onChange={(e) => setQuickInput(e.target.value)}
            placeholder="যেকোনো ডোমেন বা ইমেইল পেস্ট করুন (যেমন: mail.yourdomain.com বা user@any.pink)"
            aria-label="ডোমেন বা ইমেইল পেস্ট করুন"
            className="font-mono-addr h-9 min-w-0 flex-1 rounded-lg border border-slate-200 bg-slate-50 px-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-600/20 sm:text-sm dark:border-slate-700/80 dark:bg-slate-950 dark:text-slate-100 dark:focus:bg-slate-950"
          />
          <button
            type="submit"
            disabled={!quickInput.trim() || switchingDomain || loading}
            className="inline-flex h-9 items-center justify-center gap-1.5 rounded-lg border border-slate-200 bg-white px-4 text-xs font-semibold text-slate-800 transition-colors hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700 disabled:opacity-50 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:border-blue-700 dark:hover:bg-blue-950/50 dark:hover:text-blue-300"
          >
            <span>ইনবক্স খুলুন</span>
            <ArrowRight className="h-3.5 w-3.5" aria-hidden="true" />
          </button>
        </form>

        {/* Quiet unboxed metadata line — zero pills */}
        <div className="mt-2.5 flex flex-wrap items-center gap-x-3 gap-y-1 border-t border-slate-100 pt-2.5 text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
          <span className="inline-flex items-center gap-1.5">
            <span
              className={`h-1.5 w-1.5 rounded-full ${status.dotClass}`}
              aria-hidden="true"
            />
            <span>{status.text}</span>
          </span>
          <span aria-hidden="true">·</span>
          <span className="font-mono-addr">
            অটো-ডিলিট {formatCountdown(remainingSeconds)}
          </span>
          {activeGmailId && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-blue-700 dark:text-blue-400">
                Gmail +এলিয়াস সক্রিয়
              </span>
            </>
          )}
          {activeOutlookId && !activeGmailId && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-blue-700 dark:text-blue-400">
                Outlook +এলিয়াস সক্রিয়
              </span>
            </>
          )}
          {providerId === 'cloudflare' && !isAliasActive && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-emerald-700 dark:text-emerald-400">
                Cloudflare কাস্টম ডোমেন
              </span>
            </>
          )}
          {apiKeyProvider && !isAliasActive && providerId !== 'cloudflare' && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-emerald-700 dark:text-emerald-400">
                {apiKeyProvider} সক্রিয়
              </span>
            </>
          )}
          <span aria-hidden="true">·</span>
          <span className="font-mono-addr">
            {domains.length} টি সক্রিয় ডোমেন
          </span>
          <span aria-hidden="true">·</span>
          <span className="font-mono-addr">
            {messageCount} টি মেইল{unreadCount > 0 ? ` (${unreadCount} অপঠিত)` : ''}
          </span>
          {activeDomainMeta &&
            typeof activeDomainMeta.blocklistTotal === 'number' &&
            activeDomainMeta.blocklistTotal > 0 && (
              <>
                <span aria-hidden="true">·</span>
                <span
                  className={
                    (activeDomainMeta.blocklistHits ?? 0) === 0
                      ? 'text-emerald-700 dark:text-emerald-400'
                      : (activeDomainMeta.blocklistHits ?? 0) === 1
                        ? 'text-amber-700 dark:text-amber-400'
                        : 'text-red-700 dark:text-red-400'
                  }
                  title={
                    activeDomainMeta.flaggedBy && activeDomainMeta.flaggedBy.length > 0
                      ? `চিহ্নিত করেছে: ${activeDomainMeta.flaggedBy.join(', ')}`
                      : 'কোনো পরীক্ষিত পাবলিক ব্লকলিস্টে পাওয়া যায়নি'
                  }
                >
                  ব্লকলিস্ট: {activeDomainMeta.blocklistHits}/{activeDomainMeta.blocklistTotal} তালিকায়
                </span>
              </>
            )}
          <span aria-hidden="true">·</span>
          <a
            href="#domain-info"
            className="text-slate-600 underline decoration-slate-300 underline-offset-2 transition-colors hover:text-blue-700 hover:decoration-blue-400 dark:text-slate-400 dark:decoration-slate-700 dark:hover:text-blue-400"
          >
            কেন ব্লক হয়?
          </a>
        </div>
      </div>
    </section>
  );
}
