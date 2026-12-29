import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {AlertCircle, Check, CheckCircle2, Clock, Copy, Plus, Trash2, Upload, X} from 'lucide-react';
import {
  addOutlookAccountsBulk,
  addPublicCloudflareDomain,
  createCloudflareSubdomainApi,
  deleteCloudflareSubdomainApi,
  fetchCloudflareSubdomains,
} from '../api.ts';
import {
  OUTLOOK_UPLOAD_ACCEPT,
  parseOutlookBulk,
  readOutlookUploadFile,
} from '../utils/parseOutlook.ts';
import type {
  CloudflareAutoSetupResult,
  CloudflareSubdomain,
  GmailAccountSummary,
  InboxSnapshot,
  OutlookAccountSummary,
  UserCustomDomain,
} from '../types.ts';

type TabId = 'cloudflare' | 'gmail' | 'outlook';

interface ConnectionsModalProps {
  open: boolean;
  initialTab?: TabId;
  prefillDomain?: string;
  inboxToken?: string | null;
  userToken?: string | null;
  outlookAccounts: OutlookAccountSummary[];
  activeOutlookId: string | null;
  gmailAccounts: GmailAccountSummary[];
  activeGmailId: string | null;
  enableOutlookOAuth?: boolean;
  enableGmailOAuth?: boolean;
  enableCloudflareUserDomains?: boolean;
  saving: boolean;
  error: string | null;
  onClose: () => void;
  onAddOutlookEntries: (
    entries: Array<{email: string; refreshToken: string; clientId: string}>,
  ) => void;
  onSelectOutlook: (id: string) => void;
  onRemoveOutlook: (id: string) => void;
  onAddGmailEntries: (
    entries: Array<{
      email: string;
      refreshToken: string;
      clientId: string;
      clientSecret?: string;
    }>,
  ) => void;
  onSelectGmail: (id: string) => void;
  onRemoveGmail: (id: string) => void;
  onUseCloudflareDomain: (domain: string) => void;
  onSessionSnapshot?: (snapshot: InboxSnapshot) => void;
  onDomainsChanged: () => void;
  onCopyText: (value: string, label: string) => void;
}

const EMAIL_RE = /^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/i;
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function buildCloudflareWorkerScript(webhookUrl: string, secret: string): string {
  return `export default {
  async email(message, env, ctx) {
    const raw = await new Response(message.raw).text();
    await fetch("${webhookUrl}", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-webhook-secret": "${secret}"
      },
      body: JSON.stringify({
        to: message.to,
        from: message.from,
        subject: message.headers.get("subject") || "",
        raw
      })
    });
  }
};`;
}

function makeAliasTag(): string {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let out = '';
  for (let i = 0; i < 6; i += 1) {
    out += chars[Math.floor(Math.random() * chars.length)];
  }
  return out;
}

function formatSubdomainCountdown(expiresAt: number, nowMs: number): string {
  const diff = Math.max(0, expiresAt - nowMs);
  if (diff <= 0) return 'মেয়াদ শেষ';
  const totalSec = Math.floor(diff / 1000);
  const mins = Math.floor(totalSec / 60);
  const secs = totalSec % 60;
  if (mins >= 60) {
    const hrs = Math.floor(mins / 60);
    const remMins = mins % 60;
    return `${hrs}ঘ ${String(remMins).padStart(2, '0')}মি`;
  }
  return `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

const MAX_UPLOAD_FILE_BYTES = 5 * 1024 * 1024;
const BULK_CHUNK_SIZE = 50;

function parseGmailLines(rawText: string) {
  const lines = rawText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const entries: Array<{
    email: string;
    refreshToken: string;
    clientId: string;
    clientSecret?: string;
  }> = [];
  let invalidCount = 0;
  for (const line of lines) {
    const parts = line.split('|').map((p) => p.trim());
    let email = '';
    let refreshToken = '';
    let clientId = '';
    let clientSecret = '';
    if (parts.length === 3) {
      [email, refreshToken, clientId] = parts;
    } else if (parts.length === 4) {
      if (parts[2].includes('.apps.googleusercontent.com')) {
        email = parts[0];
        refreshToken = parts[1];
        clientId = parts[2];
        clientSecret = parts[3];
      } else {
        email = parts[0];
        refreshToken = parts[2];
        clientId = parts[3];
      }
    } else if (parts.length >= 5) {
      email = parts[0];
      refreshToken = parts[2];
      clientId = parts[3];
      clientSecret = parts[4];
    } else {
      invalidCount += 1;
      continue;
    }
    if (!EMAIL_RE.test(email) || clientId.length < 10 || refreshToken.length < 20) {
      invalidCount += 1;
      continue;
    }
    entries.push({
      email: email.toLowerCase(),
      refreshToken,
      clientId,
      ...(clientSecret ? {clientSecret} : {}),
    });
  }
  return {entries, invalidCount};
}

export function ConnectionsModal({
  open,
  initialTab = 'cloudflare',
  prefillDomain = '',
  inboxToken = null,
  userToken = null,
  outlookAccounts,
  activeOutlookId,
  gmailAccounts,
  activeGmailId,
  enableOutlookOAuth = true,
  enableGmailOAuth = true,
  enableCloudflareUserDomains = true,
  saving,
  error,
  onClose,
  onAddOutlookEntries,
  onSelectOutlook,
  onRemoveOutlook,
  onAddGmailEntries,
  onSelectGmail,
  onRemoveGmail,
  onUseCloudflareDomain,
  onSessionSnapshot,
  onDomainsChanged,
  onCopyText,
}: ConnectionsModalProps) {
  const [tab, setTab] = useState<TabId>(initialTab);
  const [outlookInput, setOutlookInput] = useState('');
  const [outlookSkipVerify, setOutlookSkipVerify] = useState(false);
  const [outlookBulkBusy, setOutlookBulkBusy] = useState(false);
  const [outlookProgress, setOutlookProgress] = useState<{done: number; total: number} | null>(null);
  const [outlookBulkReport, setOutlookBulkReport] = useState<{
    added: string[];
    failed: Array<{email: string; error: string}>;
  } | null>(null);
  const outlookFileInputRef = useRef<HTMLInputElement | null>(null);
  const [gmailInput, setGmailInput] = useState('');
  const [gmailAliasBase, setGmailAliasBase] = useState('');
  const [generatedGmailAlias, setGeneratedGmailAlias] = useState('');
  const [localError, setLocalError] = useState<string | null>(null);

  const outlookPreview = useMemo(
    () => (outlookInput.trim() ? parseOutlookBulk(outlookInput) : null),
    [outlookInput],
  );

  const [newDomain, setNewDomain] = useState('');
  const [cfApiToken, setCfApiToken] = useState('');
  const [cfAccountId, setCfAccountId] = useState('');
  const [cfBusy, setCfBusy] = useState(false);
  const [cfError, setCfError] = useState<string | null>(null);
  const [cfResult, setCfResult] = useState<{
    alreadyRegistered: boolean;
    domain: UserCustomDomain;
    autoSetup: CloudflareAutoSetupResult | null;
    workerCode: string;
    session: InboxSnapshot | null;
  } | null>(null);

  const [subdomains, setSubdomains] = useState<CloudflareSubdomain[]>([]);
  const [subParentDomains, setSubParentDomains] = useState<string[]>([]);
  const [selectedParent, setSelectedParent] = useState('');
  const [subPrefix, setSubPrefix] = useState('');
  const [subLimit, setSubLimit] = useState(0);
  const [subTtlMinutes, setSubTtlMinutes] = useState(60);
  const [subBusy, setSubBusy] = useState(false);
  const [subDeletingId, setSubDeletingId] = useState<string | null>(null);
  const [subError, setSubError] = useState<string | null>(null);
  const [subNotice, setSubNotice] = useState<string | null>(null);
  const [nowMs, setNowMs] = useState(() => Date.now());

  const loadSubdomains = useCallback(async () => {
    try {
      const data = await fetchCloudflareSubdomains(userToken);
      setSubdomains(data.subdomains);
      setSubParentDomains(data.parentDomains);
      setSubLimit(data.limit);
      setSubTtlMinutes(data.ttlMinutes);
      setSelectedParent((curr) =>
        curr && data.parentDomains.includes(curr) ? curr : (data.parentDomains[0] ?? ''),
      );
    } catch {
      // Quietly keep previous state if request fails
    }
  }, [userToken]);

  useEffect(() => {
    if (open) {
      setTab(initialTab);
      setLocalError(null);
      setCfError(null);
      setSubError(null);
      setSubNotice(null);
      if (prefillDomain) {
        setNewDomain(prefillDomain);
      }
      void loadSubdomains();
    }
  }, [open, initialTab, prefillDomain, loadSubdomains]);

  useEffect(() => {
    if (!open || tab !== 'cloudflare' || subdomains.length === 0) return;
    const timer = window.setInterval(() => {
      const ts = Date.now();
      setNowMs(ts);
      setSubdomains((prev) => {
        const filtered = prev.filter((s) => s.expiresAt > ts);
        return filtered.length === prev.length ? prev : filtered;
      });
    }, 1000);
    return () => window.clearInterval(timer);
  }, [open, tab, subdomains.length]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const handleAddCloudflareDomain = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanedDomain = newDomain.trim().toLowerCase();
    if (!cleanedDomain) return;
    setCfBusy(true);
    setCfError(null);
    setCfResult(null);
    try {
      const res = await addPublicCloudflareDomain(cleanedDomain, {
        inboxToken,
        userToken,
        cfApiToken: cfApiToken.trim() || undefined,
        cfAccountId: cfAccountId.trim() || undefined,
      });
      setCfResult(res);
      setNewDomain('');
      setCfApiToken('');
      setCfAccountId('');
      setSelectedParent(res.domain.domain);
      if (res.session && onSessionSnapshot) {
        onSessionSnapshot(res.session);
      }
      void loadSubdomains();
      onDomainsChanged();
    } catch (err) {
      setCfError(err instanceof Error ? err.message : 'ডোমেন যোগ করা যায়নি।');
    } finally {
      setCfBusy(false);
    }
  };

  const handleCreateSubdomain = async (e: React.FormEvent) => {
    e.preventDefault();
    setSubBusy(true);
    setSubError(null);
    setSubNotice(null);
    try {
      const res = await createCloudflareSubdomainApi(
        {
          parentDomain: selectedParent || undefined,
          prefix: subPrefix.trim() || undefined,
        },
        {inboxToken, userToken},
      );
      setSubPrefix('');
      setSubLimit(res.limit);
      setSubTtlMinutes(res.ttlMinutes);
      setSubdomains((prev) => [res.subdomain, ...prev.filter((s) => s.id !== res.subdomain.id)]);
      setNowMs(Date.now());
      if (res.session && onSessionSnapshot) {
        onSessionSnapshot(res.session);
      }
      setSubNotice(
        res.session?.emailAddress
          ? `${res.session.emailAddress} চালু হয়েছে — ${res.ttlMinutes} মিনিট পর অটো ডিলিট হবে।`
          : `${res.subdomain.subdomain} তৈরি হয়েছে — ${res.ttlMinutes} মিনিট পর অটো ডিলিট হবে।`,
      );
      onDomainsChanged();
    } catch (err) {
      setSubError(err instanceof Error ? err.message : 'সাবডোমেন তৈরি করা যায়নি।');
    } finally {
      setSubBusy(false);
    }
  };

  const handleDeleteSubdomain = async (id: string, name: string) => {
    setSubDeletingId(id);
    setSubError(null);
    setSubNotice(null);
    try {
      await deleteCloudflareSubdomainApi(id, userToken);
      setSubdomains((prev) => prev.filter((s) => s.id !== id));
      setSubNotice(`${name} ডিলিট করা হয়েছে।`);
      onDomainsChanged();
    } catch (err) {
      setSubError(err instanceof Error ? err.message : 'সাবডোমেন ডিলিট করা যায়নি।');
    } finally {
      setSubDeletingId(null);
    }
  };

  const handleGenerateGmailAlias = (e: React.FormEvent) => {
    e.preventDefault();
    const raw = gmailAliasBase.trim().toLowerCase();
    const cleanBase = raw.split('@')[0].split('+')[0].replace(/[^a-z0-9.]/g, '');
    if (cleanBase.length < 2) {
      setLocalError('আপনার Gmail এর নাম দিন (যেমন: rahim বা rahim@gmail.com)।');
      return;
    }
    setLocalError(null);
    const alias = `${cleanBase}+${makeAliasTag()}@gmail.com`;
    setGeneratedGmailAlias(alias);
    onCopyText(alias, 'Gmail +এলিয়াস');
  };

  const handleOutlookFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (file.size > MAX_UPLOAD_FILE_BYTES) {
      setLocalError('ফাইলটি ৫ MB-এর চেয়ে ছোট হতে হবে।');
      return;
    }
    try {
      const content = await readOutlookUploadFile(file);
      if (!content.trim()) {
        setLocalError('ফাইলটিতে কোনো ডেটা পাওয়া যায়নি।');
        return;
      }
      setLocalError(null);
      setOutlookBulkReport(null);
      setOutlookInput((prev) => (prev.trim() ? `${prev.trim()}\n${content}` : content));
    } catch {
      setLocalError('ফাইলটি পড়া যায়নি। সঠিক .xlsx, .xls, .ods, .csv, .tsv, .txt বা .json ফাইল দিন।');
    }
  };

  const handleOutlookSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const parsed = parseOutlookBulk(outlookInput);
    if (parsed.entries.length === 0) {
      setLocalError(
        'কোনো বৈধ Outlook/Outmail অ্যাকাউন্ট পাওয়া যায়নি। Email, Refresh Token ও Client ID (UUID) থাকলে যেকোনো ফরম্যাট কাজ করবে।',
      );
      return;
    }
    setLocalError(null);
    setOutlookBulkReport(null);

    if (!inboxToken) {
      onAddOutlookEntries(parsed.entries);
      setOutlookInput('');
      return;
    }

    setOutlookBulkBusy(true);
    setOutlookProgress({done: 0, total: parsed.entries.length});
    const addedAll: string[] = [];
    const failedAll: Array<{email: string; error: string}> = [];
    let latestSnapshot: InboxSnapshot | null = null;

    try {
      for (let i = 0; i < parsed.entries.length; i += BULK_CHUNK_SIZE) {
        const chunk = parsed.entries.slice(i, i + BULK_CHUNK_SIZE);
        try {
          const res = await addOutlookAccountsBulk(inboxToken, chunk, {
            skipVerify: outlookSkipVerify,
            userToken,
          });
          addedAll.push(...res.added);
          failedAll.push(...res.failed);
          latestSnapshot = res.snapshot;
        } catch (err) {
          const typedErr = err as Error & {
            added?: string[];
            failed?: Array<{email: string; error: string}>;
          };
          if (typedErr.added?.length) addedAll.push(...typedErr.added);
          if (typedErr.failed?.length) {
            failedAll.push(...typedErr.failed);
          } else {
            const reason = err instanceof Error ? err.message : 'আপলোড ব্যর্থ হয়েছে';
            failedAll.push(...chunk.map((c) => ({email: c.email, error: reason})));
          }
        }
        setOutlookProgress({
          done: Math.min(i + chunk.length, parsed.entries.length),
          total: parsed.entries.length,
        });
      }
      if (latestSnapshot && onSessionSnapshot) {
        onSessionSnapshot(latestSnapshot);
      }
      setOutlookBulkReport({added: addedAll, failed: failedAll});
      if (addedAll.length > 0) {
        setOutlookInput('');
      }
      if (addedAll.length === 0 && failedAll.length > 0) {
        setLocalError(failedAll[0].error);
      }
    } finally {
      setOutlookBulkBusy(false);
      setOutlookProgress(null);
    }
  };

  const handleGmailSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const {entries, invalidCount} = parseGmailLines(gmailInput);
    if (entries.length === 0) {
      setLocalError('সঠিক ফরম্যাটে দিন: email|refresh_token|client_id|client_secret');
      return;
    }
    setLocalError(invalidCount > 0 ? `${invalidCount}টি লাইনের ফরম্যাট ভুল ছিল।` : null);
    onAddGmailEntries(entries);
    setGmailInput('');
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="connections-modal-title"
      onClick={onClose}
    >
      <div
        className="animate-inbox-in max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-4">
          <div>
            <h2
              id="connections-modal-title"
              className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100"
            >
              ডোমেন ও ইমেইল সংযোগ
            </h2>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
              কোনো সাইনআপ ছাড়াই নিজের Cloudflare ডোমেন যুক্ত করুন অথবা Gmail / Outlook ব্যবহার করুন।
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="বন্ধ করুন"
            className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 dark:hover:bg-slate-800 dark:hover:text-slate-100"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mt-4 inline-flex w-full rounded-lg bg-slate-100 p-1 dark:bg-slate-800/80">
          {(
            [
              {id: 'cloudflare', label: 'Cloudflare ডোমেন'},
              {id: 'gmail', label: `Gmail${gmailAccounts.length > 0 ? ` (${gmailAccounts.length})` : ''}`},
              {id: 'outlook', label: `Outlook${outlookAccounts.length > 0 ? ` (${outlookAccounts.length})` : ''}`},
            ] as const
          ).map((item) => (
            <button
              key={item.id}
              type="button"
              onClick={() => {
                setTab(item.id);
                setLocalError(null);
              }}
              className={`flex-1 rounded-md px-2 py-1.5 text-xs font-semibold transition-colors sm:text-sm whitespace-nowrap ${
                tab === item.id
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400'
              }`}
            >
              {item.label}
            </button>
          ))}
        </div>

        {tab === 'cloudflare' && !enableCloudflareUserDomains && (
          <div className="mt-5 rounded-lg border border-amber-200 bg-amber-50 p-4 text-sm text-amber-800 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-300">
            নতুন Cloudflare ডোমেন যুক্ত করা বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।
          </div>
        )}

        {tab === 'cloudflare' && enableCloudflareUserDomains && (
          <div className="mt-5 space-y-4">
            <form onSubmit={handleAddCloudflareDomain} className="space-y-2.5">
              <label
                htmlFor="cf-domain-input"
                className="block text-sm font-medium text-slate-700 dark:text-slate-300"
              >
                আপনার ডোমেন নাম পেস্ট করুন (সাইনআপ লাগবে না)
              </label>
              <div className="flex flex-col gap-2 sm:flex-row">
                <input
                  id="cf-domain-input"
                  type="text"
                  required
                  spellCheck={false}
                  value={newDomain}
                  onChange={(e) => setNewDomain(e.target.value)}
                  placeholder="mail.yourdomain.com"
                  className="font-mono-addr h-11 flex-1 rounded-lg border border-slate-300 bg-white px-3.5 text-sm text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                />
                <button
                  type="submit"
                  disabled={cfBusy}
                  className="inline-flex h-11 items-center justify-center gap-1.5 rounded-lg bg-blue-700 px-5 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60 whitespace-nowrap"
                >
                  <Plus className="h-4 w-4" />
                  <span>{cfBusy ? 'অটো-সেটআপ হচ্ছে...' : 'অটো জেনারেট করুন'}</span>
                </button>
              </div>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                ডোমেন দিলেই অটোমেটিক নতুন ইমেইল ঠিকানা, Webhook Secret ও Worker কোড তৈরি হয়ে ইনবক্স চালু হয়ে যাবে। চাইলে নিচে Cloudflare API Token দিলে DNS/MX, Email Routing, Worker ও Catch-All রুল সবকিছু এক ক্লিকেই অটোমেটিক সেটআপ হবে।
              </p>

              <details className="rounded-lg border border-slate-200 bg-slate-50/60 p-3 dark:border-slate-800 dark:bg-slate-950/50">
                <summary className="cursor-pointer text-xs font-semibold text-slate-700 dark:text-slate-300">
                  সম্পূর্ণ অটোমেটিক Cloudflare API সেটআপ (ঐচ্ছিক)
                </summary>
                <div className="mt-3 space-y-2.5">
                  <div>
                    <label
                      htmlFor="cf-api-token"
                      className="block text-xs font-medium text-slate-600 dark:text-slate-400"
                    >
                      Cloudflare API Token (Zone Read, Email Routing Edit, Workers Scripts Edit)
                    </label>
                    <input
                      id="cf-api-token"
                      type="password"
                      autoComplete="off"
                      spellCheck={false}
                      value={cfApiToken}
                      onChange={(e) => setCfApiToken(e.target.value)}
                      placeholder="আপনার Cloudflare API Token (সংরক্ষণ করা হয় না)"
                      className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-blue-600 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                  </div>
                  <div>
                    <label
                      htmlFor="cf-account-id"
                      className="block text-xs font-medium text-slate-600 dark:text-slate-400"
                    >
                      Account ID (ঐচ্ছিক — Zone থেকেই অটো শনাক্ত হয়)
                    </label>
                    <input
                      id="cf-account-id"
                      type="text"
                      spellCheck={false}
                      value={cfAccountId}
                      onChange={(e) => setCfAccountId(e.target.value)}
                      placeholder="খালি রাখলে অটোমেটিক বের হবে"
                      className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-blue-600 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                  </div>
                </div>
              </details>
            </form>

            {cfError && <p className="text-sm text-red-600 dark:text-red-400">{cfError}</p>}

            {cfResult && (
              <div className="space-y-3 rounded-lg border border-emerald-200 bg-emerald-50/50 p-4 text-xs dark:border-emerald-900/60 dark:bg-emerald-950/30">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="min-w-0">
                    <p className="font-mono-addr text-sm font-semibold text-slate-900 dark:text-slate-100">
                      {cfResult.session?.emailAddress || cfResult.domain.domain}
                    </p>
                    <p className="text-xs text-emerald-700 dark:text-emerald-400">
                      {cfResult.autoSetup?.ok
                        ? 'সম্পূর্ণ অটোমেটিক Cloudflare সেটআপ ও ইমেইল তৈরি সফল হয়েছে!'
                        : cfResult.alreadyRegistered
                          ? 'ডোমেনটি আগে থেকেই যুক্ত আছে — নতুন ইমেইল স্বয়ংক্রিয়ভাবে চালু হয়েছে।'
                          : 'ডোমেন ও নতুন ইমেইল অটোমেটিক তৈরি হয়েছে! নিচের Worker কোডটি Cloudflare-এ একবার বসান।'}
                    </p>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    {cfResult.session?.emailAddress && (
                      <button
                        type="button"
                        onClick={() => onCopyText(cfResult.session!.emailAddress, 'নতুন ইমেইল')}
                        className="inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-white px-3 py-1.5 text-xs font-medium text-emerald-800 hover:bg-emerald-50 dark:border-emerald-800 dark:bg-slate-900 dark:text-emerald-300"
                      >
                        <Copy className="h-3 w-3" /> কপি
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        if (!cfResult.session) onUseCloudflareDomain(cfResult.domain.domain);
                        onClose();
                      }}
                      className="rounded-lg bg-blue-700 px-4 py-1.5 text-xs font-semibold text-white hover:bg-blue-800"
                    >
                      ইনবক্সে যান
                    </button>
                  </div>
                </div>

                {cfResult.autoSetup && cfResult.autoSetup.steps.length > 0 && (
                  <ul className="space-y-1.5 border-t border-emerald-200 pt-3 dark:border-emerald-900/60">
                    {cfResult.autoSetup.steps.map((s) => (
                      <li key={s.step} className="flex items-start gap-2 text-xs">
                        {s.ok ? (
                          <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" />
                        ) : (
                          <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
                        )}
                        <div>
                          <span className="font-semibold text-slate-800 dark:text-slate-200">
                            {s.label}:{' '}
                          </span>
                          <span className="text-slate-600 dark:text-slate-400">{s.detail}</span>
                        </div>
                      </li>
                    ))}
                    {cfResult.autoSetup.error && (
                      <li className="text-[11px] text-amber-700 dark:text-amber-400">
                        {cfResult.autoSetup.error}
                      </li>
                    )}
                  </ul>
                )}

                {cfResult.domain.webhookSecret && !cfResult.autoSetup?.ok && (
                  <div className="space-y-2 border-t border-emerald-200 pt-3 dark:border-emerald-900/60">
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-medium text-slate-700 dark:text-slate-300">
                        Webhook URL:
                      </span>
                      <button
                        type="button"
                        onClick={() => onCopyText(cfResult.domain.webhookUrl, 'Webhook URL')}
                        className="inline-flex items-center gap-1 text-blue-700 hover:underline dark:text-blue-400"
                      >
                        <Copy className="h-3 w-3" /> কপি
                      </button>
                    </div>
                    <div className="font-mono-addr break-all rounded border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] dark:border-slate-700 dark:bg-slate-900">
                      {cfResult.domain.webhookUrl}
                    </div>

                    <div className="flex items-center justify-between gap-2 pt-1">
                      <span className="font-medium text-slate-700 dark:text-slate-300">
                        Webhook Secret:
                      </span>
                      <button
                        type="button"
                        onClick={() => onCopyText(cfResult.domain.webhookSecret, 'Webhook Secret')}
                        className="inline-flex items-center gap-1 text-blue-700 hover:underline dark:text-blue-400"
                      >
                        <Copy className="h-3 w-3" /> কপি
                      </button>
                    </div>
                    <div className="font-mono-addr break-all rounded border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] dark:border-slate-700 dark:bg-slate-900">
                      {cfResult.domain.webhookSecret}
                    </div>

                    <div className="flex items-center justify-between gap-2 pt-1">
                      <span className="font-medium text-slate-700 dark:text-slate-300">
                        Cloudflare Email Worker কোড:
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          onCopyText(
                            cfResult.workerCode ||
                              buildCloudflareWorkerScript(
                                cfResult.domain.webhookUrl,
                                cfResult.domain.webhookSecret,
                              ),
                            'Worker কোড',
                          )
                        }
                        className="inline-flex items-center gap-1 text-blue-700 hover:underline dark:text-blue-400"
                      >
                        <Copy className="h-3 w-3" /> কপি
                      </button>
                    </div>
                    <pre className="clean-scroll overflow-x-auto rounded border border-slate-200 bg-white p-2.5 font-mono-addr text-[10px] leading-relaxed dark:border-slate-700 dark:bg-slate-900">
                      {cfResult.workerCode ||
                        buildCloudflareWorkerScript(
                          cfResult.domain.webhookUrl,
                          cfResult.domain.webhookSecret,
                        )}
                    </pre>
                  </div>
                )}
              </div>
            )}

            {/* Temporary auto-expiring Cloudflare subdomain generator */}
            <div className="space-y-3 border-t border-slate-200 pt-4 dark:border-slate-800">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    অটো সাবডোমেন জেনারেটর
                  </h3>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    {subTtlMinutes === 60 ? '১ ঘণ্টা' : `${subTtlMinutes} মিনিট`} পর অটো ডিলিট হবে · চাইলে এখনই একটা একটা করে ডিলিট করুন
                  </p>
                </div>
                <span className="font-mono-addr text-xs font-medium text-slate-600 dark:text-slate-400">
                  {subLimit === 0 ? 'আনলিমিটেড' : `${subdomains.length} / ${subLimit} সক্রিয়`}
                </span>
              </div>

              {subParentDomains.length === 0 ? (
                <p className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-xs text-slate-500 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400">
                  উপরে একটি Cloudflare ডোমেন যুক্ত করলে এখানে অটোমেটিক সাবডোমেন জেনারেট করতে পারবেন।
                </p>
              ) : (
                <form onSubmit={handleCreateSubdomain} className="grid grid-cols-1 gap-2 sm:grid-cols-[1fr_150px_auto]">
                  <select
                    aria-label="মূল Cloudflare ডোমেন"
                    value={selectedParent}
                    onChange={(e) => setSelectedParent(e.target.value)}
                    className="font-mono-addr h-10 rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-blue-600 focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  >
                    {subParentDomains.map((dom) => (
                      <option key={dom} value={dom}>
                        {dom}
                      </option>
                    ))}
                  </select>
                  <input
                    type="text"
                    spellCheck={false}
                    maxLength={24}
                    value={subPrefix}
                    onChange={(e) => setSubPrefix(e.target.value)}
                    placeholder="প্রিফিক্স (ঐচ্ছিক)"
                    className="font-mono-addr h-10 rounded-lg border border-slate-300 bg-white px-3 text-xs text-slate-900 focus:border-blue-600 focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                  />
                  <button
                    type="submit"
                    disabled={subBusy || (subLimit > 0 && subdomains.length >= subLimit)}
                    className="inline-flex h-10 items-center justify-center gap-1.5 whitespace-nowrap rounded-lg bg-slate-900 px-4 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-50 dark:bg-blue-600 dark:hover:bg-blue-500"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    {subBusy ? 'তৈরি হচ্ছে...' : 'সাবডোমেন বানান'}
                  </button>
                </form>
              )}

              {subError && <p className="text-xs text-red-600 dark:text-red-400">{subError}</p>}
              {subNotice && <p className="text-xs text-emerald-700 dark:text-emerald-400">{subNotice}</p>}

              {subdomains.length > 0 && (
                <ul className="divide-y divide-slate-100 rounded-lg border border-slate-200 dark:divide-slate-800 dark:border-slate-800">
                  {subdomains.map((sub) => (
                    <li
                      key={sub.id}
                      className="flex flex-wrap items-center justify-between gap-2 px-3 py-2.5 text-xs"
                    >
                      <button
                        type="button"
                        onClick={() => {
                          onUseCloudflareDomain(sub.subdomain);
                          onClose();
                        }}
                        className="min-w-0 flex-1 text-left"
                      >
                        <span className="font-mono-addr block truncate font-semibold text-slate-900 hover:text-blue-700 dark:text-slate-100 dark:hover:text-blue-400">
                          {sub.subdomain}
                        </span>
                        <span className="inline-flex items-center gap-1 text-[11px] text-slate-500 dark:text-slate-400">
                          <Clock className="h-3 w-3" />
                          <span className="font-mono-addr">
                            বাকি {formatSubdomainCountdown(sub.expiresAt, nowMs)}
                          </span>
                          <span>· ব্যবহার করতে ক্লিক করুন</span>
                        </span>
                      </button>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => onCopyText(sub.subdomain, 'সাবডোমেন')}
                          aria-label={`${sub.subdomain} কপি`}
                          className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
                        >
                          <Copy className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          disabled={subDeletingId === sub.id}
                          onClick={() => void handleDeleteSubdomain(sub.id, sub.subdomain)}
                          aria-label={`${sub.subdomain} ডিলিট করুন`}
                          title="ডিলিট করুন"
                          className="inline-flex h-8 items-center gap-1 rounded-md border border-red-200 px-2.5 text-[11px] font-medium text-red-600 hover:bg-red-50 disabled:opacity-50 dark:border-red-900/60 dark:text-red-400 dark:hover:bg-red-950/40"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                          <span>ডিলিট</span>
                        </button>
                      </div>
                    </li>
                  ))}
                </ul>
              )}
            </div>
          </div>
        )}

        {tab === 'gmail' && !enableGmailOAuth && (
          <div className="mt-5 rounded-lg border border-amber-200 bg-amber-50 p-4 text-sm text-amber-800 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-300">
            Gmail অপশনটি বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।
          </div>
        )}

        {tab === 'gmail' && enableGmailOAuth && (
          <div className="mt-5 space-y-5">
            {/* Instant tokenless Gmail +alias generator */}
            <form onSubmit={handleGenerateGmailAlias} className="space-y-2.5">
              <label
                htmlFor="gmail-alias-base"
                className="block text-sm font-medium text-slate-700 dark:text-slate-300"
              >
                সহজ Gmail +এলিয়াস তৈরি (টোকেন ছাড়া)
              </label>
              <div className="flex flex-col gap-2 sm:flex-row">
                <input
                  id="gmail-alias-base"
                  type="text"
                  spellCheck={false}
                  value={gmailAliasBase}
                  onChange={(e) => setGmailAliasBase(e.target.value)}
                  placeholder="আপনার নাম বা name@gmail.com"
                  className="font-mono-addr h-11 flex-1 rounded-lg border border-slate-300 bg-white px-3.5 text-sm text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                />
                <button
                  type="submit"
                  className="inline-flex h-11 items-center justify-center rounded-lg bg-blue-700 px-5 text-sm font-semibold text-white hover:bg-blue-800 whitespace-nowrap"
                >
                  +এলিয়াস বানান
                </button>
              </div>
              {generatedGmailAlias && (
                <div className="flex items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-emerald-50/60 px-3 py-2 dark:border-emerald-900/60 dark:bg-emerald-950/30">
                  <span className="font-mono-addr truncate text-sm font-medium text-slate-900 dark:text-slate-100">
                    {generatedGmailAlias}
                  </span>
                  <button
                    type="button"
                    onClick={() => onCopyText(generatedGmailAlias, 'Gmail +এলিয়াস')}
                    className="inline-flex items-center gap-1 text-xs font-medium text-blue-700 hover:underline dark:text-blue-400"
                  >
                    <Copy className="h-3.5 w-3.5" /> কপি
                  </button>
                </div>
              )}
              <p className="text-xs leading-relaxed text-slate-500 dark:text-slate-400">
                বাস্তব নিরাপত্তার কারণে শুধু নাম দিলে Google-এর ভেতরের ব্যক্তিগত Gmail ইনবক্স কোনো ওয়েবসাইট পড়তে পারে না। উপরের ঠিকানাটি আপনার নিজের Gmail-এ মেইল আনবে; সরাসরি এখানে পড়তে চাইলে Gmail থেকে আপনার Cloudflare ডোমেনে ফরওয়ার্ড করুন অথবা নিচের OAuth অপশন ব্যবহার করুন।
              </p>
            </form>

            {/* Optional OAuth direct inbox reader */}
            <details className="rounded-lg border border-slate-200 p-3.5 dark:border-slate-800">
              <summary className="cursor-pointer text-xs font-semibold text-slate-700 dark:text-slate-300">
                সরাসরি এখানে Gmail ইনবক্স পড়তে OAuth টোকেন যুক্ত করুন (ঐচ্ছিক)
              </summary>
              <form onSubmit={handleGmailSubmit} className="mt-3 space-y-3">
                <textarea
                  rows={3}
                  spellCheck={false}
                  value={gmailInput}
                  onChange={(e) => setGmailInput(e.target.value)}
                  placeholder="name@gmail.com|refresh_token|client_id|client_secret"
                  className="font-mono-addr w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                />
                {(localError || error) && (
                  <p className="text-sm text-red-600 dark:text-red-400">{localError || error}</p>
                )}
                <div className="flex justify-end">
                  <button
                    type="submit"
                    disabled={saving}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-blue-700 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    <span>{saving ? 'যাচাই হচ্ছে...' : 'OAuth যুক্ত করুন'}</span>
                  </button>
                </div>
              </form>
            </details>

            {gmailAccounts.length > 0 && (
              <ul className="space-y-1.5 border-t border-slate-200 pt-4 dark:border-slate-800">
                {gmailAccounts.map((acc) => {
                  const active = acc.id === activeGmailId;
                  return (
                    <li
                      key={acc.id}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-2 ${
                        active
                          ? 'border-blue-200 bg-blue-50/70 dark:border-blue-900/70 dark:bg-blue-950/40'
                          : 'border-slate-200 dark:border-slate-800'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          onSelectGmail(acc.id);
                          onClose();
                        }}
                        className="min-w-0 flex-1 text-left"
                      >
                        <span className="font-mono-addr block truncate text-xs font-medium text-slate-900 dark:text-slate-100">
                          {acc.email}
                        </span>
                        <span className="text-[11px] text-slate-500">
                          {active ? 'সক্রিয় (+alias)' : 'চালু করতে ক্লিক করুন'}
                        </span>
                      </button>
                      <div className="flex items-center gap-1">
                        {active && <Check className="h-4 w-4 text-blue-700 dark:text-blue-400" />}
                        <button
                          type="button"
                          onClick={() => onRemoveGmail(acc.id)}
                          aria-label={`${acc.email} সরান`}
                          className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/60"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </li>
                  );
                })}
              </ul>
            )}
          </div>
        )}

        {tab === 'outlook' && !enableOutlookOAuth && (
          <div className="mt-5 rounded-lg border border-amber-200 bg-amber-50 p-4 text-sm text-amber-800 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-300">
            Outlook সংযোগ বর্তমানে অ্যাডমিন দ্বারা বন্ধ রাখা হয়েছে।
          </div>
        )}

        {tab === 'outlook' && enableOutlookOAuth && (
          <div className="mt-5">
            <form onSubmit={handleOutlookSubmit} className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label
                  htmlFor="outlook-lines"
                  className="block text-sm font-medium text-slate-700 dark:text-slate-300"
                >
                  Outmail / Outlook বাল্ক আপলোড (সব ফরম্যাট সাপোর্টেড)
                </label>
                <div>
                  <input
                    ref={outlookFileInputRef}
                    type="file"
                    accept={OUTLOOK_UPLOAD_ACCEPT}
                    onChange={handleOutlookFileChange}
                    className="hidden"
                  />
                  <button
                    type="button"
                    onClick={() => outlookFileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    ফাইল আপলোড (.xlsx/.csv/.txt/.json)
                  </button>
                </div>
              </div>
              <textarea
                id="outlook-lines"
                rows={4}
                spellCheck={false}
                value={outlookInput}
                onChange={(e) => setOutlookInput(e.target.value)}
                placeholder={'যেকোনো ফরম্যাটে পেস্ট বা Excel / Google Sheet (.xlsx, .xls, .ods, .csv, .tsv) আপলোড করুন:\nemail|refresh_token|client_id\nemail|password|refresh_token|client_id\nemail:password:client_id:refresh_token\nemail----pass----token----client_id  অথবা  Google Sheet থেকে কপি-পেস্ট / JSON'}
                className="font-mono-addr w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
              {outlookPreview && (
                <p className="text-xs text-slate-600 dark:text-slate-400">
                  শনাক্ত হয়েছে:{' '}
                  <span className="font-mono-addr font-semibold text-emerald-700 dark:text-emerald-400">
                    {outlookPreview.entries.length} টি
                  </span>
                  {outlookPreview.duplicateCount > 0 && (
                    <span> · ডুপ্লিকেট {outlookPreview.duplicateCount}</span>
                  )}
                  {outlookPreview.invalidLines.length > 0 && (
                    <span className="text-amber-700 dark:text-amber-400">
                      {' '}
                      · অসম্পূর্ণ লাইন {outlookPreview.invalidLines.length}
                    </span>
                  )}
                </p>
              )}
              <p className="text-xs text-slate-500 dark:text-slate-400">
                <span className="font-mono-addr">| : :: ; , Tab ---- Space JSON CSV</span> — যেকোনো অর্ডার ও ফরম্যাট অটোমেটিক শনাক্ত হয়। পাসওয়ার্ড থাকলে ব্রাউজারেই বাদ দেওয়া হয়। টোকেন এনক্রিপ্টেড অবস্থায় স্থায়ীভাবে সংরক্ষিত থাকে।
              </p>
              {(localError || error) && (
                <p className="text-sm text-red-600 dark:text-red-400">{localError || error}</p>
              )}
              <div className="flex flex-wrap items-center justify-between gap-3">
                <label className="inline-flex cursor-pointer items-center gap-2 text-xs text-slate-600 dark:text-slate-400">
                  <input
                    type="checkbox"
                    checked={outlookSkipVerify}
                    onChange={(e) => setOutlookSkipVerify(e.target.checked)}
                    className="h-3.5 w-3.5 accent-blue-600"
                  />
                  লাইভ ভেরিফিকেশন ছাড়াই দ্রুত বাল্ক আপলোড
                </label>
                <button
                  type="submit"
                  disabled={saving || outlookBulkBusy || !outlookInput.trim()}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-blue-700 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  <Plus className="h-4 w-4" />
                  <span>
                    {outlookBulkBusy && outlookProgress
                      ? `আপলোড হচ্ছে... ${outlookProgress.done}/${outlookProgress.total}`
                      : saving
                        ? 'যাচাই হচ্ছে...'
                        : 'বাল্ক আপলোড করুন'}
                  </span>
                </button>
              </div>
            </form>

            {outlookBulkReport && (
              <div className="mt-3 rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs dark:border-slate-800 dark:bg-slate-950">
                <p className="font-semibold text-emerald-700 dark:text-emerald-400">
                  সফলভাবে সংরক্ষিত: {outlookBulkReport.added.length} টি
                </p>
                {outlookBulkReport.failed.length > 0 && (
                  <ul className="mt-1.5 max-h-28 space-y-0.5 overflow-y-auto text-red-600 dark:text-red-400">
                    {outlookBulkReport.failed.map((f, idx) => (
                      <li key={`${f.email}-${idx}`}>
                        <span className="font-mono-addr">{f.email}</span> — {f.error}
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            )}

            {outlookAccounts.length > 0 && (
              <ul className="mt-4 space-y-1.5 border-t border-slate-200 pt-4 dark:border-slate-800">
                {outlookAccounts.map((acc) => {
                  const active = acc.id === activeOutlookId;
                  return (
                    <li
                      key={acc.id}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-2 ${
                        active
                          ? 'border-blue-200 bg-blue-50/70 dark:border-blue-900/70 dark:bg-blue-950/40'
                          : 'border-slate-200 dark:border-slate-800'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => {
                          onSelectOutlook(acc.id);
                          onClose();
                        }}
                        className="min-w-0 flex-1 text-left"
                      >
                        <span className="font-mono-addr block truncate text-xs font-medium text-slate-900 dark:text-slate-100">
                          {acc.email}
                        </span>
                        <span className="text-[11px] text-slate-500">
                          {active ? 'সক্রিয় (+alias)' : 'চালু করতে ক্লিক করুন'}
                          {acc.isAdminManaged ? ' · অ্যাডমিন প্রদত্ত' : ' · স্থায়ীভাবে সংরক্ষিত'}
                        </span>
                      </button>
                      <div className="flex items-center gap-1">
                        {active && <Check className="h-4 w-4 text-blue-700 dark:text-blue-400" />}
                        {!acc.isAdminManaged && (
                          <button
                            type="button"
                            onClick={() => onRemoveOutlook(acc.id)}
                            aria-label={`${acc.email} সরান`}
                            title="স্থায়ীভাবে মুছুন"
                            className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/60"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        )}
                      </div>
                    </li>
                  );
                })}
              </ul>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
