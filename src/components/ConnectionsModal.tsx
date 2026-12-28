import {useEffect, useState} from 'react';
import {Check, Copy, Plus, Trash2, X} from 'lucide-react';
import {addPublicCloudflareDomain} from '../api.ts';
import type {
  GmailAccountSummary,
  OutlookAccountSummary,
  UserCustomDomain,
} from '../types.ts';

type TabId = 'cloudflare' | 'gmail' | 'outlook';

interface ConnectionsModalProps {
  open: boolean;
  initialTab?: TabId;
  prefillDomain?: string;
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

function parseOutlookLines(rawText: string) {
  const lines = rawText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const entries: Array<{email: string; refreshToken: string; clientId: string}> = [];
  let invalidCount = 0;
  for (const line of lines) {
    const parts = line.split('|').map((p) => p.trim());
    let email = '';
    let refreshToken = '';
    let clientId = '';
    if (parts.length === 3) {
      [email, refreshToken, clientId] = parts;
    } else if (parts.length >= 4) {
      email = parts[0];
      refreshToken = parts[2];
      clientId = parts[3];
    } else {
      invalidCount += 1;
      continue;
    }
    if (!EMAIL_RE.test(email) || !UUID_RE.test(clientId) || refreshToken.length < 20) {
      invalidCount += 1;
      continue;
    }
    entries.push({email: email.toLowerCase(), refreshToken, clientId});
  }
  return {entries, invalidCount};
}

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
  onDomainsChanged,
  onCopyText,
}: ConnectionsModalProps) {
  const [tab, setTab] = useState<TabId>(initialTab);
  const [outlookInput, setOutlookInput] = useState('');
  const [gmailInput, setGmailInput] = useState('');
  const [gmailAliasBase, setGmailAliasBase] = useState('');
  const [generatedGmailAlias, setGeneratedGmailAlias] = useState('');
  const [localError, setLocalError] = useState<string | null>(null);

  const [newDomain, setNewDomain] = useState('');
  const [cfBusy, setCfBusy] = useState(false);
  const [cfError, setCfError] = useState<string | null>(null);
  const [cfResult, setCfResult] = useState<{
    alreadyRegistered: boolean;
    domain: UserCustomDomain;
  } | null>(null);

  useEffect(() => {
    if (open) {
      setTab(initialTab);
      setLocalError(null);
      setCfError(null);
      if (prefillDomain) {
        setNewDomain(prefillDomain);
      }
    }
  }, [open, initialTab, prefillDomain]);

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
    setCfBusy(true);
    setCfError(null);
    setCfResult(null);
    try {
      const res = await addPublicCloudflareDomain(newDomain.trim().toLowerCase());
      setCfResult(res);
      setNewDomain('');
      onDomainsChanged();
    } catch (err) {
      setCfError(err instanceof Error ? err.message : 'ডোমেন যোগ করা যায়নি।');
    } finally {
      setCfBusy(false);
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

  const handleOutlookSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const {entries, invalidCount} = parseOutlookLines(outlookInput);
    if (entries.length === 0) {
      setLocalError('সঠিক ফরম্যাটে দিন: email|refresh_token|client_id');
      return;
    }
    setLocalError(invalidCount > 0 ? `${invalidCount}টি লাইনের ফরম্যাট ভুল ছিল।` : null);
    onAddOutlookEntries(entries);
    setOutlookInput('');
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
                  <span>{cfBusy ? 'যুক্ত হচ্ছে...' : 'ডোমেন চালু করুন'}</span>
                </button>
              </div>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Cloudflare Email Routing → Catch-All রুটে নিচের Worker কোডটি একবার বসালেই এই ডোমেনের যে কোনো নাম দিয়ে সরাসরি ইনবক্স ও OTP পড়তে পারবেন।
              </p>
            </form>

            {cfError && <p className="text-sm text-red-600 dark:text-red-400">{cfError}</p>}

            {cfResult && (
              <div className="space-y-3 rounded-lg border border-emerald-200 bg-emerald-50/50 p-4 text-xs dark:border-emerald-900/60 dark:bg-emerald-950/30">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <p className="font-mono-addr text-sm font-semibold text-slate-900 dark:text-slate-100">
                      {cfResult.domain.domain}
                    </p>
                    <p className="text-xs text-emerald-700 dark:text-emerald-400">
                      {cfResult.alreadyRegistered
                        ? 'এই ডোমেনটি আগে থেকেই যুক্ত আছে — সরাসরি ইনবক্স খুলুন।'
                        : 'ডোমেন যুক্ত হয়েছে! নিচের Worker কোডটি এখনই কপি করে Cloudflare-এ বসান।'}
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onUseCloudflareDomain(cfResult.domain.domain);
                      onClose();
                    }}
                    className="rounded-lg bg-blue-700 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800"
                  >
                    ইনবক্স খুলুন
                  </button>
                </div>

                {!cfResult.alreadyRegistered && cfResult.domain.webhookSecret && (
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
                        Webhook Secret (এখনই সংরক্ষণ করুন):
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
                      {buildCloudflareWorkerScript(
                        cfResult.domain.webhookUrl,
                        cfResult.domain.webhookSecret,
                      )}
                    </pre>
                  </div>
                )}
              </div>
            )}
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
              <label
                htmlFor="outlook-lines"
                className="block text-sm font-medium text-slate-700 dark:text-slate-300"
              >
                Outlook OAuth লাইন পেস্ট করুন
              </label>
              <textarea
                id="outlook-lines"
                rows={3}
                spellCheck={false}
                value={outlookInput}
                onChange={(e) => setOutlookInput(e.target.value)}
                placeholder="name@outlook.com|refresh_token|client_id"
                className="font-mono-addr w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
              <p className="text-xs text-slate-500 dark:text-slate-400">
                ৪-অংশের লাইন দিলেও পাসওয়ার্ড ব্রাউজারেই বাদ দেওয়া হয়। টোকেন কেবল এই সেশনের RAM-এ থাকে।
              </p>
              {(localError || error) && (
                <p className="text-sm text-red-600 dark:text-red-400">{localError || error}</p>
              )}
              <div className="flex justify-end">
                <button
                  type="submit"
                  disabled={saving}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-blue-700 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60"
                >
                  <Plus className="h-4 w-4" />
                  <span>{saving ? 'যাচাই হচ্ছে...' : 'Outlook যুক্ত করুন'}</span>
                </button>
              </div>
            </form>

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
                        </span>
                      </button>
                      <div className="flex items-center gap-1">
                        {active && <Check className="h-4 w-4 text-blue-700 dark:text-blue-400" />}
                        <button
                          type="button"
                          onClick={() => onRemoveOutlook(acc.id)}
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
      </div>
    </div>
  );
}
