import {useMemo, useRef, useState} from 'react';
import {
  ArrowLeft,
  Check,
  CheckCircle2,
  Copy,
  Loader2,
  Mail,
  RotateCcw,
  Square,
  Trash2,
  Upload,
  X,
  XCircle,
} from 'lucide-react';
import {fetchDirectInbox} from '../api.ts';
import type {DirectInboxMessage, DirectInboxMode} from '../types.ts';
import {
  OUTLOOK_UPLOAD_ACCEPT,
  parseGetInboxBulk,
  readOutlookUploadFile,
  type GetInboxAccountItem,
} from '../utils/parseOutlook.ts';

interface GetInboxPageProps {
  onBack: () => void;
}

type QueueStatus = 'queued' | 'loading' | 'success' | 'error';

interface QueueRow {
  serial: number;
  id: string;
  item: GetInboxAccountItem;
  mode: DirectInboxMode;
  status: QueueStatus;
  messages: DirectInboxMessage[];
  latestCode: string | null;
  error?: string;
}

const MODE_OPTIONS: ReadonlyArray<{
  id: DirectInboxMode;
  title: string;
  subtitle: string;
}> = [
  {
    id: 'graph',
    title: 'Graph API',
    subtitle: 'Microsoft Graph API (email|refresh_token|client_id|client_secret)',
  },
  {
    id: 'oauth2_imap',
    title: 'OAuth2 (IMAP/POP3)',
    subtitle: 'Outlook XOAUTH2 IMAP (email|refresh_token|client_id|client_secret)',
  },
  {
    id: 'roundcube',
    title: 'Roundcube',
    subtitle: 'IMAP / Webmail লগইন (email|password বা email|password|host|port)',
  },
];

const MAX_UPLOAD_BYTES = 5 * 1024 * 1024;

function copyTextSafe(text: string): Promise<boolean> {
  if (navigator.clipboard?.writeText) {
    return navigator.clipboard
      .writeText(text)
      .then(() => true)
      .catch(() => false);
  }
  return Promise.resolve(false);
}

export function GetInboxPage({onBack}: GetInboxPageProps) {
  const [mode, setMode] = useState<DirectInboxMode>('graph');
  const [rawInput, setRawInput] = useState('');
  const [rows, setRows] = useState<QueueRow[]>([]);
  const [running, setRunning] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [viewingRowId, setViewingRowId] = useState<string | null>(null);
  const [selectedMsgId, setSelectedMsgId] = useState<string | null>(null);
  const [bodyMode, setBodyMode] = useState<'html' | 'text'>('html');

  const stopRef = useRef(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const preview = useMemo(
    () => (rawInput.trim() ? parseGetInboxBulk(rawInput, mode) : null),
    [rawInput, mode],
  );

  const viewingRow = useMemo(
    () => rows.find((r) => r.id === viewingRowId) ?? null,
    [rows, viewingRowId],
  );

  const activeMessage = useMemo(() => {
    if (!viewingRow) return null;
    if (selectedMsgId) {
      const found = viewingRow.messages.find((m) => m.id === selectedMsgId);
      if (found) return found;
    }
    return viewingRow.messages[0] ?? null;
  }, [viewingRow, selectedMsgId]);

  const stats = useMemo(() => {
    let success = 0;
    let error = 0;
    let pending = 0;
    for (const r of rows) {
      if (r.status === 'success') success += 1;
      else if (r.status === 'error') error += 1;
      else pending += 1;
    }
    return {total: rows.length, success, error, pending};
  }, [rows]);

  const handleCopy = async (text: string, key: string) => {
    const ok = await copyTextSafe(text);
    if (ok) {
      setCopiedId(key);
      window.setTimeout(() => {
        setCopiedId((prev) => (prev === key ? null : prev));
      }, 1500);
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    if (file.size > MAX_UPLOAD_BYTES) {
      setUploadError('ফাইলটি ৫ MB-এর চেয়ে ছোট হতে হবে।');
      return;
    }
    try {
      const content = await readOutlookUploadFile(file);
      if (!content.trim()) {
        setUploadError('ফাইলটিতে কোনো ডেটা পাওয়া যায়নি।');
        return;
      }
      setUploadError(null);
      setRawInput((prev) => (prev.trim() ? `${prev.trim()}\n${content}` : content));
    } catch {
      setUploadError('ফাইলটি পড়া যায়নি। সঠিক .xlsx, .xls, .ods, .csv, .tsv, .txt বা .json ফাইল দিন।');
    }
  };

  const runSerialQueue = async (targets: QueueRow[]) => {
    if (targets.length === 0) return;
    stopRef.current = false;
    setRunning(true);

    for (const row of targets) {
      if (stopRef.current) break;
      setRows((prev) =>
        prev.map((r) => (r.id === row.id ? {...r, status: 'loading', error: undefined} : r)),
      );

      try {
        const res = await fetchDirectInbox(
          row.item.kind === 'roundcube'
            ? {
                mode: 'roundcube',
                email: row.item.email,
                password: row.item.password,
                host: row.item.host,
                port: row.item.port,
              }
            : {
                mode: row.mode,
                email: row.item.email,
                refreshToken: row.item.refreshToken,
                clientId: row.item.clientId,
                clientSecret: row.item.clientSecret,
              },
        );
        setRows((prev) =>
          prev.map((r) =>
            r.id === row.id
              ? {
                  ...r,
                  status: 'success',
                  messages: res.messages,
                  latestCode: res.latestCode,
                  error: undefined,
                }
              : r,
          ),
        );
      } catch (err) {
        const message = err instanceof Error ? err.message : 'ইনবক্স লোড করা যায়নি।';
        setRows((prev) =>
          prev.map((r) =>
            r.id === row.id
              ? {
                  ...r,
                  status: 'error',
                  error: message,
                }
              : r,
          ),
        );
      }
    }

    setRunning(false);
  };

  const handleStart = async (e: React.FormEvent) => {
    e.preventDefault();
    if (running) return;
    const parsed = parseGetInboxBulk(rawInput, mode);
    if (parsed.items.length === 0) {
      setUploadError(
        mode === 'roundcube'
          ? 'কোনো বৈধ অ্যাকাউন্ট পাওয়া যায়নি। ফরম্যাট: email|password (অথবা email|password|host|port)।'
          : 'কোনো বৈধ অ্যাকাউন্ট পাওয়া যায়নি। ফরম্যাট: email|refresh_token|client_id|client_secret (বা client_secret ছাড়াও চলবে)।',
      );
      return;
    }
    setUploadError(null);
    const nextRows: QueueRow[] = parsed.items.map((item, idx) => ({
      serial: idx + 1,
      id: `${Date.now()}-${idx}-${item.email}`,
      item,
      mode,
      status: 'queued',
      messages: [],
      latestCode: null,
    }));
    setRows(nextRows);
    setViewingRowId(null);
    setSelectedMsgId(null);
    await runSerialQueue(nextRows);
  };

  const handleRetryFailed = () => {
    if (running) return;
    const failed = rows.filter((r) => r.status === 'error' || r.status === 'queued');
    void runSerialQueue(failed);
  };

  const handleRetryOne = (row: QueueRow) => {
    if (running) return;
    void runSerialQueue([row]);
  };

  const handleDeleteRow = (id: string) => {
    setRows((prev) =>
      prev.filter((r) => r.id !== id).map((r, idx) => ({...r, serial: idx + 1})),
    );
    if (viewingRowId === id) {
      setViewingRowId(null);
      setSelectedMsgId(null);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white/95 backdrop-blur-sm dark:border-slate-800 dark:bg-slate-950/95">
        <div className="mx-auto flex h-14 max-w-6xl items-center justify-between gap-3 px-4 sm:px-6">
          <button
            type="button"
            onClick={onBack}
            className="inline-flex items-center gap-1.5 text-sm font-medium text-slate-600 transition-colors hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100"
          >
            <ArrowLeft className="h-4 w-4" />
            ড্যাশবোর্ডে ফিরুন
          </button>
          <span className="font-display text-base font-bold tracking-tight">BartaDrop</span>
        </div>
      </header>

      <main className="mx-auto max-w-6xl space-y-6 px-4 py-8 sm:px-6">
        <div className="flex items-start gap-3">
          <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-blue-700 text-white dark:bg-blue-600">
            <Mail className="h-5 w-5" />
          </div>
          <div>
            <h1 className="font-display text-2xl font-bold tracking-tight">Get Inbox Message</h1>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
              Graph API, OAuth2 (IMAP/POP3) অথবা Roundcube ব্যবহার করে বাল্ক অ্যাকাউন্ট থেকে সিরিয়াল বাই সিরিয়াল ইনবক্স মেসেজ ও OTP কোড পড়ুন।
            </p>
          </div>
        </div>

        <form
          onSubmit={handleStart}
          className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
        >
          <fieldset>
            <legend className="text-xs font-semibold uppercase tracking-wide text-slate-500 dark:text-slate-400">
              সংযোগ মোড নির্বাচন করুন
            </legend>
            <div className="mt-2.5 grid grid-cols-1 gap-2 sm:grid-cols-3">
              {MODE_OPTIONS.map((opt) => {
                const selected = mode === opt.id;
                return (
                  <label
                    key={opt.id}
                    className={`flex cursor-pointer items-center justify-between gap-2 rounded-lg border px-3.5 py-3 text-sm transition-colors ${
                      selected
                        ? 'border-blue-600 bg-blue-50 text-blue-900 dark:border-blue-500 dark:bg-blue-950/40 dark:text-blue-100'
                        : 'border-slate-200 bg-slate-50 text-slate-700 hover:border-slate-300 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-300 dark:hover:border-slate-700'
                    }`}
                  >
                    <span className="font-semibold">{opt.title}</span>
                    <input
                      type="radio"
                      name="get-inbox-mode"
                      checked={selected}
                      onChange={() => {
                        setMode(opt.id);
                        setUploadError(null);
                      }}
                      className="h-4 w-4 accent-blue-700"
                    />
                  </label>
                );
              })}
            </div>
          </fieldset>

          <div className="space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label
                htmlFor="get-inbox-textarea"
                className="text-sm font-medium text-slate-700 dark:text-slate-300"
              >
                বাল্ক অ্যাকাউন্ট তালিকা (প্রতি লাইনে একটি)
              </label>
              <div>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept={OUTLOOK_UPLOAD_ACCEPT}
                  onChange={handleFileChange}
                  className="hidden"
                />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-200 dark:hover:bg-slate-800"
                >
                  <Upload className="h-3.5 w-3.5" />
                  ফাইল আপলোড (.xlsx/.csv/.txt/.json)
                </button>
              </div>
            </div>

            <textarea
              id="get-inbox-textarea"
              rows={6}
              spellCheck={false}
              value={rawInput}
              onChange={(e) => setRawInput(e.target.value)}
              placeholder={
                mode === 'roundcube'
                  ? 'user1@outlook.com|password\nuser2@domain.com|password|mail.domain.com|993\nঅথবা Google Sheet / Excel ফাইল আপলোড করুন'
                  : 'user1@outlook.com|M.C501_...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx|client_secret\nuser2@hotmail.com|M.C501_...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx\nঅথবা Excel / Google Sheet / CSV / JSON আপলোড করুন'
              }
              className="font-mono-addr w-full rounded-lg border border-slate-300 bg-white px-3.5 py-3 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />

            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500 dark:text-slate-400">
              <span>
                {mode === 'roundcube'
                  ? 'Format: email|password অথবা email|password|imap_host|port (প্রতি লাইনে একটি)'
                  : 'Format: email|refresh_token|client_id|client_secret (client_secret ঐচ্ছিক · সব ডেলিমিটার সাপোর্টেড)'}
              </span>
              {preview && (
                <span>
                  শনাক্ত:{' '}
                  <strong className="font-mono-addr text-emerald-700 dark:text-emerald-400">
                    {preview.items.length} টি
                  </strong>
                  {preview.duplicateCount > 0 && ` · ডুপ্লিকেট ${preview.duplicateCount}`}
                  {preview.invalidLines.length > 0 && (
                    <span className="text-amber-700 dark:text-amber-400">
                      {' '}
                      · বাদ পড়া লাইন {preview.invalidLines.length}
                    </span>
                  )}
                </span>
              )}
            </div>
          </div>

          {uploadError && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300">
              {uploadError}
            </div>
          )}

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="submit"
              disabled={running}
              className="inline-flex h-11 items-center justify-center gap-2 rounded-lg bg-blue-700 px-6 text-sm font-semibold text-white transition-colors hover:bg-blue-800 disabled:opacity-60 dark:bg-blue-600 dark:hover:bg-blue-500"
            >
              {running ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  সিরিয়াল চেক চলছে... ({stats.success + stats.error}/{stats.total})
                </>
              ) : (
                <>
                  <Mail className="h-4 w-4" />
                  Get Inbox Message
                </>
              )}
            </button>

            {running && (
              <button
                type="button"
                onClick={() => {
                  stopRef.current = true;
                }}
                className="inline-flex h-11 items-center gap-1.5 rounded-lg border border-red-300 bg-red-50 px-4 text-sm font-semibold text-red-700 hover:bg-red-100 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
              >
                <Square className="h-3.5 w-3.5" />
                থামান
              </button>
            )}
          </div>

          <p className="text-[11px] text-slate-500 dark:text-slate-400">
            নিরাপত্তা নোট: এখানে দেওয়া পাসওয়ার্ড, Client Secret বা Refresh Token সার্ভারে সেভ বা লগ করা হয় না—শুধু ইনবক্স রিড করার সময় মেমোরিতে ব্যবহার হয়।
          </p>
        </form>

        {rows.length > 0 && (
          <section className="overflow-hidden rounded-xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-900">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5 dark:border-slate-800">
              <div className="text-sm font-semibold">
                সিরিয়াল ফলাফল ({stats.total}) ·{' '}
                <span className="text-emerald-700 dark:text-emerald-400">সফল {stats.success}</span> ·{' '}
                <span className="text-red-700 dark:text-red-400">ব্যর্থ {stats.error}</span> ·{' '}
                <span className="text-slate-500">বাকি {stats.pending}</span>
              </div>
              <div className="flex items-center gap-2">
                {stats.error > 0 && !running && (
                  <button
                    type="button"
                    onClick={handleRetryFailed}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-300"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                    ব্যর্থগুলো আবার চেষ্টা
                  </button>
                )}
                {!running && (
                  <button
                    type="button"
                    onClick={() => {
                      setRows([]);
                      setViewingRowId(null);
                      setSelectedMsgId(null);
                    }}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    তালিকা মুছুন
                  </button>
                )}
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full min-w-[680px] text-left text-xs">
                <thead className="border-b border-slate-200 bg-slate-50 text-slate-600 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400">
                  <tr>
                    <th className="w-12 px-4 py-2.5 font-semibold">#</th>
                    <th className="px-4 py-2.5 font-semibold">ইমেইল</th>
                    <th className="w-36 px-4 py-2.5 font-semibold">স্ট্যাটাস</th>
                    <th className="px-4 py-2.5 font-semibold">সর্বশেষ মেইল / OTP</th>
                    <th className="w-40 px-4 py-2.5 text-right font-semibold">অ্যাকশন</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {rows.map((row) => {
                    const latest = row.messages[0];
                    return (
                      <tr
                        key={row.id}
                        className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40"
                      >
                        <td className="font-mono-addr px-4 py-3 font-semibold text-slate-500">
                          {row.serial}
                        </td>
                        <td className="font-mono-addr px-4 py-3 font-medium text-slate-900 dark:text-slate-100">
                          {row.item.email}
                        </td>
                        <td className="px-4 py-3">
                          {row.status === 'queued' && (
                            <span className="text-slate-500">অপেক্ষমান</span>
                          )}
                          {row.status === 'loading' && (
                            <span className="inline-flex items-center gap-1 text-blue-700 dark:text-blue-400">
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                              লোড হচ্ছে...
                            </span>
                          )}
                          {row.status === 'success' && (
                            <span className="inline-flex items-center gap-1 font-medium text-emerald-700 dark:text-emerald-400">
                              <CheckCircle2 className="h-3.5 w-3.5" />
                              সফল ({row.messages.length})
                            </span>
                          )}
                          {row.status === 'error' && (
                            <span className="inline-flex items-center gap-1 font-medium text-red-700 dark:text-red-400">
                              <XCircle className="h-3.5 w-3.5" />
                              ব্যর্থ
                            </span>
                          )}
                        </td>
                        <td className="max-w-xs px-4 py-3">
                          {row.status === 'error' ? (
                            <span className="text-red-700 dark:text-red-400">{row.error}</span>
                          ) : latest ? (
                            <div className="space-y-1">
                              <p className="truncate font-medium text-slate-900 dark:text-slate-100">
                                {latest.subject}
                              </p>
                              <div className="flex flex-wrap items-center gap-2">
                                <span className="truncate text-[11px] text-slate-500">
                                  {latest.from}
                                </span>
                                {row.latestCode && (
                                  <button
                                    type="button"
                                    onClick={() => void handleCopy(row.latestCode!, `otp-${row.id}`)}
                                    className="font-mono-addr inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-50 px-1.5 py-0.5 text-[11px] font-bold text-emerald-800 hover:bg-emerald-100 dark:border-emerald-800 dark:bg-emerald-950/50 dark:text-emerald-300"
                                  >
                                    {copiedId === `otp-${row.id}` ? (
                                      <Check className="h-3 w-3" />
                                    ) : (
                                      <Copy className="h-3 w-3" />
                                    )}
                                    {row.latestCode}
                                  </button>
                                )}
                              </div>
                            </div>
                          ) : row.status === 'success' ? (
                            <span className="text-slate-500">ইনবক্স খালি</span>
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>
                        <td className="px-4 py-3 text-right">
                          <div className="inline-flex items-center gap-1.5">
                            {row.status === 'success' && row.messages.length > 0 && (
                              <button
                                type="button"
                                onClick={() => {
                                  setViewingRowId(row.id);
                                  setSelectedMsgId(row.messages[0]?.id ?? null);
                                  setBodyMode('html');
                                }}
                                className="rounded-md bg-blue-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-blue-800 dark:bg-blue-600 dark:hover:bg-blue-500"
                              >
                                দেখুন
                              </button>
                            )}
                            {row.status === 'error' && !running && (
                              <button
                                type="button"
                                onClick={() => handleRetryOne(row)}
                                title="আবার চেষ্টা"
                                className="rounded-md border border-slate-300 p-1 text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
                              >
                                <RotateCcw className="h-3.5 w-3.5" />
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => handleDeleteRow(row.id)}
                              title="মুছে ফেলুন"
                              className="rounded-md border border-slate-300 p-1 text-slate-500 hover:border-red-300 hover:text-red-700 dark:border-slate-700 dark:hover:border-red-900 dark:hover:text-red-400"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}
      </main>

      {viewingRow && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-4 backdrop-blur-xs"
          onClick={(e) => {
            if (e.target === e.currentTarget) setViewingRowId(null);
          }}
        >
          <div className="flex max-h-[88vh] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl dark:border-slate-800 dark:bg-slate-900">
            <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 dark:border-slate-800">
              <div className="min-w-0">
                <p className="font-mono-addr truncate text-sm font-semibold">
                  #{viewingRow.serial} · {viewingRow.item.email}
                </p>
                <p className="text-xs text-slate-500">{viewingRow.messages.length} টি মেসেজ</p>
              </div>
              <button
                type="button"
                onClick={() => setViewingRowId(null)}
                aria-label="বন্ধ করুন"
                className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 dark:hover:bg-slate-800 dark:hover:text-slate-100"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <div className="grid flex-1 grid-cols-1 overflow-hidden md:grid-cols-[300px_1fr]">
              <div className="max-h-60 overflow-y-auto border-b border-slate-200 md:max-h-none md:border-r md:border-b-0 dark:border-slate-800">
                {viewingRow.messages.map((m) => {
                  const active = activeMessage?.id === m.id;
                  return (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => setSelectedMsgId(m.id)}
                      className={`w-full border-b border-slate-100 px-4 py-3 text-left transition-colors dark:border-slate-800/80 ${
                        active
                          ? 'bg-blue-50 dark:bg-blue-950/40'
                          : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
                      }`}
                    >
                      <p className="truncate text-xs font-semibold text-slate-900 dark:text-slate-100">
                        {m.subject}
                      </p>
                      <p className="mt-0.5 truncate text-[11px] text-slate-500">{m.from}</p>
                      {m.detectedCodes.length > 0 && (
                        <p className="font-mono-addr mt-1 text-[11px] font-bold text-emerald-700 dark:text-emerald-400">
                          OTP: {m.detectedCodes[0]}
                        </p>
                      )}
                    </button>
                  );
                })}
              </div>

              <div className="flex flex-1 flex-col overflow-hidden">
                {activeMessage && (
                  <>
                    <div className="border-b border-slate-200 px-5 py-3 dark:border-slate-800">
                      <h2 className="text-sm font-bold text-slate-900 dark:text-slate-100">
                        {activeMessage.subject}
                      </h2>
                      <p className="mt-0.5 text-xs text-slate-500">
                        প্রেরক: {activeMessage.from} · {activeMessage.date}
                      </p>
                      <div className="mt-2 flex flex-wrap items-center gap-2">
                        {activeMessage.detectedCodes.map((code) => (
                          <button
                            key={code}
                            type="button"
                            onClick={() => void handleCopy(code, `modal-${code}`)}
                            className="font-mono-addr inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-50 px-2 py-0.5 text-xs font-bold text-emerald-800 dark:border-emerald-800 dark:bg-emerald-950/50 dark:text-emerald-300"
                          >
                            {copiedId === `modal-${code}` ? (
                              <Check className="h-3 w-3" />
                            ) : (
                              <Copy className="h-3 w-3" />
                            )}
                            {code}
                          </button>
                        ))}
                        <div className="ml-auto flex rounded-md border border-slate-200 text-[11px] dark:border-slate-700">
                          <button
                            type="button"
                            onClick={() => setBodyMode('html')}
                            className={`px-2 py-1 ${
                              bodyMode === 'html'
                                ? 'bg-slate-900 text-white dark:bg-slate-100 dark:text-slate-900'
                                : 'text-slate-600 dark:text-slate-400'
                            }`}
                          >
                            HTML
                          </button>
                          <button
                            type="button"
                            onClick={() => setBodyMode('text')}
                            className={`px-2 py-1 ${
                              bodyMode === 'text'
                                ? 'bg-slate-900 text-white dark:bg-slate-100 dark:text-slate-900'
                                : 'text-slate-600 dark:text-slate-400'
                            }`}
                          >
                            Text
                          </button>
                        </div>
                      </div>
                    </div>
                    <div className="flex-1 overflow-auto bg-white p-4 dark:bg-slate-950">
                      {bodyMode === 'html' && activeMessage.sanitizedHtml ? (
                        <iframe
                          title="ইমেইল প্রিভিউ"
                          sandbox=""
                          srcDoc={`<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:system-ui,-apple-system,sans-serif;font-size:14px;line-height:1.5;margin:12px;color:#0f172a;word-break:break-word;}img{max-width:100%;height:auto;}a{color:#1d4ed8;}</style></head><body>${activeMessage.sanitizedHtml}</body></html>`}
                          className="h-[420px] w-full rounded border border-slate-200 bg-white"
                        />
                      ) : (
                        <pre className="whitespace-pre-wrap font-mono-addr text-xs text-slate-800 dark:text-slate-200">
                          {activeMessage.plainText || '(কোনো কনটেন্ট নেই)'}
                        </pre>
                      )}
                    </div>
                  </>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
