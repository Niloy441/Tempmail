import {useEffect, useMemo, useRef, useState} from 'react';
import {
  ArrowLeft,
  Check,
  CheckCircle2,
  ChevronDown,
  Copy,
  Download,
  FileSpreadsheet,
  HelpCircle,
  Info,
  Loader2,
  Mail,
  Menu,
  RotateCcw,
  Search,
  Sparkles,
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
  normalizeLinesToPipeFormat,
  parseGetInboxBulk,
  readOutlookUploadFile,
  type GetInboxAccountItem,
} from '../utils/parseOutlook.ts';

interface GetInboxPageProps {
  onBack: () => void;
}

type QueueStatus = 'queued' | 'loading' | 'success' | 'error';
type ResultFilter = 'all' | 'success' | 'otp' | 'error' | 'empty' | 'queued';

interface QueueRow {
  serial: number;
  id: string;
  rawLine: string;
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
  shortDesc: string;
  formatHint: string;
  placeholder: string;
}> = [
  {
    id: 'graph',
    title: 'Graph API',
    shortDesc: 'Microsoft Graph REST API — দ্রুত ও নির্ভরযোগ্য',
    formatHint: 'Format: email|refresh_token|client_id|client_secret (each line)',
    placeholder:
      'user1@outlook.com|M.C501_BAY...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx|client_secret\nuser2@hotmail.com|M.C501_BAY...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
  },
  {
    id: 'oauth2_imap',
    title: 'OAuth2 (IMAP/POP3)',
    shortDesc: 'Microsoft XOAUTH2 IMAP প্রোটোকল',
    formatHint: 'Format: email|refresh_token|client_id|client_secret (each line)',
    placeholder:
      'user1@outlook.com|M.C501_BAY...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx|client_secret\nuser2@live.com|M.C501_BAY...|xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
  },
  {
    id: 'roundcube',
    title: 'Roundcube',
    shortDesc: 'Webmail / IMAP পাসওয়ার্ড লগইন',
    formatHint: 'Format: email|password or email|password|host|port (each line)',
    placeholder:
      'user1@domain.com|password123|mail.domain.com|993\nuser2@domain.com|password456',
  },
];

const MAX_UPLOAD_BYTES = 5 * 1024 * 1024;

function copyTextSafe(text: string): Promise<boolean> {
  if (!text) return Promise.resolve(false);
  if (navigator.clipboard?.writeText) {
    return navigator.clipboard
      .writeText(text)
      .then(() => true)
      .catch(() => false);
  }
  try {
    const el = document.createElement('textarea');
    el.value = text;
    el.setAttribute('readonly', '');
    el.style.position = 'fixed';
    el.style.opacity = '0';
    document.body.appendChild(el);
    el.select();
    const ok = document.execCommand('copy');
    el.remove();
    return Promise.resolve(ok);
  } catch {
    return Promise.resolve(false);
  }
}

function downloadBlobFile(content: string | Blob, filename: string, mime = 'text/plain;charset=utf-8') {
  const blob = content instanceof Blob ? content : new Blob([content], {type: mime});
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function itemToRawLine(item: GetInboxAccountItem): string {
  if (item.kind === 'roundcube') {
    return [item.email, item.password, item.host ?? '', item.port ? String(item.port) : '']
      .filter(Boolean)
      .join('|');
  }
  return [item.email, item.refreshToken, item.clientId, item.clientSecret ?? '']
    .filter(Boolean)
    .join('|');
}

function csvCell(val: string | number): string {
  const s = String(val ?? '');
  return `"${s.replace(/"/g, '""')}"`;
}

export function GetInboxPage({onBack}: GetInboxPageProps) {
  const [mode, setMode] = useState<DirectInboxMode>('graph');
  const [modePickerOpen, setModePickerOpen] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const [helpOpen, setHelpOpen] = useState(false);

  const [rawInput, setRawInput] = useState('');
  const [defaultImapHost, setDefaultImapHost] = useState('');
  const [defaultImapPort, setDefaultImapPort] = useState('993');
  const [concurrency, setConcurrency] = useState<1 | 3>(1);

  const [rows, setRows] = useState<QueueRow[]>([]);
  const [running, setRunning] = useState(false);
  const [dragActive, setDragActive] = useState(false);

  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  const [resultFilter, setResultFilter] = useState<ResultFilter>('all');
  const [searchQuery, setSearchQuery] = useState('');

  const [viewingRowId, setViewingRowId] = useState<string | null>(null);
  const [selectedMsgId, setSelectedMsgId] = useState<string | null>(null);
  const [bodyMode, setBodyMode] = useState<'html' | 'text'>('html');

  const stopRef = useRef(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const noticeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const activeModeMeta = useMemo(
    () => MODE_OPTIONS.find((m) => m.id === mode) ?? MODE_OPTIONS[0],
    [mode],
  );

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setModePickerOpen(false);
        setMenuOpen(false);
        setHelpOpen(false);
        setViewingRowId(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const flashNotice = (msg: string) => {
    if (noticeTimerRef.current) clearTimeout(noticeTimerRef.current);
    setStatusNotice(msg);
    noticeTimerRef.current = setTimeout(() => setStatusNotice(null), 2800);
  };

  const preview = useMemo(
    () => (rawInput.trim() ? parseGetInboxBulk(rawInput, mode) : null),
    [rawInput, mode],
  );

  const lineCount = useMemo(
    () =>
      rawInput
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean).length,
    [rawInput],
  );

  const stats = useMemo(() => {
    let success = 0;
    let error = 0;
    let pending = 0;
    let withOtp = 0;
    let empty = 0;
    for (const r of rows) {
      if (r.status === 'success') {
        success += 1;
        if (r.latestCode) withOtp += 1;
        if (r.messages.length === 0) empty += 1;
      } else if (r.status === 'error') {
        error += 1;
      } else {
        pending += 1;
      }
    }
    return {total: rows.length, success, error, pending, withOtp, empty};
  }, [rows]);

  const progressPct =
    stats.total > 0 ? Math.round(((stats.success + stats.error) / stats.total) * 100) : 0;

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return rows.filter((row) => {
      if (resultFilter === 'success' && row.status !== 'success') return false;
      if (resultFilter === 'otp' && !row.latestCode) return false;
      if (resultFilter === 'error' && row.status !== 'error') return false;
      if (resultFilter === 'empty' && !(row.status === 'success' && row.messages.length === 0))
        return false;
      if (resultFilter === 'queued' && !(row.status === 'queued' || row.status === 'loading'))
        return false;
      if (!q) return true;
      const latest = row.messages[0];
      return (
        String(row.serial).includes(q) ||
        row.item.email.toLowerCase().includes(q) ||
        (row.latestCode ?? '').toLowerCase().includes(q) ||
        (latest?.subject ?? '').toLowerCase().includes(q) ||
        (latest?.from ?? '').toLowerCase().includes(q) ||
        (row.error ?? '').toLowerCase().includes(q)
      );
    });
  }, [rows, resultFilter, searchQuery]);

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

  const handleCopy = async (text: string, key: string, toastText?: string) => {
    const ok = await copyTextSafe(text);
    if (ok) {
      setCopiedKey(key);
      if (toastText) flashNotice(toastText);
      window.setTimeout(() => {
        setCopiedKey((prev) => (prev === key ? null : prev));
      }, 1600);
    }
  };

  const buildRowsFromText = (text: string, nextMode: DirectInboxMode): QueueRow[] => {
    const parsed = parseGetInboxBulk(text, nextMode);
    const stamp = Date.now();
    return parsed.items.map((item, idx) => ({
      serial: idx + 1,
      id: `${stamp}-${idx}-${item.email}`,
      rawLine: itemToRawLine(item),
      item,
      mode: nextMode,
      status: 'queued',
      messages: [],
      latestCode: null,
    }));
  };

  const ingestUploadedFile = async (file: File) => {
    if (file.size > MAX_UPLOAD_BYTES) {
      setUploadError('ফাইলটি ৫ MB-এর চেয়ে ছোট হতে হবে।');
      return;
    }
    try {
      const pipeContent = await readOutlookUploadFile(file, {
        separator: '|',
        skipHeader: true,
      });
      if (!pipeContent.trim()) {
        setUploadError('ফাইলটিতে কোনো ডেটা পাওয়া যায়নি।');
        return;
      }
      const normalized = normalizeLinesToPipeFormat(pipeContent);
      const nextBlock = normalized || pipeContent.trim();
      const merged = rawInput.trim() ? `${rawInput.trim()}\n${nextBlock}` : nextBlock;

      setUploadError(null);
      setRawInput(merged);

      // Immediately line up every imported Excel/CSV/TXT row in the serial queue (#1, #2, #3...)
      const queuedRows = buildRowsFromText(merged, mode);
      if (queuedRows.length > 0 && !running) {
        setRows(queuedRows);
        setResultFilter('all');
        setViewingRowId(null);
        setSelectedMsgId(null);
        flashNotice(`${queuedRows.length}টি অ্যাকাউন্ট লাইন বাই লাইন সিরিয়ালে বসানো হয়েছে।`);
      } else {
        const addedCount = nextBlock.split(/\r?\n/).filter((l) => l.trim()).length;
        flashNotice(`${addedCount}টি লাইন টেক্সট বক্সে যুক্ত হয়েছে।`);
      }
    } catch {
      setUploadError(
        'ফাইলটি পড়া যায়নি। সঠিক .xlsx, .xls, .ods, .csv, .tsv, .txt বা .json ফাইল দিন।',
      );
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    await ingestUploadedFile(file);
  };

  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragActive(false);
    const file = e.dataTransfer.files?.[0];
    if (file) await ingestUploadedFile(file);
  };

  const handleNormalizePipe = () => {
    if (!rawInput.trim()) return;
    const normalized = normalizeLinesToPipeFormat(rawInput);
    if (!normalized) {
      setUploadError('ফরম্যাট করার মতো কোনো বৈধ লাইন পাওয়া যায়নি।');
      return;
    }
    setUploadError(null);
    setRawInput(normalized);
    if (!running) {
      const queuedRows = buildRowsFromText(normalized, mode);
      if (queuedRows.length > 0) setRows(queuedRows);
    }
    flashNotice('সব লাইন email|token|client_id|secret ফরম্যাটে সাজানো হয়েছে।');
  };

  const handleDeduplicate = () => {
    const parsed = parseGetInboxBulk(rawInput, mode);
    if (parsed.items.length === 0) return;
    const nextText = parsed.items.map(itemToRawLine).join('\n');
    setRawInput(nextText);
    if (!running) setRows(buildRowsFromText(nextText, mode));
    flashNotice(
      parsed.duplicateCount > 0
        ? `${parsed.duplicateCount}টি ডুপ্লিকেট লাইন বাদ দেওয়া হয়েছে।`
        : 'কোনো ডুপ্লিকেট লাইন পাওয়া যায়নি।',
    );
  };

  const fetchOneRow = async (row: QueueRow) => {
    setRows((prev) =>
      prev.map((r) => (r.id === row.id ? {...r, status: 'loading', error: undefined} : r)),
    );
    try {
      const parsedPort = Number.parseInt(defaultImapPort, 10);
      const fallbackPort = parsedPort >= 1 && parsedPort <= 65535 ? parsedPort : undefined;
      const res = await fetchDirectInbox(
        row.item.kind === 'roundcube'
          ? {
              mode: 'roundcube',
              email: row.item.email,
              password: row.item.password,
              host: row.item.host || defaultImapHost.trim() || undefined,
              port: row.item.port || fallbackPort,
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
        prev.map((r) => (r.id === row.id ? {...r, status: 'error', error: message} : r)),
      );
    }
  };

  const runQueue = async (targets: QueueRow[]) => {
    if (targets.length === 0) return;
    stopRef.current = false;
    setRunning(true);

    if (concurrency === 1) {
      for (const row of targets) {
        if (stopRef.current) break;
        await fetchOneRow(row);
      }
    } else {
      let cursor = 0;
      const workers = Array.from({length: Math.min(concurrency, targets.length)}).map(async () => {
        while (!stopRef.current) {
          const idx = cursor;
          cursor += 1;
          if (idx >= targets.length) break;
          await fetchOneRow(targets[idx]);
        }
      });
      await Promise.all(workers);
    }

    setRunning(false);
  };

  const handleStart = async (e: React.FormEvent) => {
    e.preventDefault();
    if (running) return;
    const nextRows = buildRowsFromText(rawInput, mode);
    if (nextRows.length === 0) {
      setUploadError(
        mode === 'roundcube'
          ? 'কোনো বৈধ অ্যাকাউন্ট পাওয়া যায়নি। ফরম্যাট: email|password অথবা email|password|host|port'
          : 'কোনো বৈধ অ্যাকাউন্ট পাওয়া যায়নি। ফরম্যাট: email|refresh_token|client_id|client_secret',
      );
      return;
    }
    setUploadError(null);
    setRows(nextRows);
    setResultFilter('all');
    setViewingRowId(null);
    setSelectedMsgId(null);
    await runQueue(nextRows);
  };

  const handleRetryFailed = () => {
    if (running) return;
    const targets = rows.filter((r) => r.status === 'error' || r.status === 'queued');
    void runQueue(targets);
  };

  const handleRetryOne = (row: QueueRow) => {
    if (running) return;
    void runQueue([row]);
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

  const handleClearAll = () => {
    if (running) return;
    setRawInput('');
    setRows([]);
    setViewingRowId(null);
    setSelectedMsgId(null);
    setUploadError(null);
    setResultFilter('all');
    setSearchQuery('');
    setMenuOpen(false);
  };

  const handleCopyAllOtps = async () => {
    const lines = rows
      .filter((r) => r.latestCode)
      .map((r) => `${r.item.email}|${r.latestCode}`);
    if (lines.length === 0) {
      flashNotice('এখনো কোনো OTP কোড পাওয়া যায়নি।');
      return;
    }
    await handleCopy(lines.join('\n'), 'all-otps', `${lines.length}টি OTP কপি হয়েছে।`);
    setMenuOpen(false);
  };

  const handleCopyEmails = async () => {
    const target = filteredRows.length > 0 ? filteredRows : rows;
    if (target.length === 0) return;
    await handleCopy(
      target.map((r) => r.item.email).join('\n'),
      'all-emails',
      `${target.length}টি ইমেইল কপি হয়েছে।`,
    );
  };

  const handleExportCsv = () => {
    if (rows.length === 0) return;
    const header = ['#', 'Email', 'Mode', 'Status', 'Messages', 'Latest OTP', 'Latest Subject', 'From', 'Error']
      .map(csvCell)
      .join(',');
    const body = rows.map((r) => {
      const latest = r.messages[0];
      return [
        r.serial,
        r.item.email,
        r.mode,
        r.status,
        r.messages.length,
        r.latestCode ?? '',
        latest?.subject ?? '',
        latest?.from ?? '',
        r.error ?? '',
      ]
        .map(csvCell)
        .join(',');
    });
    downloadBlobFile([header, ...body].join('\n'), `get-inbox-${Date.now()}.csv`, 'text/csv;charset=utf-8');
    flashNotice('CSV ফাইল ডাউনলোড হচ্ছে।');
    setMenuOpen(false);
  };

  const handleExportXlsx = async () => {
    if (rows.length === 0) return;
    const XLSX = await import('xlsx');
    const data = rows.map((r) => {
      const latest = r.messages[0];
      return {
        Serial: r.serial,
        Email: r.item.email,
        Mode: r.mode,
        Status: r.status,
        Messages: r.messages.length,
        'Latest OTP': r.latestCode ?? '',
        'Latest Subject': latest?.subject ?? '',
        From: latest?.from ?? '',
        Date: latest?.date ?? '',
        Error: r.error ?? '',
      };
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, 'Inbox Results');
    XLSX.writeFile(wb, `get-inbox-${Date.now()}.xlsx`);
    flashNotice('Excel (.xlsx) ফাইল ডাউনলোড হচ্ছে।');
    setMenuOpen(false);
  };

  const handleDownloadFailed = () => {
    const failed = rows.filter((r) => r.status === 'error');
    if (failed.length === 0) {
      flashNotice('কোনো ব্যর্থ অ্যাকাউন্ট নেই।');
      return;
    }
    downloadBlobFile(
      failed.map((r) => r.rawLine).join('\n'),
      `get-inbox-failed-${Date.now()}.txt`,
    );
    flashNotice(`${failed.length}টি ব্যর্থ লাইন ডাউনলোড হয়েছে।`);
  };

  const modeSelectLabel = activeModeMeta.title;

  return (
    <div className="min-h-screen bg-[#0b0907] text-[#e8e2d8] selection:bg-[#b85d19]/40 selection:text-white">
      {/* Top Navbar matching MailGen obsidian + amber identity */}
      <header className="sticky top-0 z-30 border-b border-[#241e17] bg-[#0e0b08]/95 backdrop-blur-md">
        <div className="mx-auto flex h-16 max-w-5xl items-center justify-between gap-3 px-4 sm:px-6">
          <button
            type="button"
            onClick={onBack}
            className="flex items-center gap-3 text-left transition hover:opacity-90"
          >
            <span className="flex h-10 w-10 items-center justify-center rounded-xl bg-gradient-to-br from-[#d97724] to-[#9b4810] text-white shadow-[0_6px_20px_rgba(184,93,25,0.32)]">
              <Mail className="h-5 w-5" />
            </span>
            <span className="font-display text-lg font-bold tracking-tight text-[#df9a57]">
              BartaDrop
            </span>
          </button>

          <div className="relative flex items-center gap-2">
            <button
              type="button"
              onClick={() => setHelpOpen(true)}
              aria-label="Format Guide"
              className="hidden h-10 items-center gap-1.5 rounded-xl border border-[#2b241c] bg-[#14110d] px-3 text-xs font-medium text-[#b9ae9f] transition hover:border-[#4b3b2a] hover:text-white sm:inline-flex"
            >
              <HelpCircle className="h-4 w-4 text-[#d9843b]" />
              গাইড
            </button>

            <button
              type="button"
              onClick={() => setMenuOpen((prev) => !prev)}
              aria-label="মেনু খুলুন"
              aria-expanded={menuOpen}
              className="flex h-10 w-10 items-center justify-center rounded-xl border border-[#2b241c] bg-[#14110d] text-[#d6cbbe] transition hover:border-[#4d3c2b] hover:text-white"
            >
              {menuOpen ? <X className="h-5 w-5" /> : <Menu className="h-5 w-5" />}
            </button>

            {menuOpen && (
              <div className="absolute top-12 right-0 z-40 w-60 overflow-hidden rounded-xl border border-[#2f271e] bg-[#16120e] py-1.5 shadow-[0_18px_48px_rgba(0,0,0,0.75)]">
                <button
                  type="button"
                  onClick={() => {
                    setMenuOpen(false);
                    onBack();
                  }}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16]"
                >
                  <ArrowLeft className="h-4 w-4 text-[#d9843b]" />
                  Back to dashboard
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setMenuOpen(false);
                    fileInputRef.current?.click();
                  }}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16]"
                >
                  <Upload className="h-4 w-4 text-[#d9843b]" />
                  Upload Excel / CSV / TXT
                </button>
                <button
                  type="button"
                  onClick={() => void handleCopyAllOtps()}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16]"
                >
                  <Copy className="h-4 w-4 text-[#d9843b]" />
                  Copy All OTPs
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportXlsx()}
                  disabled={rows.length === 0}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16] disabled:opacity-40"
                >
                  <FileSpreadsheet className="h-4 w-4 text-[#d9843b]" />
                  Export Excel (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={handleExportCsv}
                  disabled={rows.length === 0}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16] disabled:opacity-40"
                >
                  <Download className="h-4 w-4 text-[#d9843b]" />
                  Export CSV (.csv)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setMenuOpen(false);
                    setHelpOpen(true);
                  }}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-[#e8e2d8] hover:bg-[#231d16]"
                >
                  <HelpCircle className="h-4 w-4 text-[#d9843b]" />
                  Format & Usage Guide
                </button>
                <div className="my-1 border-t border-[#282119]" />
                <button
                  type="button"
                  onClick={handleClearAll}
                  disabled={running}
                  className="flex w-full items-center gap-2.5 px-4 py-2.5 text-left text-xs font-medium text-red-400 hover:bg-red-950/35 disabled:opacity-40"
                >
                  <Trash2 className="h-4 w-4" />
                  Clear All
                </button>
              </div>
            )}
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-5xl space-y-6 px-4 py-6 sm:px-6 sm:py-8">
        {/* Back link */}
        <div>
          <button
            type="button"
            onClick={onBack}
            className="inline-flex items-center gap-2 text-sm font-medium text-[#8d8274] transition hover:text-[#e8e2d8]"
          >
            <ArrowLeft className="h-4 w-4" />
            Back to dashboard
          </button>
        </div>

        {/* Hero block matching screenshot */}
        <div className="flex items-start gap-4">
          <div className="flex h-14 w-14 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-[#d97724] to-[#a04c12] text-white shadow-[0_10px_28px_rgba(184,93,25,0.28)]">
            <Mail className="h-6 w-6" />
          </div>
          <div>
            <h1 className="font-display text-2xl font-bold tracking-tight text-[#ede7dd] sm:text-3xl">
              Get Inbox Message
            </h1>
            <p className="mt-1 text-sm text-[#8f8375]">
              Get inbox messages via OAuth2, Graph API or Roundcube.
            </p>
          </div>
        </div>

        {/* Toast notice */}
        {statusNotice && (
          <div
            role="status"
            className="flex items-center gap-2 rounded-xl border border-[#73421b] bg-[#21150c] px-4 py-2.5 text-xs font-medium text-[#f2c28b]"
          >
            <CheckCircle2 className="h-4 w-4 shrink-0 text-[#df8638]" />
            <span>{statusNotice}</span>
          </div>
        )}

        {/* Main form card matching screenshot */}
        <form
          onSubmit={handleStart}
          className="space-y-4 rounded-2xl border border-[#2a221a] bg-[#13100c] p-4 shadow-[0_20px_60px_rgba(0,0,0,0.45)] sm:p-6"
        >
          {/* Mode selector trigger (opens MailGen-style dark radio dialog) */}
          <div className="space-y-1.5">
            <span className="block text-xs font-medium text-[#9f9384]">Mode</span>
            <button
              type="button"
              onClick={() => setModePickerOpen(true)}
              aria-haspopup="listbox"
              aria-expanded={modePickerOpen}
              className="flex h-12 w-full items-center justify-between rounded-xl border border-[#32291f] bg-[#191510] px-4 text-left text-sm font-semibold text-[#ede7dd] transition hover:border-[#b85d19]/70 focus:border-[#d97724] focus:outline-none focus:ring-2 focus:ring-[#d97724]/25"
            >
              <span>{modeSelectLabel}</span>
              <ChevronDown className="h-4 w-4 text-[#9f9384]" />
            </button>
          </div>

          {/* Roundcube optional defaults */}
          {mode === 'roundcube' && (
            <div className="grid grid-cols-1 gap-3 rounded-xl border border-[#2b231b] bg-[#0e0b08] p-3.5 sm:grid-cols-[1fr_140px]">
              <div>
                <label
                  htmlFor="rc-host"
                  className="block text-[11px] font-medium text-[#9f9384]"
                >
                  Default IMAP Host (ঐচ্ছিক)
                </label>
                <input
                  id="rc-host"
                  type="text"
                  value={defaultImapHost}
                  onChange={(e) => setDefaultImapHost(e.target.value)}
                  placeholder="mail.yourdomain.com"
                  className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-[#31281f] bg-[#14110d] px-3 text-xs text-[#ede7dd] placeholder:text-[#5c5348] focus:border-[#d97724] focus:outline-none"
                />
              </div>
              <div>
                <label
                  htmlFor="rc-port"
                  className="block text-[11px] font-medium text-[#9f9384]"
                >
                  Port
                </label>
                <input
                  id="rc-port"
                  type="number"
                  min={1}
                  max={65535}
                  value={defaultImapPort}
                  onChange={(e) => setDefaultImapPort(e.target.value)}
                  className="font-mono-addr mt-1 h-9 w-full rounded-lg border border-[#31281f] bg-[#14110d] px-3 text-xs text-[#ede7dd] focus:border-[#d97724] focus:outline-none"
                />
              </div>
            </div>
          )}

          {/* Upload & quick line tools bar */}
          <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
            <div className="flex flex-wrap items-center gap-2">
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
                className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-[#6e3f18] bg-[#21150c] px-3 text-xs font-semibold text-[#f0b97d] transition hover:border-[#b85d19] hover:bg-[#2c1c10]"
              >
                <Upload className="h-3.5 w-3.5" />
                Upload Excel / Sheet / CSV / TXT
              </button>
              <button
                type="button"
                onClick={handleNormalizePipe}
                disabled={!rawInput.trim()}
                className="inline-flex h-9 items-center gap-1 rounded-lg border border-[#2f271e] bg-[#18140f] px-2.5 text-xs font-medium text-[#bdb2a3] transition hover:border-[#4b3b2a] hover:text-white disabled:opacity-40"
              >
                <Sparkles className="h-3.5 w-3.5 text-[#d9843b]" />
                Line Format (|)
              </button>
              <button
                type="button"
                onClick={handleDeduplicate}
                disabled={!rawInput.trim()}
                className="inline-flex h-9 items-center rounded-lg border border-[#2f271e] bg-[#18140f] px-2.5 text-xs font-medium text-[#bdb2a3] transition hover:border-[#4b3b2a] hover:text-white disabled:opacity-40"
              >
                ডুপ্লিকেট বাদ
              </button>
            </div>

            <div className="flex items-center gap-3 text-xs text-[#8f8375]">
              <span className="font-mono-addr">
                {lineCount} line{lineCount === 1 ? '' : 's'}
                {preview && preview.items.length > 0 && (
                  <>
                    {' '}
                    · <strong className="text-emerald-400">{preview.items.length} valid</strong>
                  </>
                )}
              </span>
              {rawInput && !running && (
                <button
                  type="button"
                  onClick={() => setRawInput('')}
                  className="text-xs font-medium text-red-400 hover:underline"
                >
                  Clear
                </button>
              )}
            </div>
          </div>

          {/* Monospace textarea with drag-and-drop Excel support */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragActive(true);
            }}
            onDragLeave={() => setDragActive(false)}
            onDrop={(e) => void handleDrop(e)}
            className="relative"
          >
            <textarea
              id="get-inbox-textarea"
              rows={7}
              spellCheck={false}
              value={rawInput}
              onChange={(e) => setRawInput(e.target.value)}
              placeholder={activeModeMeta.placeholder}
              className={`font-mono-addr w-full resize-y overflow-x-auto whitespace-pre rounded-xl border bg-[#0a0806] px-4 py-3.5 text-[13px] leading-relaxed text-[#ece6dc] placeholder:text-[#4e463c] focus:outline-none focus:ring-2 ${
                dragActive
                  ? 'border-[#d97724] ring-2 ring-[#d97724]/30'
                  : 'border-[#2d251d] focus:border-[#b85d19] focus:ring-[#b85d19]/20'
              }`}
            />
            {dragActive && (
              <div className="pointer-events-none absolute inset-0 flex items-center justify-center rounded-xl border-2 border-dashed border-[#d97724] bg-[#160f09]/90 text-sm font-semibold text-[#f2c28b]">
                Excel / CSV / TXT ফাইলটি এখানে ছেড়ে দিন — লাইন বাই লাইন বসে যাবে
              </div>
            )}
          </div>

          {/* Format info hint matching screenshot */}
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-[#7e7467]">
            <p className="flex items-start gap-2">
              <Info className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#c9762e]" />
              <span className="font-mono-addr text-[11px] leading-relaxed">
                {activeModeMeta.formatHint}
                {preview && preview.duplicateCount > 0 && ` · Duplicate ${preview.duplicateCount}`}
                {preview && preview.invalidLines.length > 0 && (
                  <span className="text-amber-400"> · Invalid {preview.invalidLines.length}</span>
                )}
              </span>
            </p>
            <span className="text-[11px] text-[#6d6358]">
              এক্সেল/শীট আপলোড করলে প্রতিটি সারি লাইন বাই লাইন বসবে
            </span>
          </div>

          {uploadError && (
            <div className="rounded-xl border border-red-900/70 bg-red-950/35 px-3.5 py-2.5 text-xs text-red-300">
              {uploadError}
            </div>
          )}

          {/* Primary warm amber submit button matching screenshot */}
          <div className="flex flex-col gap-2.5 sm:flex-row">
            <button
              type="submit"
              disabled={running}
              className="inline-flex h-12 flex-1 items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-[#c86a22] to-[#a75013] px-6 text-sm font-bold text-white shadow-[0_8px_24px_rgba(184,93,25,0.28)] transition hover:brightness-110 disabled:cursor-not-allowed disabled:opacity-65"
            >
              {running ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Fetching... {stats.success + stats.error}/{stats.total} ({progressPct}%)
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
                className="inline-flex h-12 items-center justify-center gap-1.5 rounded-xl border border-red-800/70 bg-red-950/40 px-5 text-sm font-semibold text-red-300 transition hover:bg-red-950/70"
              >
                <Square className="h-3.5 w-3.5" />
                Stop
              </button>
            )}
          </div>

          {running && stats.total > 0 && (
            <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#241e17]">
              <div
                className="h-full rounded-full bg-gradient-to-r from-[#e0822f] to-[#b85d19] transition-all duration-300"
                style={{width: `${progressPct}%`}}
              />
            </div>
          )}

          <p className="text-[11px] text-[#6d6358]">
            পাসওয়ার্ড, Refresh Token বা Client Secret সার্ভারে সেভ বা লগ করা হয় না — কেবল তাৎক্ষণিক ইনবক্স পড়ার কাজে মেমোরিতে ব্যবহৃত হয়।
          </p>
        </form>

        {/* Serial Results Queue (populated immediately on Excel upload & during/after fetch) */}
        {rows.length > 0 && (
          <section className="overflow-hidden rounded-2xl border border-[#2a221a] bg-[#13100c] shadow-[0_20px_60px_rgba(0,0,0,0.45)]">
            {/* Summary & Toolbar */}
            <div className="space-y-3 border-b border-[#251f18] p-4 sm:p-5">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="text-sm font-semibold text-[#ede7dd]">
                  Serial Queue ({stats.total})
                  <span className="ml-2 text-xs font-normal text-[#8f8375]">
                    · <span className="text-emerald-400">Success {stats.success}</span> ·{' '}
                    <span className="text-[#df9a57]">OTP {stats.withOtp}</span> ·{' '}
                    <span className="text-red-400">Failed {stats.error}</span> ·{' '}
                    <span>Pending {stats.pending}</span>
                  </span>
                </div>

                {/* Concurrency toggle */}
                <div className="flex items-center gap-2 text-xs">
                  <span className="text-[#8f8375]">Speed:</span>
                  <div className="inline-flex rounded-lg border border-[#2d251d] bg-[#0b0907] p-0.5">
                    {([1, 3] as const).map((n) => (
                      <button
                        key={n}
                        type="button"
                        disabled={running}
                        onClick={() => setConcurrency(n)}
                        className={`rounded-md px-2.5 py-1 text-[11px] font-semibold transition ${
                          concurrency === n
                            ? 'bg-[#b85d19] text-white'
                            : 'text-[#8f8375] hover:text-white'
                        }`}
                      >
                        {n === 1 ? 'Serial (1×)' : 'Fast (3×)'}
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              {/* Filter chips + search + export actions */}
              <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
                <div className="flex flex-wrap items-center gap-1.5 text-xs">
                  {(
                    [
                      {id: 'all', label: `All (${stats.total})`},
                      {id: 'success', label: `Success (${stats.success})`},
                      {id: 'otp', label: `With OTP (${stats.withOtp})`},
                      {id: 'error', label: `Failed (${stats.error})`},
                      {id: 'empty', label: `Empty (${stats.empty})`},
                      {id: 'queued', label: `Pending (${stats.pending})`},
                    ] as const
                  ).map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setResultFilter(f.id)}
                      className={`rounded-lg border px-2.5 py-1 text-[11px] font-semibold transition ${
                        resultFilter === f.id
                          ? 'border-[#b85d19] bg-[#2a1a0e] text-[#f2c28b]'
                          : 'border-[#2c241c] bg-[#0e0b08] text-[#9b8f80] hover:border-[#493a2b] hover:text-white'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>

                <div className="relative w-full lg:w-64">
                  <Search className="pointer-events-none absolute top-1/2 left-3 h-3.5 w-3.5 -translate-y-1/2 text-[#73695d]" />
                  <input
                    type="search"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search email, OTP, subject..."
                    className="h-9 w-full rounded-lg border border-[#2d251d] bg-[#0a0806] pr-3 pl-9 text-xs text-[#ede7dd] placeholder:text-[#5c5348] focus:border-[#b85d19] focus:outline-none"
                  />
                </div>
              </div>

              {/* Bulk copy & export actions */}
              <div className="flex flex-wrap items-center gap-2 pt-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => void handleCopyAllOtps()}
                  className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#2f271e] bg-[#191510] px-2.5 text-[11px] font-semibold text-[#e6d6c3] hover:border-[#b85d19]"
                >
                  {copiedKey === 'all-otps' ? <Check className="h-3 w-3 text-emerald-400" /> : <Copy className="h-3 w-3 text-[#d9843b]" />}
                  Copy All OTPs
                </button>
                <button
                  type="button"
                  onClick={() => void handleCopyEmails()}
                  className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#2f271e] bg-[#191510] px-2.5 text-[11px] font-medium text-[#c5b9aa] hover:border-[#4c3c2c] hover:text-white"
                >
                  <Copy className="h-3 w-3" />
                  Copy Emails
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportXlsx()}
                  className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#2f271e] bg-[#191510] px-2.5 text-[11px] font-medium text-[#c5b9aa] hover:border-[#4c3c2c] hover:text-white"
                >
                  <FileSpreadsheet className="h-3 w-3 text-emerald-400" />
                  Export Excel
                </button>
                <button
                  type="button"
                  onClick={handleExportCsv}
                  className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#2f271e] bg-[#191510] px-2.5 text-[11px] font-medium text-[#c5b9aa] hover:border-[#4c3c2c] hover:text-white"
                >
                  <Download className="h-3 w-3" />
                  Export CSV
                </button>
                {stats.error > 0 && !running && (
                  <>
                    <button
                      type="button"
                      onClick={handleRetryFailed}
                      className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#8a4d1e] bg-[#26170b] px-2.5 text-[11px] font-semibold text-[#f2c28b] hover:bg-[#352010]"
                    >
                      <RotateCcw className="h-3 w-3" />
                      Retry Failed
                    </button>
                    <button
                      type="button"
                      onClick={handleDownloadFailed}
                      className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#3a2a1e] bg-[#191410] px-2.5 text-[11px] font-medium text-amber-300 hover:border-amber-600/60"
                    >
                      <Download className="h-3 w-3" />
                      Failed (.txt)
                    </button>
                  </>
                )}
                {!running && (
                  <button
                    type="button"
                    onClick={() => {
                      setRows([]);
                      setViewingRowId(null);
                      setSelectedMsgId(null);
                    }}
                    className="ml-auto inline-flex h-8 items-center gap-1 rounded-lg border border-[#332720] px-2.5 text-[11px] font-medium text-red-400 hover:bg-red-950/30"
                  >
                    <Trash2 className="h-3 w-3" />
                    Clear Table
                  </button>
                )}
              </div>
            </div>

            {/* Table */}
            <div className="overflow-x-auto">
              <table className="w-full min-w-[720px] text-left text-xs">
                <thead className="border-b border-[#241e17] bg-[#0e0b08] text-[#8f8375]">
                  <tr>
                    <th className="w-12 px-4 py-3 font-semibold">#</th>
                    <th className="px-4 py-3 font-semibold">Email</th>
                    <th className="w-32 px-4 py-3 font-semibold">Status</th>
                    <th className="px-4 py-3 font-semibold">Latest Message / OTP</th>
                    <th className="w-36 px-4 py-3 text-right font-semibold">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#201a14]">
                  {filteredRows.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="px-4 py-10 text-center text-xs text-[#7c7164]">
                        এই ফিল্টারে কোনো অ্যাকাউন্ট পাওয়া যায়নি।
                      </td>
                    </tr>
                  ) : (
                    filteredRows.map((row) => {
                      const latest = row.messages[0];
                      return (
                        <tr
                          key={row.id}
                          className="transition hover:bg-[#19140f]"
                        >
                          <td className="font-mono-addr px-4 py-3 font-semibold text-[#df9a57]">
                            {row.serial}
                          </td>
                          <td className="px-4 py-3">
                            <button
                              type="button"
                              onClick={() => void handleCopy(row.item.email, `em-${row.id}`, 'ইমেইল কপি হয়েছে।')}
                              className="font-mono-addr text-left font-medium text-[#ede7dd] hover:text-[#f0b97d]"
                              title="কপি করতে ক্লিক করুন"
                            >
                              {row.item.email}
                            </button>
                          </td>
                          <td className="px-4 py-3">
                            {row.status === 'queued' && (
                              <span className="text-[#8f8375]">Queued</span>
                            )}
                            {row.status === 'loading' && (
                              <span className="inline-flex items-center gap-1.5 text-[#f0b97d]">
                                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                                Fetching...
                              </span>
                            )}
                            {row.status === 'success' && (
                              <span className="inline-flex items-center gap-1 font-medium text-emerald-400">
                                <CheckCircle2 className="h-3.5 w-3.5" />
                                OK ({row.messages.length})
                              </span>
                            )}
                            {row.status === 'error' && (
                              <span className="inline-flex items-center gap-1 font-medium text-red-400">
                                <XCircle className="h-3.5 w-3.5" />
                                Failed
                              </span>
                            )}
                          </td>
                          <td className="max-w-xs px-4 py-3">
                            {row.status === 'error' ? (
                              <span className="text-red-300/90">{row.error}</span>
                            ) : latest ? (
                              <div className="space-y-1">
                                <p className="truncate font-medium text-[#ede7dd]">
                                  {latest.subject}
                                </p>
                                <div className="flex flex-wrap items-center gap-2">
                                  <span className="truncate text-[11px] text-[#8b8072]">
                                    {latest.from}
                                  </span>
                                  {row.latestCode && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        void handleCopy(
                                          row.latestCode!,
                                          `otp-${row.id}`,
                                          `OTP ${row.latestCode} কপি হয়েছে।`,
                                        )
                                      }
                                      className="font-mono-addr inline-flex items-center gap-1 rounded-md border border-[#8e521e] bg-[#2a190c] px-2 py-0.5 text-[11px] font-bold text-[#f4c68e] hover:bg-[#3a2210]"
                                    >
                                      {copiedKey === `otp-${row.id}` ? (
                                        <Check className="h-3 w-3 text-emerald-400" />
                                      ) : (
                                        <Copy className="h-3 w-3" />
                                      )}
                                      {row.latestCode}
                                    </button>
                                  )}
                                </div>
                              </div>
                            ) : row.status === 'success' ? (
                              <span className="text-[#7e7467]">ইনবক্স খালি</span>
                            ) : (
                              <span className="text-[#5c5348]">—</span>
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
                                  className="rounded-lg bg-[#b85d19] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#cc6a20]"
                                >
                                  View
                                </button>
                              )}
                              {(row.status === 'error' || row.status === 'success') && !running && (
                                <button
                                  type="button"
                                  onClick={() => handleRetryOne(row)}
                                  title="পুনরায় চেক করুন"
                                  className="rounded-lg border border-[#32291f] bg-[#191510] p-1.5 text-[#b9ae9f] hover:border-[#b85d19] hover:text-white"
                                >
                                  <RotateCcw className="h-3.5 w-3.5" />
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(row.id)}
                                title="মুছে ফেলুন"
                                className="rounded-lg border border-[#32291f] bg-[#191510] p-1.5 text-[#8f8375] hover:border-red-900 hover:text-red-400"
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
          </section>
        )}
      </main>

      {/* MailGen-style Mode Radio Selector Overlay (exact match to screenshot) */}
      {modePickerOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="সংযোগ মোড নির্বাচন করুন"
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-[2px]"
          onClick={(e) => {
            if (e.target === e.currentTarget) setModePickerOpen(false);
          }}
        >
          <div className="w-full max-w-md overflow-hidden rounded-2xl border border-[#38363a] bg-[#232528] shadow-[0_24px_80px_rgba(0,0,0,0.85)]">
            <ul role="listbox" aria-label="Mode options" className="divide-y divide-[#34363a]">
              {MODE_OPTIONS.map((opt) => {
                const selected = mode === opt.id;
                return (
                  <li key={opt.id}>
                    <button
                      type="button"
                      role="option"
                      aria-selected={selected}
                      onClick={() => {
                        setMode(opt.id);
                        setUploadError(null);
                        setModePickerOpen(false);
                      }}
                      className={`flex w-full items-center justify-between gap-4 px-5 py-4 text-left transition ${
                        selected ? 'bg-[#2c2f34]' : 'hover:bg-[#2a2d32]'
                      }`}
                    >
                      <div>
                        <p className="text-[17px] font-medium text-[#f1f3f5]">{opt.title}</p>
                        <p className="mt-0.5 text-[11px] text-[#9fa5ae]">{opt.shortDesc}</p>
                      </div>
                      <span
                        className={`flex h-6 w-6 shrink-0 items-center justify-center rounded-full border-2 transition ${
                          selected
                            ? 'border-[#b8c4ff] bg-[#b8c4ff]/15'
                            : 'border-[#c4c8cf] bg-transparent'
                        }`}
                      >
                        {selected && (
                          <span className="h-3 w-3 rounded-full bg-[#b8c4ff]" />
                        )}
                      </span>
                    </button>
                  </li>
                );
              })}
            </ul>
          </div>
        </div>
      )}

      {/* Email Reader Modal */}
      {viewingRow && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-xs"
          onClick={(e) => {
            if (e.target === e.currentTarget) setViewingRowId(null);
          }}
        >
          <div className="flex max-h-[88vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-[#2f271e] bg-[#13100c] shadow-[0_24px_80px_rgba(0,0,0,0.85)]">
            <div className="flex items-center justify-between border-b border-[#251f18] px-5 py-3.5">
              <div className="min-w-0">
                <p className="font-mono-addr truncate text-sm font-semibold text-[#ede7dd]">
                  <span className="text-[#df9a57]">#{viewingRow.serial}</span> · {viewingRow.item.email}
                </p>
                <p className="text-xs text-[#8f8375]">{viewingRow.messages.length} টি মেসেজ</p>
              </div>
              <button
                type="button"
                onClick={() => setViewingRowId(null)}
                aria-label="বন্ধ করুন"
                className="rounded-lg p-1.5 text-[#9f9384] hover:bg-[#211b15] hover:text-white"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <div className="grid flex-1 grid-cols-1 overflow-hidden md:grid-cols-[300px_1fr]">
              <div className="max-h-56 overflow-y-auto border-b border-[#251f18] bg-[#0f0c09] md:max-h-none md:border-r md:border-b-0">
                {viewingRow.messages.map((m) => {
                  const active = activeMessage?.id === m.id;
                  return (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => setSelectedMsgId(m.id)}
                      className={`w-full border-b border-[#201a14] px-4 py-3 text-left transition ${
                        active ? 'bg-[#28190d]' : 'hover:bg-[#18130e]'
                      }`}
                    >
                      <p className="truncate text-xs font-semibold text-[#ede7dd]">{m.subject}</p>
                      <p className="mt-0.5 truncate text-[11px] text-[#8f8375]">{m.from}</p>
                      {m.detectedCodes.length > 0 && (
                        <p className="font-mono-addr mt-1 text-[11px] font-bold text-[#f2c28b]">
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
                    <div className="border-b border-[#251f18] px-5 py-3.5">
                      <h2 className="text-sm font-bold text-[#ede7dd]">{activeMessage.subject}</h2>
                      <p className="mt-0.5 text-xs text-[#8f8375]">
                        From: {activeMessage.from} · {activeMessage.date}
                      </p>
                      <div className="mt-2.5 flex flex-wrap items-center gap-2">
                        {activeMessage.detectedCodes.map((code) => (
                          <button
                            key={code}
                            type="button"
                            onClick={() =>
                              void handleCopy(code, `modal-${code}`, `OTP ${code} কপি হয়েছে।`)
                            }
                            className="font-mono-addr inline-flex items-center gap-1 rounded-md border border-[#8e521e] bg-[#2a190c] px-2.5 py-1 text-xs font-bold text-[#f4c68e]"
                          >
                            {copiedKey === `modal-${code}` ? (
                              <Check className="h-3 w-3 text-emerald-400" />
                            ) : (
                              <Copy className="h-3 w-3" />
                            )}
                            {code}
                          </button>
                        ))}
                        <button
                          type="button"
                          onClick={() =>
                            void handleCopy(
                              activeMessage.plainText || activeMessage.subject,
                              'modal-body',
                              'মেসেজ কপি হয়েছে।',
                            )
                          }
                          className="inline-flex items-center gap-1 rounded-md border border-[#332a20] bg-[#1a1510] px-2.5 py-1 text-[11px] font-medium text-[#c5b9aa] hover:text-white"
                        >
                          <Copy className="h-3 w-3" />
                          Copy Text
                        </button>
                        <div className="ml-auto inline-flex rounded-lg border border-[#32291f] bg-[#0b0907] p-0.5 text-[11px]">
                          <button
                            type="button"
                            onClick={() => setBodyMode('html')}
                            className={`rounded-md px-2.5 py-1 font-semibold ${
                              bodyMode === 'html'
                                ? 'bg-[#b85d19] text-white'
                                : 'text-[#8f8375] hover:text-white'
                            }`}
                          >
                            HTML
                          </button>
                          <button
                            type="button"
                            onClick={() => setBodyMode('text')}
                            className={`rounded-md px-2.5 py-1 font-semibold ${
                              bodyMode === 'text'
                                ? 'bg-[#b85d19] text-white'
                                : 'text-[#8f8375] hover:text-white'
                            }`}
                          >
                            Text
                          </button>
                        </div>
                      </div>
                    </div>

                    <div className="flex-1 overflow-auto bg-[#0b0907] p-4">
                      {bodyMode === 'html' && activeMessage.sanitizedHtml ? (
                        <iframe
                          title="Email Preview"
                          sandbox=""
                          srcDoc={`<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:system-ui,-apple-system,sans-serif;font-size:14px;line-height:1.55;margin:14px;color:#0f172a;word-break:break-word;}img{max-width:100%;height:auto;}a{color:#b85d19;}</style></head><body>${activeMessage.sanitizedHtml}</body></html>`}
                          className="h-[430px] w-full rounded-xl border border-[#2b231b] bg-white"
                        />
                      ) : (
                        <pre className="font-mono-addr whitespace-pre-wrap text-xs leading-relaxed text-[#e8e2d8]">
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

      {/* Format Guide Modal */}
      {helpOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-xs"
          onClick={(e) => {
            if (e.target === e.currentTarget) setHelpOpen(false);
          }}
        >
          <div className="w-full max-w-lg space-y-4 rounded-2xl border border-[#2f271e] bg-[#13100c] p-6 shadow-2xl">
            <div className="flex items-center justify-between">
              <h2 className="font-display text-lg font-bold text-[#ede7dd]">
                ফরম্যাট ও ব্যবহার নির্দেশিকা
              </h2>
              <button
                type="button"
                onClick={() => setHelpOpen(false)}
                className="rounded-lg p-1 text-[#9f9384] hover:bg-[#211b15] hover:text-white"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
            <div className="space-y-3 text-xs leading-relaxed text-[#b9ae9f]">
              <div className="rounded-xl border border-[#2b231b] bg-[#0b0907] p-3">
                <p className="font-semibold text-[#f0b97d]">Graph API / OAuth2 (IMAP/POP3)</p>
                <p className="font-mono-addr mt-1 text-[#e8e2d8]">
                  email|refresh_token|client_id|client_secret
                </p>
                <p className="mt-1 text-[11px] text-[#8f8375]">
                  client_secret না থাকলেও চলবে। `:` বা `;` বা `,` বা Tab অথবা যেকোনো অর্ডারে দিলেও অটো শনাক্ত হবে।
                </p>
              </div>
              <div className="rounded-xl border border-[#2b231b] bg-[#0b0907] p-3">
                <p className="font-semibold text-[#f0b97d]">Roundcube (Webmail / IMAP)</p>
                <p className="font-mono-addr mt-1 text-[#e8e2d8]">
                  email|password অথবা email|password|host|port
                </p>
                <p className="mt-1 text-[11px] text-[#8f8375]">
                  উপরের Default Host & Port দিলে শুধু email|password লিখলেই কাজ করবে।
                </p>
              </div>
              <div className="rounded-xl border border-[#2b231b] bg-[#0b0907] p-3">
                <p className="font-semibold text-[#f0b97d]">Excel / Google Sheet Upload</p>
                <p className="mt-1 text-[11px] text-[#b9ae9f]">
                  `.xlsx`, `.xls`, `.xlsm`, `.ods`, `.csv`, `.tsv`, `.txt`, `.json` ফাইল আপলোড বা ড্র্যাগ-ড্রপ করলেই প্রতিটি সারি অটোমেটিক `|` দিয়ে লাইন বাই লাইন টেক্সট বক্স ও সিরিয়াল কিউ (#1, #2, #3...) তে বসে যাবে।
                </p>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
