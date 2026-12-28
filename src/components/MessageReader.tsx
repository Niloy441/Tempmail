import {useMemo, useState} from 'react';
import {
  ArrowLeft,
  Check,
  Copy,
  Download,
  MailOpen,
  Trash2,
} from 'lucide-react';
import type {EmailDetail} from '../types.ts';

interface MessageReaderProps {
  message: EmailDetail | null;
  loading: boolean;
  error: string | null;
  activeAddress: string;
  deleting: boolean;
  allowDelete?: boolean;
  onBack: () => void;
  onDelete: (id: string) => void;
  onDownload: (id: string) => void;
  onCopyText: (value: string, label: string) => void;
}

type ViewMode = 'html' | 'text' | 'source';

function buildSandboxedDocument(sanitizedHtml: string): string {
  // Strict CSP inside sandbox="" iframe: zero scripts, zero same-origin, zero form actions
  return `<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8" />
    <meta
      http-equiv="Content-Security-Policy"
      content="default-src 'none'; img-src https: http:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none';"
    />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <style>
      body {
        margin: 0;
        padding: 20px;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        font-size: 14px;
        line-height: 1.65;
        color: #0f172a;
        background: #ffffff;
        word-break: break-word;
      }
      img {
        max-width: 100%;
        height: auto;
      }
      a {
        color: #1d4ed8;
        text-decoration: underline;
      }
      pre {
        white-space: pre-wrap;
        font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
        font-size: 13px;
      }
      blockquote {
        margin: 8px 0;
        padding-left: 12px;
        border-left: 2px solid #cbd5e1;
        color: #475569;
      }
      table {
        max-width: 100%;
        border-collapse: collapse;
      }
    </style>
  </head>
  <body>${sanitizedHtml}</body>
</html>`;
}

function renderPlainTextWithSafeLinks(text: string) {
  const urlPattern = /(https?:\/\/[^\s<>"{}|\\^`[\]]+)/gi;
  const parts = text.split(urlPattern);
  return parts.map((part, idx) => {
    if (/^https?:\/\//i.test(part)) {
      return (
        <a
          key={idx}
          href={part}
          target="_blank"
          rel="noopener noreferrer nofollow"
          className="text-blue-700 underline underline-offset-2 hover:text-blue-900 dark:text-blue-400 dark:hover:text-blue-300"
        >
          {part}
        </a>
      );
    }
    return <span key={idx}>{part}</span>;
  });
}

export function MessageReader({
  message,
  loading,
  error,
  activeAddress,
  deleting,
  allowDelete = true,
  onBack,
  onDelete,
  onDownload,
  onCopyText,
}: MessageReaderProps) {
  const [viewMode, setViewMode] = useState<ViewMode>('html');
  const [copiedCode, setCopiedCode] = useState<string | null>(null);

  const srcDoc = useMemo(() => {
    if (!message) return '';
    return buildSandboxedDocument(message.sanitizedHtml);
  }, [message]);

  const handleCopyCode = (code: string) => {
    onCopyText(code, `OTP ${code}`);
    setCopiedCode(code);
    setTimeout(() => {
      setCopiedCode((curr) => (curr === code ? null : curr));
    }, 1800);
  };

  if (loading) {
    return (
      <div className="flex h-full min-h-[420px] flex-col p-6">
        <div className="animate-pulse space-y-4">
          <div className="h-6 w-2/3 rounded bg-slate-200 dark:bg-slate-800" />
          <div className="flex gap-4">
            <div className="h-4 w-48 rounded bg-slate-200 dark:bg-slate-800" />
            <div className="h-4 w-28 rounded bg-slate-100 dark:bg-slate-800/70" />
          </div>
          <div className="mt-6 h-px bg-slate-100 dark:bg-slate-800" />
          <div className="space-y-2.5 pt-2">
            <div className="h-4 w-full rounded bg-slate-100 dark:bg-slate-800/70" />
            <div className="h-4 w-11/12 rounded bg-slate-100 dark:bg-slate-800/70" />
            <div className="h-4 w-4/5 rounded bg-slate-100 dark:bg-slate-800/70" />
            <div className="h-4 w-3/4 rounded bg-slate-100 dark:bg-slate-800/70" />
          </div>
        </div>
      </div>
    );
  }

  if (error) {
    return (
      <div className="flex h-full min-h-[420px] flex-col items-center justify-center p-8 text-center">
        <p className="text-sm font-medium text-red-600 dark:text-red-400">{error}</p>
        <button
          type="button"
          onClick={onBack}
          className="mt-4 inline-flex items-center gap-1.5 rounded-lg border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 lg:hidden dark:border-slate-700 dark:text-slate-200"
        >
          <ArrowLeft className="h-3.5 w-3.5" />
          <span>তালিকায় ফিরুন</span>
        </button>
      </div>
    );
  }

  if (!message) {
    return (
      <div className="flex h-full min-h-[420px] flex-col items-center justify-center p-8 text-center">
        <div className="flex h-12 w-12 items-center justify-center rounded-full bg-slate-100 text-slate-400 dark:bg-slate-800 dark:text-slate-500">
          <MailOpen className="h-6 w-6" aria-hidden="true" />
        </div>
        <h2 className="mt-4 font-display text-base font-semibold text-slate-900 dark:text-slate-100">
          পড়ার জন্য একটি মেইল নির্বাচন করুন
        </h2>
        <p className="mt-1.5 max-w-md text-sm leading-relaxed text-slate-500 dark:text-slate-400">
          বাম পাশের তালিকা থেকে যেকোনো মেইলে ক্লিক করলে সম্পূর্ণ বার্তা, ভেরিফিকেশন কোড ও লিংক এখানে নিরাপদভাবে প্রদর্শিত হবে।
        </p>

        {activeAddress && (
          <div className="mt-6 w-full max-w-md border-t border-slate-200 pt-5 text-left dark:border-slate-800">
            <p className="text-xs font-medium text-slate-500 dark:text-slate-400">
              দ্রুত শুরু করার ধাপ
            </p>
            <ol className="mt-2.5 space-y-2 text-xs text-slate-600 dark:text-slate-300">
              <li className="flex gap-2">
                <span className="font-mono-addr text-slate-400">01.</span>
                <span>উপরের &ldquo;কপি করুন&rdquo; বাটনে ক্লিক করে ঠিকানাটি নিন।</span>
              </li>
              <li className="flex gap-2">
                <span className="font-mono-addr text-slate-400">02.</span>
                <span>যেকোনো ফর্ম বা অ্যাকাউন্ট ভেরিফিকেশনে ঠিকানাটি ব্যবহার করুন।</span>
              </li>
              <li className="flex gap-2">
                <span className="font-mono-addr text-slate-400">03.</span>
                <span>মেইল এলে রিফ্রেশ ছাড়াই রিয়েল-টাইমে এখানে চলে আসবে।</span>
              </li>
            </ol>
          </div>
        )}
      </div>
    );
  }

  const formattedDate =
    Number.isFinite(message.timestamp) && message.timestamp > 0
      ? new Date(message.timestamp).toLocaleString('en-GB', {
          day: '2-digit',
          month: 'short',
          year: 'numeric',
          hour: '2-digit',
          minute: '2-digit',
        })
      : message.date;

  return (
    <article className="animate-inbox-in flex h-full min-h-[420px] flex-col">
      {/* Header */}
      <div className="border-b border-slate-200 px-4 py-4 sm:px-6 dark:border-slate-800">
        <div className="flex items-start justify-between gap-3">
          <div className="min-w-0 flex-1">
            <button
              type="button"
              onClick={onBack}
              className="mb-2 inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-slate-900 lg:hidden dark:text-slate-400 dark:hover:text-slate-100"
            >
              <ArrowLeft className="h-3.5 w-3.5" aria-hidden="true" />
              <span>ইনবক্সে ফিরুন</span>
            </button>
            <h2 className="font-display text-lg font-semibold leading-snug text-slate-900 sm:text-xl dark:text-slate-100">
              {message.subject}
            </h2>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => onDownload(message.id)}
              title=".eml ফাইল হিসেবে ডাউনলোড করুন"
              aria-label=".eml ফাইল ডাউনলোড করুন"
              className="flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
            </button>
            {allowDelete && (
              <button
                type="button"
                disabled={deleting}
                onClick={() => onDelete(message.id)}
                title="মেইলটি মুছে ফেলুন"
                aria-label="মেইলটি মুছে ফেলুন"
                className="flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 text-slate-600 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 disabled:opacity-50 dark:border-slate-700 dark:text-slate-300 dark:hover:border-red-900/60 dark:hover:bg-red-950/60 dark:hover:text-red-400"
              >
                <Trash2 className="h-4 w-4" aria-hidden="true" />
              </button>
            )}
          </div>
        </div>

        {/* Clean unboxed sender metadata */}
        <div className="mt-3 grid gap-1 text-xs text-slate-600 sm:grid-cols-[1fr_auto] sm:items-center dark:text-slate-400">
          <div className="min-w-0 truncate">
            <span className="text-slate-400 dark:text-slate-500">প্রেরক: </span>
            <span className="font-mono-addr font-medium text-slate-900 dark:text-slate-100">
              {message.from}
            </span>
          </div>
          <span className="font-mono-addr shrink-0 text-slate-500 dark:text-slate-400">
            {formattedDate}
          </span>
          <div className="min-w-0 truncate sm:col-span-2">
            <span className="text-slate-400 dark:text-slate-500">প্রাপক: </span>
            <span className="font-mono-addr text-slate-700 dark:text-slate-300">
              {activeAddress}
            </span>
            {message.replyTo && (
              <>
                <span aria-hidden="true" className="mx-2 text-slate-300 dark:text-slate-700">
                  ·
                </span>
                <span className="text-slate-400 dark:text-slate-500">Reply-To: </span>
                <span className="font-mono-addr text-slate-700 dark:text-slate-300">
                  {message.replyTo}
                </span>
              </>
            )}
          </div>
        </div>

        {/* One-click OTP code extraction bar (only when real numeric codes are detected) */}
        {message.detectedCodes.length > 0 && (
          <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-slate-100 pt-3 dark:border-slate-800">
            <span className="text-xs font-medium text-slate-600 dark:text-slate-300">
              শনাক্তকৃত কোড:
            </span>
            {message.detectedCodes.map((code) => (
              <button
                key={code}
                type="button"
                onClick={() => handleCopyCode(code)}
                className="inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-blue-50 px-3 py-1 font-mono-addr text-sm font-semibold text-blue-800 transition-colors hover:bg-blue-100 dark:border-blue-800/70 dark:bg-blue-950/60 dark:text-blue-300 dark:hover:bg-blue-900/60"
              >
                <span>{code}</span>
                {copiedCode === code ? (
                  <Check className="h-3.5 w-3.5 text-emerald-700 dark:text-emerald-400" />
                ) : (
                  <Copy className="h-3.5 w-3.5" />
                )}
              </button>
            ))}
          </div>
        )}

        {/* View mode selector */}
        <div className="mt-3 flex items-center justify-between gap-2 border-t border-slate-100 pt-3 dark:border-slate-800">
          <div className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-0.5 dark:bg-slate-800/80">
            {(
              [
                {key: 'html', label: 'HTML'},
                {key: 'text', label: 'টেক্সট'},
                {key: 'source', label: 'সোর্স'},
              ] as const
            ).map((tab) => (
              <button
                key={tab.key}
                type="button"
                onClick={() => setViewMode(tab.key)}
                className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  viewMode === tab.key
                    ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {viewMode === 'source' && (
            <button
              type="button"
              onClick={() => onCopyText(message.rawSource, 'ইমেইল সোর্স')}
              className="inline-flex items-center gap-1 text-xs font-medium text-blue-700 hover:underline dark:text-blue-400"
            >
              <Copy className="h-3 w-3" aria-hidden="true" />
              <span>সোর্স কপি</span>
            </button>
          )}
        </div>
      </div>

      {/* Body */}
      <div className="clean-scroll flex-1 overflow-y-auto bg-white dark:bg-slate-900">
        {viewMode === 'html' && (
          <iframe
            title={`মেইল বিষয়বস্তু: ${message.subject}`}
            sandbox=""
            referrerPolicy="no-referrer"
            srcDoc={srcDoc}
            className="h-full min-h-[380px] w-full border-0 bg-white"
          />
        )}

        {viewMode === 'text' && (
          <div className="whitespace-pre-wrap px-5 py-5 text-sm leading-7 text-slate-800 sm:px-6 dark:text-slate-200">
            {message.plainText
              ? renderPlainTextWithSafeLinks(message.plainText)
              : 'এই মেইলে কোনো প্লেইন টেক্সট বিষয়বস্তু নেই।'}
          </div>
        )}

        {viewMode === 'source' && (
          <pre className="overflow-x-auto px-5 py-5 font-mono-addr text-xs leading-relaxed text-slate-700 sm:px-6 dark:text-slate-300">
            {message.rawSource}
          </pre>
        )}
      </div>
    </article>
  );
}
