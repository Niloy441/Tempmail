import {useEffect, useState} from 'react';
import {CheckCircle2, KeyRound, ShieldAlert, X} from 'lucide-react';
import {redeemActivationKeyApi} from '../api.ts';
import type {ActivationStatus} from '../types.ts';

interface ActivationKeyModalProps {
  open: boolean;
  locked?: boolean;
  status: ActivationStatus | null;
  userToken: string | null;
  onClose: () => void;
  onRedeemed: (nextStatus: ActivationStatus, code: string) => void;
}

export function formatValidityRemaining(validUntil: number | null): string {
  if (validUntil === -1) return 'লাইফটাইম (সীমাহীন)';
  if (!validUntil) return 'অ্যাক্টিভেট করা হয়নি';
  const diff = validUntil - Date.now();
  if (diff <= 0) return 'মেয়াদ শেষ হয়ে গেছে';
  const days = Math.floor(diff / (24 * 60 * 60 * 1000));
  const hours = Math.floor((diff % (24 * 60 * 60 * 1000)) / (60 * 60 * 1000));
  if (days > 0) return `বাকি ${days} দিন ${hours} ঘণ্টা`;
  const mins = Math.max(1, Math.floor((diff % (60 * 60 * 1000)) / 60000));
  return hours > 0 ? `বাকি ${hours} ঘণ্টা ${mins} মিনিট` : `বাকি ${mins} মিনিট`;
}

export function ActivationKeyModal({
  open,
  locked = false,
  status,
  userToken,
  onClose,
  onRedeemed,
}: ActivationKeyModalProps) {
  const [code, setCode] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setError(null);
      setSuccessMsg(null);
    }
  }, [open]);

  useEffect(() => {
    if (!open || locked) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, locked, onClose]);

  if (!open) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = code.trim().toUpperCase();
    if (!trimmed) return;
    setBusy(true);
    setError(null);
    setSuccessMsg(null);
    try {
      const res = await redeemActivationKeyApi(trimmed, userToken);
      setSuccessMsg(
        res.validUntil === -1
          ? 'লাইফটাইম অ্যাক্টিভেশন সফল হয়েছে!'
          : `অ্যাক্টিভেশন সফল! ${formatValidityRemaining(res.validUntil)}।`,
      );
      setCode('');
      onRedeemed(res.status, res.code);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'অ্যাক্টিভেশন কি যাচাই করা যায়নি।');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="activation-modal-title"
      onClick={() => {
        if (!locked) onClose();
      }}
    >
      <div
        className="animate-inbox-in w-full max-w-md rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-4">
          <div className="flex items-start gap-2.5">
            <KeyRound className="mt-0.5 h-5 w-5 shrink-0 text-blue-700 dark:text-blue-400" />
            <div>
              <h2
                id="activation-modal-title"
                className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100"
              >
                অ্যাক্টিভেশন কি
              </h2>
              <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
                {locked
                  ? 'এই অ্যাকাউন্টটি ব্যবহার চালিয়ে যেতে একটি বৈধ অ্যাক্টিভেশন কি দিন।'
                  : 'আপনার অ্যাক্টিভেশন কি রিডিম করুন অথবা বর্তমান মেয়াদ দেখুন।'}
              </p>
            </div>
          </div>
          {!locked && (
            <button
              type="button"
              onClick={onClose}
              aria-label="বন্ধ করুন"
              className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 dark:hover:bg-slate-800 dark:hover:text-slate-100"
            >
              <X className="h-4 w-4" />
            </button>
          )}
        </div>

        {/* Current activation status block */}
        <div className="mt-4 rounded-lg border border-slate-200 bg-slate-50 p-3.5 text-sm dark:border-slate-800 dark:bg-slate-950">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-slate-500 dark:text-slate-400">
              বর্তমান অবস্থা
            </span>
            {status?.isActivated ? (
              <span className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
                <CheckCircle2 className="h-3.5 w-3.5" />
                সক্রিয়
              </span>
            ) : (
              <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700 dark:text-amber-400">
                <ShieldAlert className="h-3.5 w-3.5" />
                {status?.validUntil && status.validUntil !== -1 && status.validUntil <= Date.now()
                  ? 'মেয়াদোত্তীর্ণ'
                  : 'সক্রিয় নয়'}
              </span>
            )}
          </div>
          <p className="font-mono-addr mt-1 text-sm font-semibold text-slate-900 dark:text-slate-100">
            {formatValidityRemaining(status?.validUntil ?? null)}
          </p>
          {status?.validUntil && status.validUntil > 0 && (
            <p className="font-mono-addr mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
              মেয়াদ শেষ: {new Date(status.validUntil).toLocaleString('en-GB')}
            </p>
          )}
        </div>

        <form onSubmit={handleSubmit} className="mt-4 space-y-3">
          <div>
            <label
              htmlFor="activation-key-input"
              className="block text-sm font-medium text-slate-700 dark:text-slate-300"
            >
              অ্যাক্টিভেশন কি কোড
            </label>
            <input
              id="activation-key-input"
              type="text"
              required
              autoFocus
              spellCheck={false}
              value={code}
              onChange={(e) => setCode(e.target.value.toUpperCase())}
              placeholder="BDROP-XXXX-XXXX-XXXX"
              className="font-mono-addr mt-1 h-11 w-full rounded-lg border border-slate-300 bg-white px-3.5 text-sm uppercase tracking-wider text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
          </div>

          {error && <p className="text-sm text-red-600 dark:text-red-400">{error}</p>}
          {successMsg && (
            <p className="text-sm font-medium text-emerald-700 dark:text-emerald-400">
              {successMsg}
            </p>
          )}

          <div className="flex justify-end gap-2 pt-1">
            {!locked && (
              <button
                type="button"
                onClick={onClose}
                className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
              >
                বন্ধ করুন
              </button>
            )}
            <button
              type="submit"
              disabled={busy || !code.trim()}
              className="rounded-lg bg-blue-700 px-5 py-2 text-sm font-semibold text-white hover:bg-blue-800 disabled:opacity-60 dark:bg-blue-600 dark:hover:bg-blue-500"
            >
              {busy ? 'যাচাই হচ্ছে...' : 'অ্যাক্টিভেট করুন'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
