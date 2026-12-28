import {useEffect, useRef, useState} from 'react';
import {X} from 'lucide-react';
import type {DomainOption} from '../types.ts';

interface CustomAddressModalProps {
  open: boolean;
  currentUser: string;
  currentDomain: string;
  domains: DomainOption[];
  saving: boolean;
  error: string | null;
  onClose: () => void;
  onSave: (username: string, domain: string) => void;
}

const USERNAME_RE = /^[a-z0-9][a-z0-9._-]{2,31}$/i;

export function CustomAddressModal({
  open,
  currentUser,
  currentDomain,
  domains,
  saving,
  error,
  onClose,
  onSave,
}: CustomAddressModalProps) {
  const [username, setUsername] = useState(currentUser);
  const [domain, setDomain] = useState(currentDomain);
  const [localError, setLocalError] = useState<string | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (open) {
      setUsername(currentUser);
      setDomain(currentDomain);
      setLocalError(null);
      setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [open, currentUser, currentDomain]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const freshDomains = domains.filter((d) => d.tier === 'fresh' || !d.tier);
  const standardDomains = domains.filter((d) => d.tier === 'standard');
  const classicDomains = domains.filter((d) => d.tier === 'classic');

  const handleSubmit = (event: React.FormEvent) => {
    event.preventDefault();
    const cleaned = username.trim().toLowerCase();
    if (!USERNAME_RE.test(cleaned)) {
      setLocalError(
        '৩ থেকে ৩২ অক্ষরের ইংরেজি নাম দিন (অক্ষর, সংখ্যা, ডট, হাইফেন বা আন্ডারস্কোর ব্যবহার করুন)।',
      );
      return;
    }
    setLocalError(null);
    onSave(cleaned, domain);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="custom-addr-title"
      onClick={onClose}
    >
      <div
        className="animate-inbox-in w-full max-w-lg rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-slate-900"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-4">
          <div>
            <h2
              id="custom-addr-title"
              className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100"
            >
              কাস্টম ইমেইল ঠিকানা সেট করুন
            </h2>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
              পছন্দের ইউজারনেম লিখে যেকোনো সক্রিয় ফ্রেশ ডোমেনে ১ ঘণ্টার ইনবক্স চালু করুন।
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

        <form onSubmit={handleSubmit} className="mt-5 space-y-4">
          <div>
            <label
              htmlFor="custom-username-input"
              className="block text-sm font-medium text-slate-700 dark:text-slate-300"
            >
              ইমেইল নাম ও ডোমেন
            </label>
            <div className="mt-1.5 flex flex-col gap-2 sm:flex-row sm:items-stretch">
              <input
                ref={inputRef}
                id="custom-username-input"
                type="text"
                autoComplete="off"
                spellCheck={false}
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder="যেমন: tanvir.app"
                className="font-mono-addr h-11 flex-1 rounded-lg border border-slate-300 bg-white px-3.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100 dark:placeholder:text-slate-500"
              />
              <div className="flex items-center">
                <span
                  aria-hidden="true"
                  className="hidden sm:inline-block pr-2 font-mono-addr text-sm text-slate-500"
                >
                  @
                </span>
                <select
                  aria-label="ডোমেন নির্বাচন করুন"
                  value={domain}
                  onChange={(e) => setDomain(e.target.value)}
                  className="font-mono-addr h-11 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20 sm:w-52 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
                >
                  {freshDomains.length > 0 && (
                    <optgroup label="তুলনামূলক কম চিহ্নিত (১/৩ ব্লকলিস্ট)">
                      {freshDomains.map((item) => (
                        <option key={item.domain} value={item.domain}>
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {standardDomains.length > 0 && (
                    <optgroup label="মাঝারিভাবে চিহ্নিত (২/৩ ব্লকলিস্ট)">
                      {standardDomains.map((item) => (
                        <option key={item.domain} value={item.domain}>
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {classicDomains.length > 0 && (
                    <optgroup label="বেশি চিহ্নিত (৩/৩ ব্লকলিস্ট)">
                      {classicDomains.map((item) => (
                        <option key={item.domain} value={item.domain}>
                          {item.domain}
                        </option>
                      ))}
                    </optgroup>
                  )}
                </select>
              </div>
            </div>
            {(localError || error) && (
              <p className="mt-2 text-sm text-red-600 dark:text-red-400">
                {localError || error}
              </p>
            )}
          </div>

          <div className="flex items-center justify-end gap-2.5 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              বাতিল
            </button>
            <button
              type="submit"
              disabled={saving}
              className="rounded-lg bg-blue-700 px-5 py-2 text-sm font-semibold text-white transition-colors hover:bg-blue-800 disabled:opacity-60 dark:bg-blue-600 dark:hover:bg-blue-500 whitespace-nowrap"
            >
              {saving ? 'আপডেট হচ্ছে...' : 'ঠিকানা সেট করুন'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
