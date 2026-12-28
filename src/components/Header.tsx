import {LogOut, Plus, User} from 'lucide-react';
import type {AuthUser} from '../types.ts';

interface HeaderProps {
  creating: boolean;
  authUser: AuthUser | null;
  enableCustomAddress?: boolean;
  hasAnyConnectionFeature?: boolean;
  onNewInbox: () => void;
  onOpenCustom: () => void;
  onOpenConnections: () => void;
  onLogout: () => void;
}

export function Header({
  creating,
  authUser,
  enableCustomAddress = true,
  hasAnyConnectionFeature = true,
  onNewInbox,
  onOpenCustom,
  onOpenConnections,
  onLogout,
}: HeaderProps) {
  return (
    <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur-sm dark:border-slate-800 dark:bg-slate-950/95">
      <div className="mx-auto flex h-14 max-w-7xl items-center justify-between gap-4 px-4 sm:gap-8 sm:px-6 lg:px-8">
        <a
          href="#top"
          className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 dark:text-slate-100"
        >
          BartaDrop
        </a>

        <nav
          aria-label="প্রধান নেভিগেশন"
          className="hidden md:flex items-center gap-7 text-sm font-medium text-slate-600 dark:text-slate-400"
        >
          <a
            href="#inbox"
            className="transition-colors hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:hover:text-slate-100"
          >
            ইনবক্স
          </a>
          {enableCustomAddress && (
            <button
              type="button"
              onClick={onOpenCustom}
              className="transition-colors hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:hover:text-slate-100"
            >
              কাস্টম ঠিকানা
            </button>
          )}
          {hasAnyConnectionFeature && (
            <button
              type="button"
              onClick={onOpenConnections}
              className="transition-colors hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:hover:text-slate-100"
            >
              সংযোগ
            </button>
          )}
          <a
            href="#how-it-works"
            className="transition-colors hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:hover:text-slate-100"
          >
            কিভাবে কাজ করে
          </a>
        </nav>

        <div className="flex items-center gap-2 shrink-0">
          {authUser && (
            <div className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-800 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200">
              <User className="h-3.5 w-3.5 text-blue-700 dark:text-blue-400" aria-hidden="true" />
              <span className="font-mono-addr max-w-[110px] truncate">{authUser.username}</span>
              <button
                type="button"
                onClick={onLogout}
                title="লগআউট"
                aria-label="লগআউট"
                className="ml-0.5 rounded p-0.5 text-slate-500 transition-colors hover:bg-slate-200 hover:text-slate-900 dark:hover:bg-slate-800 dark:hover:text-slate-100"
              >
                <LogOut className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={onNewInbox}
            disabled={creating}
            className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-blue-700 px-3.5 text-xs font-semibold text-white transition-colors hover:bg-blue-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 disabled:opacity-60 whitespace-nowrap shrink-0 sm:px-4 sm:text-sm dark:bg-blue-600 dark:hover:bg-blue-500"
          >
            <Plus className="h-4 w-4 shrink-0" aria-hidden="true" />
            <span>{creating ? 'তৈরি হচ্ছে...' : 'নতুন ইমেইল'}</span>
          </button>
        </div>
      </div>
    </header>
  );
}
