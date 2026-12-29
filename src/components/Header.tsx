import {KeyRound, LogIn, LogOut, MailCheck, Plus, User, UserPlus} from 'lucide-react';
import type {AuthUser} from '../types.ts';

interface HeaderProps {
  creating: boolean;
  authUser: AuthUser | null;
  allowSignup?: boolean;
  enableCustomAddress?: boolean;
  hasAnyConnectionFeature?: boolean;
  showActivationKey?: boolean;
  isActivated?: boolean;
  onNewInbox: () => void;
  onOpenCustom: () => void;
  onOpenConnections: () => void;
  onOpenGetInbox: () => void;
  onOpenActivation: () => void;
  onOpenAuth: (mode: 'login' | 'signup') => void;
  onLogout: () => void;
}

export function Header({
  creating,
  authUser,
  allowSignup = true,
  enableCustomAddress = true,
  hasAnyConnectionFeature = true,
  showActivationKey = false,
  isActivated = false,
  onNewInbox,
  onOpenCustom,
  onOpenConnections,
  onOpenGetInbox,
  onOpenActivation,
  onOpenAuth,
  onLogout,
}: HeaderProps) {
  return (
    <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur-sm dark:border-slate-800 dark:bg-slate-950/95">
      <div className="mx-auto flex h-14 max-w-7xl items-center justify-between gap-3 px-4 sm:gap-8 sm:px-6 lg:px-8">
        <a
          href="#top"
          className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 dark:text-slate-100"
        >
          BartaDrop
        </a>

        <nav
          aria-label="প্রধান নেভিগেশন"
          className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600 dark:text-slate-400"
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
          <button
            type="button"
            onClick={onOpenGetInbox}
            className="inline-flex items-center gap-1 transition-colors hover:text-blue-700 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:hover:text-blue-400"
          >
            <MailCheck className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Get Inbox</span>
          </button>
          {showActivationKey && (
            <button
              type="button"
              onClick={onOpenActivation}
              className={`inline-flex items-center gap-1 transition-colors hover:underline underline-offset-4 whitespace-nowrap shrink-0 ${
                isActivated
                  ? 'text-emerald-700 hover:text-emerald-800 dark:text-emerald-400'
                  : 'text-amber-700 hover:text-amber-800 dark:text-amber-400'
              }`}
            >
              <KeyRound className="h-3.5 w-3.5" aria-hidden="true" />
              <span>অ্যাক্টিভেশন কি</span>
            </button>
          )}
        </nav>

        <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
          <button
            type="button"
            onClick={onOpenGetInbox}
            title="Get Inbox"
            aria-label="Get Inbox"
            className="inline-flex md:hidden h-9 w-9 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 transition-colors hover:bg-slate-50 shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
          >
            <MailCheck className="h-4 w-4" aria-hidden="true" />
          </button>
          {showActivationKey && (
            <button
              type="button"
              onClick={onOpenActivation}
              title="অ্যাক্টিভেশন কি"
              aria-label="অ্যাক্টিভেশন কি"
              className={`inline-flex md:hidden h-9 w-9 items-center justify-center rounded-lg border transition-colors shrink-0 ${
                isActivated
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-700 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-400'
                  : 'border-amber-200 bg-amber-50 text-amber-700 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-400'
              }`}
            >
              <KeyRound className="h-4 w-4" aria-hidden="true" />
            </button>
          )}

          {authUser ? (
            <div className="flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-800 whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200">
              <User className="h-3.5 w-3.5 text-blue-700 dark:text-blue-400" aria-hidden="true" />
              <span className="font-mono-addr max-w-[84px] sm:max-w-[115px] truncate">
                {authUser.username}
              </span>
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
          ) : (
            <>
              <button
                type="button"
                onClick={() => onOpenAuth('login')}
                className="inline-flex h-9 items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap shrink-0 sm:px-3 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                <LogIn className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>লগইন</span>
              </button>
              {allowSignup && (
                <button
                  type="button"
                  onClick={() => onOpenAuth('signup')}
                  className="inline-flex h-9 items-center gap-1 rounded-lg border border-blue-200 bg-blue-50 px-2.5 text-xs font-semibold text-blue-700 transition-colors hover:bg-blue-100 whitespace-nowrap shrink-0 sm:px-3 dark:border-blue-900/70 dark:bg-blue-950/50 dark:text-blue-300 dark:hover:bg-blue-900/60"
                >
                  <UserPlus className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>সাইনআপ</span>
                </button>
              )}
            </>
          )}

          <button
            type="button"
            onClick={onNewInbox}
            disabled={creating}
            className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-blue-700 px-3 text-xs font-semibold text-white transition-colors hover:bg-blue-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 disabled:opacity-60 whitespace-nowrap shrink-0 sm:px-4 sm:text-sm dark:bg-blue-600 dark:hover:bg-blue-500"
          >
            <Plus className="h-4 w-4 shrink-0" aria-hidden="true" />
            <span className="hidden sm:inline">{creating ? 'তৈরি হচ্ছে...' : 'নতুন ইমেইল'}</span>
          </button>
        </div>
      </div>
    </header>
  );
}
