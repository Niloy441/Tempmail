import {useEffect, useState} from 'react';
import {
  AlertTriangle,
  Ban,
  Clock,
  Eye,
  EyeOff,
  Lock,
  RefreshCw,
  ShieldAlert,
  ShieldCheck,
} from 'lucide-react';
import {fetchAuthPolicy, loginUser, signupUser} from '../api.ts';
import type {AuthApiError} from '../api.ts';
import type {AuthPolicy, AuthUser} from '../types.ts';
import {AuthGateScene} from './AuthGateScene.tsx';

interface AuthGatePageProps {
  initialPolicy?: AuthPolicy | null;
  externalNotice?: string | null;
  onAuthenticated: (token: string, user: AuthUser) => void;
}

export function formatCooldownDuration(seconds: number): string {
  const s = Math.max(0, Math.floor(seconds));
  if (s < 60) return `${s} সেকেন্ড`;
  const m = Math.floor(s / 60);
  const rem = s % 60;
  return rem > 0 ? `${m} মিনিট ${rem} সেকেন্ড` : `${m} মিনিট`;
}

export function AuthGatePage({
  initialPolicy,
  externalNotice,
  onAuthenticated,
}: AuthGatePageProps) {
  const [policy, setPolicy] = useState<AuthPolicy | null>(initialPolicy ?? null);
  const [checkingPolicy, setCheckingPolicy] = useState(!initialPolicy);

  const [mode, setMode] = useState<'login' | 'signup'>('login');
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);

  const [busy, setBusy] = useState(false);
  const [errorText, setErrorText] = useState<string | null>(null);
  const [errorCode, setErrorCode] = useState<string | null>(null);
  const [strikeInfo, setStrikeInfo] = useState<{count: number; max: number} | null>(null);
  const [cooldownSeconds, setCooldownSeconds] = useState(0);

  useEffect(() => {
    if (initialPolicy) {
      setPolicy(initialPolicy);
      setCheckingPolicy(false);
    }
  }, [initialPolicy]);

  const reloadPolicy = async () => {
    setCheckingPolicy(true);
    try {
      const next = await fetchAuthPolicy();
      setPolicy(next);
      if (next.ipLocked) {
        setErrorCode('IP_LOCKED');
        setErrorText(
          next.lockReason ||
            'আপনার আইপি ও ডিভাইস স্থায়ীভাবে ব্যান করা হয়েছে। অ্যাডমিন আনব্যান না করা পর্যন্ত প্রবেশ করা যাবে না।',
        );
      } else if (next.vpnBlocked) {
        setErrorCode('VPN_BLOCKED');
        setErrorText(
          next.vpnReason ||
            'VPN বা প্রক্সি সংযোগ শনাক্ত হয়েছে। অনুগ্রহ করে VPN বন্ধ করে আবার চেষ্টা করুন।',
        );
      } else if (errorCode === 'VPN_BLOCKED' || errorCode === 'IP_LOCKED') {
        setErrorCode(null);
        setErrorText(null);
      }
    } finally {
      setCheckingPolicy(false);
    }
  };

  useEffect(() => {
    if (!initialPolicy) {
      void reloadPolicy();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (cooldownSeconds <= 0) return;
    const timer = window.setInterval(() => {
      setCooldownSeconds((prev) => (prev <= 1 ? 0 : prev - 1));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [cooldownSeconds]);

  const isHardBlocked = Boolean(policy?.ipLocked || policy?.vpnBlocked);
  const allowSignup = policy?.allowSignup !== false;
  const maxStrikes = policy?.maxStrikes ?? 3;

  const switchMode = (nextMode: 'login' | 'signup') => {
    if (nextMode === 'signup' && !allowSignup) return;
    setMode(nextMode);
    setErrorText(null);
    setErrorCode(null);
    setStrikeInfo(null);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (busy || isHardBlocked || (mode === 'login' && cooldownSeconds > 0)) return;

    const cleanUser = username.trim();
    if (cleanUser.length < 3) {
      setErrorText('ইউজারনেম কমপক্ষে ৩ অক্ষরের হতে হবে।');
      setErrorCode('VALIDATION');
      return;
    }
    if (password.length < (mode === 'signup' ? 6 : 1)) {
      setErrorText(
        mode === 'signup'
          ? 'পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে।'
          : 'পাসওয়ার্ড লিখুন।',
      );
      setErrorCode('VALIDATION');
      return;
    }
    if (mode === 'signup' && password !== confirmPassword) {
      setErrorText('দুটি পাসওয়ার্ড এক হতে হবে।');
      setErrorCode('VALIDATION');
      return;
    }

    setBusy(true);
    setErrorText(null);
    setErrorCode(null);
    setStrikeInfo(null);

    try {
      const result =
        mode === 'signup'
          ? await signupUser(cleanUser, password)
          : await loginUser(cleanUser, password);
      setCooldownSeconds(0);
      setPassword('');
      setConfirmPassword('');
      onAuthenticated(result.token, result.user);
    } catch (err) {
      const authErr = err as AuthApiError;
      const code = authErr.code ?? '';
      setErrorCode(code || 'ERROR');
      setErrorText(authErr.message || 'প্রবেশ করা যায়নি। আবার চেষ্টা করুন।');

      if (code === 'LOGIN_COOLDOWN' && authErr.retryAfterSeconds && authErr.retryAfterSeconds > 0) {
        setCooldownSeconds(Math.ceil(authErr.retryAfterSeconds));
      }
      if (
        (code === 'MULTI_ACCOUNT_WARNING' || code === 'MULTI_ACCOUNT_BANNED') &&
        typeof authErr.strikeCount === 'number'
      ) {
        setStrikeInfo({
          count: authErr.strikeCount,
          max: authErr.maxStrikes ?? maxStrikes,
        });
      }
      if (code === 'IP_LOCKED' || code === 'VPN_BLOCKED' || code === 'MULTI_ACCOUNT_BANNED') {
        void reloadPolicy();
      }
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="relative min-h-screen w-full overflow-hidden bg-[#040712] text-slate-100">
      {/* Live interactive Three.js 3D crystalline security vault */}
      <AuthGateScene />

      {/* Subtle directional vignette for legibility over WebGL */}
      <div
        aria-hidden="true"
        className="pointer-events-none absolute inset-0 z-10 bg-[radial-gradient(circle_at_30%_50%,rgba(4,7,18,0.18),rgba(4,7,18,0.72)_65%,rgba(2,4,10,0.92)_100%)]"
      />

      <main className="relative z-20 mx-auto flex min-h-screen w-full max-w-6xl flex-col items-center justify-center px-5 py-10 lg:grid lg:grid-cols-[1.1fr_440px] lg:items-center lg:gap-14 lg:px-10">
        {/* Left editorial hero */}
        <section className="mb-10 hidden max-w-xl lg:block">
          <div className="flex items-center gap-3">
            <span className="flex h-10 w-10 items-center justify-center rounded-xl border border-cyan-400/35 bg-cyan-500/10 text-cyan-300 shadow-[0_0_24px_rgba(34,211,238,0.22)]">
              <ShieldCheck className="h-5 w-5" />
            </span>
            <span className="font-display text-xl font-bold tracking-tight text-white">
              BartaDrop
            </span>
          </div>

          <h1 className="font-display mt-8 text-5xl leading-[1.08] font-bold tracking-tight text-white">
            সুরক্ষিত প্রবেশ
            <span className="block bg-gradient-to-r from-cyan-300 via-sky-300 to-indigo-300 bg-clip-text text-transparent">
              আপনার ব্যক্তিগত মেইল ভল্টে
            </span>
          </h1>

          <p className="mt-5 max-w-md text-base leading-relaxed text-slate-300/90">
            লগইন ছাড়া কোনো ইনবক্স, ডোমেন বা ব্যাকএন্ড তথ্য দেখানো হয় না। আপনার
            একটি অ্যাকাউন্ট দিয়েই সব টেম্প মেইল, Outlook ও Cloudflare ডোমেন
            নিরাপদে ব্যবহার করুন।
          </p>

          <dl className="mt-10 grid grid-cols-3 gap-6 border-t border-white/10 pt-6 text-sm">
            <div>
              <dt className="font-mono-addr text-[11px] uppercase tracking-wider text-cyan-300/80">
                Access Control
              </dt>
              <dd className="mt-1 font-medium text-white">১০০% লগইন-গেটেড</dd>
            </div>
            <div>
              <dt className="font-mono-addr text-[11px] uppercase tracking-wider text-cyan-300/80">
                Account Policy
              </dt>
              <dd className="mt-1 font-medium text-white">
                {policy?.enforceSingleAccount === false
                  ? 'একাধিক অ্যাকাউন্ট অনুমোদিত'
                  : `১ ডিভাইস · ১ অ্যাকাউন্ট (${maxStrikes} স্ট্রাইক)`}
              </dd>
            </div>
            <div>
              <dt className="font-mono-addr text-[11px] uppercase tracking-wider text-cyan-300/80">
                Attack Shield
              </dt>
              <dd className="mt-1 font-medium text-white">অটো লক ও VPN ফিল্টার</dd>
            </div>
          </dl>
        </section>

        {/* Mobile brand mark */}
        <div className="mb-6 flex items-center gap-2.5 lg:hidden">
          <span className="flex h-9 w-9 items-center justify-center rounded-xl border border-cyan-400/35 bg-cyan-500/10 text-cyan-300">
            <ShieldCheck className="h-4.5 w-4.5" />
          </span>
          <span className="font-display text-lg font-bold tracking-tight text-white">
            BartaDrop
          </span>
        </div>

        {/* Right glass auth card */}
        <section
          aria-label="লগইন ও সাইনআপ ফর্ম"
          className="w-full max-w-[440px] rounded-2xl border border-white/15 bg-[#080d1e]/75 p-6 shadow-[0_24px_80px_rgba(0,0,0,0.65)] backdrop-blur-xl sm:p-8"
        >
          {externalNotice && (
            <div className="mb-5 flex items-start gap-2.5 rounded-xl border border-amber-400/35 bg-amber-500/10 px-3.5 py-2.5 text-xs leading-relaxed text-amber-200">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-300" />
              <span>{externalNotice}</span>
            </div>
          )}

          {checkingPolicy ? (
            <div className="flex flex-col items-center justify-center gap-3 py-14 text-sm text-slate-300">
              <RefreshCw className="h-5 w-5 animate-spin text-cyan-400" />
              <span>নিরাপত্তা যাচাই চলছে...</span>
            </div>
          ) : policy?.ipLocked ? (
            <div className="space-y-4 py-4 text-center">
              <div className="mx-auto flex h-14 w-14 items-center justify-center rounded-2xl border border-red-500/40 bg-red-500/15 text-red-400">
                <Ban className="h-7 w-7" />
              </div>
              <h2 className="font-display text-xl font-bold text-white">
                অ্যাক্সেস স্থায়ীভাবে বন্ধ
              </h2>
              <p className="text-sm leading-relaxed text-red-200/90">
                {policy.lockReason ||
                  'একই ডিভাইস বা আইপি থেকে একাধিক অ্যাকাউন্ট খোলার চেষ্টার কারণে আপনার আইপি ও অ্যাকাউন্ট ব্যান করা হয়েছে।'}
              </p>
              <p className="text-xs text-slate-400">
                কেবলমাত্র অ্যাডমিন আপনার ব্যান ও আইপি লক খুলে দিলে পুনরায় প্রবেশ করতে পারবেন।
              </p>
              <button
                type="button"
                onClick={() => void reloadPolicy()}
                className="inline-flex h-10 items-center justify-center gap-2 rounded-xl border border-white/15 bg-white/5 px-4 text-xs font-semibold text-slate-200 transition hover:bg-white/10"
              >
                <RefreshCw className="h-3.5 w-3.5" /> পুনরায় যাচাই করুন
              </button>
            </div>
          ) : policy?.vpnBlocked ? (
            <div className="space-y-4 py-4 text-center">
              <div className="mx-auto flex h-14 w-14 items-center justify-center rounded-2xl border border-amber-500/40 bg-amber-500/15 text-amber-300">
                <ShieldAlert className="h-7 w-7" />
              </div>
              <h2 className="font-display text-xl font-bold text-white">
                VPN বা প্রক্সি শনাক্ত হয়েছে
              </h2>
              <p className="text-sm leading-relaxed text-amber-100/90">
                {policy.vpnReason ||
                  'বর্তমানে VPN/প্রক্সি ব্যবহার করে এই সাইটে প্রবেশ করা নিষিদ্ধ। অনুগ্রহ করে VPN বন্ধ করে আবার চেষ্টা করুন।'}
              </p>
              <button
                type="button"
                onClick={() => void reloadPolicy()}
                className="inline-flex h-10 items-center justify-center gap-2 rounded-xl bg-cyan-500 px-5 text-xs font-semibold text-slate-950 transition hover:bg-cyan-400"
              >
                <RefreshCw className="h-3.5 w-3.5" /> VPN বন্ধ করেছি, আবার দেখুন
              </button>
            </div>
          ) : (
            <>
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h2 className="font-display text-xl font-bold tracking-tight text-white">
                    {mode === 'login' ? 'অ্যাকাউন্টে লগইন করুন' : 'নতুন অ্যাকাউন্ট তৈরি করুন'}
                  </h2>
                  <p className="mt-1 text-xs text-slate-400">
                    {mode === 'login'
                      ? 'প্রবেশ করতে আপনার ইউজারনেম ও পাসওয়ার্ড দিন।'
                      : 'প্রতিটি ইউজার ও ডিভাইসের জন্য কেবল ১টি অ্যাকাউন্ট অনুমোদিত।'}
                  </p>
                </div>
                <Lock className="mt-1 h-4 w-4 shrink-0 text-cyan-400/80" />
              </div>

              {allowSignup && (
                <div className="mt-5 grid grid-cols-2 rounded-xl border border-white/10 bg-black/30 p-1">
                  <button
                    type="button"
                    onClick={() => switchMode('login')}
                    className={`h-9 rounded-lg text-xs font-semibold transition ${
                      mode === 'login'
                        ? 'bg-cyan-500/20 text-cyan-200 ring-1 ring-cyan-400/40'
                        : 'text-slate-400 hover:text-white'
                    }`}
                  >
                    লগইন
                  </button>
                  <button
                    type="button"
                    onClick={() => switchMode('signup')}
                    className={`h-9 rounded-lg text-xs font-semibold transition ${
                      mode === 'signup'
                        ? 'bg-cyan-500/20 text-cyan-200 ring-1 ring-cyan-400/40'
                        : 'text-slate-400 hover:text-white'
                    }`}
                  >
                    সাইনআপ
                  </button>
                </div>
              )}

              {mode === 'signup' && policy?.enforceSingleAccount !== false && (
                <div className="mt-4 flex items-start gap-2 rounded-xl border border-sky-400/25 bg-sky-500/10 px-3 py-2 text-[11px] leading-relaxed text-sky-200/90">
                  <ShieldAlert className="mt-0.5 h-3.5 w-3.5 shrink-0 text-sky-300" />
                  <span>
                    একই ইউজার/আইপি থেকে দ্বিতীয় অ্যাকাউন্ট খোলার চেষ্টা করলে নোটিশ দেওয়া হবে এবং{' '}
                    {maxStrikes} বারের পর উভয় অ্যাকাউন্ট ও আইপি স্থায়ীভাবে ব্যান হবে।
                  </span>
                </div>
              )}

              <form onSubmit={handleSubmit} className="mt-5 space-y-4">
                <div>
                  <label
                    htmlFor="gate-username"
                    className="block text-xs font-medium text-slate-300"
                  >
                    ইউজারনেম
                  </label>
                  <input
                    id="gate-username"
                    type="text"
                    required
                    autoComplete="username"
                    placeholder="আপনার ইউজারনেম"
                    value={username}
                    onChange={(e) => setUsername(e.target.value)}
                    disabled={busy}
                    className="font-mono-addr mt-1.5 h-11 w-full rounded-xl border border-white/15 bg-black/35 px-3.5 text-sm text-white placeholder:text-slate-500 focus:border-cyan-400 focus:outline-none focus:ring-2 focus:ring-cyan-400/20 disabled:opacity-60"
                  />
                </div>

                <div>
                  <label
                    htmlFor="gate-password"
                    className="block text-xs font-medium text-slate-300"
                  >
                    পাসওয়ার্ড
                  </label>
                  <div className="relative mt-1.5">
                    <input
                      id="gate-password"
                      type={showPassword ? 'text' : 'password'}
                      required
                      autoComplete={mode === 'signup' ? 'new-password' : 'current-password'}
                      placeholder={mode === 'signup' ? 'কমপক্ষে ৬ অক্ষর' : 'আপনার পাসওয়ার্ড'}
                      value={password}
                      onChange={(e) => setPassword(e.target.value)}
                      disabled={busy}
                      className="h-11 w-full rounded-xl border border-white/15 bg-black/35 pr-11 pl-3.5 text-sm text-white placeholder:text-slate-500 focus:border-cyan-400 focus:outline-none focus:ring-2 focus:ring-cyan-400/20 disabled:opacity-60"
                    />
                    <button
                      type="button"
                      onClick={() => setShowPassword((prev) => !prev)}
                      aria-label={showPassword ? 'পাসওয়ার্ড লুকান' : 'পাসওয়ার্ড দেখুন'}
                      className="absolute top-1/2 right-2.5 flex h-7 w-7 -translate-y-1/2 items-center justify-center rounded-lg text-slate-400 hover:bg-white/10 hover:text-white"
                    >
                      {showPassword ? <EyeOff className="h-4 w-4" /> : <Eye className="h-4 w-4" />}
                    </button>
                  </div>
                </div>

                {mode === 'signup' && (
                  <div>
                    <label
                      htmlFor="gate-confirm-password"
                      className="block text-xs font-medium text-slate-300"
                    >
                      পাসওয়ার্ড নিশ্চিত করুন
                    </label>
                    <input
                      id="gate-confirm-password"
                      type={showPassword ? 'text' : 'password'}
                      required
                      autoComplete="new-password"
                      placeholder="আবার পাসওয়ার্ড দিন"
                      value={confirmPassword}
                      onChange={(e) => setConfirmPassword(e.target.value)}
                      disabled={busy}
                      className="mt-1.5 h-11 w-full rounded-xl border border-white/15 bg-black/35 px-3.5 text-sm text-white placeholder:text-slate-500 focus:border-cyan-400 focus:outline-none focus:ring-2 focus:ring-cyan-400/20 disabled:opacity-60"
                    />
                  </div>
                )}

                {cooldownSeconds > 0 && mode === 'login' && (
                  <div
                    role="alert"
                    className="flex items-start gap-2.5 rounded-xl border border-amber-400/40 bg-amber-500/15 px-3.5 py-2.5 text-xs text-amber-100"
                  >
                    <Clock className="mt-0.5 h-4 w-4 shrink-0 text-amber-300" />
                    <div className="space-y-0.5">
                      <p className="font-semibold text-amber-200">
                        নিরাপত্তা লক চালু: {formatCooldownDuration(cooldownSeconds)}
                      </p>
                      <p className="text-[11px] text-amber-200/80">
                        একাধিকবার ভুল পাসওয়ার্ড দেওয়ার কারণে অপেক্ষা করতে হচ্ছে। সময় শেষ হলে আবার চেষ্টা করুন।
                      </p>
                    </div>
                  </div>
                )}

                {errorText && (
                  <div
                    role="alert"
                    className={`rounded-xl border px-3.5 py-2.5 text-xs leading-relaxed ${
                      errorCode === 'MULTI_ACCOUNT_BANNED' || errorCode === 'ACCOUNT_BANNED'
                        ? 'border-red-500/50 bg-red-500/15 text-red-100'
                        : errorCode === 'MULTI_ACCOUNT_WARNING'
                          ? 'border-amber-400/45 bg-amber-500/15 text-amber-100'
                          : 'border-red-400/35 bg-red-500/10 text-red-200'
                    }`}
                  >
                    <p>{errorText}</p>
                    {strikeInfo && (
                      <div className="mt-2 flex items-center gap-2">
                        <div className="flex flex-1 gap-1">
                          {Array.from({length: strikeInfo.max}).map((_, idx) => (
                            <span
                              key={idx}
                              className={`h-1.5 flex-1 rounded-full ${
                                idx < strikeInfo.count
                                  ? strikeInfo.count >= strikeInfo.max
                                    ? 'bg-red-500'
                                    : 'bg-amber-400'
                                  : 'bg-white/15'
                              }`}
                            />
                          ))}
                        </div>
                        <span className="font-mono-addr text-[11px] font-semibold">
                          {strikeInfo.count}/{strikeInfo.max}
                        </span>
                      </div>
                    )}
                  </div>
                )}

                <button
                  type="submit"
                  disabled={busy || (mode === 'login' && cooldownSeconds > 0)}
                  className="inline-flex h-11 w-full items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-cyan-400 via-sky-400 to-indigo-400 px-4 text-sm font-bold text-slate-950 shadow-[0_10px_30px_rgba(34,211,238,0.28)] transition hover:brightness-110 disabled:cursor-not-allowed disabled:opacity-55"
                >
                  {busy
                    ? 'যাচাই হচ্ছে...'
                    : mode === 'login' && cooldownSeconds > 0
                      ? `${formatCooldownDuration(cooldownSeconds)} অপেক্ষা করুন`
                      : mode === 'login'
                        ? 'সুরক্ষিতভাবে লগইন করুন'
                        : 'অ্যাকাউন্ট তৈরি করুন'}
                </button>
              </form>

              <p className="mt-5 text-center text-[11px] text-slate-500">
                লগইন ছাড়া এই অ্যাপ্লিকেশনের কোনো ফিচার বা ডেটা অ্যাক্সেসযোগ্য নয়।
              </p>
            </>
          )}
        </section>
      </main>
    </div>
  );
}
