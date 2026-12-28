import {Moon, Sun} from 'lucide-react';

interface InfoSectionProps {
  googleDomainNotice: string;
  isDark: boolean;
  onToggleTheme: () => void;
}

export function InfoSection({
  googleDomainNotice,
  isDark,
  onToggleTheme,
}: InfoSectionProps) {
  return (
    <>
      <section
        id="how-it-works"
        className="mx-auto max-w-7xl px-4 py-12 sm:px-6 lg:px-8"
      >
        <div className="grid gap-8 border-t border-slate-200 pt-10 md:grid-cols-3 dark:border-slate-800">
          <div>
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              ০১. লাইভ ব্লকলিস্ট যাচাইকৃত ডোমেন
            </h2>
            <p className="mt-2 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
              এখানে ৪টি স্বাধীন মেইল নেটওয়ার্কের ৩৬টি ডোমেন রয়েছে এবং প্রতিটি ডোমেনকে সরাসরি ৩টি বড় পাবলিক ব্লকলিস্টে (
              <span className="font-mono-addr">disposable-email-domains</span>,{' '}
              <span className="font-mono-addr">mailchecker</span>,{' '}
              <span className="font-mono-addr">ivolo</span>) যাচাই করে সাজানো হয়। সবচেয়ে কম চিহ্নিত ডোমেনগুলো (যেমন{' '}
              <span className="font-mono-addr">any.pink</span> ও{' '}
              <span className="font-mono-addr">fextemp.com</span>) সবার আগে দেখানো হয়।
            </p>
          </div>

          <div id="domain-info">
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              ০২. কেন কড়াকড়ি সাইটে ব্লক হয়?
            </h2>
            <p className="mt-2 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
              বাস্তব সত্য হলো, ফ্রি পাবলিক টেম্প মেইলের প্রায় সব ডোমেনই কিছু দিনের মধ্যে পাবলিক ব্লকলিস্টে যুক্ত হয়ে যায়—তাই কড়াকড়ি পার্টনার/সাপ্লায়ার রেজিস্ট্রেশন সাইটগুলো সেগুলো ব্লক করতে পারে। এই ধরনের সাইটে শতভাগ নিশ্চিত সাইন-আপের জন্য আলাদা একটি নতুন প্রাইভেট ইমেইল (যেমন Proton Mail বা আলাদা Gmail) অথবা নিজস্ব কেনা ডোমেন ব্যবহার করতে হয়।
            </p>
          </div>

          <div>
            <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              ০৩. রিয়েল-টাইম ও নিরাপদ রিডার
            </h2>
            <p className="mt-2 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
              নতুন মেইল Server-Sent Events (SSE) এর মাধ্যমে তাৎক্ষণিকভাবে চলে আসে এবং OTP কোড এক ক্লিকেই কপি করা যায়। প্রতিটি HTML ইমেইল সার্ভারে পরিষ্কার করে স্ক্রিপ্ট-বিহীন বিচ্ছিন্ন ফ্রেমে দেখানো হয়।
            </p>
          </div>
        </div>
      </section>

      <footer className="border-t border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-950">
        <div className="mx-auto flex max-w-7xl flex-col gap-3 px-4 py-5 text-xs text-slate-500 sm:flex-row sm:items-center sm:justify-between sm:px-6 lg:px-8 dark:text-slate-400">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-display font-semibold text-slate-900 dark:text-slate-100">
              BartaDrop
            </span>
            <span aria-hidden="true">·</span>
            <span>রিয়েল-টাইম টেম্পোরারি ইমেইল সার্ভিস</span>
          </div>

          <div className="flex items-center gap-5">
            <a
              href="#top"
              className="transition-colors hover:text-slate-900 dark:hover:text-slate-100 whitespace-nowrap"
            >
              উপরে যান
            </a>
            <button
              type="button"
              onClick={onToggleTheme}
              aria-label={isDark ? 'লাইট মোড চালু করুন' : 'ডার্ক মোড চালু করুন'}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              {isDark ? (
                <>
                  <Sun className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>লাইট মোড</span>
                </>
              ) : (
                <>
                  <Moon className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>ডার্ক মোড</span>
                </>
              )}
            </button>
          </div>
        </div>
      </footer>
    </>
  );
}
