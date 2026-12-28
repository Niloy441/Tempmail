import {Copy, Inbox, Search, Trash2} from 'lucide-react';
import type {EmailSummary} from '../types.ts';

interface MessageListProps {
  messages: EmailSummary[];
  selectedId: string | null;
  searchQuery: string;
  filterMode: 'all' | 'unread';
  loading: boolean;
  deletingId: string | null;
  allowDelete?: boolean;
  onSearchChange: (q: string) => void;
  onFilterChange: (mode: 'all' | 'unread') => void;
  onSelect: (id: string) => void;
  onDelete: (id: string) => void;
  onCopyAddress: () => void;
  onCopyText?: (value: string, label: string) => void;
}

function formatMessageTime(timestamp: number, fallbackDate: string): string {
  if (Number.isFinite(timestamp) && timestamp > 0) {
    const date = new Date(timestamp);
    const now = new Date();
    const isToday =
      date.getDate() === now.getDate() &&
      date.getMonth() === now.getMonth() &&
      date.getFullYear() === now.getFullYear();
    if (isToday) {
      return date.toLocaleTimeString('en-GB', {hour: '2-digit', minute: '2-digit'});
    }
    return date.toLocaleDateString('en-GB', {day: '2-digit', month: 'short'});
  }
  return fallbackDate || '--:--';
}

export function MessageList({
  messages,
  selectedId,
  searchQuery,
  filterMode,
  loading,
  deletingId,
  allowDelete = true,
  onSearchChange,
  onFilterChange,
  onSelect,
  onDelete,
  onCopyAddress,
  onCopyText,
}: MessageListProps) {
  const unreadCount = messages.filter((m) => !m.read).length;

  return (
    <div className="flex h-full min-h-[420px] flex-col border-b border-slate-200 lg:border-b-0 lg:border-r dark:border-slate-800">
      {/* Compact search + segmented filter controls */}
      <div className="border-b border-slate-200 p-3 dark:border-slate-800">
        <div className="relative">
          <Search
            className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400"
            aria-hidden="true"
          />
          <input
            type="search"
            value={searchQuery}
            onChange={(e) => onSearchChange(e.target.value)}
            placeholder="প্রেরক বা বিষয় খুঁজুন..."
            aria-label="মেইল খুঁজুন"
            className="h-9 w-full rounded-lg border border-slate-200 bg-slate-50 pl-9 pr-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-600/15 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100 dark:placeholder:text-slate-500 dark:focus:bg-slate-900"
          />
        </div>

        <div className="mt-2.5 flex items-center justify-between gap-2">
          <div className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-0.5 dark:bg-slate-800/80">
            <button
              type="button"
              onClick={() => onFilterChange('all')}
              className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                filterMode === 'all'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
              }`}
            >
              সব ({messages.length})
            </button>
            <button
              type="button"
              onClick={() => onFilterChange('unread')}
              className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                filterMode === 'unread'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-900 dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
              }`}
            >
              অপঠিত ({unreadCount})
            </button>
          </div>

          <span className="font-mono-addr text-xs text-slate-500 dark:text-slate-400">
            ইনবক্স
          </span>
        </div>
      </div>

      {/* Scrollable message list */}
      <div className="clean-scroll flex-1 overflow-y-auto">
        {loading ? (
          <div className="divide-y divide-slate-100 dark:divide-slate-800/70">
            {[0, 1, 2].map((row) => (
              <div key={row} className="p-3.5 animate-pulse space-y-2">
                <div className="flex items-center justify-between gap-4">
                  <div className="h-3.5 w-36 rounded bg-slate-200 dark:bg-slate-800" />
                  <div className="h-3 w-12 rounded bg-slate-200 dark:bg-slate-800" />
                </div>
                <div className="h-4 w-56 rounded bg-slate-200 dark:bg-slate-800" />
                <div className="h-3 w-full rounded bg-slate-100 dark:bg-slate-800/60" />
              </div>
            ))}
          </div>
        ) : messages.length === 0 ? (
          <div className="flex h-full min-h-[300px] flex-col items-center justify-center px-6 py-10 text-center">
            <div className="flex h-11 w-11 items-center justify-center rounded-full bg-slate-100 text-slate-500 dark:bg-slate-800 dark:text-slate-400">
              <Inbox className="h-5 w-5" aria-hidden="true" />
            </div>
            <h3 className="mt-3 text-sm font-semibold text-slate-900 dark:text-slate-100">
              {searchQuery || filterMode === 'unread'
                ? 'কোনো মিল খুঁজে পাওয়া যায়নি'
                : 'নতুন মেইলের অপেক্ষায়'}
            </h3>
            <p className="mt-1 max-w-xs text-xs leading-relaxed text-slate-500 dark:text-slate-400">
              {searchQuery || filterMode === 'unread'
                ? 'ফিল্টার পরিবর্তন করে বা অন্য শব্দ দিয়ে খুঁজে দেখুন।'
                : 'উপরের ঠিকানাটি কপি করে যেকোনো জায়গায় ব্যবহার করুন। মেইল এলে স্বয়ংক্রিয়ভাবে এখানে দেখা যাবে।'}
            </p>
            {!searchQuery && filterMode === 'all' && (
              <button
                type="button"
                onClick={onCopyAddress}
                className="mt-4 inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                <span>ঠিকানা কপি করুন</span>
              </button>
            )}
          </div>
        ) : (
          <ul className="divide-y divide-slate-100 dark:divide-slate-800/80">
            {messages.map((msg) => {
              const isSelected = msg.id === selectedId;
              const isUnread = !msg.read;
              return (
                <li
                  key={msg.id}
                  className={`group relative transition-colors ${
                    isSelected
                      ? 'bg-blue-50/75 dark:bg-blue-950/35'
                      : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => onSelect(msg.id)}
                    className="block w-full px-3.5 py-3 pr-10 text-left focus-visible:outline-2 focus-visible:outline-inset focus-visible:outline-blue-600"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span
                        className={`truncate text-xs ${
                          isUnread
                            ? 'font-semibold text-slate-900 dark:text-slate-100'
                            : 'font-medium text-slate-600 dark:text-slate-400'
                        }`}
                      >
                        {isUnread && (
                          <span
                            className="mr-1.5 inline-block h-1.5 w-1.5 rounded-full bg-blue-600 align-middle"
                            aria-hidden="true"
                          />
                        )}
                        {msg.from}
                      </span>
                      <span className="font-mono-addr shrink-0 text-[11px] text-slate-500 dark:text-slate-400">
                        {formatMessageTime(msg.timestamp, msg.date)}
                      </span>
                    </div>

                    <p
                      className={`mt-1 truncate text-sm ${
                        isUnread
                          ? 'font-semibold text-slate-900 dark:text-slate-100'
                          : 'font-normal text-slate-700 dark:text-slate-300'
                      }`}
                    >
                      {msg.subject}
                    </p>

                    {msg.excerpt && (
                      <p className="mt-0.5 line-clamp-1 text-xs text-slate-500 dark:text-slate-400">
                        {msg.excerpt}
                      </p>
                    )}
                  </button>

                  {msg.detectedCodes && msg.detectedCodes.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 px-3.5 pb-2.5">
                      {msg.detectedCodes.map((code) => (
                        <button
                          key={code}
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            if (onCopyText) onCopyText(code, `OTP ${code}`);
                          }}
                          className="inline-flex items-center gap-1 rounded border border-blue-200 bg-blue-50 px-2 py-0.5 font-mono-addr text-[11px] font-semibold text-blue-800 transition-colors hover:bg-blue-100 dark:border-blue-800/70 dark:bg-blue-950/60 dark:text-blue-300"
                        >
                          <span>OTP: {code}</span>
                          <Copy className="h-2.5 w-2.5" aria-hidden="true" />
                        </button>
                      ))}
                    </div>
                  )}

                  {allowDelete && (
                    <button
                      type="button"
                      disabled={deletingId === msg.id}
                      onClick={(e) => {
                        e.stopPropagation();
                        onDelete(msg.id);
                      }}
                      title="মেইল মুছুন"
                      aria-label={`${msg.subject} মুছুন`}
                      className="absolute right-2 top-1/2 flex h-7 w-7 -translate-y-1/2 items-center justify-center rounded-md text-slate-400 opacity-0 transition-all hover:bg-red-50 hover:text-red-600 focus-visible:opacity-100 group-hover:opacity-100 disabled:opacity-40 dark:hover:bg-red-950/60 dark:hover:text-red-400"
                    >
                      <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  )}
                </li>
              );
            })}
          </ul>
        )}
      </div>
    </div>
  );
}
