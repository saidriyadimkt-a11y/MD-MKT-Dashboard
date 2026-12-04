import React from 'react';
import { RefreshCw } from 'lucide-react';

interface MasterRefreshButtonProps {
  isRefreshing: boolean;
  lastFetchedAtISO?: string;
  onRefresh: () => void;
  label?: string;
}

function formatClockID(iso?: string): string {
  if (!iso) return '';
  const dt = new Date(iso);
  if (Number.isNaN(dt.getTime())) return '';
  return dt.toLocaleTimeString('id-ID', {
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  });
}

export const MasterRefreshButton: React.FC<MasterRefreshButtonProps> = ({
  isRefreshing,
  lastFetchedAtISO,
  onRefresh,
  label = 'Refresh',
}) => {
  const timeText = formatClockID(lastFetchedAtISO);

  return (
    <button
      type="button"
      onClick={onRefresh}
      disabled={isRefreshing}
      title={
        timeText
          ? `Terakhir dimuat pukul ${timeText} (klik untuk tarik data terbaru)`
          : 'Tarik ulang data terbaru dari penyimpanan'
      }
      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0"
    >
      <RefreshCw
        className={`w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 ${
          isRefreshing ? 'animate-spin' : ''
        }`}
      />
      <span>{isRefreshing ? 'Memuat...' : label}</span>
      {timeText && !isRefreshing && (
        <span className="hidden md:inline text-[10px] font-mono-num font-normal text-[#7A6A22]/80 dark:text-slate-400">
          · {timeText}
        </span>
      )}
    </button>
  );
};
