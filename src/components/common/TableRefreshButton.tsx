import React, { useState } from 'react';
import { RefreshCw } from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';

export interface TableRefreshButtonProps {
  /** Optional view-specific refresh hook (runs alongside global workspace refresh unless skipGlobalRefresh is true) */
  onRefresh?: () => void | Promise<void>;
  /** Set true if onRefresh already reloads everything needed without re-fetching the entire workspace */
  skipGlobalRefresh?: boolean;
  /** Optional custom loading state override */
  isRefreshing?: boolean;
  /** Button text label (default: 'Refresh') */
  label?: string;
  /** Compact icon+text sizing for tight table headers */
  size?: 'xs' | 'sm' | 'md';
  /** Show last refreshed clock badge on wider screens */
  showTimestamp?: boolean;
  /** Optional custom toast message after refresh */
  toastMessage?: string;
  /** Extra CSS classes */
  className?: string;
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

export const TableRefreshButton: React.FC<TableRefreshButtonProps> = ({
  onRefresh,
  skipGlobalRefresh = false,
  isRefreshing: externalRefreshing,
  label = 'Refresh',
  size = 'sm',
  showTimestamp = false,
  toastMessage,
  className = '',
}) => {
  const { isRefreshingWorkspace, lastRefreshedAtISO, refreshWorkspaceData } = useRetailStore();
  const [localSpinning, setLocalSpinning] = useState(false);

  const spinning = Boolean(externalRefreshing || localSpinning || (!skipGlobalRefresh && isRefreshingWorkspace));
  const timeText = formatClockID(lastRefreshedAtISO);

  const handleClick = async () => {
    if (spinning) return;
    setLocalSpinning(true);
    try {
      if (!skipGlobalRefresh) {
        await refreshWorkspaceData({ silent: Boolean(onRefresh && !toastMessage), label: toastMessage });
      }
      if (onRefresh) {
        await Promise.resolve(onRefresh());
      }
    } finally {
      window.setTimeout(() => setLocalSpinning(false), 200);
    }
  };

  const sizeClass =
    size === 'xs'
      ? 'px-2.5 py-1.5 text-[11px] rounded-lg gap-1'
      : size === 'md'
        ? 'px-3.5 py-2 text-xs rounded-xl gap-1.5'
        : 'px-3 py-1.5 text-xs rounded-xl gap-1.5';

  const iconClass = size === 'xs' ? 'w-3 h-3' : 'w-3.5 h-3.5';

  return (
    <button
      type="button"
      onClick={handleClick}
      disabled={spinning}
      title={
        timeText
          ? `Refresh data terbaru (terakhir diperbarui pukul ${timeText})`
          : 'Refresh data terbaru'
      }
      aria-label={label || 'Refresh'}
      className={`no-print inline-flex items-center justify-center border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 hover:border-[#D4C59A] dark:hover:border-slate-600 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${sizeClass} ${className}`}
    >
      <RefreshCw
        className={`${iconClass} text-[#7A6A22] dark:text-indigo-400 shrink-0 ${
          spinning ? 'animate-spin' : ''
        }`}
      />
      {label && <span>{spinning ? 'Memuat...' : label}</span>}
      {showTimestamp && timeText && !spinning && (
        <span className="hidden lg:inline text-[10px] font-mono-num font-normal text-[#7A6A22]/80 dark:text-slate-400">
          · {timeText}
        </span>
      )}
    </button>
  );
};
