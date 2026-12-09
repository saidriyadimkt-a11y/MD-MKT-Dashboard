import React from 'react';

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

/**
 * In-table / sub-header refresh buttons are intentionally hidden.
 * Users refresh from the global top header bar (TopBar).
 */
export const TableRefreshButton: React.FC<TableRefreshButtonProps> = () => null;
