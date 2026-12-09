import React from 'react';

interface MasterRefreshButtonProps {
  isRefreshing: boolean;
  lastFetchedAtISO?: string;
  onRefresh: () => void;
  label?: string;
}

/**
 * In-table / sub-header refresh buttons are intentionally hidden.
 * Users refresh from the global top header bar (TopBar).
 */
export const MasterRefreshButton: React.FC<MasterRefreshButtonProps> = () => null;
