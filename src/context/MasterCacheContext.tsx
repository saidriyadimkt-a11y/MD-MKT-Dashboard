import React, {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { MasterDatasetKind } from '../data/erpNavigation';
import {
  DailySalesPerfRecord,
  DailyStockSnapshot,
  ItemTarget,
  Product,
  Transaction,
} from '../types/retail';
import { idbGet } from '../utils/indexedDb';
import {
  StoredMasterDataset,
  readStoredMasterDataset,
} from '../utils/masterSubmenuStorage';
import { useRetailStore } from './RetailStoreContext';

export type MasterSubmenuCacheKey =
  | 'mst-sales'
  | 'mst-harga'
  | 'mst-stok'
  | 'mst-member'
  | 'mst-social-media'
  | 'mst-event-cs'
  | 'mst-product'
  | 'mst-tag-product'
  | 'mst-kalender'
  | 'mst-monitoring';

export const MASTER_SUBMENU_LABELS: Record<MasterSubmenuCacheKey, string> = {
  'mst-sales': 'Master Sales',
  'mst-harga': 'Master Harga',
  'mst-stok': 'Master Stok',
  'mst-member': 'Master Member',
  'mst-social-media': 'Master Social Media',
  'mst-event-cs': 'Master Event & CS',
  'mst-product': 'Master Product',
  'mst-tag-product': 'Master Tag Product',
  'mst-kalender': 'Master Kalender',
  'mst-monitoring': 'Monitoring Upload',
};

export interface MasterSalesCachedPayload {
  txCount: number;
  explicitPerfCount: number;
  unmappedItemCodes: Array<{ itemCode: string; name: string }>;
}

export interface MasterHargaCachedPayload {
  productCount: number;
  pricedCount: number;
}

export interface MasterStokCachedPayload {
  snapshotCount: number;
}

export interface MasterProductCachedPayload {
  productCount: number;
  itemTargetCount: number;
}

export interface MasterKalenderCachedPayload {
  entryCount: number;
}

export interface MasterMonitoringCachedPayload {
  memberRows: StoredMasterDataset;
  socialRows: StoredMasterDataset;
  eventCsRows: StoredMasterDataset;
  tagProductRows: StoredMasterDataset;
  snapshotCount: number;
  explicitPerfCount: number;
}

export interface MasterSubmenuCacheEntry<T = unknown> {
  status: 'idle' | 'loading' | 'ready';
  isRefreshing: boolean;
  lastFetchedAtISO?: string;
  data?: T;
}

interface MasterCacheContextValue {
  entries: Partial<Record<MasterSubmenuCacheKey, MasterSubmenuCacheEntry>>;
  ensureSubmenuLoaded: (key: MasterSubmenuCacheKey) => void;
  refreshSubmenu: (key: MasterSubmenuCacheKey) => Promise<void>;
  invalidateSubmenu: (key: MasterSubmenuCacheKey) => void;
  updateSubmenuData: <T>(key: MasterSubmenuCacheKey, data: T) => void;
  isAnyMasterLoading: boolean;
  activeLoadingKeys: MasterSubmenuCacheKey[];
  suspenseLoadingCount: number;
  beginSuspenseLoading: () => void;
  endSuspenseLoading: () => void;
}

const MasterCacheContext = createContext<MasterCacheContextValue | null>(null);

function nextTickYield(ms = 0): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

export const MasterCacheProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const {
    products,
    itemTargets,
    transactions,
    dailyStockSnapshots,
    dailyPerfRecords,
    hijriCalendar,
    resolveItemHierarchy,
    pushToast,
  } = useRetailStore();

  const [entries, setEntries] = useState<
    Partial<Record<MasterSubmenuCacheKey, MasterSubmenuCacheEntry>>
  >({});
  const entriesRef = useRef(entries);
  entriesRef.current = entries;

  const inflightRef = useRef<Set<MasterSubmenuCacheKey>>(new Set());
  const [suspenseLoadingCount, setSuspenseLoadingCount] = useState(0);

  // Latest store refs so async on-demand fetchers read current state without re-triggering unrelated submenus
  const storeRef = useRef({
    products,
    itemTargets,
    transactions,
    dailyStockSnapshots,
    dailyPerfRecords,
    hijriCalendar,
    resolveItemHierarchy,
    pushToast,
  });
  storeRef.current = {
    products,
    itemTargets,
    transactions,
    dailyStockSnapshots,
    dailyPerfRecords,
    hijriCalendar,
    resolveItemHierarchy,
    pushToast,
  };

  const beginSuspenseLoading = useCallback(() => {
    setSuspenseLoadingCount((c) => c + 1);
  }, []);

  const endSuspenseLoading = useCallback(() => {
    setSuspenseLoadingCount((c) => Math.max(0, c - 1));
  }, []);

  const computePayloadForSubmenu = useCallback(
    async (key: MasterSubmenuCacheKey): Promise<unknown> => {
      const s = storeRef.current;

      switch (key) {
        case 'mst-sales': {
          // Fetch ONLY sales-related slice from IndexedDB (if store is still empty) + current store
          const txList =
            s.transactions.length > 0
              ? s.transactions
              : (await idbGet<Transaction[]>('transactions')) ?? [];
          const perfList =
            s.dailyPerfRecords.length > 0
              ? s.dailyPerfRecords
              : (await idbGet<DailySalesPerfRecord[]>('dailyPerfRecords')) ?? [];

          const missing = new Map<string, string>();
          const checkedCodes = new Set<string>();
          for (let i = 0; i < txList.length; i++) {
            const tx = txList[i];
            const items = tx.items;
            for (let j = 0; j < items.length; j++) {
              const it = items[j];
              const code = it.itemCode.trim();
              if (!code || checkedCodes.has(code)) continue;
              checkedCodes.add(code);
              const resolved = s.resolveItemHierarchy(code, it.productName, it.unitPrice, it);
              if (!resolved.mapped) {
                missing.set(code, it.productName);
              }
            }
          }

          const payload: MasterSalesCachedPayload = {
            txCount: txList.length,
            explicitPerfCount: perfList.filter((r) => r.source !== 'tx-aggregated').length,
            unmappedItemCodes: Array.from(missing.entries()).map(([itemCode, name]) => ({
              itemCode,
              name,
            })),
          };
          return payload;
        }

        case 'mst-harga': {
          const prodList =
            s.products.length > 0
              ? s.products
              : (await idbGet<Product[]>('products')) ?? [];
          const payload: MasterHargaCachedPayload = {
            productCount: prodList.length,
            pricedCount: prodList.filter((p) => p.sellPrice > 0 || p.costPrice > 0).length,
          };
          return payload;
        }

        case 'mst-stok': {
          const snaps =
            s.dailyStockSnapshots.length > 0
              ? s.dailyStockSnapshots
              : (await idbGet<DailyStockSnapshot[]>('dailyStockSnapshots')) ?? [];
          const payload: MasterStokCachedPayload = {
            snapshotCount: snaps.length,
          };
          return payload;
        }

        case 'mst-product': {
          const prodList =
            s.products.length > 0
              ? s.products
              : (await idbGet<Product[]>('products')) ?? [];
          const tgtList =
            s.itemTargets.length > 0
              ? s.itemTargets
              : (await idbGet<ItemTarget[]>('itemTargets')) ?? [];
          const payload: MasterProductCachedPayload = {
            productCount: prodList.length,
            itemTargetCount: tgtList.length,
          };
          return payload;
        }

        case 'mst-member':
        case 'mst-social-media':
        case 'mst-event-cs':
        case 'mst-tag-product': {
          const kindMap: Record<
            'mst-member' | 'mst-social-media' | 'mst-event-cs' | 'mst-tag-product',
            Exclude<MasterDatasetKind, 'master-harga'>
          > = {
            'mst-member': 'master-member',
            'mst-social-media': 'master-social-media',
            'mst-event-cs': 'master-event-cs',
            'mst-tag-product': 'master-tag-product',
          };
          return readStoredMasterDataset(kindMap[key]);
        }

        case 'mst-kalender': {
          const payload: MasterKalenderCachedPayload = {
            entryCount: s.hijriCalendar.length,
          };
          return payload;
        }

        case 'mst-monitoring': {
          const payload: MasterMonitoringCachedPayload = {
            memberRows: readStoredMasterDataset('master-member'),
            socialRows: readStoredMasterDataset('master-social-media'),
            eventCsRows: readStoredMasterDataset('master-event-cs'),
            tagProductRows: readStoredMasterDataset('master-tag-product'),
            snapshotCount: s.dailyStockSnapshots.length,
            explicitPerfCount: s.dailyPerfRecords.filter((r) => r.source !== 'tx-aggregated')
              .length,
          };
          return payload;
        }
      }
    },
    []
  );

  const runFetch = useCallback(
    async (key: MasterSubmenuCacheKey, isRefresh: boolean) => {
      if (inflightRef.current.has(key)) return;
      inflightRef.current.add(key);

      setEntries((prev) => ({
        ...prev,
        [key]: {
          status: isRefresh && prev[key]?.status === 'ready' ? 'ready' : 'loading',
          isRefreshing: isRefresh,
          lastFetchedAtISO: prev[key]?.lastFetchedAtISO,
          data: prev[key]?.data,
        },
      }));

      try {
        // Yield a single macrotask tick only when refreshing so spinner paints without adding artificial lag
        if (isRefresh) {
          await nextTickYield(0);
        }
        const data = await computePayloadForSubmenu(key);
        const nowISO = new Date().toISOString();

        setEntries((prev) => ({
          ...prev,
          [key]: {
            status: 'ready',
            isRefreshing: false,
            lastFetchedAtISO: nowISO,
            data,
          },
        }));

        if (isRefresh) {
          storeRef.current.pushToast(`${MASTER_SUBMENU_LABELS[key]} berhasil diperbarui`, 'info');
        }
      } finally {
        inflightRef.current.delete(key);
      }
    },
    [computePayloadForSubmenu]
  );

  const ensureSubmenuLoaded = useCallback(
    (key: MasterSubmenuCacheKey) => {
      const existing = entriesRef.current[key];
      if (existing?.status === 'ready' || existing?.status === 'loading') {
        return;
      }
      void runFetch(key, false);
    },
    [runFetch]
  );

  const refreshSubmenu = useCallback(
    async (key: MasterSubmenuCacheKey) => {
      await runFetch(key, true);
    },
    [runFetch]
  );

  const invalidateSubmenu = useCallback((key: MasterSubmenuCacheKey) => {
    setEntries((prev) => {
      if (!prev[key]) return prev;
      const copy = { ...prev };
      delete copy[key];
      return copy;
    });
  }, []);

  const updateSubmenuData = useCallback(<T,>(key: MasterSubmenuCacheKey, data: T) => {
    setEntries((prev) => ({
      ...prev,
      [key]: {
        status: 'ready',
        isRefreshing: false,
        lastFetchedAtISO: new Date().toISOString(),
        data,
      },
    }));
  }, []);

  const activeLoadingKeys = useMemo(() => {
    return (Object.entries(entries) as Array<[MasterSubmenuCacheKey, MasterSubmenuCacheEntry | undefined]>)
      .filter(([, entry]) => entry?.status === 'loading' || entry?.isRefreshing)
      .map(([k]) => k);
  }, [entries]);

  const value = useMemo<MasterCacheContextValue>(
    () => ({
      entries,
      ensureSubmenuLoaded,
      refreshSubmenu,
      invalidateSubmenu,
      updateSubmenuData,
      isAnyMasterLoading: activeLoadingKeys.length > 0,
      activeLoadingKeys,
      suspenseLoadingCount,
      beginSuspenseLoading,
      endSuspenseLoading,
    }),
    [
      entries,
      ensureSubmenuLoaded,
      refreshSubmenu,
      invalidateSubmenu,
      updateSubmenuData,
      activeLoadingKeys,
      suspenseLoadingCount,
      beginSuspenseLoading,
      endSuspenseLoading,
    ]
  );

  return <MasterCacheContext.Provider value={value}>{children}</MasterCacheContext.Provider>;
};

export function useMasterCache(): MasterCacheContextValue {
  const ctx = useContext(MasterCacheContext);
  if (!ctx) throw new Error('useMasterCache must be used within MasterCacheProvider');
  return ctx;
}

export function useMasterSubmenuCache<T = unknown>(key: MasterSubmenuCacheKey | null) {
  const { entries, ensureSubmenuLoaded, refreshSubmenu, invalidateSubmenu, updateSubmenuData } =
    useMasterCache();

  const entry = key ? (entries[key] as MasterSubmenuCacheEntry<T> | undefined) : undefined;

  useEffect(() => {
    if (key && !entry) {
      ensureSubmenuLoaded(key);
    }
  }, [key, entry, ensureSubmenuLoaded]);

  const isInitialLoading = Boolean(key && (!entry || entry.status === 'loading'));
  const isRefreshing = Boolean(entry?.isRefreshing);
  const isReady = Boolean(!key || entry?.status === 'ready');

  const refresh = useCallback(() => {
    if (key) {
      void refreshSubmenu(key);
    }
  }, [key, refreshSubmenu]);

  const invalidate = useCallback(() => {
    if (key) {
      invalidateSubmenu(key);
    }
  }, [key, invalidateSubmenu]);

  const setCachedData = useCallback(
    (nextData: T) => {
      if (key) {
        updateSubmenuData(key, nextData);
      }
    },
    [key, updateSubmenuData]
  );

  return {
    entry,
    data: entry?.data,
    isInitialLoading,
    isRefreshing,
    isReady,
    lastFetchedAtISO: entry?.lastFetchedAtISO,
    refresh,
    invalidate,
    setCachedData,
  };
}
