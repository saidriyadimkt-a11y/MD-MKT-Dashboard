import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  CalendarCheck2,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Clock,
  Download,
  FileSpreadsheet,
  FolderOpen,
  HardDriveDownload,
  RotateCcw,
  Search,
  Trash2,
  UploadCloud,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import {
  MasterMonitoringCachedPayload,
  useMasterSubmenuCache,
} from '../../context/MasterCacheContext';
import { ImportKind, UploadLogEntry } from '../../types/retail';
import { ERP_MODULES } from '../../data/erpNavigation';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import { exportToCSV, formatDateID } from '../../utils/formatters';
import {
  filterBranchesBySelection,
  formatBranchSelectionLabel,
} from '../../utils/branchFilter';
import { StoredMasterDataset } from '../../utils/masterSubmenuStorage';
import {
  MasterWholesalePriceStore,
  hydrateMasterWholesalePrices,
  readMasterWholesalePricesSync,
} from '../../utils/wholesalePricing';
import { BackupDataPanel, RestoreBackupPanel } from './MonitoringBackupPanels';
import { AutoBackupSettingsPanel } from './AutoBackupSettingsPanel';
import { TablePagination } from '../common/TablePagination';
import { MasterSkeletonLoader } from '../common/MasterSkeletonLoader';
import { MasterRefreshButton } from '../common/MasterRefreshButton';
import { WorkspaceFilterBar } from '../common/WorkspaceFilterBar';
import {
  EXCEL_EMPTY_TOKEN,
  ExcelHeaderFilter,
  ExcelSortState,
  FREEZE_TD_LEFT_EDGE,
  FREEZE_TD_RIGHT,
  FREEZE_TH_BASE,
  FREEZE_TH_CORNER_LEFT,
  FREEZE_TH_CORNER_RIGHT,
  FreezeTableContainer,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';

type MonitoringSubTab = 'monitoring' | 'backup' | 'autobackup' | 'restore';
type MonitoringGroupId =
  | 'data-import'
  | 'catalog-stock-price'
  | 'customer-channel-schedule';
type StatusFilter = 'all' | 'uploaded' | 'missing';

interface MonitoringColumnDef {
  id: string;
  label: string;
  shortLabel: string;
  unitLabel: string;
  importKinds: ImportKind[];
  /** Node ID under Master module for direct upload navigation */
  nodeId?: string;
  /** Specific ImportKind shortcut for MasterView import screen */
  uploadImportKind?: ImportKind;
}

interface ColumnCoverageMap {
  counts: Map<string, number>;
  stores: Map<string, Set<string>>;
  files: Map<string, UploadLogEntry[]>;
}

interface CellStatus {
  uploaded: boolean;
  rowCount: number;
  storeNames: string[];
  files: UploadLogEntry[];
}

interface DateStatusRow {
  dateISO: string;
  dayNumber: string;
  dayName: string;
  cells: Record<string, CellStatus>;
  relatedFiles: UploadLogEntry[];
}

interface MonthGroup {
  monthKey: string; // YYYY-MM
  year: string;
  monthIndex: number; // 1..12
  monthLabel: string;
  totalDays: number;
  colUploadedDays: Record<string, number>;
  dates: DateStatusRow[];
  relatedFilesCount: number;
}

interface YearGroup {
  year: string;
  totalDays: number;
  colUploadedDays: Record<string, number>;
  months: MonthGroup[];
}

const MONITORING_GROUPS: ReadonlyArray<{
  id: MonitoringGroupId;
  label: string;
  sidebarSection: string;
}> = [
  {
    id: 'data-import',
    label: 'Data Import & Monitoring',
    sidebarSection: 'Data Import & Monitoring',
  },
  {
    id: 'catalog-stock-price',
    label: 'Catalog, Stock & Price',
    sidebarSection: 'Catalog, Stock & Price',
  },
  {
    id: 'customer-channel-schedule',
    label: 'Customer, Channel & Schedule',
    sidebarSection: 'Customer, Channel & Schedule',
  },
];

const KNOWN_MASTER_NODE_IDS = new Set<string>([
  'mst-monitoring',
  'mst-sales',
  'mst-product',
  'mst-tag-product',
  'mst-harga',
  'mst-stok',
  'mst-member',
  'mst-social-media',
  'mst-event-cs',
  'mst-kalender',
]);

const BASE_GROUP_COLUMNS: Record<MonitoringGroupId, MonitoringColumnDef[]> = {
  'data-import': [
    {
      id: 'sales-invoice',
      label: '1. Import Transaksi Sales',
      shortLabel: 'Sales Invoice',
      unitLabel: 'invoice',
      importKinds: ['customer-invoices'],
      uploadImportKind: 'customer-invoices',
      nodeId: 'mst-sales',
    },
    {
      id: 'sales-spd',
      label: '2. Import SPD, STD & APC',
      shortLabel: 'SPD, STD & APC',
      unitLabel: 'baris',
      importKinds: ['daily-sales-perf'],
      uploadImportKind: 'daily-sales-perf',
      nodeId: 'mst-sales',
    },
  ],
  'catalog-stock-price': [
    {
      id: 'cat-product',
      label: 'Product',
      shortLabel: 'Product',
      unitLabel: 'SKU',
      importKinds: ['master-product', 'targets'],
      nodeId: 'mst-product',
    },
    {
      id: 'cat-tag-product',
      label: 'Tag Product',
      shortLabel: 'Tag Product',
      unitLabel: 'tag',
      importKinds: ['master-tag-product'],
      nodeId: 'mst-tag-product',
    },
    {
      id: 'cat-pricing-hpp',
      label: 'Pricing · HPP',
      shortLabel: 'HPP',
      unitLabel: 'SKU',
      importKinds: ['master-harga'],
      nodeId: 'mst-harga',
    },
    {
      id: 'cat-pricing-retail',
      label: 'Pricing · H.Jual Retail',
      shortLabel: 'H.Jual Retail',
      unitLabel: 'SKU',
      importKinds: ['master-harga'],
      nodeId: 'mst-harga',
    },
    {
      id: 'cat-pricing-grosir',
      label: 'Pricing · H.Jual Grosir',
      shortLabel: 'H.Jual Grosir',
      unitLabel: 'SKU',
      importKinds: ['master-harga'],
      nodeId: 'mst-harga',
    },
    {
      id: 'cat-stock',
      label: 'Stock (Stok Harian)',
      shortLabel: 'Stok Harian',
      unitLabel: 'snapshot',
      importKinds: ['daily-stock', 'oos-report'],
      uploadImportKind: 'daily-stock',
      nodeId: 'mst-stok',
    },
  ],
  'customer-channel-schedule': [
    {
      id: 'ccs-member',
      label: 'Member',
      shortLabel: 'Member',
      unitLabel: 'baris',
      importKinds: ['master-member'],
      nodeId: 'mst-member',
    },
    {
      id: 'ccs-social',
      label: 'Social Media',
      shortLabel: 'Social Media',
      unitLabel: 'baris',
      importKinds: ['master-social-media'],
      nodeId: 'mst-social-media',
    },
    {
      id: 'ccs-event-cs',
      label: 'Event & CS',
      shortLabel: 'Event & CS',
      unitLabel: 'baris',
      importKinds: ['master-event-cs'],
      nodeId: 'mst-event-cs',
    },
    {
      id: 'ccs-calendar',
      label: 'Calendar',
      shortLabel: 'Calendar',
      unitLabel: 'entri',
      importKinds: [],
      nodeId: 'mst-kalender',
    },
  ],
};

const LOOSE_MONTH_MAP: Record<string, string> = {
  jan: '01',
  januari: '01',
  january: '01',
  feb: '02',
  februari: '02',
  february: '02',
  mar: '03',
  maret: '03',
  march: '03',
  apr: '04',
  april: '04',
  mei: '05',
  may: '05',
  jun: '06',
  juni: '06',
  june: '06',
  jul: '07',
  juli: '07',
  july: '07',
  agt: '08',
  agu: '08',
  aug: '08',
  agustus: '08',
  august: '08',
  sep: '09',
  sept: '09',
  september: '09',
  okt: '10',
  oct: '10',
  oktober: '10',
  october: '10',
  nov: '11',
  november: '11',
  des: '12',
  dec: '12',
  desember: '12',
  december: '12',
};

const DATASET_DATE_HEADER_RE = /(tgl|tanggal|date|periode|period|join|created|updated|waktu)/i;
const DATASET_STORE_HEADER_RE = /(toko|cabang|site|outlet|branch|store|lokasi)/i;

function parseLooseDateToISO(raw: unknown): string | null {
  if (raw === null || raw === undefined) return null;
  const s = String(raw).trim();
  if (!s) return null;

  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]);
    let y = Number(dmy[3]);
    if (y < 100) y += 2000;
    if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  const textDate = s.match(/^(\d{1,2})[-\s/]+([a-zA-Z]{3,9})[-\s/]+(\d{2,4})/);
  if (textDate) {
    const d = Number(textDate[1]);
    const mStr = LOOSE_MONTH_MAP[textDate[2].toLowerCase()];
    let y = Number(textDate[3]);
    if (y < 100) y += 2000;
    if (mStr && y >= 2000 && y <= 2100 && d >= 1 && d <= 31) {
      return `${y}-${mStr}-${String(d).padStart(2, '0')}`;
    }
  }

  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Math.floor(Number(s));
    if (serial >= 36526 && serial <= 73050) {
      const dt = new Date((serial - 25569) * 86400 * 1000);
      if (!Number.isNaN(dt.getTime())) {
        return dt.toISOString().slice(0, 10);
      }
    }
  }

  return null;
}

const IMPORT_KIND_LABELS: Record<ImportKind, string> = {
  'customer-invoices': 'Sales Invoice',
  'daily-sales-perf': 'SPD, STD & APC',
  'daily-stock': 'Stok Harian',
  'oos-report': 'Report OOS (Stok 0)',
  'master-product': 'Master Produk',
  targets: 'Target Item & SPD',
  'master-harga': 'Master Harga',
  'master-member': 'Master Member',
  'master-social-media': 'Master Social Media',
  'master-event-cs': 'Master Event & CS',
  'master-tag-product': 'Master Tag Product',
};

const MONTHS_FULL_ID = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

const DAYS_FULL_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

function getDaysInMonth(year: number, month1To12: number): number {
  return new Date(Date.UTC(year, month1To12, 0)).getUTCDate();
}

function getDayNameID(dateISO: string): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return '-';
  const dt = new Date(Date.UTC(y, m - 1, d));
  return DAYS_FULL_ID[dt.getUTCDay()] ?? '-';
}

function formatDateTimeID(iso: string): string {
  const dt = new Date(iso);
  if (Number.isNaN(dt.getTime())) return iso;
  const datePart = formatDateID(dt.toISOString().slice(0, 10));
  const hh = String(dt.getHours()).padStart(2, '0');
  const mm = String(dt.getMinutes()).padStart(2, '0');
  return `${datePart} · ${hh}:${mm}`;
}

export const MonitoringUploadView: React.FC = () => {
  const {
    products,
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    hijriCalendar,
    uploadLogs,
    accessibleBranches,
    filters,
    dateBounds,
    currentUser,
    openModule,
    navigateToMasterImport,
    deleteUploadLog,
    ensureFullProductDailyPrices,
  } = useRetailStore();

  const canImport = currentUser?.permissions.canImport ?? false;
  const canExport = currentUser?.permissions.canExport ?? false;
  const canClearData = currentUser?.permissions.canClearData ?? false;

  const {
    data: cachedMonitoring,
    isInitialLoading,
    isRefreshing,
    lastFetchedAtISO,
    refresh,
  } = useMasterSubmenuCache<MasterMonitoringCachedPayload>('mst-monitoring');

  const [activeSubTab, setActiveSubTab] = useState<MonitoringSubTab>('monitoring');
  const [activeGroup, setActiveGroup] = useState<MonitoringGroupId>('data-import');
  const [yearFilter, setYearFilter] = useState<string>('all');
  const [kindFilter, setKindFilter] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [fileListKindFilter, setFileListKindFilter] = useState<string[]>([]);
  const [hierColFilters, setHierColFilters] = useState<Record<string, string[]>>({});
  const [hierSort, setHierSort] = useState<ExcelSortState>(null);
  const [logColFilters, setLogColFilters] = useState<Record<string, string[]>>({});
  const [logSort, setLogSort] = useState<ExcelSortState>(null);
  const [wholesaleStore, setWholesaleStore] = useState<MasterWholesalePriceStore>(() =>
    readMasterWholesalePricesSync()
  );

  useEffect(() => {
    if (activeGroup !== 'catalog-stock-price') return;
    void ensureFullProductDailyPrices();
    void hydrateMasterWholesalePrices().then((latest) => {
      if (latest) setWholesaleStore(latest);
    });
  }, [activeGroup, ensureFullProductDailyPrices]);

  const [expandedYears, setExpandedYears] = useState<Record<string, boolean>>({});
  const [expandedMonths, setExpandedMonths] = useState<Record<string, boolean>>({});
  const LOG_PAGE_SIZE = 50;
  const [logPage, setLogPage] = useState<number>(1);

  const emptyStoredDs = useMemo<StoredMasterDataset>(
    () => ({ headers: [], rows: [], updatedAtISO: '' }),
    []
  );

  // Dynamically derive columns per group synced with Master sidebar navigation
  const groupColumnsMap = useMemo<Record<MonitoringGroupId, MonitoringColumnDef[]>>(() => {
    const masterNodes = ERP_MODULES.find((m) => m.id === 'master')?.nodes ?? [];
    const map: Record<MonitoringGroupId, MonitoringColumnDef[]> = {
      'data-import': [...BASE_GROUP_COLUMNS['data-import']],
      'catalog-stock-price': [...BASE_GROUP_COLUMNS['catalog-stock-price']],
      'customer-channel-schedule': [...BASE_GROUP_COLUMNS['customer-channel-schedule']],
    };
    for (const grp of MONITORING_GROUPS) {
      const extras = masterNodes.filter(
        (n) => n.section === grp.sidebarSection && !KNOWN_MASTER_NODE_IDS.has(n.id)
      );
      extras.forEach((n) => {
        map[grp.id].push({
          id: `sidebar-${n.id}`,
          label: n.label,
          shortLabel: n.label,
          unitLabel: 'baris',
          importKinds: n.importKind ? [n.importKind] : [],
          nodeId: n.id,
          uploadImportKind: n.importKind,
        });
      });
    }
    return map;
  }, []);

  const activeColumns = useMemo<MonitoringColumnDef[]>(
    () => groupColumnsMap[activeGroup] ?? [],
    [groupColumnsMap, activeGroup]
  );

  const visibleColumns = useMemo<MonitoringColumnDef[]>(
    () =>
      kindFilter === 'all'
        ? activeColumns
        : activeColumns.filter((c) => c.id === kindFilter),
    [activeColumns, kindFilter]
  );

  const handleSelectGroup = (nextGroup: MonitoringGroupId) => {
    setActiveGroup(nextGroup);
    setKindFilter('all');
    setHierColFilters({});
    setHierSort(null);
  };

  // Determine active branch scope (respecting TopBar branch selection & RBAC accessible branches)
  const scopedBranchIds = useMemo(() => {
    const matched = filterBranchesBySelection(accessibleBranches, filters.selectedBranchId);
    return new Set(
      (matched.length > 0 ? matched : accessibleBranches).map((b) => b.id)
    );
  }, [accessibleBranches, filters.selectedBranchId]);

  const activeBranchScopeLabel = useMemo(() => {
    const allLabel =
      accessibleBranches.length === 1
        ? accessibleBranches[0].name
        : `Semua Toko (${accessibleBranches.length})`;
    return formatBranchSelectionLabel(accessibleBranches, filters.selectedBranchId, {
      allLabel,
      maxNames: 4,
    });
  }, [accessibleBranches, filters.selectedBranchId]);

  const branchNameById = useMemo(() => {
    const map = new Map<string, string>();
    accessibleBranches.forEach((b) => map.set(b.id, b.name));
    return map;
  }, [accessibleBranches]);

  const scopedBranchNameByKey = useMemo(() => {
    const map = new Map<string, string>();
    accessibleBranches.forEach((b) => {
      if (!scopedBranchIds.has(b.id)) return;
      const nameKey = b.name.trim().toLowerCase();
      if (nameKey) map.set(nameKey, b.name);
      const codeKey = (b.code || '').trim().toLowerCase();
      if (codeKey) map.set(codeKey, b.name);
      map.set(b.id.trim().toLowerCase(), b.name);
    });
    return map;
  }, [accessibleBranches, scopedBranchIds]);

  // Build row counts and uploaded store lists per (DailyUploadKind, dateISO) from live data stores
  const liveCountMaps = useMemo(() => {
    const invoiceCounts = new Map<string, number>();
    const invoiceStores = new Map<string, Set<string>>();
    const perfCounts = new Map<string, number>();
    const perfStores = new Map<string, Set<string>>();
    const stockCounts = new Map<string, number>();
    const stockStores = new Map<string, Set<string>>();
    const anyPerfStoresByDate = new Map<string, Set<string>>();

    const addStore = (target: Map<string, Set<string>>, dateISO: string, label: string) => {
      const clean = label.trim();
      if (!clean) return;
      let set = target.get(dateISO);
      if (!set) {
        set = new Set<string>();
        target.set(dateISO, set);
      }
      set.add(clean);
    };

    transactions.forEach((tx) => {
      if (!scopedBranchIds.has(tx.branchId) || !tx.dateISO) return;
      if (tx.totalAmount <= 0 && tx.totalDpp <= 0) return;
      invoiceCounts.set(tx.dateISO, (invoiceCounts.get(tx.dateISO) ?? 0) + 1);
      addStore(invoiceStores, tx.dateISO, branchNameById.get(tx.branchId) ?? tx.branchId);
    });

    dailyPerfRecords.forEach((rec) => {
      if (!scopedBranchIds.has(rec.branchId) || !rec.dateISO) return;
      const storeLabel = branchNameById.get(rec.branchId) ?? rec.siteName ?? rec.branchId;
      if (rec.source === 'tx-aggregated') {
        if (rec.spdActual <= 0 && !(rec.netSalesDpp && rec.netSalesDpp > 0) && rec.stdActual <= 0) {
          return;
        }
        addStore(anyPerfStoresByDate, rec.dateISO, storeLabel);
        // Populate Sales Invoice store coverage even for older dates outside browser's partial transaction window
        addStore(invoiceStores, rec.dateISO, storeLabel);
        if (!invoiceCounts.has(rec.dateISO)) {
          invoiceCounts.set(rec.dateISO, Math.max(1, Math.round(rec.stdActual || 1)));
        }
        return;
      }
      if (rec.spdActual <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) return;
      addStore(anyPerfStoresByDate, rec.dateISO, storeLabel);
      perfCounts.set(rec.dateISO, (perfCounts.get(rec.dateISO) ?? 0) + 1);
      addStore(perfStores, rec.dateISO, storeLabel);
    });

    // Also recognize dates explicitly uploaded via SPD/STD/APC files even when merged with Sales Invoice
    // (syncTxAggregatedDailyPerf normalizes overlapping rows to 'tx-aggregated' to preserve DPP accuracy)
    uploadLogs.forEach((log) => {
      if (log.importKind !== 'daily-sales-perf') return;
      if (!Array.isArray(log.coveredDates) || log.coveredDates.length === 0) return;
      const matchedLogStores: string[] = [];
      const seenLogStores = new Set<string>();
      (log.branchLabels ?? []).forEach((lbl) => {
        const canonical = scopedBranchNameByKey.get(String(lbl || '').trim().toLowerCase());
        if (canonical && !seenLogStores.has(canonical)) {
          seenLogStores.add(canonical);
          matchedLogStores.push(canonical);
        }
      });
      // If log had branch labels (e.g. specific store upload) and NONE match active branch scope, skip
      const hasAnyBranchLabels = (log.branchLabels?.length ?? 0) > 0;
      if (hasAnyBranchLabels && matchedLogStores.length === 0) return;

      log.coveredDates.forEach((dateISO) => {
        if (!dateISO || !/^\d{4}-\d{2}-\d{2}$/.test(dateISO)) return;
        const activeOnDate = anyPerfStoresByDate.get(dateISO);
        const storesToCredit =
          matchedLogStores.length > 0
            ? activeOnDate && activeOnDate.size > 0
              ? matchedLogStores.filter((s) => activeOnDate.has(s))
              : matchedLogStores
            : activeOnDate
              ? Array.from(activeOnDate)
              : [];
        const finalStores =
          storesToCredit.length > 0
            ? storesToCredit
            : matchedLogStores;
        if (finalStores.length === 0 && hasAnyBranchLabels) return;
        finalStores.forEach((s) => addStore(perfStores, dateISO, s));
        const currentCnt = perfCounts.get(dateISO) ?? 0;
        const creditedCnt = Math.max(1, finalStores.length);
        if (creditedCnt > currentCnt) {
          perfCounts.set(dateISO, creditedCnt);
        }
      });
    });

    dailyStockSnapshots.forEach((snap) => {
      if (!scopedBranchIds.has(snap.branchId) || !snap.dateISO) return;
      stockCounts.set(snap.dateISO, (stockCounts.get(snap.dateISO) ?? 0) + 1);
      addStore(stockStores, snap.dateISO, branchNameById.get(snap.branchId) ?? snap.branchId);
    });

    return { invoiceCounts, invoiceStores, perfCounts, perfStores, stockCounts, stockStores };
  }, [
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    uploadLogs,
    scopedBranchIds,
    branchNameById,
    scopedBranchNameByKey,
  ]);

  // Build per-column daily coverage maps for the active Group
  const activeGroupCoverage = useMemo<Record<string, ColumnCoverageMap>>(() => {
    const createEmpty = (): ColumnCoverageMap => ({
      counts: new Map<string, number>(),
      stores: new Map<string, Set<string>>(),
      files: new Map<string, UploadLogEntry[]>(),
    });

    const addStoreToMap = (
      target: Map<string, Set<string>>,
      dateISO: string,
      rawStore: string
    ) => {
      const clean = rawStore.trim();
      if (!clean) return;
      const canonical = scopedBranchNameByKey.get(clean.toLowerCase()) ?? clean;
      let set = target.get(dateISO);
      if (!set) {
        set = new Set<string>();
        target.set(dateISO, set);
      }
      set.add(canonical);
    };

    const addFileToMap = (
      target: Map<string, UploadLogEntry[]>,
      dateISO: string,
      log: UploadLogEntry
    ) => {
      const existing = target.get(dateISO);
      if (existing) {
        if (!existing.some((x) => x.id === log.id)) existing.push(log);
      } else {
        target.set(dateISO, [log]);
      }
    };

    const populateFromLogs = (
      cov: ColumnCoverageMap,
      kinds: ImportKind[],
      opts?: { summaryFilter?: (log: UploadLogEntry) => boolean; fallbackUploadDate?: boolean }
    ) => {
      if (kinds.length === 0) return;
      uploadLogs.forEach((log) => {
        if (!kinds.includes(log.importKind)) return;
        if (opts?.summaryFilter && !opts.summaryFilter(log)) return;
        const dates =
          log.coveredDates && log.coveredDates.length > 0
            ? log.coveredDates
            : opts?.fallbackUploadDate !== false && log.uploadedAtISO
              ? [log.uploadedAtISO.slice(0, 10)]
              : [];

        const matchedLogStores: string[] = [];
        (log.branchLabels ?? []).forEach((lbl) => {
          const canonical = scopedBranchNameByKey.get(String(lbl || '').trim().toLowerCase());
          if (canonical) matchedLogStores.push(canonical);
        });
        const hasAnyBranchLabels = (log.branchLabels?.length ?? 0) > 0;
        if (hasAnyBranchLabels && matchedLogStores.length === 0) return;

        dates.forEach((dateISO) => {
          if (!dateISO || !/^\d{4}-\d{2}-\d{2}$/.test(dateISO)) return;
          addFileToMap(cov.files, dateISO, log);
          matchedLogStores.forEach((s) => addStoreToMap(cov.stores, dateISO, s));
          const prev = cov.counts.get(dateISO) ?? 0;
          if (prev === 0) {
            cov.counts.set(dateISO, Math.max(1, log.rowCount || 1));
          }
        });
      });
    };

    const populateFromStoredDataset = (cov: ColumnCoverageMap, ds: StoredMasterDataset) => {
      if (!ds || ds.rows.length === 0) return;
      const dateHeaders = ds.headers.filter((h) => DATASET_DATE_HEADER_RE.test(h));
      const storeHeaders = ds.headers.filter((h) => DATASET_STORE_HEADER_RE.test(h));
      let datedRowsFound = 0;

      if (dateHeaders.length > 0) {
        for (let i = 0; i < ds.rows.length; i++) {
          const row = ds.rows[i];
          let iso: string | null = null;
          for (let j = 0; j < dateHeaders.length; j++) {
            iso = parseLooseDateToISO(row[dateHeaders[j]]);
            if (iso) break;
          }
          if (!iso) continue;
          datedRowsFound += 1;
          cov.counts.set(iso, (cov.counts.get(iso) ?? 0) + 1);
          if (storeHeaders.length > 0) {
            for (let s = 0; s < storeHeaders.length; s++) {
              const sv = String(row[storeHeaders[s]] ?? '').trim();
              if (sv) {
                addStoreToMap(cov.stores, iso, sv);
                break;
              }
            }
          }
        }
      }

      if (datedRowsFound === 0 && ds.updatedAtISO && /^\d{4}-\d{2}-\d{2}/.test(ds.updatedAtISO)) {
        const updISO = ds.updatedAtISO.slice(0, 10);
        if ((cov.counts.get(updISO) ?? 0) === 0) {
          cov.counts.set(updISO, ds.rows.length);
        }
      }
    };

    const result: Record<string, ColumnCoverageMap> = {};

    activeColumns.forEach((col) => {
      const cov = createEmpty();

      if (col.id === 'sales-invoice') {
        liveCountMaps.invoiceCounts.forEach((cnt, dt) => cov.counts.set(dt, cnt));
        liveCountMaps.invoiceStores.forEach((st, dt) => cov.stores.set(dt, new Set(st)));
        uploadLogs.forEach((log) => {
          if (log.importKind !== 'customer-invoices') return;
          log.coveredDates.forEach((dt) => {
            if (cov.counts.has(dt)) addFileToMap(cov.files, dt, log);
          });
        });
      } else if (col.id === 'sales-spd') {
        liveCountMaps.perfCounts.forEach((cnt, dt) => cov.counts.set(dt, cnt));
        liveCountMaps.perfStores.forEach((st, dt) => cov.stores.set(dt, new Set(st)));
        uploadLogs.forEach((log) => {
          if (log.importKind !== 'daily-sales-perf') return;
          log.coveredDates.forEach((dt) => {
            if (cov.counts.has(dt)) addFileToMap(cov.files, dt, log);
          });
        });
      } else if (col.id === 'cat-stock') {
        liveCountMaps.stockCounts.forEach((cnt, dt) => cov.counts.set(dt, cnt));
        liveCountMaps.stockStores.forEach((st, dt) => cov.stores.set(dt, new Set(st)));
        uploadLogs.forEach((log) => {
          if (log.importKind !== 'daily-stock' && log.importKind !== 'oos-report') return;
          log.coveredDates.forEach((dt) => {
            if (cov.counts.has(dt)) addFileToMap(cov.files, dt, log);
          });
        });
      } else if (col.id === 'cat-product') {
        populateFromLogs(cov, ['master-product', 'targets'], { fallbackUploadDate: true });
      } else if (col.id === 'cat-tag-product') {
        populateFromStoredDataset(cov, cachedMonitoring?.tagProductRows ?? emptyStoredDs);
        populateFromLogs(cov, ['master-tag-product'], { fallbackUploadDate: true });
      } else if (col.id === 'cat-pricing-hpp') {
        products.forEach((p) => {
          if (!p.dailyCostByDate) return;
          Object.entries(p.dailyCostByDate).forEach(([dt, val]) => {
            if (val > 0 && /^\d{4}-\d{2}-\d{2}$/.test(dt)) {
              cov.counts.set(dt, (cov.counts.get(dt) ?? 0) + 1);
            }
          });
        });
        populateFromLogs(cov, ['master-harga'], {
          fallbackUploadDate: true,
          summaryFilter: (l) => {
            const txt = `${l.fileName} ${l.summaryText ?? ''}`.toLowerCase();
            return !txt.includes('grosir') || txt.includes('hpp');
          },
        });
      } else if (col.id === 'cat-pricing-retail') {
        products.forEach((p) => {
          if (!p.dailySellPriceByDate) return;
          Object.entries(p.dailySellPriceByDate).forEach(([dt, val]) => {
            if (val > 0 && /^\d{4}-\d{2}-\d{2}$/.test(dt)) {
              cov.counts.set(dt, (cov.counts.get(dt) ?? 0) + 1);
            }
          });
        });
        populateFromLogs(cov, ['master-harga'], {
          fallbackUploadDate: true,
          summaryFilter: (l) => {
            const txt = `${l.fileName} ${l.summaryText ?? ''}`.toLowerCase();
            return !txt.includes('grosir') && !txt.includes('hpp only');
          },
        });
      } else if (col.id === 'cat-pricing-grosir') {
        (wholesaleStore.items ?? []).forEach((item) => {
          const map = item.dailyWholesalePriceByDate;
          if (map) {
            Object.entries(map).forEach(([dt, val]) => {
              if (val > 0 && /^\d{4}-\d{2}-\d{2}$/.test(dt)) {
                cov.counts.set(dt, (cov.counts.get(dt) ?? 0) + 1);
              }
            });
          } else if (item.wholesalePrice > 0 && item.updatedAtISO) {
            const dt = item.updatedAtISO.slice(0, 10);
            if (/^\d{4}-\d{2}-\d{2}$/.test(dt)) {
              cov.counts.set(dt, (cov.counts.get(dt) ?? 0) + 1);
            }
          }
        });
        populateFromLogs(cov, ['master-harga'], {
          fallbackUploadDate: true,
          summaryFilter: (l) =>
            `${l.fileName} ${l.summaryText ?? ''}`.toLowerCase().includes('grosir'),
        });
      } else if (col.id === 'ccs-member') {
        populateFromStoredDataset(cov, cachedMonitoring?.memberRows ?? emptyStoredDs);
        populateFromLogs(cov, ['master-member'], { fallbackUploadDate: true });
      } else if (col.id === 'ccs-social') {
        populateFromStoredDataset(cov, cachedMonitoring?.socialRows ?? emptyStoredDs);
        populateFromLogs(cov, ['master-social-media'], { fallbackUploadDate: true });
      } else if (col.id === 'ccs-event-cs') {
        populateFromStoredDataset(cov, cachedMonitoring?.eventCsRows ?? emptyStoredDs);
        populateFromLogs(cov, ['master-event-cs'], { fallbackUploadDate: true });
      } else if (col.id === 'ccs-calendar') {
        hijriCalendar.forEach((entry) => {
          if (entry.masehiISO && /^\d{4}-\d{2}-\d{2}$/.test(entry.masehiISO)) {
            cov.counts.set(entry.masehiISO, 1);
          }
        });
      } else {
        populateFromLogs(cov, col.importKinds, { fallbackUploadDate: true });
      }

      result[col.id] = cov;
    });

    return result;
  }, [
    activeColumns,
    liveCountMaps,
    uploadLogs,
    products,
    wholesaleStore,
    cachedMonitoring,
    emptyStoredDs,
    hijriCalendar,
    scopedBranchNameByKey,
  ]);

  // Collect all active YYYY-MM month keys to monitor (preserving core KPI range + active group dates)
  const coreMonthKeys = useMemo(() => {
    const monthSet = new Set<string>();
    const addDate = (iso?: string) => {
      if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
        monthSet.add(iso.slice(0, 7));
      }
    };

    liveCountMaps.invoiceCounts.forEach((_, d) => addDate(d));
    liveCountMaps.perfCounts.forEach((_, d) => addDate(d));
    liveCountMaps.stockCounts.forEach((_, d) => addDate(d));
    uploadLogs.forEach((log) => {
      log.coveredDates.forEach((d) => addDate(d));
      if (log.uploadedAtISO) addDate(log.uploadedAtISO.slice(0, 10));
    });

    addDate(dateBounds.startISO);
    addDate(dateBounds.endISO);
    addDate(REFERENCE_TODAY_ISO);

    return Array.from(monthSet).sort((a, b) => b.localeCompare(a));
  }, [liveCountMaps, uploadLogs, dateBounds]);

  const allMonthKeys = useMemo(() => {
    const monthSet = new Set<string>(coreMonthKeys);
    Object.values(activeGroupCoverage).forEach((cov) => {
      cov.counts.forEach((_, d) => {
        if (/^\d{4}-\d{2}-\d{2}$/.test(d)) monthSet.add(d.slice(0, 7));
      });
    });
    return Array.from(monthSet).sort((a, b) => b.localeCompare(a));
  }, [coreMonthKeys, activeGroupCoverage]);

  // Build complete Year -> Month -> Date hierarchy dynamically for the active Group
  const fullHierarchy = useMemo<YearGroup[]>(() => {
    const yearMap = new Map<string, MonthGroup[]>();

    allMonthKeys.forEach((monthKey) => {
      const [yearStr, monthStr] = monthKey.split('-');
      const yearNum = Number(yearStr);
      const monthNum = Number(monthStr);
      if (!yearNum || !monthNum) return;

      const totalDays = getDaysInMonth(yearNum, monthNum);
      const dates: DateStatusRow[] = [];
      const colUploadedDays: Record<string, number> = {};
      activeColumns.forEach((c) => {
        colUploadedDays[c.id] = 0;
      });
      const monthFileIds = new Set<string>();

      for (let d = 1; d <= totalDays; d++) {
        const dayStr = String(d).padStart(2, '0');
        const dateISO = `${monthKey}-${dayStr}`;

        const cells: Record<string, CellStatus> = {};
        const fileMap = new Map<string, UploadLogEntry>();

        activeColumns.forEach((col) => {
          const cov = activeGroupCoverage[col.id];
          const rowCount = cov?.counts.get(dateISO) ?? 0;
          const files = cov?.files.get(dateISO) ?? [];
          const uploaded = rowCount > 0;
          if (uploaded) {
            colUploadedDays[col.id] = (colUploadedDays[col.id] ?? 0) + 1;
            files.forEach((f) => {
              fileMap.set(f.id, f);
              monthFileIds.add(f.id);
            });
          }
          const storeNames = Array.from(cov?.stores.get(dateISO) ?? []).sort((a, b) =>
            a.localeCompare(b, 'id')
          );
          cells[col.id] = {
            uploaded,
            rowCount,
            storeNames,
            files,
          };
        });

        dates.push({
          dateISO,
          dayNumber: dayStr,
          dayName: getDayNameID(dateISO),
          cells,
          relatedFiles: Array.from(fileMap.values()),
        });
      }

      const monthGroup: MonthGroup = {
        monthKey,
        year: yearStr,
        monthIndex: monthNum,
        monthLabel: `${MONTHS_FULL_ID[monthNum - 1] ?? monthStr} ${yearStr}`,
        totalDays,
        colUploadedDays,
        dates,
        relatedFilesCount: monthFileIds.size,
      };

      const existing = yearMap.get(yearStr);
      if (existing) {
        existing.push(monthGroup);
      } else {
        yearMap.set(yearStr, [monthGroup]);
      }
    });

    return Array.from(yearMap.entries())
      .sort((a, b) => b[0].localeCompare(a[0]))
      .map(([year, months]) => {
        const colUploadedDays: Record<string, number> = {};
        activeColumns.forEach((c) => {
          colUploadedDays[c.id] = months.reduce(
            (s, m) => s + (m.colUploadedDays[c.id] ?? 0),
            0
          );
        });
        return {
          year,
          totalDays: months.reduce((s, m) => s + m.totalDays, 0),
          colUploadedDays,
          months: months.sort((a, b) => b.monthIndex - a.monthIndex),
        };
      });
  }, [allMonthKeys, activeColumns, activeGroupCoverage]);

  const availableYears = useMemo(() => fullHierarchy.map((y) => y.year), [fullHierarchy]);

  // Initialize default expansion on first load (latest year + latest month)
  useEffect(() => {
    if (fullHierarchy.length === 0) return;
    setExpandedYears((prev) => {
      if (Object.keys(prev).length > 0) return prev;
      return { [fullHierarchy[0].year]: true };
    });
    const firstMonth = fullHierarchy[0]?.months[0];
    if (firstMonth) {
      setExpandedMonths((prev) => {
        if (Object.keys(prev).length > 0) return prev;
        return { [firstMonth.monthKey]: true };
      });
    }
  }, [fullHierarchy]);

  // Apply interactive Year, File Type, Status, Search, and Excel header filters/sort to the hierarchy
  const baseHierarchy = useMemo<YearGroup[]>(() => {
    const q = searchTerm.trim().toLowerCase();

    const matchesStatusForKind = (row: DateStatusRow): boolean => {
      if (statusFilter === 'all') return true;
      const checkCols = visibleColumns.length > 0 ? visibleColumns : activeColumns;
      const statuses = checkCols.map((c) => Boolean(row.cells[c.id]?.uploaded));
      if (statusFilter === 'uploaded') return statuses.some(Boolean);
      return statuses.some((s) => !s);
    };

    return fullHierarchy
      .filter((yg) => yearFilter === 'all' || yg.year === yearFilter)
      .map((yg) => {
        const filteredMonths = yg.months
          .map((mg) => {
            const monthTextMatch =
              q.length > 0 &&
              (mg.monthLabel.toLowerCase().includes(q) || mg.monthKey.includes(q));

            const filteredDates = mg.dates.filter((row) => {
              if (!matchesStatusForKind(row)) return false;
              if (!q || monthTextMatch) return true;
              const formattedID = formatDateID(row.dateISO).toLowerCase();
              const ddmmyyyy = `${row.dateISO.slice(8, 10)}/${row.dateISO.slice(5, 7)}/${row.dateISO.slice(0, 4)}`;
              const fileMatch = row.relatedFiles.some((f) =>
                f.fileName.toLowerCase().includes(q)
              );
              return (
                row.dateISO.includes(q) ||
                formattedID.includes(q) ||
                ddmmyyyy.includes(q) ||
                row.dayName.toLowerCase().includes(q) ||
                fileMatch
              );
            });

            if (filteredDates.length === 0) return null;
            return {
              ...mg,
              dates: filteredDates,
            };
          })
          .filter((m): m is MonthGroup => m !== null);

        if (filteredMonths.length === 0) return null;
        return {
          ...yg,
          months: filteredMonths,
        };
      })
      .filter((y): y is YearGroup => y !== null);
  }, [fullHierarchy, yearFilter, visibleColumns, activeColumns, statusFilter, searchTerm]);

  const flatBaseDateRows = useMemo<DateStatusRow[]>(() => {
    const out: DateStatusRow[] = [];
    for (const yg of baseHierarchy) {
      for (const mg of yg.months) {
        for (const d of mg.dates) out.push(d);
      }
    }
    return out;
  }, [baseHierarchy]);

  const filteredHierarchy = useMemo<YearGroup[]>(() => {
    const fPeriode = hierColFilters.periode;
    const fFiles = hierColFilters.files;

    const matchDateRow = (row: DateStatusRow): boolean => {
      if (!matchColumnFilterValue(row.dateISO, fPeriode)) return false;
      for (let i = 0; i < visibleColumns.length; i++) {
        const colId = visibleColumns[i].id;
        const allowed = hierColFilters[colId];
        if (allowed && allowed.length > 0) {
          const uploaded = Boolean(row.cells[colId]?.uploaded);
          if (!matchColumnFilterValue(uploaded ? 'Sudah Upload' : 'Belum Upload', allowed)) {
            return false;
          }
        }
      }
      if (fFiles && fFiles.length > 0) {
        if (row.relatedFiles.length === 0) {
          if (!fFiles.includes(EXCEL_EMPTY_TOKEN)) return false;
        } else {
          const hit = row.relatedFiles.some((rf) => fFiles.includes(rf.fileName));
          if (!hit) return false;
        }
      }
      return true;
    };

    const dir = hierSort?.dir === 'asc' ? 1 : -1;
    const sortDates = (dates: DateStatusRow[]): DateStatusRow[] => {
      if (!hierSort) return dates;
      const copy = [...dates];
      copy.sort((a, b) => {
        if (hierSort.col === 'periode') {
          return a.dateISO.localeCompare(b.dateISO) * dir;
        }
        if (hierSort.col === 'files') {
          const av = a.relatedFiles[0]?.fileName ?? '';
          const bv = b.relatedFiles[0]?.fileName ?? '';
          return av.localeCompare(bv, 'id', { numeric: true }) * dir;
        }
        const ca = a.cells[hierSort.col];
        const cb = b.cells[hierSort.col];
        if (ca || cb) {
          const av = (ca?.uploaded ? 1e9 : 0) + (ca?.rowCount ?? 0);
          const bv = (cb?.uploaded ? 1e9 : 0) + (cb?.rowCount ?? 0);
          return (av - bv) * dir;
        }
        return 0;
      });
      return copy;
    };

    const groups = baseHierarchy
      .map((yg) => {
        let months = yg.months
          .map((mg) => {
            const matchedDates = sortDates(mg.dates.filter(matchDateRow));
            if (matchedDates.length === 0) return null;
            return { ...mg, dates: matchedDates };
          })
          .filter((m): m is MonthGroup => m !== null);
        if (months.length === 0) return null;
        if (hierSort?.col === 'periode') {
          months = [...months].sort((a, b) => a.monthKey.localeCompare(b.monthKey) * dir);
        }
        return { ...yg, months };
      })
      .filter((y): y is YearGroup => y !== null);

    if (hierSort?.col === 'periode') {
      groups.sort((a, b) => a.year.localeCompare(b.year) * dir);
    }
    return groups;
  }, [baseHierarchy, visibleColumns, hierColFilters, hierSort]);

  const hasActiveHierFilter = useMemo(
    () =>
      Object.values(hierColFilters).some((v) => v && v.length > 0) || hierSort !== null,
    [hierColFilters, hierSort]
  );

  const setHierColFilter = (col: string, nextValues: string[], isAll: boolean) => {
    setHierColFilters((prev) => {
      const next = { ...prev };
      if (isAll || nextValues.length === 0) delete next[col];
      else next[col] = nextValues;
      return next;
    });
  };

  // Overall KPI Summary metrics across monitored months (always fixed to top 5 core KPI cards)
  const summaryStats = useMemo(() => {
    let totalDays = 0;
    let invDays = 0;
    let perfDays = 0;
    let stockDays = 0;

    coreMonthKeys.forEach((mk) => {
      const [yStr, mStr] = mk.split('-');
      const yNum = Number(yStr);
      const mNum = Number(mStr);
      if (!yNum || !mNum) return;
      const days = getDaysInMonth(yNum, mNum);
      totalDays += days;
      for (let d = 1; d <= days; d++) {
        const dt = `${mk}-${String(d).padStart(2, '0')}`;
        if ((liveCountMaps.invoiceCounts.get(dt) ?? 0) > 0) invDays += 1;
        if ((liveCountMaps.perfCounts.get(dt) ?? 0) > 0) perfDays += 1;
        if ((liveCountMaps.stockCounts.get(dt) ?? 0) > 0) stockDays += 1;
      }
    });

    const activeUniqueDates = new Set<string>([
      ...Array.from(liveCountMaps.invoiceCounts.keys()),
      ...Array.from(liveCountMaps.perfCounts.keys()),
      ...Array.from(liveCountMaps.stockCounts.keys()),
    ]).size;

    return {
      totalFiles: uploadLogs.length,
      totalRowsLogged: uploadLogs.reduce((s, l) => s + l.rowCount, 0),
      totalDays,
      monitoredMonthCount: coreMonthKeys.length,
      activeUniqueDates,
      invDays,
      invPct: totalDays > 0 ? (invDays / totalDays) * 100 : 0,
      perfDays,
      perfPct: totalDays > 0 ? (perfDays / totalDays) * 100 : 0,
      stockDays,
      stockPct: totalDays > 0 ? (stockDays / totalDays) * 100 : 0,
    };
  }, [coreMonthKeys, liveCountMaps, uploadLogs]);

  const getLogDateRangeText = (log: UploadLogEntry): string => {
    const firstDate = log.coveredDates[0];
    const lastDate = log.coveredDates[log.coveredDates.length - 1];
    return log.coveredDates.length === 0
      ? 'Non-harian (Master/Target)'
      : firstDate === lastDate
        ? `${formatDateID(firstDate)} · 1 hari`
        : `${formatDateID(firstDate)} – ${formatDateID(lastDate)} · ${log.coveredDates.length} hari`;
  };

  // Base filtered uploaded file list (before column Excel filters)
  const baseUploadLogs = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return uploadLogs.filter((log) => {
      if (fileListKindFilter.length > 0 && !fileListKindFilter.includes(log.importKind)) return false;
      if (!q) return true;
      return (
        log.fileName.toLowerCase().includes(q) ||
        log.uploadedByUsername.toLowerCase().includes(q) ||
        log.uploadedByName.toLowerCase().includes(q) ||
        IMPORT_KIND_LABELS[log.importKind].toLowerCase().includes(q) ||
        log.coveredDates.some((d) => d.includes(q)) ||
        log.branchLabels.some((b) => b.toLowerCase().includes(q))
      );
    });
  }, [uploadLogs, fileListKindFilter, searchTerm]);

  // Filtered & sorted uploaded file list with ExcelHeaderFilter
  const filteredUploadLogs = useMemo(() => {
    const rows = baseUploadLogs.filter((log) => {
      if (!matchColumnFilterValue(formatDateTimeID(log.uploadedAtISO), logColFilters.uploadedAt)) {
        return false;
      }
      if (!matchColumnFilterValue(log.fileName, logColFilters.fileName)) return false;
      if (!matchColumnFilterValue(IMPORT_KIND_LABELS[log.importKind], logColFilters.importKind)) {
        return false;
      }
      if (!matchColumnFilterValue(getLogDateRangeText(log), logColFilters.dateRange)) return false;
      if (!matchColumnFilterValue(log.rowCount, logColFilters.volume)) return false;
      if (
        !matchColumnFilterValue(
          `${log.uploadedByName} (@${log.uploadedByUsername})`,
          logColFilters.uploadedBy
        )
      ) {
        return false;
      }
      return true;
    });

    if (!logSort) return rows;
    const dir = logSort.dir === 'asc' ? 1 : -1;
    const sorted = [...rows];
    sorted.sort((a, b) => {
      if (logSort.col === 'uploadedAt') {
        return a.uploadedAtISO.localeCompare(b.uploadedAtISO) * dir;
      }
      if (logSort.col === 'fileName') {
        return a.fileName.localeCompare(b.fileName, 'id', { numeric: true }) * dir;
      }
      if (logSort.col === 'importKind') {
        return (
          IMPORT_KIND_LABELS[a.importKind].localeCompare(IMPORT_KIND_LABELS[b.importKind], 'id') *
          dir
        );
      }
      if (logSort.col === 'dateRange') {
        return (a.coveredDates[0] ?? '').localeCompare(b.coveredDates[0] ?? '') * dir;
      }
      if (logSort.col === 'volume') {
        return (a.rowCount - b.rowCount) * dir;
      }
      if (logSort.col === 'uploadedBy') {
        return a.uploadedByName.localeCompare(b.uploadedByName, 'id') * dir;
      }
      return 0;
    });
    return sorted;
  }, [baseUploadLogs, logColFilters, logSort]);

  const hasActiveLogFilter = useMemo(
    () =>
      Object.values(logColFilters).some((v) => v && v.length > 0) || logSort !== null,
    [logColFilters, logSort]
  );

  const setLogColFilter = (col: string, nextValues: string[], isAll: boolean) => {
    setLogColFilters((prev) => {
      const next = { ...prev };
      if (isAll || nextValues.length === 0) delete next[col];
      else next[col] = nextValues;
      return next;
    });
  };

  useEffect(() => {
    setLogPage(1);
  }, [fileListKindFilter, searchTerm, uploadLogs.length, logColFilters, logSort]);

  const paginatedUploadLogs = useMemo(() => {
    const start = (logPage - 1) * LOG_PAGE_SIZE;
    return filteredUploadLogs.slice(start, start + LOG_PAGE_SIZE);
  }, [filteredUploadLogs, logPage]);

  const toggleYear = (year: string) => {
    setExpandedYears((prev) => ({ ...prev, [year]: !prev[year] }));
  };

  const toggleMonth = (monthKey: string) => {
    setExpandedMonths((prev) => ({ ...prev, [monthKey]: !prev[monthKey] }));
  };

  const handleExpandAll = () => {
    const nextYears: Record<string, boolean> = {};
    const nextMonths: Record<string, boolean> = {};
    filteredHierarchy.forEach((yg) => {
      nextYears[yg.year] = true;
      yg.months.forEach((mg) => {
        nextMonths[mg.monthKey] = true;
      });
    });
    setExpandedYears(nextYears);
    setExpandedMonths(nextMonths);
  };

  const handleCollapseAll = () => {
    setExpandedYears({});
    setExpandedMonths({});
  };

  const handleExportAuditCSV = () => {
    const headers = [
      'Tahun',
      'Bulan',
      'Tanggal',
      'Hari',
      ...visibleColumns.flatMap((col) => [`Status ${col.label}`, `Jumlah ${col.label}`]),
      'Nama File Upload Terkait',
    ];
    const rows: Array<Array<string | number>> = [];
    filteredHierarchy.forEach((yg) => {
      yg.months.forEach((mg) => {
        mg.dates.forEach((row) => {
          rows.push([
            yg.year,
            mg.monthLabel,
            row.dateISO,
            row.dayName,
            ...visibleColumns.flatMap((col) => {
              const cell = row.cells[col.id];
              return [cell?.uploaded ? 'Sudah Upload' : 'Belum Upload', cell?.rowCount ?? 0];
            }),
            row.relatedFiles.map((f) => f.fileName).join(' | ') || '-',
          ]);
        });
      });
    });
    exportToCSV(`monitoring-upload-${activeGroup}-${REFERENCE_TODAY_ISO}.csv`, headers, rows);
  };

  const handleQuickUploadForColumn = (col: MonitoringColumnDef) => {
    if (col.uploadImportKind) {
      navigateToMasterImport(col.uploadImportKind);
      return;
    }
    if (col.nodeId) {
      openModule('master', col.nodeId);
      return;
    }
    navigateToMasterImport('customer-invoices');
  };

  const renderDateCell = (cell: CellStatus | undefined, col: MonitoringColumnDef) => {
    const safeCell: CellStatus = cell ?? {
      uploaded: false,
      rowCount: 0,
      storeNames: [],
      files: [],
    };
    if (safeCell.uploaded) {
      const storeCount = safeCell.storeNames.length;
      const detailTooltip = `${safeCell.rowCount.toLocaleString('id-ID')} ${col.unitLabel}${
        safeCell.files.length > 0 ? ` · ${safeCell.files[0].fileName}` : ''
      }`;

      return (
        <div className="flex flex-col gap-1" title={detailTooltip}>
          <div className="inline-flex items-center gap-1.5 text-emerald-700 dark:text-emerald-400 text-xs font-semibold whitespace-nowrap">
            <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
            <span>Sudah Upload</span>
            {storeCount > 0 && (
              <span className="text-[10px] font-mono-num px-1.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300 border border-emerald-200/70 dark:border-emerald-800/60">
                {storeCount} toko
              </span>
            )}
          </div>
          {storeCount > 0 ? (
            <div className="flex flex-wrap gap-1 max-w-[260px]">
              {safeCell.storeNames.map((storeName) => (
                <span
                  key={storeName}
                  className="inline-flex items-center px-1.5 py-0.5 rounded-md text-[10px] font-semibold bg-[#FAF6EF] text-[#3B2314] border border-[#E6DCC6] dark:bg-slate-800 dark:text-slate-200 dark:border-slate-700 leading-tight"
                >
                  {storeName}
                </span>
              ))}
            </div>
          ) : (
            <div className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
              {safeCell.rowCount.toLocaleString('id-ID')} {col.unitLabel}
            </div>
          )}
        </div>
      );
    }

    return (
      <div className="flex items-center justify-between gap-2">
        <div className="inline-flex items-center gap-1.5 text-rose-600 dark:text-rose-400 text-xs font-medium whitespace-nowrap">
          <AlertCircle className="w-3.5 h-3.5 shrink-0" />
          <span>Belum Upload</span>
        </div>
        {canImport && (
          <button
            type="button"
            onClick={() => handleQuickUploadForColumn(col)}
            className="px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-[#F59E0B] hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Upload
          </button>
        )}
      </div>
    );
  };

  const renderGroupProgressCell = (uploadedDays: number, totalDays: number) => {
    const missing = Math.max(0, totalDays - uploadedDays);
    const pct = totalDays > 0 ? Math.round((uploadedDays / totalDays) * 100) : 0;
    const allDone = totalDays > 0 && uploadedDays === totalDays;
    return (
      <div className="space-y-1">
        <div className="flex items-center gap-2 text-xs font-mono-num whitespace-nowrap">
          <span
            className={`font-semibold ${
              allDone
                ? 'text-emerald-700 dark:text-emerald-400'
                : uploadedDays > 0
                  ? 'text-slate-800 dark:text-slate-100'
                  : 'text-rose-600 dark:text-rose-400'
            }`}
          >
            {uploadedDays}/{totalDays} hari ({pct}%)
          </span>
          {missing > 0 && (
            <span className="text-[11px] text-rose-600 dark:text-rose-400">
              · {missing} belum
            </span>
          )}
        </div>
        <div className="w-full max-w-[160px] h-1.5 rounded-full bg-slate-100 dark:bg-slate-800 overflow-hidden">
          <div
            className={`h-full rounded-full transition-all ${
              allDone
                ? 'bg-emerald-500'
                : uploadedDays > 0
                  ? 'bg-[#F9A602]'
                  : 'bg-rose-400/50'
            }`}
            style={{ width: `${Math.min(100, pct)}%` }}
          />
        </div>
      </div>
    );
  };

  if (isInitialLoading) {
    return (
      <MasterSkeletonLoader
        variant="master-monitoring"
        label="Memuat Monitoring Upload..."
      />
    );
  }

  return (
    <div className="space-y-6">
      {/* Page Header */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold text-slate-900 dark:text-white tracking-tight">
            Monitoring Upload &amp; Kelengkapan File
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <MasterRefreshButton
            isRefreshing={isRefreshing}
            lastFetchedAtISO={lastFetchedAtISO}
            onRefresh={refresh}
          />
          {activeSubTab === 'monitoring' && canExport && (
            <button
              type="button"
              onClick={handleExportAuditCSV}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5 text-[#F9A602]" />
              <span>Ekspor Audit CSV</span>
            </button>
          )}
          {canImport && (
            <button
              type="button"
              onClick={() => navigateToMasterImport('customer-invoices')}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap shrink-0"
            >
              <UploadCloud className="w-4 h-4" />
              <span>Upload File Baru</span>
            </button>
          )}
        </div>
      </div>

      {/* Sub-menu Navigation Tabs + Inline Store & Period Filter */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5 p-1.5 rounded-2xl bg-slate-100/90 dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800 w-fit max-w-full">
          <button
            type="button"
            onClick={() => setActiveSubTab('monitoring')}
            className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              activeSubTab === 'monitoring'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
            }`}
          >
            <CalendarCheck2 className="w-4 h-4 text-[#F9A602]" />
            <span>Monitoring &amp; Kelengkapan</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveSubTab('backup')}
            className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              activeSubTab === 'backup'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
            }`}
          >
            <HardDriveDownload className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
            <span>Backup Data</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveSubTab('autobackup')}
            className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              activeSubTab === 'autobackup'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
            }`}
          >
            <Clock className="w-4 h-4 text-indigo-600 dark:text-indigo-400" />
            <span>Auto Backup</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveSubTab('restore')}
            className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              activeSubTab === 'restore'
                ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
            }`}
          >
            <RotateCcw className="w-4 h-4 text-amber-600 dark:text-amber-400" />
            <span>Import Backup / Pemulihan</span>
          </button>
        </div>

        {activeSubTab === 'monitoring' && (
          <WorkspaceFilterBar showStore showPeriod align="right" />
        )}
      </div>

      {activeSubTab === 'backup' && <BackupDataPanel />}

      {activeSubTab === 'autobackup' && <AutoBackupSettingsPanel />}

      {activeSubTab === 'restore' && (
        <RestoreBackupPanel onNavigateMonitoring={() => setActiveSubTab('monitoring')} />
      )}

      {activeSubTab === 'monitoring' && (
        <>
          {/* Summary Metric Strip */}
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-5 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Total File Di-upload
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.totalFiles.toLocaleString('id-ID')}
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            {summaryStats.totalRowsLogged.toLocaleString('id-ID')} total baris tercatat
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Tanggal Terisi Data
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.activeUniqueDates}
            <span className="text-sm font-normal text-slate-400"> / {summaryStats.totalDays} hr</span>
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            {summaryStats.monitoredMonthCount} bulan kalender terpantau
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Sales Invoice
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.invPct.toFixed(1)}%
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            {summaryStats.invDays}/{summaryStats.totalDays} hari sudah upload
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            SPD, STD &amp; APC
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.perfPct.toFixed(1)}%
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            {summaryStats.perfDays}/{summaryStats.totalDays} hari sudah upload
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Stok Harian
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.stockPct.toFixed(1)}%
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            {summaryStats.stockDays}/{summaryStats.totalDays} hari sudah upload
          </div>
        </div>
      </div>

      {/* Section 1: Tabel Hierarki Tahun -> Bulan -> Tanggal (Dynamic Per Sidebar Group) */}
      <div className="bg-white dark:bg-[#0B1021] rounded-2xl border border-[#E8E2CC] dark:border-[#263044] overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-[#E8E2CC] dark:border-[#263044] space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <CalendarCheck2 className="w-5 h-5 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
              <h2 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                Cek Status Upload Per Tanggal (Tahun → Bulan → Tanggal)
              </h2>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleExpandAll}
                className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-[#263044] text-xs font-medium text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-[#151C2C] whitespace-nowrap shrink-0 cursor-pointer"
              >
                Buka Semua
              </button>
              <button
                type="button"
                onClick={handleCollapseAll}
                className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-[#263044] text-xs font-medium text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-[#151C2C] whitespace-nowrap shrink-0 cursor-pointer"
              >
                Tutup Semua
              </button>
            </div>
          </div>

          {/* Group Selector Tabs (Mirrors Left Sidebar Master Sections) */}
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex flex-wrap items-center gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-[#263044]">
              {MONITORING_GROUPS.map((grp) => {
                const isActive = activeGroup === grp.id;
                const colCount = (groupColumnsMap[grp.id] ?? []).length;
                return (
                  <button
                    key={grp.id}
                    type="button"
                    onClick={() => handleSelectGroup(grp.id)}
                    className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg text-xs transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      isActive
                        ? 'bg-[#5C4E0E] text-white dark:bg-[#F59E0B] dark:text-slate-950 font-bold shadow-xs'
                        : 'text-[#5C4E0E]/85 dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 font-semibold'
                    }`}
                  >
                    <span>{grp.label}</span>
                    <span
                      className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                        isActive
                          ? 'bg-white/20 text-white dark:bg-slate-950/20 dark:text-slate-950'
                          : 'bg-[#DDD5B8]/70 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-400'
                      }`}
                    >
                      {colCount}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Filter Toolbar */}
          <div className="flex flex-wrap items-center gap-2.5">
            {(() => {
              const isAllYears = yearFilter === 'all';
              const yrNum = isAllYears ? Number(availableYears[0]) || 2026 : Number(yearFilter) || 2026;
              const { startDate, endDate } = yearToRangeISO(yrNum);
              return (
                <SingleCalendarRangePicker
                  startDate={startDate}
                  endDate={endDate}
                  align="left"
                  displayLabel={isAllYears ? 'Semua Tahun' : `Tahun ${yrNum}`}
                  extraActionLabel="Semua Tahun"
                  onExtraAction={() => setYearFilter('all')}
                  onChangeRange={(_, endISO) => {
                    const { year } = extractYearMonthFromISO(endISO);
                    setYearFilter(String(year));
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC] dark:bg-[#151C2C] hover:border-[#5C4E0E] dark:hover:border-[#F59E0B] text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}

            <div className="inline-flex flex-wrap items-center gap-0.5 p-1 rounded-xl bg-[#FDF9EC] dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-[#263044] text-xs">
              <button
                type="button"
                onClick={() => setKindFilter('all')}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  kindFilter === 'all'
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#0B1021] dark:text-[#F59E0B] shadow-xs'
                    : 'text-[#5C4E0E]/80 dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                Semua Jenis
              </button>
              {activeColumns.map((col) => (
                <button
                  key={col.id}
                  type="button"
                  onClick={() => setKindFilter(col.id)}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    kindFilter === col.id
                      ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#0B1021] dark:text-[#F59E0B] shadow-xs'
                      : 'text-[#5C4E0E]/80 dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                  }`}
                >
                  {col.shortLabel}
                </button>
              ))}
            </div>

            <div className="inline-flex items-center p-1 rounded-xl bg-[#FDF9EC] dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-[#263044] text-xs">
              {(
                [
                  { id: 'all', label: 'Semua Status' },
                  { id: 'uploaded', label: 'Sudah Upload' },
                  { id: 'missing', label: 'Belum Upload' },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setStatusFilter(item.id)}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    statusFilter === item.id
                      ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#0B1021] dark:text-[#F59E0B] shadow-xs'
                      : 'text-[#5C4E0E]/80 dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            <div className="relative flex-1 min-w-[210px]">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Cari tanggal (18/11/2026), bulan, atau nama file..."
                className="w-full pl-8 pr-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC]/60 dark:bg-[#151C2C] text-xs text-slate-800 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-[#5C4E0E] dark:focus:border-[#F59E0B]"
              />
            </div>

            {hasActiveHierFilter && (
              <button
                type="button"
                onClick={() => {
                  setHierColFilters({});
                  setHierSort(null);
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>
        </div>

        {/* Hierarchical Table (Freeze Panes + Dynamic Group Columns + Header Excel Filter/Sort) */}
        <div className="p-3">
          <FreezeTableContainer maxHeightClass="max-h-[480px]">
            <table className="w-full text-left border-separate border-spacing-0 min-w-[880px]">
              <thead>
                <tr className="text-[11px] uppercase tracking-wider">
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[260px] min-w-[260px] max-w-[260px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                  >
                    <ExcelHeaderFilter
                      label="Periode (Tahun / Bulan / Tanggal)"
                      colKey="periode"
                      getOptions={() =>
                        buildColumnFilterOptions(flatBaseDateRows, (r) => r.dateISO, {
                          formatLabel: (iso) => {
                            const row = flatBaseDateRows.find((d) => d.dateISO === String(iso));
                            return `${formatDateID(String(iso))}${row ? ` (${row.dayName})` : ''}`;
                          },
                        })
                      }
                      selectedValues={hierColFilters.periode ?? []}
                      onApplyFilter={(vals, isAll) => setHierColFilter('periode', vals, isAll)}
                      sortState={hierSort}
                      onSortChange={setHierSort}
                      searchPlaceholder="Cari tanggal / bulan..."
                    />
                  </th>
                  {visibleColumns.map((col) => (
                    <th key={col.id} className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[190px]`}>
                      <ExcelHeaderFilter
                        label={col.label}
                        colKey={col.id}
                        getOptions={() =>
                          buildColumnFilterOptions(flatBaseDateRows, (r) =>
                            r.cells[col.id]?.uploaded ? 'Sudah Upload' : 'Belum Upload'
                          )
                        }
                        selectedValues={hierColFilters[col.id] ?? []}
                        onApplyFilter={(vals, isAll) => setHierColFilter(col.id, vals, isAll)}
                        sortState={hierSort}
                        onSortChange={setHierSort}
                        searchPlaceholder={`Cari status ${col.shortLabel}...`}
                      />
                    </th>
                  ))}
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[230px]`}>
                    <ExcelHeaderFilter
                      label="File Upload Terkait"
                      colKey="files"
                      getOptions={() => {
                        const fileCounts = new Map<string, number>();
                        let emptyCount = 0;
                        flatBaseDateRows.forEach((r) => {
                          if (r.relatedFiles.length === 0) {
                            emptyCount += 1;
                          } else {
                            const seen = new Set<string>();
                            r.relatedFiles.forEach((f) => {
                              if (!seen.has(f.fileName)) {
                                seen.add(f.fileName);
                                fileCounts.set(f.fileName, (fileCounts.get(f.fileName) ?? 0) + 1);
                              }
                            });
                          }
                        });
                        const opts = Array.from(fileCounts.entries())
                          .sort((a, b) => a[0].localeCompare(b[0], 'id', { numeric: true }))
                          .map(([fn, cnt]) => ({
                            value: fn,
                            label: fn,
                            rightText: `${cnt.toLocaleString('id-ID')} tgl`,
                            searchText: fn,
                          }));
                        if (emptyCount > 0) {
                          opts.push({
                            value: EXCEL_EMPTY_TOKEN,
                            label: '(Belum ada file / -)',
                            rightText: `${emptyCount.toLocaleString('id-ID')} tgl`,
                            searchText: 'kosong belum ada file -',
                          });
                        }
                        return opts;
                      }}
                      selectedValues={hierColFilters.files ?? []}
                      onApplyFilter={(vals, isAll) => setHierColFilter('files', vals, isAll)}
                      sortState={hierSort}
                      onSortChange={setHierSort}
                      searchPlaceholder="Cari nama file..."
                    />
                  </th>
                </tr>
              </thead>
              <tbody className="text-xs">
                {filteredHierarchy.length === 0 ? (
                  <tr>
                    <td
                      colSpan={visibleColumns.length + 2}
                      className="py-10 text-center text-slate-500 dark:text-slate-400"
                    >
                      Tidak ada tanggal atau grup bulan yang sesuai dengan filter saat ini.
                    </td>
                  </tr>
                ) : (
                  filteredHierarchy.map((yg) => {
                    const yearOpen = Boolean(expandedYears[yg.year]);
                    return (
                      <React.Fragment key={yg.year}>
                        {/* LEVEL 1: YEAR ROW */}
                        <tr
                          onClick={() => toggleYear(yg.year)}
                          className="group bg-[#FDF9EC] dark:bg-[#151C2C] hover:bg-[#F5EED6] dark:hover:bg-[#1E293B] cursor-pointer transition-colors"
                        >
                          <td className="sticky left-0 z-20 w-[260px] min-w-[260px] max-w-[260px] py-3 px-3 bg-[#FDF9EC] dark:bg-[#151C2C] group-hover:bg-[#F5EED6] dark:group-hover:bg-[#1E293B] border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                            <div className="flex items-center gap-2 font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                              {yearOpen ? (
                                <ChevronDown className="w-4 h-4 text-[#F9A602] shrink-0" />
                              ) : (
                                <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                              )}
                              <span className="font-mono-num">Tahun {yg.year}</span>
                              <span className="text-[11px] font-normal text-slate-500 dark:text-slate-400">
                                · {yg.months.length} bulan
                              </span>
                            </div>
                          </td>
                          {visibleColumns.map((col) => (
                            <td
                              key={`${yg.year}-${col.id}`}
                              className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]"
                            >
                              {renderGroupProgressCell(yg.colUploadedDays[col.id] ?? 0, yg.totalDays)}
                            </td>
                          ))}
                          <td className="py-3 px-3 border-b border-[#E8E2CC] dark:border-[#1E293B] text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                            Klik untuk {yearOpen ? 'tutup' : 'buka'} rincian bulan
                          </td>
                        </tr>

                        {/* LEVEL 2: MONTH ROWS */}
                        {yearOpen &&
                          yg.months.map((mg) => {
                            const monthOpen = Boolean(expandedMonths[mg.monthKey]);
                            return (
                              <React.Fragment key={mg.monthKey}>
                                <tr
                                  onClick={() => toggleMonth(mg.monthKey)}
                                  className="group bg-white dark:bg-[#0F172A] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] cursor-pointer transition-colors"
                                >
                                  <td
                                    className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[260px] min-w-[260px] max-w-[260px] py-2.5 pl-8 pr-3`}
                                  >
                                    <div className="flex items-center gap-2 font-semibold text-slate-800 dark:text-slate-100">
                                      {monthOpen ? (
                                        <ChevronDown className="w-4 h-4 text-[#F9A602] shrink-0" />
                                      ) : (
                                        <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                                      )}
                                      <span className="truncate">{mg.monthLabel}</span>
                                      <span className="text-[11px] font-normal text-slate-400 font-mono-num shrink-0">
                                        ({mg.dates.length} tgl)
                                      </span>
                                    </div>
                                  </td>
                                  {visibleColumns.map((col) => (
                                    <td
                                      key={`${mg.monthKey}-${col.id}`}
                                      className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]"
                                    >
                                      {renderGroupProgressCell(
                                        mg.colUploadedDays[col.id] ?? 0,
                                        mg.totalDays
                                      )}
                                    </td>
                                  ))}
                                  <td className="py-2.5 px-3 border-b border-[#E8E2CC] dark:border-[#1E293B] text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                                    {mg.relatedFilesCount > 0
                                      ? `${mg.relatedFilesCount} file tercatat`
                                      : 'Belum ada log file'}
                                  </td>
                                </tr>

                                {/* LEVEL 3: DATE ROWS */}
                                {monthOpen &&
                                  mg.dates.map((row) => (
                                    <tr
                                      key={row.dateISO}
                                      className="group bg-[#FDFBF4] dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                                    >
                                      <td className="sticky left-0 z-20 w-[260px] min-w-[260px] max-w-[260px] py-2.5 pl-12 pr-3 whitespace-nowrap bg-[#FDFBF4] dark:bg-[#0B1021] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                                        <div className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                                          {formatDateID(row.dateISO)}
                                        </div>
                                        <div className="text-[11px] text-slate-400">
                                          {row.dayName} · <span className="font-mono-num">{row.dateISO}</span>
                                        </div>
                                      </td>
                                      {visibleColumns.map((col) => (
                                        <td
                                          key={`${row.dateISO}-${col.id}`}
                                          className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]"
                                        >
                                          {renderDateCell(row.cells[col.id], col)}
                                        </td>
                                      ))}
                                      <td className="py-2.5 px-3 border-b border-[#E8E2CC] dark:border-[#1E293B]">
                                        {row.relatedFiles.length > 0 ? (
                                          <div className="space-y-0.5">
                                            {row.relatedFiles.slice(0, 2).map((f) => (
                                              <div
                                                key={f.id}
                                                className="text-[11px] text-slate-700 dark:text-slate-200 truncate max-w-[260px]"
                                                title={f.fileName}
                                              >
                                                {f.fileName}
                                                <span className="text-slate-400">
                                                  {' '}
                                                  · {IMPORT_KIND_LABELS[f.importKind]}
                                                </span>
                                              </div>
                                            ))}
                                            {row.relatedFiles.length > 2 && (
                                              <div className="text-[11px] text-slate-400">
                                                +{row.relatedFiles.length - 2} file lainnya
                                              </div>
                                            )}
                                          </div>
                                        ) : (
                                          <span className="text-[11px] text-slate-400">-</span>
                                        )}
                                      </td>
                                    </tr>
                                  ))}
                              </React.Fragment>
                            );
                          })}
                      </React.Fragment>
                    );
                  })
                )}
              </tbody>
            </table>
          </FreezeTableContainer>
        </div>
      </div>

      {/* Section 2: Daftar File yang Sudah Di-upload */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <FileSpreadsheet className="w-5 h-5 text-[#F9A602] shrink-0" />
            <div>
              <h2 className="font-display text-base font-bold text-slate-900 dark:text-white">
                Daftar File yang Sudah Di-upload
              </h2>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <ExcelColumnFilter
              variant="pill"
              label="Jenis File"
              shortLabel="Jenis"
              options={[
                { value: 'customer-invoices', label: 'Sales Invoice' },
                { value: 'daily-sales-perf', label: 'SPD, STD & APC' },
                { value: 'master-harga', label: 'Master Harga' },
                { value: 'daily-stock', label: 'Stok Harian' },
                { value: 'oos-report', label: 'Report OOS (Stok 0)' },
                { value: 'master-member', label: 'Master Member' },
                { value: 'master-social-media', label: 'Master Social Media' },
                { value: 'master-event-cs', label: 'Master Event & CS' },
                { value: 'master-product', label: 'Master Produk' },
                { value: 'targets', label: 'Target Item & SPD' },
                { value: 'master-tag-product', label: 'Master Tag Product' },
              ]}
              selectedValues={fileListKindFilter}
              onApply={(vals, isAll) => {
                setFileListKindFilter(isAll ? [] : vals);
              }}
            />
            {hasActiveLogFilter && (
              <button
                type="button"
                onClick={() => {
                  setLogColFilters({});
                  setLogSort(null);
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>
        </div>

        {filteredUploadLogs.length === 0 && !hasActiveLogFilter ? (
          <div className="p-10 text-center space-y-3">
            <div className="w-11 h-11 rounded-2xl bg-slate-100 dark:bg-slate-800 text-slate-400 flex items-center justify-center mx-auto">
              <FolderOpen className="w-5 h-5" />
            </div>
            <div className="text-sm font-semibold text-slate-800 dark:text-slate-100">
              {uploadLogs.length === 0
                ? 'Belum ada file upload yang tercatat'
                : 'Tidak ada file yang cocok dengan filter pencarian'}
            </div>
            <p className="text-xs text-slate-500 dark:text-slate-400 max-w-md mx-auto">
              Setiap kali Anda mengimpor file Excel (.xlsx/.xls) atau CSV melalui menu Master → Import Data, nama file, waktu upload, dan tanggal data yang tercakup akan otomatis dicatat di sini.
            </p>
            {canImport && uploadLogs.length === 0 && (
              <button
                type="button"
                onClick={() => navigateToMasterImport('customer-invoices')}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
              >
                <UploadCloud className="w-3.5 h-3.5" />
                <span>Upload File Pertama di Master</span>
              </button>
            )}
          </div>
        ) : (
          <>
            <div className="p-3">
              <FreezeTableContainer maxHeightClass="max-h-[460px]">
                <table className="w-full text-left border-separate border-spacing-0 min-w-[960px]">
                  <thead>
                    <tr className="text-[11px] uppercase tracking-wider">
                      <th
                        className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[168px] min-w-[168px] max-w-[168px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                      >
                        <ExcelHeaderFilter
                          label="Waktu Upload"
                          colKey="uploadedAt"
                          getOptions={() =>
                            buildColumnFilterOptions(baseUploadLogs, (l) =>
                              formatDateTimeID(l.uploadedAtISO)
                            )
                          }
                          selectedValues={logColFilters.uploadedAt ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('uploadedAt', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari waktu upload..."
                        />
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[240px]`}>
                        <ExcelHeaderFilter
                          label="Nama File"
                          colKey="fileName"
                          getOptions={() => buildColumnFilterOptions(baseUploadLogs, (l) => l.fileName)}
                          selectedValues={logColFilters.fileName ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('fileName', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari nama file..."
                        />
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[155px]`}>
                        <ExcelHeaderFilter
                          label="Jenis File"
                          colKey="importKind"
                          getOptions={() =>
                            buildColumnFilterOptions(baseUploadLogs, (l) => IMPORT_KIND_LABELS[l.importKind])
                          }
                          selectedValues={logColFilters.importKind ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('importKind', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari jenis file..."
                        />
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[200px]`}>
                        <ExcelHeaderFilter
                          label="Cakupan Tanggal"
                          colKey="dateRange"
                          getOptions={() =>
                            buildColumnFilterOptions(baseUploadLogs, (l) => getLogDateRangeText(l))
                          }
                          selectedValues={logColFilters.dateRange ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('dateRange', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari cakupan tanggal..."
                        />
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[165px]`}>
                        <ExcelHeaderFilter
                          label="Volume & Toko"
                          colKey="volume"
                          isNumeric
                          getOptions={() =>
                            buildColumnFilterOptions(baseUploadLogs, (l) => l.rowCount, {
                              isNumeric: true,
                              formatLabel: (v) => `${Number(v).toLocaleString('id-ID')} baris`,
                            })
                          }
                          selectedValues={logColFilters.volume ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('volume', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari jumlah baris..."
                        />
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[165px]`}>
                        <ExcelHeaderFilter
                          label="Pengupload"
                          colKey="uploadedBy"
                          getOptions={() =>
                            buildColumnFilterOptions(
                              baseUploadLogs,
                              (l) => `${l.uploadedByName} (@${l.uploadedByUsername})`
                            )
                          }
                          selectedValues={logColFilters.uploadedBy ?? []}
                          onApplyFilter={(vals, isAll) => setLogColFilter('uploadedBy', vals, isAll)}
                          sortState={logSort}
                          onSortChange={setLogSort}
                          searchPlaceholder="Cari pengupload..."
                        />
                      </th>
                      {canClearData && (
                        <th
                          className={`${FREEZE_TH_CORNER_RIGHT} w-[72px] min-w-[72px] py-2.5 px-3 text-right`}
                        >
                          Aksi
                        </th>
                      )}
                    </tr>
                  </thead>
                  <tbody className="text-xs">
                    {paginatedUploadLogs.length === 0 ? (
                      <tr>
                        <td
                          colSpan={canClearData ? 7 : 6}
                          className="py-10 text-center text-slate-500 dark:text-slate-400"
                        >
                          Tidak ada file upload yang cocok dengan filter kolom saat ini.
                        </td>
                      </tr>
                    ) : (
                      paginatedUploadLogs.map((log) => {
                        const dateRangeText = getLogDateRangeText(log);

                        return (
                          <tr
                            key={log.id}
                            className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                          >
                            <td
                              className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[168px] min-w-[168px] max-w-[168px] py-2.5 px-3 font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap`}
                            >
                              {formatDateTimeID(log.uploadedAtISO)}
                            </td>
                            <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                              <div
                                className="font-semibold text-slate-900 dark:text-white truncate max-w-[260px]"
                                title={log.fileName}
                              >
                                {log.fileName}
                              </div>
                              <div className="text-[11px] text-slate-400">
                                Mode: {log.importMode === 'replace' ? 'Ganti Data Lama' : 'Gabung / Update'}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] font-medium text-slate-700 dark:text-slate-200 whitespace-nowrap">
                              {IMPORT_KIND_LABELS[log.importKind]}
                            </td>
                            <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                              {dateRangeText}
                            </td>
                            <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                              <div className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                                {log.rowCount.toLocaleString('id-ID')} baris
                              </div>
                              {log.branchLabels.length > 0 && (
                                <div
                                  className="text-[11px] text-slate-400 truncate max-w-[220px]"
                                  title={log.branchLabels.join(', ')}
                                >
                                  {log.branchLabels.slice(0, 3).join(', ')}
                                  {log.branchLabels.length > 3 ? ` +${log.branchLabels.length - 3}` : ''}
                                </div>
                              )}
                            </td>
                            <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                              <div className="font-medium text-slate-800 dark:text-slate-100">
                                {log.uploadedByName}
                              </div>
                              <div className="text-[11px] text-slate-400 font-mono-num">
                                @{log.uploadedByUsername}
                              </div>
                            </td>
                            {canClearData && (
                              <td
                                className={`${FREEZE_TD_RIGHT} w-[72px] min-w-[72px] py-2.5 px-3 text-right`}
                              >
                                <button
                                  type="button"
                                  onClick={() => deleteUploadLog(log.id)}
                                  aria-label={`Hapus log ${log.fileName}`}
                                  className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            )}
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </FreezeTableContainer>
            </div>
            <TablePagination
              currentPage={logPage}
              totalItems={filteredUploadLogs.length}
              pageSize={LOG_PAGE_SIZE}
              onPageChange={setLogPage}
              unitLabel="file"
            />
          </>
        )}
      </div>
        </>
      )}
    </div>
  );
};
