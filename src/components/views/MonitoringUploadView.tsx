import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  Calendar,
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
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import {
  MasterMonitoringCachedPayload,
  MasterSubmenuCacheKey,
  useMasterCache,
  useMasterSubmenuCache,
} from '../../context/MasterCacheContext';
import { ImportKind, UploadLogEntry } from '../../types/retail';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import { exportToCSV, formatDateID } from '../../utils/formatters';
import {
  filterBranchesBySelection,
  formatBranchSelectionLabel,
} from '../../utils/branchFilter';
import {
  MasterSubmenuKind,
  StoredMasterDataset,
  countMatchingMasterDatasetRows,
  deleteStoredMasterDatasetByPeriod,
  inspectStoredMasterDatasetPeriods,
} from '../../utils/masterSubmenuStorage';
import { matchesYearMonthPeriod } from '../../utils/salesDedup';
import { BackupDataPanel, RestoreBackupPanel } from './MonitoringBackupPanels';
import { AutoBackupSettingsPanel } from './AutoBackupSettingsPanel';
import { TablePagination } from '../common/TablePagination';
import { MasterSkeletonLoader } from '../common/MasterSkeletonLoader';
import { MasterRefreshButton } from '../common/MasterRefreshButton';

type MonitoringSubTab = 'monitoring' | 'backup' | 'autobackup' | 'restore';
type DailyUploadKind = 'customer-invoices' | 'daily-sales-perf' | 'daily-stock';
type KindFilter = 'all' | DailyUploadKind;
type StatusFilter = 'all' | 'uploaded' | 'missing';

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
  invoice: CellStatus;
  dailyPerf: CellStatus;
  dailyStock: CellStatus;
  relatedFiles: UploadLogEntry[];
}

interface MonthGroup {
  monthKey: string; // YYYY-MM
  year: string;
  monthIndex: number; // 1..12
  monthLabel: string;
  totalDays: number;
  invoiceUploadedDays: number;
  perfUploadedDays: number;
  stockUploadedDays: number;
  dates: DateStatusRow[];
  relatedFilesCount: number;
}

interface YearGroup {
  year: string;
  totalDays: number;
  invoiceUploadedDays: number;
  perfUploadedDays: number;
  stockUploadedDays: number;
  months: MonthGroup[];
}

const DAILY_KIND_META: Record<
  DailyUploadKind,
  { label: string; shortLabel: string; unitLabel: string }
> = {
  'customer-invoices': {
    label: 'Sales Invoice',
    shortLabel: 'Invoice',
    unitLabel: 'invoice',
  },
  'daily-sales-perf': {
    label: 'SPD, STD & APC',
    shortLabel: 'SPD/STD/APC',
    unitLabel: 'baris',
  },
  'daily-stock': {
    label: 'Stok Harian',
    shortLabel: 'Stok',
    unitLabel: 'snapshot',
  },
};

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

const DELETE_MONTH_OPTIONS = [
  { value: 'ALL', label: 'Semua Bulan' },
  { value: '01', label: '01_JAN' },
  { value: '02', label: '02_FEB' },
  { value: '03', label: '03_MAR' },
  { value: '04', label: '04_APR' },
  { value: '05', label: '05_MEI' },
  { value: '06', label: '06_JUN' },
  { value: '07', label: '07_JUL' },
  { value: '08', label: '08_AGU' },
  { value: '09', label: '09_SEP' },
  { value: '10', label: '10_OKT' },
  { value: '11', label: '11_NOV' },
  { value: '12', label: '12_DES' },
] as const;

type MonitoringDeleteTargetNodeId =
  | 'mst-sales'
  | 'mst-harga'
  | 'mst-stok'
  | 'mst-member'
  | 'mst-social-media'
  | 'mst-event-cs'
  | 'mst-product'
  | 'mst-tag-product';

const SUBMENU_KIND_BY_NODE_ID: Partial<Record<MonitoringDeleteTargetNodeId, MasterSubmenuKind>> = {
  'mst-member': 'master-member',
  'mst-social-media': 'master-social-media',
  'mst-event-cs': 'master-event-cs',
  'mst-tag-product': 'master-tag-product',
};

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
    itemTargets,
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    uploadLogs,
    accessibleBranches,
    filters,
    dateBounds,
    currentUser,
    openModule,
    navigateToMasterImport,
    deleteUploadLog,
    deleteMasterDataByPeriod,
    ensureFullProductDailyPrices,
    pushToast,
  } = useRetailStore();

  const canImport = currentUser?.permissions.canImport ?? false;
  const canExport = currentUser?.permissions.canExport ?? false;
  const canClearData = currentUser?.permissions.canClearData ?? false;

  const { invalidateSubmenu } = useMasterCache();
  const {
    data: cachedMonitoring,
    isInitialLoading,
    isRefreshing,
    lastFetchedAtISO,
    refresh,
  } = useMasterSubmenuCache<MasterMonitoringCachedPayload>('mst-monitoring');

  const [activeSubTab, setActiveSubTab] = useState<MonitoringSubTab>('monitoring');
  const [yearFilter, setYearFilter] = useState<string>('all');
  const [kindFilter, setKindFilter] = useState<KindFilter>('all');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [fileListKindFilter, setFileListKindFilter] = useState<'all' | ImportKind>('all');

  // Period-based delete modal state for Monitoring Master Data cards (Sales s/d Tag Product)
  const [deleteTarget, setDeleteTarget] = useState<{
    nodeId: MonitoringDeleteTargetNodeId;
    label: string;
  } | null>(null);
  const [deleteYear, setDeleteYear] = useState<string>('ALL');
  const [deleteMonth, setDeleteMonth] = useState<string>('ALL');
  const [isDeletingPeriod, setIsDeletingPeriod] = useState<boolean>(false);

  useEffect(() => {
    if (deleteTarget?.nodeId === 'mst-harga') {
      void ensureFullProductDailyPrices();
    }
  }, [deleteTarget?.nodeId, ensureFullProductDailyPrices]);

  const [expandedYears, setExpandedYears] = useState<Record<string, boolean>>({});
  const [expandedMonths, setExpandedMonths] = useState<Record<string, boolean>>({});
  const LOG_PAGE_SIZE = 50;
  const [logPage, setLogPage] = useState<number>(1);

  const emptyStoredDs = useMemo<StoredMasterDataset>(
    () => ({ headers: [], rows: [], updatedAtISO: '' }),
    []
  );

  const getSubmenuDatasetByNode = (nodeId: MonitoringDeleteTargetNodeId): StoredMasterDataset => {
    if (nodeId === 'mst-member') return cachedMonitoring?.memberRows ?? emptyStoredDs;
    if (nodeId === 'mst-social-media') return cachedMonitoring?.socialRows ?? emptyStoredDs;
    if (nodeId === 'mst-event-cs') return cachedMonitoring?.eventCsRows ?? emptyStoredDs;
    if (nodeId === 'mst-tag-product') return cachedMonitoring?.tagProductRows ?? emptyStoredDs;
    return emptyStoredDs;
  };

  // Compute available years for the currently selected delete card using useMemo
  const deleteModalAvailableYears = useMemo<string[]>(() => {
    if (!deleteTarget) return [];
    const yrSet = new Set<string>();
    const addYr = (iso?: string) => {
      if (iso && /^\d{4}/.test(iso)) yrSet.add(iso.slice(0, 4));
    };

    if (deleteTarget.nodeId === 'mst-sales') {
      transactions.forEach((tx) => addYr(tx.dateISO));
      dailyPerfRecords.forEach((r) => addYr(r.dateISO));
    } else if (deleteTarget.nodeId === 'mst-harga') {
      products.forEach((p) => {
        if (p.dailyCostByDate) Object.keys(p.dailyCostByDate).forEach(addYr);
        if (p.dailySellPriceByDate) Object.keys(p.dailySellPriceByDate).forEach(addYr);
      });
      uploadLogs
        .filter((l) => l.importKind === 'master-harga')
        .forEach((l) => {
          addYr(l.uploadedAtISO);
          l.coveredDates?.forEach(addYr);
        });
    } else if (deleteTarget.nodeId === 'mst-stok') {
      dailyStockSnapshots.forEach((s) => addYr(s.dateISO));
    } else if (deleteTarget.nodeId === 'mst-product') {
      products.forEach((p) => {
        if (p.dailyCostByDate) Object.keys(p.dailyCostByDate).forEach(addYr);
        if (p.dailySellPriceByDate) Object.keys(p.dailySellPriceByDate).forEach(addYr);
      });
      uploadLogs
        .filter((l) => l.importKind === 'master-product' || l.importKind === 'targets')
        .forEach((l) => {
          addYr(l.uploadedAtISO);
          l.coveredDates?.forEach(addYr);
        });
    } else {
      const ds = getSubmenuDatasetByNode(deleteTarget.nodeId);
      const inspection = inspectStoredMasterDatasetPeriods(ds);
      inspection.availableYears.forEach((y) => yrSet.add(y));
    }

    if (yrSet.size === 0) {
      addYr(dateBounds.endISO);
      yrSet.add(String(new Date().getFullYear()));
    }
    return Array.from(yrSet).sort((a, b) => Number(b) - Number(a));
  }, [
    deleteTarget,
    transactions,
    dailyPerfRecords,
    products,
    dailyStockSnapshots,
    uploadLogs,
    cachedMonitoring,
    dateBounds.endISO,
  ]);

  // Compute live deletion impact preview using useMemo
  const deleteModalPreview = useMemo<{
    count: number;
    headline: string;
    note?: string;
  }>(() => {
    if (!deleteTarget) return { count: 0, headline: '' };
    const isAll = deleteYear === 'ALL' && deleteMonth === 'ALL';
    const monthLabel =
      DELETE_MONTH_OPTIONS.find((m) => m.value === deleteMonth)?.label ?? deleteMonth;
    const periodText = isAll
      ? 'Semua Tahun & Semua Bulan'
      : deleteYear !== 'ALL' && deleteMonth !== 'ALL'
        ? `${monthLabel} ${deleteYear}`
        : deleteYear !== 'ALL'
          ? `Tahun ${deleteYear} (Semua Bulan)`
          : `${monthLabel} (Semua Tahun)`;

    if (deleteTarget.nodeId === 'mst-sales') {
      const txCount = transactions.filter((tx) =>
        matchesYearMonthPeriod(tx.dateISO, deleteYear, deleteMonth)
      ).length;
      const perfCount = dailyPerfRecords.filter((r) =>
        matchesYearMonthPeriod(r.dateISO, deleteYear, deleteMonth)
      ).length;
      const total = txCount + perfCount;
      return {
        count: total,
        headline:
          total > 0
            ? `${txCount.toLocaleString('id-ID')} invoice & ${perfCount.toLocaleString('id-ID')} baris performa harian akan dihapus untuk ${periodText}.`
            : `Tidak ada data Sales yang cocok pada periode ${periodText}.`,
        note:
          total > 0
            ? 'Seluruh report Net Sales, SPD/STD/APC, GM%, dan KPI akan otomatis dihitung ulang secara bersih setelah penghapusan.'
            : undefined,
      };
    }

    if (deleteTarget.nodeId === 'mst-harga') {
      let dailyEntries = 0;
      let skuSet = 0;
      let flatPriced = 0;
      products.forEach((p) => {
        let hit = false;
        if (p.dailyCostByDate) {
          Object.keys(p.dailyCostByDate).forEach((d) => {
            if (matchesYearMonthPeriod(d, deleteYear, deleteMonth)) {
              dailyEntries += 1;
              hit = true;
            }
          });
        }
        if (p.dailySellPriceByDate) {
          Object.keys(p.dailySellPriceByDate).forEach((d) => {
            if (matchesYearMonthPeriod(d, deleteYear, deleteMonth)) {
              dailyEntries += 1;
              hit = true;
            }
          });
        }
        if (p.costPrice > 0 || p.sellPrice > 0) flatPriced += 1;
        if (hit) skuSet += 1;
      });
      const count = isAll ? dailyEntries + flatPriced : dailyEntries;
      return {
        count,
        headline: isAll
          ? `${flatPriced.toLocaleString('id-ID')} SKU berharga & ${dailyEntries.toLocaleString('id-ID')} entri harga harian akan dikosongkan (${periodText}).`
          : dailyEntries > 0
            ? `${dailyEntries.toLocaleString('id-ID')} entri HPP/Harga Jual harian pada ${skuSet.toLocaleString('id-ID')} SKU akan dihapus untuk ${periodText}.`
            : `Tidak ada entri harga harian yang cocok pada periode ${periodText}.`,
        note:
          !isAll && dailyEntries === 0 && flatPriced > 0
            ? 'Data harga saat ini tersimpan sebagai harga flat tanpa tanggal. Pilih "Semua Tahun" & "Semua Bulan" untuk mengosongkan harga flat.'
            : count > 0
              ? 'Perhitungan HPP & GM% pada seluruh laporan akan otomatis disesuaikan ulang.'
              : undefined,
      };
    }

    if (deleteTarget.nodeId === 'mst-stok') {
      const snapCount = dailyStockSnapshots.filter((s) =>
        matchesYearMonthPeriod(s.dateISO, deleteYear, deleteMonth)
      ).length;
      return {
        count: snapCount,
        headline:
          snapCount > 0
            ? `${snapCount.toLocaleString('id-ID')} snapshot stok harian akan dihapus untuk ${periodText}.`
            : `Tidak ada snapshot stok yang cocok pada periode ${periodText}.`,
        note:
          snapCount > 0
            ? 'Saldo stok aktif per cabang akan diperbarui mengikuti snapshot terbaru yang tersisa.'
            : undefined,
      };
    }

    if (deleteTarget.nodeId === 'mst-product') {
      if (isAll) {
        return {
          count: products.length,
          headline: `${products.length.toLocaleString('id-ID')} Master Produk & ${itemTargets.length.toLocaleString('id-ID')} Target Item akan dikosongkan.`,
          note: 'Katalog produk dan target item akan dibersihkan penuh.',
        };
      }
      const matchedLogs = uploadLogs.filter(
        (l) =>
          (l.importKind === 'master-product' || l.importKind === 'targets') &&
          ((l.coveredDates?.some((d) => matchesYearMonthPeriod(d, deleteYear, deleteMonth)) ??
            false) ||
            matchesYearMonthPeriod(l.uploadedAtISO.slice(0, 10), deleteYear, deleteMonth))
      );
      let datedMatched = 0;
      products.forEach((p) => {
        const allDates = [
          ...Object.keys(p.dailyCostByDate ?? {}),
          ...Object.keys(p.dailySellPriceByDate ?? {}),
        ];
        if (allDates.length > 0) {
          const hasMatch = allDates.some((d) => matchesYearMonthPeriod(d, deleteYear, deleteMonth));
          const hasOther = allDates.some((d) => !matchesYearMonthPeriod(d, deleteYear, deleteMonth));
          if (hasMatch && !hasOther) datedMatched += 1;
        }
      });
      const count = datedMatched > 0 ? datedMatched : matchedLogs.length > 0 ? products.length : 0;
      return {
        count,
        headline:
          count > 0
            ? `${count.toLocaleString('id-ID')} data Master Product akan dihapus untuk ${periodText}.`
            : `Tidak ada data Master Product yang cocok pada periode ${periodText}.`,
        note:
          count === 0 && products.length > 0
            ? 'Master Product bersifat katalog SKU tanpa tanggal transaksi. Pilih periode upload terkait atau pilih "Semua Tahun" & "Semua Bulan" untuk menghapus seluruh katalog.'
            : undefined,
      };
    }

    const ds = getSubmenuDatasetByNode(deleteTarget.nodeId);
    const { matchCount, usesUploadTimestampFallback } = countMatchingMasterDatasetRows(
      ds,
      deleteYear,
      deleteMonth
    );
    return {
      count: matchCount,
      headline:
        matchCount > 0
          ? `${matchCount.toLocaleString('id-ID')} baris data ${deleteTarget.label} akan dihapus untuk ${periodText}.`
          : `Tidak ada baris data ${deleteTarget.label} yang cocok pada periode ${periodText}.`,
      note: usesUploadTimestampFallback
        ? matchCount > 0
          ? 'Tabel ini tidak memiliki kolom tanggal per baris, sehingga pencocokan menggunakan periode pembaruan dataset terakhir.'
          : 'Tabel ini tidak memiliki kolom tanggal per baris. Pilih periode pembaruan dataset atau pilih "Semua Tahun" & "Semua Bulan" untuk mengosongkan.'
        : undefined,
    };
  }, [
    deleteTarget,
    deleteYear,
    deleteMonth,
    transactions,
    dailyPerfRecords,
    products,
    itemTargets,
    dailyStockSnapshots,
    uploadLogs,
    cachedMonitoring,
  ]);

  const handleOpenDeleteModal = (nodeId: MonitoringDeleteTargetNodeId, label: string) => {
    setDeleteTarget({ nodeId, label });
    const defaultYr = dateBounds.endISO?.slice(0, 4) || String(new Date().getFullYear());
    const defaultMo = dateBounds.endISO?.slice(5, 7) || 'ALL';
    setDeleteYear(defaultYr);
    setDeleteMonth(defaultMo);
  };

  const handleConfirmPeriodDelete = () => {
    if (!deleteTarget || isDeletingPeriod) return;
    setIsDeletingPeriod(true);
    try {
      const submenuKind = SUBMENU_KIND_BY_NODE_ID[deleteTarget.nodeId];
      if (submenuKind) {
        const res = deleteStoredMasterDatasetByPeriod(submenuKind, deleteYear, deleteMonth);
        const monthLabel =
          DELETE_MONTH_OPTIONS.find((m) => m.value === deleteMonth)?.label ?? deleteMonth;
        const periodText =
          deleteYear === 'ALL' && deleteMonth === 'ALL'
            ? 'Semua Periode'
            : deleteYear !== 'ALL' && deleteMonth !== 'ALL'
              ? `${monthLabel} ${deleteYear}`
              : deleteYear !== 'ALL'
                ? `Tahun ${deleteYear}`
                : `${monthLabel} (Semua Tahun)`;
        if (res.deletedCount > 0) {
          pushToast(
            `${res.deletedCount.toLocaleString('id-ID')} baris data ${deleteTarget.label} (${periodText}) berhasil dihapus`,
            'success'
          );
          window.dispatchEvent(new CustomEvent('mdmkt:global-refresh'));
        } else {
          pushToast(`Tidak ada data ${deleteTarget.label} pada periode ${periodText}`, 'info');
        }
      } else {
        deleteMasterDataByPeriod(
          deleteTarget.nodeId as 'mst-sales' | 'mst-harga' | 'mst-stok' | 'mst-product',
          deleteYear,
          deleteMonth
        );
      }

      invalidateSubmenu(deleteTarget.nodeId as MasterSubmenuCacheKey);
      invalidateSubmenu('mst-monitoring');
      refresh();
      setDeleteTarget(null);
    } finally {
      setIsDeletingPeriod(false);
    }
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

  // Map (DailyUploadKind, dateISO) -> UploadLogEntry[]
  const logsByKindAndDate = useMemo(() => {
    const map = new Map<string, UploadLogEntry[]>();
    uploadLogs.forEach((log) => {
      if (
        log.importKind !== 'customer-invoices' &&
        log.importKind !== 'daily-sales-perf' &&
        log.importKind !== 'daily-stock' &&
        log.importKind !== 'oos-report'
      ) {
        return;
      }
      const mappedKind: DailyUploadKind =
        log.importKind === 'oos-report' ? 'daily-stock' : log.importKind;
      log.coveredDates.forEach((dateISO) => {
        const key = `${mappedKind}::${dateISO}`;
        const existing = map.get(key);
        if (existing) {
          existing.push(log);
        } else {
          map.set(key, [log]);
        }
      });
    });
    return map;
  }, [uploadLogs]);

  // Collect all active YYYY-MM month keys to monitor
  const allMonthKeys = useMemo(() => {
    const monthSet = new Set<string>();
    const addDate = (iso?: string) => {
      if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
        monthSet.add(iso.slice(0, 7));
      }
    };

    liveCountMaps.invoiceCounts.forEach((_, d) => addDate(d));
    liveCountMaps.perfCounts.forEach((_, d) => addDate(d));
    liveCountMaps.stockCounts.forEach((_, d) => addDate(d));
    uploadLogs.forEach((log) => log.coveredDates.forEach((d) => addDate(d)));

    addDate(dateBounds.startISO);
    addDate(dateBounds.endISO);
    addDate(REFERENCE_TODAY_ISO);

    return Array.from(monthSet).sort((a, b) => b.localeCompare(a));
  }, [liveCountMaps, uploadLogs, dateBounds]);

  // Build complete Year -> Month -> Date hierarchy before view filters
  const fullHierarchy = useMemo<YearGroup[]>(() => {
    const yearMap = new Map<string, MonthGroup[]>();

    allMonthKeys.forEach((monthKey) => {
      const [yearStr, monthStr] = monthKey.split('-');
      const yearNum = Number(yearStr);
      const monthNum = Number(monthStr);
      if (!yearNum || !monthNum) return;

      const totalDays = getDaysInMonth(yearNum, monthNum);
      const dates: DateStatusRow[] = [];
      let invoiceUploadedDays = 0;
      let perfUploadedDays = 0;
      let stockUploadedDays = 0;
      const monthFileIds = new Set<string>();

      for (let d = 1; d <= totalDays; d++) {
        const dayStr = String(d).padStart(2, '0');
        const dateISO = `${monthKey}-${dayStr}`;

        const invCount = liveCountMaps.invoiceCounts.get(dateISO) ?? 0;
        const invFiles = logsByKindAndDate.get(`customer-invoices::${dateISO}`) ?? [];
        const perfCount = liveCountMaps.perfCounts.get(dateISO) ?? 0;
        const perfFiles = logsByKindAndDate.get(`daily-sales-perf::${dateISO}`) ?? [];
        const stockCount = liveCountMaps.stockCounts.get(dateISO) ?? 0;
        const stockFiles = logsByKindAndDate.get(`daily-stock::${dateISO}`) ?? [];

        const invUploaded = invCount > 0;
        const perfUploaded = perfCount > 0;
        const stockUploaded = stockCount > 0;

        if (invUploaded) invoiceUploadedDays += 1;
        if (perfUploaded) perfUploadedDays += 1;
        if (stockUploaded) stockUploadedDays += 1;

        const fileMap = new Map<string, UploadLogEntry>();
        const activeFiles = [
          ...(invUploaded ? invFiles : []),
          ...(perfUploaded ? perfFiles : []),
          ...(stockUploaded ? stockFiles : []),
        ];
        activeFiles.forEach((f) => {
          fileMap.set(f.id, f);
          monthFileIds.add(f.id);
        });

        const invStores = Array.from(liveCountMaps.invoiceStores.get(dateISO) ?? []).sort((a, b) =>
          a.localeCompare(b, 'id')
        );
        const perfStores = Array.from(liveCountMaps.perfStores.get(dateISO) ?? []).sort((a, b) =>
          a.localeCompare(b, 'id')
        );
        const stockStores = Array.from(liveCountMaps.stockStores.get(dateISO) ?? []).sort((a, b) =>
          a.localeCompare(b, 'id')
        );

        dates.push({
          dateISO,
          dayNumber: dayStr,
          dayName: getDayNameID(dateISO),
          invoice: {
            uploaded: invUploaded,
            rowCount: invCount,
            storeNames: invStores,
            files: invFiles,
          },
          dailyPerf: {
            uploaded: perfUploaded,
            rowCount: perfCount,
            storeNames: perfStores,
            files: perfFiles,
          },
          dailyStock: {
            uploaded: stockUploaded,
            rowCount: stockCount,
            storeNames: stockStores,
            files: stockFiles,
          },
          relatedFiles: Array.from(fileMap.values()),
        });
      }

      const monthGroup: MonthGroup = {
        monthKey,
        year: yearStr,
        monthIndex: monthNum,
        monthLabel: `${MONTHS_FULL_ID[monthNum - 1] ?? monthStr} ${yearStr}`,
        totalDays,
        invoiceUploadedDays,
        perfUploadedDays,
        stockUploadedDays,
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
      .map(([year, months]) => ({
        year,
        totalDays: months.reduce((s, m) => s + m.totalDays, 0),
        invoiceUploadedDays: months.reduce((s, m) => s + m.invoiceUploadedDays, 0),
        perfUploadedDays: months.reduce((s, m) => s + m.perfUploadedDays, 0),
        stockUploadedDays: months.reduce((s, m) => s + m.stockUploadedDays, 0),
        months: months.sort((a, b) => b.monthIndex - a.monthIndex),
      }));
  }, [allMonthKeys, liveCountMaps, logsByKindAndDate]);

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

  // Apply interactive Year, File Type, Status, and Search filters to the hierarchy
  const filteredHierarchy = useMemo<YearGroup[]>(() => {
    const q = searchTerm.trim().toLowerCase();

    const matchesStatusForKind = (row: DateStatusRow): boolean => {
      if (statusFilter === 'all') return true;
      const checkKinds: DailyUploadKind[] =
        kindFilter === 'all'
          ? ['customer-invoices', 'daily-sales-perf', 'daily-stock']
          : [kindFilter];

      const statuses = checkKinds.map((k) => {
        if (k === 'customer-invoices') return row.invoice.uploaded;
        if (k === 'daily-sales-perf') return row.dailyPerf.uploaded;
        return row.dailyStock.uploaded;
      });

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
  }, [fullHierarchy, yearFilter, kindFilter, statusFilter, searchTerm]);

  // Overall KPI Summary metrics across monitored months
  const summaryStats = useMemo(() => {
    const totalDays = fullHierarchy.reduce((s, y) => s + y.totalDays, 0);
    const invDays = fullHierarchy.reduce((s, y) => s + y.invoiceUploadedDays, 0);
    const perfDays = fullHierarchy.reduce((s, y) => s + y.perfUploadedDays, 0);
    const stockDays = fullHierarchy.reduce((s, y) => s + y.stockUploadedDays, 0);
    const activeUniqueDates = new Set<string>([
      ...Array.from(liveCountMaps.invoiceCounts.keys()),
      ...Array.from(liveCountMaps.perfCounts.keys()),
      ...Array.from(liveCountMaps.stockCounts.keys()),
    ]).size;

    return {
      totalFiles: uploadLogs.length,
      totalRowsLogged: uploadLogs.reduce((s, l) => s + l.rowCount, 0),
      totalDays,
      activeUniqueDates,
      invDays,
      invPct: totalDays > 0 ? (invDays / totalDays) * 100 : 0,
      perfDays,
      perfPct: totalDays > 0 ? (perfDays / totalDays) * 100 : 0,
      stockDays,
      stockPct: totalDays > 0 ? (stockDays / totalDays) * 100 : 0,
    };
  }, [fullHierarchy, liveCountMaps, uploadLogs]);

  // Filtered uploaded file list
  const filteredUploadLogs = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return uploadLogs.filter((log) => {
      if (fileListKindFilter !== 'all' && log.importKind !== fileListKindFilter) return false;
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

  useEffect(() => {
    setLogPage(1);
  }, [fileListKindFilter, searchTerm, uploadLogs.length]);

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
      'Status Sales Invoice',
      'Jumlah Invoice',
      'Status SPD STD APC',
      'Baris SPD STD APC',
      'Status Stok Harian',
      'Baris Stok Harian',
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
            row.invoice.uploaded ? 'Sudah Upload' : 'Belum Upload',
            row.invoice.rowCount,
            row.dailyPerf.uploaded ? 'Sudah Upload' : 'Belum Upload',
            row.dailyPerf.rowCount,
            row.dailyStock.uploaded ? 'Sudah Upload' : 'Belum Upload',
            row.dailyStock.rowCount,
            row.relatedFiles.map((f) => f.fileName).join(' | ') || '-',
          ]);
        });
      });
    });
    exportToCSV(`monitoring-upload-${REFERENCE_TODAY_ISO}.csv`, headers, rows);
  };

  const showInvoiceCol = kindFilter === 'all' || kindFilter === 'customer-invoices';
  const showPerfCol = kindFilter === 'all' || kindFilter === 'daily-sales-perf';
  const showStockCol = kindFilter === 'all' || kindFilter === 'daily-stock';

  const renderDateCell = (cell: CellStatus, kind: DailyUploadKind) => {
    const meta = DAILY_KIND_META[kind];
    if (cell.uploaded) {
      const storeCount = cell.storeNames.length;
      const detailTooltip = `${cell.rowCount.toLocaleString('id-ID')} ${meta.unitLabel}${
        cell.files.length > 0 ? ` · ${cell.files[0].fileName}` : ''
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
              {cell.storeNames.map((storeName) => (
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
              {cell.rowCount.toLocaleString('id-ID')} {meta.unitLabel}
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
            onClick={() => navigateToMasterImport(kind)}
            className="px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 transition-colors whitespace-nowrap shrink-0"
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
          <p className="text-xs sm:text-sm text-slate-500 dark:text-slate-400 mt-0.5">
            Daftar file hasil upload dan cek status upload per Tahun, Bulan &amp; Tanggal terpisah per jenis file · Scope: {activeBranchScopeLabel}
          </p>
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

      {/* Sub-menu Navigation Tabs */}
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
            {allMonthKeys.length} bulan kalender terpantau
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

      {/* Monitoring Status Master Data (Submenu Sales s/d Tag Product) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4 sm:p-5 space-y-3.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-base font-bold text-slate-900 dark:text-white">
              Monitoring Master Data (Sales s/d Tag Product)
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Status kelengkapan dan jumlah baris aktif dari masing-masing submenu Master Data
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          {(() => {
            const latestLogFor = (kinds: ImportKind[]) =>
              uploadLogs.find((l) => kinds.includes(l.importKind));

            const emptyDs = { headers: [], rows: [], updatedAtISO: '' };
            const explicitPerfCount =
              cachedMonitoring?.explicitPerfCount ??
              dailyPerfRecords.filter((r) => r.source !== 'tx-aggregated').length;
            const memberData = cachedMonitoring?.memberRows ?? emptyDs;
            const socialData = cachedMonitoring?.socialRows ?? emptyDs;
            const eventCsData = cachedMonitoring?.eventCsRows ?? emptyDs;
            const tagProductData = cachedMonitoring?.tagProductRows ?? emptyDs;
            const hargaCount = products.filter((p) => p.sellPrice > 0 || p.costPrice > 0).length;

            const masterItems: Array<{
              nodeId: MonitoringDeleteTargetNodeId;
              label: string;
              countText: string;
              hasData: boolean;
              lastLog?: UploadLogEntry;
            }> = [
              {
                nodeId: 'mst-sales',
                label: 'Sales',
                countText: `${transactions.length.toLocaleString('id-ID')} inv · ${explicitPerfCount.toLocaleString('id-ID')} SPD`,
                hasData: transactions.length > 0 || explicitPerfCount > 0,
                lastLog: latestLogFor(['customer-invoices', 'daily-sales-perf']),
              },
              {
                nodeId: 'mst-harga',
                label: 'Harga',
                countText: `${hargaCount.toLocaleString('id-ID')} SKU berharga`,
                hasData: hargaCount > 0,
                lastLog: latestLogFor(['master-harga']),
              },
              {
                nodeId: 'mst-stok',
                label: 'Stok',
                countText: `${dailyStockSnapshots.length.toLocaleString('id-ID')} snapshot`,
                hasData: dailyStockSnapshots.length > 0,
                lastLog: latestLogFor(['daily-stock']),
              },
              {
                nodeId: 'mst-member',
                label: 'Member',
                countText: `${memberData.rows.length.toLocaleString('id-ID')} member`,
                hasData: memberData.rows.length > 0,
                lastLog: latestLogFor(['master-member']),
              },
              {
                nodeId: 'mst-social-media',
                label: 'Social Media',
                countText: `${socialData.rows.length.toLocaleString('id-ID')} akun`,
                hasData: socialData.rows.length > 0,
                lastLog: latestLogFor(['master-social-media']),
              },
              {
                nodeId: 'mst-event-cs',
                label: 'Event & CS',
                countText: `${eventCsData.rows.length.toLocaleString('id-ID')} item`,
                hasData: eventCsData.rows.length > 0,
                lastLog: latestLogFor(['master-event-cs']),
              },
              {
                nodeId: 'mst-product',
                label: 'Product',
                countText: `${products.length.toLocaleString('id-ID')} SKU · ${itemTargets.length} target`,
                hasData: products.length > 0,
                lastLog: latestLogFor(['master-product', 'targets']),
              },
              {
                nodeId: 'mst-tag-product',
                label: 'Tag Product',
                countText: `${tagProductData.rows.length.toLocaleString('id-ID')} tag`,
                hasData: tagProductData.rows.length > 0,
                lastLog: latestLogFor(['master-tag-product']),
              },
            ];

            return masterItems.map((item) => (
              <div
                key={item.nodeId}
                className="rounded-xl border border-slate-200/80 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-800/40 p-3.5 flex flex-col justify-between gap-2.5"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="text-xs font-bold text-slate-900 dark:text-white truncate">
                      {item.label}
                    </div>
                    <div className="text-[11px] font-mono-num text-slate-500 dark:text-slate-400 mt-0.5 truncate">
                      {item.countText}
                    </div>
                  </div>
                  <span
                    className={`inline-flex items-center gap-1 text-[11px] font-semibold whitespace-nowrap shrink-0 ${
                      item.hasData
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {item.hasData ? (
                      <>
                        <CheckCircle2 className="w-3.5 h-3.5" />
                        <span>Terisi</span>
                      </>
                    ) : (
                      <>
                        <AlertCircle className="w-3.5 h-3.5" />
                        <span>Belum Upload</span>
                      </>
                    )}
                  </span>
                </div>

                <div className="flex items-center justify-between gap-2 pt-1.5 border-t border-slate-200/60 dark:border-slate-700/60">
                  <div
                    className="text-[11px] text-slate-400 truncate min-w-0"
                    title={item.lastLog?.fileName || 'Belum ada riwayat upload file'}
                  >
                    {item.lastLog
                      ? `${item.lastLog.fileName}`
                      : item.hasData
                        ? 'Data master aktif'
                        : 'Belum ada file'}
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    {canClearData && (
                      <button
                        type="button"
                        onClick={() => handleOpenDeleteModal(item.nodeId, item.label)}
                        disabled={!item.hasData}
                        title={`Hapus data ${item.label} berdasarkan Bulan & Tahun`}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg border border-rose-200/80 dark:border-rose-900/70 bg-rose-50/70 dark:bg-rose-950/40 text-[11px] font-semibold text-rose-700 dark:text-rose-300 hover:bg-rose-100 dark:hover:bg-rose-950/70 disabled:opacity-40 disabled:cursor-not-allowed transition-colors whitespace-nowrap"
                      >
                        <Trash2 className="w-3 h-3" />
                        <span>Hapus Data</span>
                      </button>
                    )}
                    {canImport && (
                      <button
                        type="button"
                        onClick={() => openModule('master', item.nodeId)}
                        className="text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline whitespace-nowrap shrink-0"
                      >
                        Upload →
                      </button>
                    )}
                  </div>
                </div>
              </div>
            ));
          })()}
        </div>
      </div>

      {/* Section 1: Tabel Hierarki Tahun -> Bulan -> Tanggal */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 overflow-hidden">
        <div className="p-4 sm:p-5 border-b border-slate-100 dark:border-slate-800 space-y-3.5">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <CalendarCheck2 className="w-5 h-5 text-[#F9A602] shrink-0" />
              <div>
                <h2 className="font-display text-base font-bold text-slate-900 dark:text-white">
                  Cek Status Upload Per Tanggal (Tahun → Bulan → Tanggal)
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Klik baris Tahun atau Bulan untuk membuka rincian status upload per tanggal dan per jenis file
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleExpandAll}
                className="px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap shrink-0"
              >
                Buka Semua
              </button>
              <button
                type="button"
                onClick={handleCollapseAll}
                className="px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap shrink-0"
              >
                Tutup Semua
              </button>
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
                  buttonClassName="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-slate-700 dark:text-slate-200 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}

            <div className="inline-flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
              {(
                [
                  { id: 'all', label: 'Semua Jenis' },
                  { id: 'customer-invoices', label: 'Sales Invoice' },
                  { id: 'daily-sales-perf', label: 'SPD, STD & APC' },
                  { id: 'daily-stock', label: 'Stok Harian' },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setKindFilter(item.id)}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 ${
                    kindFilter === item.id
                      ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                      : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            <div className="inline-flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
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
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 ${
                    statusFilter === item.id
                      ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                      : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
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
                className="w-full pl-8 pr-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs text-slate-800 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-[#F9A602]"
              />
            </div>
          </div>
        </div>

        {/* Hierarchical Table */}
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse min-w-[780px]">
            <thead>
              <tr className="border-b border-slate-200/80 dark:border-slate-800 bg-slate-50/80 dark:bg-slate-800/60 text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                <th className="py-3 px-4 w-[240px]">Periode (Tahun / Bulan / Tanggal)</th>
                {showInvoiceCol && <th className="py-3 px-4">Sales Invoice</th>}
                {showPerfCol && <th className="py-3 px-4">SPD, STD &amp; APC</th>}
                {showStockCol && <th className="py-3 px-4">Stok Harian</th>}
                <th className="py-3 px-4">File Upload Terkait</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80 text-xs">
              {filteredHierarchy.length === 0 ? (
                <tr>
                  <td colSpan={5} className="py-10 text-center text-slate-500 dark:text-slate-400">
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
                        className="bg-slate-50/90 dark:bg-slate-800/50 hover:bg-slate-100/80 dark:hover:bg-slate-800 cursor-pointer transition-colors"
                      >
                        <td className="py-3 px-4">
                          <div className="flex items-center gap-2 font-display text-sm font-bold text-slate-900 dark:text-white">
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
                        {showInvoiceCol && (
                          <td className="py-3 px-4">
                            {renderGroupProgressCell(yg.invoiceUploadedDays, yg.totalDays)}
                          </td>
                        )}
                        {showPerfCol && (
                          <td className="py-3 px-4">
                            {renderGroupProgressCell(yg.perfUploadedDays, yg.totalDays)}
                          </td>
                        )}
                        {showStockCol && (
                          <td className="py-3 px-4">
                            {renderGroupProgressCell(yg.stockUploadedDays, yg.totalDays)}
                          </td>
                        )}
                        <td className="py-3 px-4 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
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
                                className="bg-white dark:bg-slate-900 hover:bg-indigo-50/40 dark:hover:bg-slate-800/40 cursor-pointer transition-colors"
                              >
                                <td className="py-2.5 pl-9 pr-4">
                                  <div className="flex items-center gap-2 font-semibold text-slate-800 dark:text-slate-100">
                                    {monthOpen ? (
                                      <ChevronDown className="w-4 h-4 text-[#F9A602] shrink-0" />
                                    ) : (
                                      <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                                    )}
                                    <span>{mg.monthLabel}</span>
                                    <span className="text-[11px] font-normal text-slate-400 font-mono-num">
                                      ({mg.dates.length} tgl)
                                    </span>
                                  </div>
                                </td>
                                {showInvoiceCol && (
                                  <td className="py-2.5 px-4">
                                    {renderGroupProgressCell(mg.invoiceUploadedDays, mg.totalDays)}
                                  </td>
                                )}
                                {showPerfCol && (
                                  <td className="py-2.5 px-4">
                                    {renderGroupProgressCell(mg.perfUploadedDays, mg.totalDays)}
                                  </td>
                                )}
                                {showStockCol && (
                                  <td className="py-2.5 px-4">
                                    {renderGroupProgressCell(mg.stockUploadedDays, mg.totalDays)}
                                  </td>
                                )}
                                <td className="py-2.5 px-4 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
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
                                    className="bg-slate-50/30 dark:bg-slate-950/30 hover:bg-slate-50 dark:hover:bg-slate-800/30 transition-colors"
                                  >
                                    <td className="py-2.5 pl-14 pr-4 whitespace-nowrap">
                                      <div className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                                        {formatDateID(row.dateISO)}
                                      </div>
                                      <div className="text-[11px] text-slate-400">
                                        {row.dayName} · <span className="font-mono-num">{row.dateISO}</span>
                                      </div>
                                    </td>
                                    {showInvoiceCol && (
                                      <td className="py-2.5 px-4">
                                        {renderDateCell(row.invoice, 'customer-invoices')}
                                      </td>
                                    )}
                                    {showPerfCol && (
                                      <td className="py-2.5 px-4">
                                        {renderDateCell(row.dailyPerf, 'daily-sales-perf')}
                                      </td>
                                    )}
                                    {showStockCol && (
                                      <td className="py-2.5 px-4">
                                        {renderDateCell(row.dailyStock, 'daily-stock')}
                                      </td>
                                    )}
                                    <td className="py-2.5 px-4">
                                      {row.relatedFiles.length > 0 ? (
                                        <div className="space-y-0.5">
                                          {row.relatedFiles.slice(0, 2).map((f) => (
                                            <div
                                              key={f.id}
                                              className="text-[11px] text-slate-700 dark:text-slate-200 truncate max-w-[240px]"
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
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Riwayat seluruh file Excel/CSV yang diimpor melalui Master → Import Data ({filteredUploadLogs.length} file)
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              value={fileListKindFilter}
              onChange={(e) => setFileListKindFilter(e.target.value as 'all' | ImportKind)}
              aria-label="Filter Jenis File Riwayat"
              className="px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200"
            >
              <option value="all">Semua Jenis File</option>
              <option value="customer-invoices">Sales Invoice</option>
              <option value="daily-sales-perf">SPD, STD &amp; APC</option>
              <option value="master-harga">Master Harga</option>
              <option value="daily-stock">Stok Harian</option>
              <option value="oos-report">Report OOS (Stok 0)</option>
              <option value="master-member">Master Member</option>
              <option value="master-social-media">Master Social Media</option>
              <option value="master-event-cs">Master Event &amp; CS</option>
              <option value="master-product">Master Produk</option>
              <option value="targets">Target Item &amp; SPD</option>
              <option value="master-tag-product">Master Tag Product</option>
            </select>
          </div>
        </div>

        {filteredUploadLogs.length === 0 ? (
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
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse min-w-[820px]">
              <thead>
                <tr className="border-b border-slate-200/80 dark:border-slate-800 bg-slate-50/80 dark:bg-slate-800/60 text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                  <th className="py-3 px-4">Waktu Upload</th>
                  <th className="py-3 px-4">Nama File</th>
                  <th className="py-3 px-4">Jenis File</th>
                  <th className="py-3 px-4">Cakupan Tanggal</th>
                  <th className="py-3 px-4">Volume &amp; Toko</th>
                  <th className="py-3 px-4">Pengupload</th>
                  {canClearData && <th className="py-3 px-4 text-right">Aksi</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80 text-xs">
                {paginatedUploadLogs.map((log) => {
                  const firstDate = log.coveredDates[0];
                  const lastDate = log.coveredDates[log.coveredDates.length - 1];
                  const dateRangeText =
                    log.coveredDates.length === 0
                      ? 'Non-harian (Master/Target)'
                      : firstDate === lastDate
                        ? `${formatDateID(firstDate)} · 1 hari`
                        : `${formatDateID(firstDate)} – ${formatDateID(lastDate)} · ${log.coveredDates.length} hari`;

                  return (
                    <tr
                      key={log.id}
                      className="hover:bg-slate-50/70 dark:hover:bg-slate-800/30 transition-colors"
                    >
                      <td className="py-3 px-4 font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {formatDateTimeID(log.uploadedAtISO)}
                      </td>
                      <td className="py-3 px-4">
                        <div className="font-semibold text-slate-900 dark:text-white truncate max-w-[260px]" title={log.fileName}>
                          {log.fileName}
                        </div>
                        <div className="text-[11px] text-slate-400">
                          Mode: {log.importMode === 'replace' ? 'Ganti Data Lama' : 'Gabung / Update'}
                        </div>
                      </td>
                      <td className="py-3 px-4 font-medium text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        {IMPORT_KIND_LABELS[log.importKind]}
                      </td>
                      <td className="py-3 px-4 font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        {dateRangeText}
                      </td>
                      <td className="py-3 px-4">
                        <div className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                          {log.rowCount.toLocaleString('id-ID')} baris
                        </div>
                        {log.branchLabels.length > 0 && (
                          <div className="text-[11px] text-slate-400 truncate max-w-[220px]" title={log.branchLabels.join(', ')}>
                            {log.branchLabels.slice(0, 3).join(', ')}
                            {log.branchLabels.length > 3 ? ` +${log.branchLabels.length - 3}` : ''}
                          </div>
                        )}
                      </td>
                      <td className="py-3 px-4 whitespace-nowrap">
                        <div className="font-medium text-slate-800 dark:text-slate-100">
                          {log.uploadedByName}
                        </div>
                        <div className="text-[11px] text-slate-400 font-mono-num">
                          @{log.uploadedByUsername}
                        </div>
                      </td>
                      {canClearData && (
                        <td className="py-3 px-4 text-right">
                          <button
                            type="button"
                            onClick={() => deleteUploadLog(log.id)}
                            aria-label={`Hapus log ${log.fileName}`}
                            className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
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

      {/* Modal Hapus Data per Periode (Bulan & Tahun) */}
      {deleteTarget && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-xs"
          onClick={() => !isDeletingPeriod && setDeleteTarget(null)}
        >
          <div
            className="w-full max-w-md rounded-2xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Header */}
            <div className="flex items-center justify-between gap-3 px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/90">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="w-9 h-9 rounded-xl bg-rose-100 dark:bg-rose-950/70 border border-rose-200 dark:border-rose-900 flex items-center justify-center shrink-0">
                  <Trash2 className="w-4 h-4 text-rose-600 dark:text-rose-400" />
                </div>
                <div className="min-w-0">
                  <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
                    Hapus Data — Master {deleteTarget.label}
                  </h3>
                  <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    Pilih periode Bulan &amp; Tahun yang ingin dihapus
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => !isDeletingPeriod && setDeleteTarget(null)}
                aria-label="Tutup modal hapus data"
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-[#EFEAD6] dark:hover:bg-slate-800 transition-colors"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Body */}
            <div className="p-5 space-y-4">
              <div className="space-y-1.5">
                <label className="flex items-center gap-1.5 text-xs font-bold text-[#5C4E0E] dark:text-slate-200">
                  <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400" />
                  <span>Periode (Tahun &amp; Bulan)</span>
                </label>
                {(() => {
                  const fallbackYr = Number(deleteModalAvailableYears[0]) || 2026;
                  const yrNum = deleteYear === 'ALL' ? fallbackYr : Number(deleteYear) || fallbackYr;
                  const range =
                    deleteMonth === 'ALL'
                      ? yearToRangeISO(yrNum)
                      : monthYearToRangeISO(yrNum, Number(deleteMonth) || 1);
                  const monthLabel =
                    DELETE_MONTH_OPTIONS.find((o) => o.value === deleteMonth)?.label ?? deleteMonth;
                  const label =
                    deleteYear === 'ALL' && deleteMonth === 'ALL'
                      ? 'Semua Tahun · Semua Bulan'
                      : deleteMonth === 'ALL'
                        ? `Tahun ${yrNum} · Semua Bulan`
                        : deleteYear === 'ALL'
                          ? `Semua Tahun · ${monthLabel}`
                          : undefined;
                  return (
                    <SingleCalendarRangePicker
                      startDate={range.startDate}
                      endDate={range.endDate}
                      align="left"
                      wrapperClassName="w-full"
                      displayLabel={label}
                      extraActionLabel="Semua Periode"
                      onExtraAction={() => {
                        setDeleteYear('ALL');
                        setDeleteMonth('ALL');
                      }}
                      onChangeRange={(startISO, endISO) => {
                        const s = extractYearMonthFromISO(startISO);
                        const e = extractYearMonthFromISO(endISO);
                        setDeleteYear(String(e.year));
                        if (s.year === e.year && s.month === 1 && e.month === 12) {
                          setDeleteMonth('ALL');
                        } else {
                          setDeleteMonth(String(e.month).padStart(2, '0'));
                        }
                      }}
                      buttonClassName="w-full inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors cursor-pointer"
                    />
                  );
                })()}
              </div>

              {/* Ringkasan Dampak Penghapusan */}
              <div
                className={`rounded-xl border p-3.5 space-y-1.5 ${
                  deleteModalPreview.count > 0
                    ? 'border-rose-200/90 dark:border-rose-900/70 bg-rose-50/70 dark:bg-rose-950/30'
                    : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/60'
                }`}
              >
                <div className="flex items-start gap-2">
                  <AlertTriangle
                    className={`w-4 h-4 shrink-0 mt-0.5 ${
                      deleteModalPreview.count > 0
                        ? 'text-rose-600 dark:text-rose-400'
                        : 'text-[#7A6A22] dark:text-slate-400'
                    }`}
                  />
                  <div className="space-y-1 text-xs">
                    <div
                      className={`font-semibold ${
                        deleteModalPreview.count > 0
                          ? 'text-rose-800 dark:text-rose-200'
                          : 'text-[#5C4E0E] dark:text-slate-200'
                      }`}
                    >
                      {deleteModalPreview.headline}
                    </div>
                    {deleteModalPreview.note && (
                      <p className="text-[11px] leading-relaxed text-slate-600 dark:text-slate-400">
                        {deleteModalPreview.note}
                      </p>
                    )}
                  </div>
                </div>
              </div>
            </div>

            {/* Footer */}
            <div className="flex items-center justify-end gap-2 px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60">
              <button
                type="button"
                onClick={() => setDeleteTarget(null)}
                disabled={isDeletingPeriod}
                className="px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFEAD6] dark:hover:bg-slate-700 transition-colors"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleConfirmPeriodDelete}
                disabled={isDeletingPeriod || deleteModalPreview.count === 0}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold shadow-xs disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>{isDeletingPeriod ? 'Menghapus...' : 'Konfirmasi Hapus'}</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
