import React, { useEffect, useMemo, useState } from 'react';
import {
  Wallet,
  ShoppingBag,
  ReceiptText,
  TrendingUp,
  ArrowUpRight,
  ArrowDownRight,
  FileDown,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { WorkspaceFilterBar } from '../common/WorkspaceFilterBar';
import { Branch, DisplayUnit, ItemTarget } from '../../types/retail';
import { addDaysUTCISO, computeLyDailyContributionRatio, resolveMappedLyDate } from '../../utils/hijriCalendar';
import { computeWeightedGmPct, resolveLineNsAndGp } from '../../utils/gmMetrics';
import {
  buildAuthoritativeSalesLedger,
  buildCanonicalDailyPerfRecords,
  deduplicateDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
  resolveTransactionNetSalesDpp,
} from '../../utils/salesDedup';
import {
  filterBranchesBySelection,
  formatBranchSelectionLabel,
  isAllBranchesSelected,
} from '../../utils/branchFilter';
import {
  formatDateID,
  formatIDR,
  formatMillionIDR,
  formatMonthYY,
  formatMonthYearID,
  formatNumber,
  formatPercent,
  formatReportAmount,
  formatShortDateID,
} from '../../utils/formatters';
import {
  computeDetailSalesData,
  DetailSortColumn,
  HierarchyFilters,
  HierarchyLevel,
} from '../../utils/salesDetailCalc';
import { exportSalesPerformPDF } from '../../utils/salesPerformPdf';
import {
  AnnualMonthPoint,
  AnnualSalesComparisonChart,
  SplinePoint,
  SplineSalesChart,
} from '../charts/InteractiveCharts';
import { SalesDetailReportSection } from './SalesDetailReportSection';
import {
  MASTER_TARGET_UPDATED_EVENT,
  MasterTargetStoreData,
  MasterTargetYearData,
  MonthCode,
  MonthlyTargetCell,
  hydrateMasterTargetFromApi,
  readMasterTargetStore,
} from '../../utils/masterTargetStorage';
import {
  MASTER_TARGET_GM_UPDATED_EVENT,
  MasterTargetGmConfig,
  TargetAllocationItemRow,
  TargetPlanningPeriodData,
  combineSameAndNewStoreItems,
  computeTargetItemDerived,
  loadMasterTargetGmConfigAsync,
  loadTargetPeriodData,
  readMasterTargetGmConfig,
  resolveTargetGmForRow,
} from '../../utils/promoMerchEngine';
import {
  ReportSlide,
  ReportSlideDeck,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';

interface StoreMtdYtdMetrics {
  branch: Branch;
  mtdLy2Ns: number;
  mtdLy2Gp: number;
  mtdLy1Ns: number;
  mtdLy1Gp: number;
  mtdLmNs: number;
  mtdLmGp: number;
  mtdCmNs: number;
  mtdCmGp: number;
  mtdTargetNs: number;
  mtdTargetGp: number;
  ytdPrev2Ns: number;
  ytdPrev2Gp: number;
  ytdPrev1Ns: number;
  ytdPrev1Gp: number;
  ytdCurrNs: number;
  ytdCurrGp: number;
  ytdTargetNs: number;
  ytdTargetGp: number;
}

function calcGrowthPct(curr: number, prev: number): number | null {
  if (prev <= 0) return null;
  return ((curr - prev) / prev) * 100;
}

function calcAchPct(curr: number, target: number): number {
  if (target <= 0) return 0;
  return (curr / target) * 100;
}

function calcGmPct(gp: number, ns: number): number {
  return computeWeightedGmPct(gp, ns);
}

function normalizeStoreTargetKey(raw: string): string {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/^(outlet|cabang|toko|store)\s+/i, '')
    .replace(/[^a-z0-9]+/g, '');
}

function getMasterTargetBranchCell(
  yearData: MasterTargetYearData | undefined,
  branch: Branch,
  monthCode: MonthCode
): MonthlyTargetCell | undefined {
  if (!yearData?.branches) return undefined;
  const direct = yearData.branches[branch.id]?.[monthCode];
  if (direct && (direct.ns > 0 || direct.gp > 0)) return direct;
  const nameNorm = normalizeStoreTargetKey(branch.name);
  const codeNorm = normalizeStoreTargetKey(branch.code ?? '');
  for (const key of Object.keys(yearData.branches)) {
    const kNorm = normalizeStoreTargetKey(key);
    if (kNorm && (kNorm === nameNorm || (codeNorm && kNorm === codeNorm))) {
      const cell = yearData.branches[key]?.[monthCode];
      if (cell && (cell.ns > 0 || cell.gp > 0)) return cell;
    }
  }
  return undefined;
}

function shiftMonthISO(baseISO: string, deltaMonths: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const targetMonthStart = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
  const lastDay = new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth() + 1, 0)
  ).getUTCDate();
  const clampedDay = Math.min(d, lastDay);
  return new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth(), clampedDay)
  )
    .toISOString()
    .slice(0, 10);
}

const SEASONAL_MONTH_WEIGHTS = [
  0.095, 0.275, 0.115, 0.055, 0.052, 0.078,
  0.062, 0.058, 0.054, 0.053, 0.051, 0.052,
];

const ANNUAL_MONTH_CODES = [
  '01_JAN',
  '02_FEB',
  '03_MAR',
  '04_APR',
  '05_MEI',
  '06_JUN',
  '07_JUL',
  '08_AGS',
  '09_SEPT',
  '10_OKT',
  '11_NOV',
  '12_DES',
];

const ANNUAL_MONTH_SHORT = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
];

function getDaysInMonthUTC(year: number, month1Based: number): number {
  return new Date(Date.UTC(year, month1Based, 0)).getUTCDate();
}

function diffDaysInclusiveISO(startISO: string, endISO: string): number {
  const s = new Date(`${startISO}T00:00:00Z`).getTime();
  const e = new Date(`${endISO}T00:00:00Z`).getTime();
  if (Number.isNaN(s) || Number.isNaN(e) || e < s) return 1;
  return Math.max(1, Math.round((e - s) / 86400000) + 1);
}

function allocateAnnualByMonth(
  annualTotal: number,
  pinnedMonthIdx?: number,
  pinnedMonthVal?: number
): number[] {
  if (annualTotal <= 0) return Array(12).fill(0);
  if (
    pinnedMonthIdx !== undefined &&
    pinnedMonthIdx >= 0 &&
    pinnedMonthIdx < 12 &&
    pinnedMonthVal !== undefined &&
    pinnedMonthVal > 0
  ) {
    const pinnedClamped = Math.min(annualTotal, pinnedMonthVal);
    const remaining = Math.max(0, annualTotal - pinnedClamped);
    const remainingWeightSum = SEASONAL_MONTH_WEIGHTS.reduce(
      (sum, w, idx) => (idx === pinnedMonthIdx ? sum : sum + w),
      0
    );
    return SEASONAL_MONTH_WEIGHTS.map((w, idx) => {
      if (idx === pinnedMonthIdx) return pinnedClamped;
      return remainingWeightSum > 0 ? (remaining * w) / remainingWeightSum : 0;
    });
  }
  const weightSum = SEASONAL_MONTH_WEIGHTS.reduce((s, w) => s + w, 0);
  return SEASONAL_MONTH_WEIGHTS.map((w) => (annualTotal * w) / weightSum);
}

export const SalesPerformView: React.FC = () => {
  const {
    accessibleBranches: branches,
    currentUser,
    products,
    targets,
    itemTargets,
    transactions,
    dailyPerfRecords,
    isTransactionsPartial,
    loadedTxFromDateISO,
    ensureTransactionRangesLoaded,
    histBaselines,
    filteredTransactions,
    filteredPerfRecords,
    usingImportedDailyPerf,
    kpiSummary,
    dateBounds,
    filters,
    settings,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
    setDisplayUnit,
    resolveItemHierarchy,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? false;

  const [overallChartMode, setOverallChartMode] = useState<'annual' | 'period'>('annual');
  const [chartGranularity, setChartGranularity] = useState<'auto' | 'daily' | 'monthly'>('auto');
  const [refreshTick, setRefreshTick] = useState(0);
  const [masterTargetStore, setMasterTargetStore] = useState<MasterTargetStoreData>(() =>
    readMasterTargetStore('store')
  );
  const [postedTargetPeriodData, setPostedTargetPeriodData] =
    useState<TargetPlanningPeriodData | null>(null);
  const [masterGmConfig, setMasterGmConfig] = useState<MasterTargetGmConfig | null>(() =>
    readMasterTargetGmConfig()
  );
  const [crossSyncTick, setCrossSyncTick] = useState(0);

  useEffect(() => {
    let active = true;
    const syncMasterGm = () => {
      void loadMasterTargetGmConfigAsync().then((cfg) => {
        if (active && cfg) setMasterGmConfig(cfg);
      });
    };
    syncMasterGm();
    const onGmUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterTargetGmConfig>)?.detail;
      if (detail && Array.isArray(detail.rules)) {
        setMasterGmConfig(detail);
      } else {
        syncMasterGm();
      }
    };
    const onGlobalRefresh = () => {
      setRefreshTick((t) => t + 1);
      syncMasterGm();
    };
    const onCrossModuleSync = () => setCrossSyncTick((t) => t + 1);
    window.addEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
    window.addEventListener('mdmkt:remote-sync', syncMasterGm);
    window.addEventListener('mdmkt:global-refresh', onGlobalRefresh);
    window.addEventListener('mdmkt:cross-module-sync', onCrossModuleSync);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
      window.removeEventListener('mdmkt:remote-sync', syncMasterGm);
      window.removeEventListener('mdmkt:global-refresh', onGlobalRefresh);
      window.removeEventListener('mdmkt:cross-module-sync', onCrossModuleSync);
    };
  }, []);

  useEffect(() => {
    setMasterTargetStore(readMasterTargetStore('store'));
    void hydrateMasterTargetFromApi('store').then(() => {
      setMasterTargetStore(readMasterTargetStore('store'));
    });
    const onMasterTargetUpdated = (ev: Event) => {
      const detailChannel = (ev as CustomEvent<{ channel?: string }>)?.detail?.channel;
      if (detailChannel && detailChannel !== 'store') return;
      setMasterTargetStore(readMasterTargetStore('store'));
    };
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, onMasterTargetUpdated);
    return () => window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, onMasterTargetUpdated);
  }, [refreshVersion, refreshTick]);

  const [detailGroupBy, setDetailGroupBy] = useState<HierarchyLevel>('subdept');
  const [detailSelectedLabels, setDetailSelectedLabels] = useState<string[] | null>(null);
  const [detailHierarchyFilters, setDetailHierarchyFilters] = useState<HierarchyFilters>({
    dept: [],
    subdept: [],
    category: [],
    subcategory: [],
    item: [],
  });
  const [detailSortCol, setDetailSortCol] = useState<DetailSortColumn>('label');
  const [detailSortDir, setDetailSortDir] = useState<'asc' | 'desc'>('asc');
  const [slideshowOpen, setSlideshowOpen] = useState(false);

  const unit = settings.displayUnit;

  const validTx = useMemo(
    () => filteredTransactions.filter((t) => t.status !== 'Retur'),
    [filteredTransactions]
  );

  // Only count active stores with data in master/scope (unless specific branch(es) selected)
  const scopedBranches = useMemo(() => {
    if (!isAllBranchesSelected(filters.selectedBranchId)) {
      return filterBranchesBySelection(branches, filters.selectedBranchId);
    }
    if (usingImportedDailyPerf) {
      const perfIds = new Set(filteredPerfRecords.map((r) => r.branchId));
      const matched = branches.filter((b) => perfIds.has(b.id));
      if (matched.length > 0) return matched;
    }
    const txIds = new Set(validTx.map((t) => t.branchId));
    if (txIds.size > 0) {
      const matched = branches.filter((b) => txIds.has(b.id));
      if (matched.length > 0) return matched;
    }
    const active = branches.filter((b) => b.status === 'aktif');
    return active.length > 0 ? active : branches;
  }, [branches, filters.selectedBranchId, usingImportedDailyPerf, filteredPerfRecords, validTx]);

  // Daily SPD target summed across active branch scope
  const dailyTargetSum = useMemo(() => {
    return scopedBranches.reduce((sum, b) => {
      const t = targets.find((tg) => tg.branchId === b.id);
      return sum + (t?.dailySpdTarget ?? 3000000);
    }, 0);
  }, [scopedBranches, targets]);

  // Active period window derived from header date picker & actual distinct working days in master data
  const activePeriod = useMemo(() => {
    const startISO = dateBounds.startISO;
    const endISO = dateBounds.endISO;

    const currYear = Number(endISO.slice(0, 4)) || 2026;
    const currMonth = Number(endISO.slice(5, 7)) || 11;
    const currMonthKey = `${currYear}-${String(currMonth).padStart(2, '0')}`;

    const lmDate = new Date(Date.UTC(currYear, currMonth - 2, 1));
    const lmYear = lmDate.getUTCFullYear();
    const lmMonth = lmDate.getUTCMonth() + 1;
    const lmMonthKey = `${lmYear}-${String(lmMonth).padStart(2, '0')}`;

    const ly1Year = currYear - 1;
    const ly2Year = currYear - 2;
    const ly1MonthKey = `${ly1Year}-${String(currMonth).padStart(2, '0')}`;
    const ly2MonthKey = `${ly2Year}-${String(currMonth).padStart(2, '0')}`;

    const sameMonthSelected = startISO.slice(0, 7) === currMonthKey;
    const rawMtdStartISO = sameMonthSelected ? startISO : `${currMonthKey}-01`;
    const rawMtdEndISO = endISO;

    const scopeBranchIdSet = new Set(scopedBranches.map((b) => b.id));
    const perfDatesInWindow = dailyPerfRecords
      .filter(
        (r) =>
          (r.spdActual > 0 || r.stdActual > 0 || r.apcActual > 0) &&
          scopeBranchIdSet.has(r.branchId) &&
          r.dateISO >= rawMtdStartISO &&
          r.dateISO <= rawMtdEndISO
      )
      .map((r) => r.dateISO);

    const txDatesInWindow = transactions
      .filter(
        (t) =>
          t.status !== 'Retur' &&
          scopeBranchIdSet.has(t.branchId) &&
          t.dateISO >= rawMtdStartISO &&
          t.dateISO <= rawMtdEndISO
      )
      .map((t) => t.dateISO);

    const distinctWorkingDates = Array.from(
      new Set(perfDatesInWindow.length > 0 ? perfDatesInWindow : txDatesInWindow)
    ).sort();

    const mtdStartISO = rawMtdStartISO;
    const mtdEndISO = rawMtdEndISO;
    const currDay = Number(mtdEndISO.slice(8, 10)) || 19;

    const lmDaysInMonth = getDaysInMonthUTC(lmYear, lmMonth);
    const lmStartDay = Math.min(Number(mtdStartISO.slice(8, 10)) || 1, lmDaysInMonth);
    const lmEndDay = Math.min(Number(mtdEndISO.slice(8, 10)) || lmDaysInMonth, lmDaysInMonth);
    const lmStartISO = `${lmMonthKey}-${String(lmStartDay).padStart(2, '0')}`;
    const lmEndISO = `${lmMonthKey}-${String(lmEndDay).padStart(2, '0')}`;

    const ly1DaysInMonth = getDaysInMonthUTC(ly1Year, currMonth);
    const ly2DaysInMonth = getDaysInMonthUTC(ly2Year, currMonth);
    const ly1MtdStartISO = `${ly1MonthKey}-${String(Math.min(Number(mtdStartISO.slice(8, 10)) || 1, ly1DaysInMonth)).padStart(2, '0')}`;
    const ly1MtdEndISO = `${ly1MonthKey}-${String(Math.min(Number(mtdEndISO.slice(8, 10)) || ly1DaysInMonth, ly1DaysInMonth)).padStart(2, '0')}`;
    const ly2MtdStartISO = `${ly2MonthKey}-${String(Math.min(Number(mtdStartISO.slice(8, 10)) || 1, ly2DaysInMonth)).padStart(2, '0')}`;
    const ly2MtdEndISO = `${ly2MonthKey}-${String(Math.min(Number(mtdEndISO.slice(8, 10)) || ly2DaysInMonth, ly2DaysInMonth)).padStart(2, '0')}`;

    const daysInCurrMonth = getDaysInMonthUTC(currYear, currMonth);
    // HK = distinct working days with actual master data inside filtered window
    const mtdWorkingDays =
      distinctWorkingDates.length > 0
        ? distinctWorkingDates.length
        : diffDaysInclusiveISO(mtdStartISO, mtdEndISO);
    const ytdStartISO = `${currYear}-01-01`;

    // Cumulative YTD weight ratio based on actual HK working days in current month
    const prevMonthsWeight = SEASONAL_MONTH_WEIGHTS.slice(0, Math.max(0, currMonth - 1)).reduce(
      (s, w) => s + w,
      0
    );
    const currMonthWeight = SEASONAL_MONTH_WEIGHTS[currMonth - 1] ?? 1 / 12;
    const dayFraction = Math.min(1, Math.max(0.01, mtdWorkingDays / daysInCurrMonth));
    const ytdWeightFactor = Math.min(1, prevMonthsWeight + currMonthWeight * dayFraction);

    // Jan-May 2026 baseline share up to selected period
    const priorMonthsWeightSum = SEASONAL_MONTH_WEIGHTS.slice(0, 5).reduce((s, w) => s + w, 0);
    const priorCoveredWeight =
      currYear > 2026
        ? priorMonthsWeightSum
        : currYear < 2026
          ? 0
          : currMonth > 5
            ? priorMonthsWeightSum
            : prevMonthsWeight + currMonthWeight * dayFraction;
    const ytdPriorWeightFactor =
      priorMonthsWeightSum > 0 ? Math.min(1, priorCoveredWeight / priorMonthsWeightSum) : 0;

    // Build Hijriyah-mapped LY1 and LY2 date sets strictly for selected MTD window & YTD
    const mtdTyDates: string[] = [];
    {
      let cur = mtdStartISO;
      let guard = 0;
      while (cur <= mtdEndISO && guard < 62) {
        mtdTyDates.push(cur);
        cur = addDaysUTCISO(cur, 1);
        guard++;
      }
    }

    const ly1MtdMappedList = mtdTyDates
      .map((d) => resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'))
      .sort();
    const ly2MtdMappedList = ly1MtdMappedList
      .map((d) => resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'))
      .sort();

    const ly1MtdDateSet = new Set(ly1MtdMappedList);
    const ly2MtdDateSet = new Set(ly2MtdMappedList);

    const ly1YtdMappedList: string[] = [];
    const ly2YtdMappedList: string[] = [];
    {
      let cur = ytdStartISO;
      let guard = 0;
      while (cur <= mtdEndISO && guard < 400) {
        const ly1Iso = resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah');
        const ly2Iso = resolveMappedLyDate(ly1Iso, hijriCalendarMap, 'hijriyah');
        ly1YtdMappedList.push(ly1Iso);
        ly2YtdMappedList.push(ly2Iso);
        cur = addDaysUTCISO(cur, 1);
        guard++;
      }
    }
    const ly1YtdDateSet = new Set(ly1YtdMappedList);
    const ly2YtdDateSet = new Set(ly2YtdMappedList);

    const ly1HijriStartISO = ly1MtdMappedList[0] ?? ly1MtdStartISO;
    const ly1HijriEndISO = ly1MtdMappedList[ly1MtdMappedList.length - 1] ?? ly1MtdEndISO;
    const ly2HijriStartISO = ly2MtdMappedList[0] ?? ly2MtdStartISO;
    const ly2HijriEndISO = ly2MtdMappedList[ly2MtdMappedList.length - 1] ?? ly2MtdEndISO;

    const isHijriMode = calendarComparisonMode === 'hijriyah';

    return {
      currYear,
      currMonth,
      currDay,
      currMonthKey,
      lmYear,
      lmMonth,
      lmMonthKey,
      ly1Year,
      ly2Year,
      ly1MonthKey,
      ly2MonthKey,
      mtdStartISO,
      mtdEndISO,
      lmStartISO,
      lmEndISO,
      ly1MtdStartISO: isHijriMode ? ly1HijriStartISO : ly1MtdStartISO,
      ly1MtdEndISO: isHijriMode ? ly1HijriEndISO : ly1MtdEndISO,
      ly2MtdStartISO: isHijriMode ? ly2HijriStartISO : ly2MtdStartISO,
      ly2MtdEndISO: isHijriMode ? ly2HijriEndISO : ly2MtdEndISO,
      ly1MtdDateSet,
      ly2MtdDateSet,
      ly1YtdDateSet,
      ly2YtdDateSet,
      ytdStartISO,
      daysInCurrMonth,
      mtdDaysSpan: mtdWorkingDays,
      mtdWorkingDays,
      ytdWeightFactor,
      ytdPriorWeightFactor,
      currMonthLabel: formatMonthYY(currMonthKey),
      lmMonthLabel: `${formatMonthYY(lmMonthKey)} (LM)`,
      ly1MonthLabel: isHijriMode ? `${formatMonthYY(ly1MonthKey)} (H)` : formatMonthYY(ly1MonthKey),
      ly2MonthLabel: isHijriMode ? `${formatMonthYY(ly2MonthKey)} (H)` : formatMonthYY(ly2MonthKey),
      currYearLabel: String(currYear),
      ly1YearLabel: isHijriMode ? `${ly1Year} (H)` : String(ly1Year),
      ly2YearLabel: isHijriMode ? `${ly2Year} (H)` : String(ly2Year),
    };
  }, [
    dateBounds.startISO,
    dateBounds.endISO,
    scopedBranches,
    dailyPerfRecords,
    transactions,
    calendarComparisonMode,
    hijriCalendarMap,
  ]);

  // Load posted Target Simulation (per item/cat/dept) for the active YYYY-MM period
  useEffect(() => {
    let cancelled = false;
    const pk = activePeriod.currMonthKey;
    void loadTargetPeriodData(pk, 'store').then((loaded) => {
      if (cancelled) return;
      if (
        loaded &&
        loaded.periodKey === pk &&
        (Boolean(loaded.postedAtISO) ||
          loaded.sameStore.items.length > 0 ||
          loaded.newStore.items.length > 0)
      ) {
        setPostedTargetPeriodData(loaded);
      } else {
        setPostedTargetPeriodData(null);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [activePeriod.currMonthKey, refreshVersion, refreshTick, crossSyncTick]);

  // Ensure CM, LM, LY1, LY2 item-level transactions are loaded from PostgreSQL when hydrated partially
  useEffect(() => {
    if (!isTransactionsPartial) return;
    void ensureTransactionRangesLoaded([
      { start: activePeriod.mtdStartISO, end: activePeriod.mtdEndISO },
      { start: activePeriod.lmStartISO, end: activePeriod.lmEndISO },
      { start: activePeriod.ly1MtdStartISO, end: activePeriod.ly1MtdEndISO },
      { start: activePeriod.ly2MtdStartISO, end: activePeriod.ly2MtdEndISO },
    ]);
  }, [
    isTransactionsPartial,
    activePeriod.mtdStartISO,
    activePeriod.mtdEndISO,
    activePeriod.lmStartISO,
    activePeriod.lmEndISO,
    activePeriod.ly1MtdStartISO,
    activePeriod.ly1MtdEndISO,
    activePeriod.ly2MtdStartISO,
    activePeriod.ly2MtdEndISO,
    ensureTransactionRangesLoaded,
  ]);

  // Scope-level authoritative daily sales map for LY daily contribution Target MTD weighting
  const scopeSalesByDate = useMemo(() => {
    const scopeIds = new Set(scopedBranches.map((b) => b.id));
    return buildAuthoritativeSalesLedger({
      dailyPerfRecords,
      transactions,
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
      scopeBranchIds: scopeIds,
      currYear: activePeriod.currYear,
      currMonthKey: activePeriod.currMonthKey,
      mtdStartISO: activePeriod.mtdStartISO,
      mtdEndISO: activePeriod.mtdEndISO,
    }).salesByDate;
  }, [
    scopedBranches,
    dailyPerfRecords,
    transactions,
    isTransactionsPartial,
    loadedTxFromDateISO,
    activePeriod.currYear,
    activePeriod.currMonthKey,
    activePeriod.mtdStartISO,
    activePeriod.mtdEndISO,
  ]);

  // Compute dynamic MTD & YTD per Branch synced to activePeriod and selectedBranchId
  // Reads pre-aggregated dailyPerfRecords first (single O(N) pass) and avoids scanning raw transactions per branch
  const storeMtdYtdRows = useMemo<StoreMtdYtdMetrics[]>(() => {
    const totalItemTargetNs = itemTargets.reduce((s, it) => s + it.targetNs, 0);
    const totalItemTargetGp = itemTargets.reduce((s, it) => s + it.targetGp, 0);
    const defaultGmRatio =
      totalItemTargetNs > 0 ? totalItemTargetGp / totalItemTargetNs : 0.305;

    const baselinesByBranch = new Map<string, typeof histBaselines>();
    histBaselines.forEach((h) => {
      const arr = baselinesByBranch.get(h.branchId);
      if (arr) arr.push(h);
      else baselinesByBranch.set(h.branchId, [h]);
    });

    const targetByBranch = new Map(targets.map((t) => [t.branchId, t]));

    // Build canonical deduplicated records: 2024/2025 from History Sales DPP, non-2024/2025 strictly from Master > Sales DPP
    const dedupedPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });
    const dedupedTxs = deduplicateTransactions(transactions);

    const globalLiveYears = new Set<number>();
    const perfByBranch = new Map<string, typeof dailyPerfRecords>();
    dedupedPerfs.forEach((rec) => {
      const recNs = resolvePerfNetSales(rec);
      if (recNs <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) return;
      const yr = Number(rec.dateISO.slice(0, 4));
      if (yr > 2000 && recNs > 0) {
        globalLiveYears.add(yr);
      }
      const arr = perfByBranch.get(rec.branchId);
      if (arr) arr.push(rec);
      else perfByBranch.set(rec.branchId, [rec]);
    });
    dedupedTxs.forEach((tx) => {
      if (tx.status === 'Retur' || !tx.dateISO) return;
      const yr = Number(tx.dateISO.slice(0, 4));
      if (yr > 2000 && (tx.totalDpp > 0 || tx.totalAmount > 0)) {
        globalLiveYears.add(yr);
      }
    });

    const hasLiveCurrYearAnywhere = globalLiveYears.has(activePeriod.currYear);
    const hasLiveLy1Anywhere = globalLiveYears.has(activePeriod.ly1Year);
    const hasLiveLy2Anywhere = globalLiveYears.has(activePeriod.ly2Year);

    // Only aggregate raw transactions once upfront if dailyPerfRecords has no entries yet
    const txAggByBranch = new Map<
      string,
      {
        mtdCmNs: number;
        mtdCmGp: number;
        mtdLmNs: number;
        mtdLmGp: number;
        mtdLy1Ns: number;
        mtdLy1Gp: number;
        mtdLy2Ns: number;
        mtdLy2Gp: number;
        ytdCurrNs: number;
        ytdCurrGp: number;
        ytdPrev1Ns: number;
        ytdPrev1Gp: number;
        ytdPrev2Ns: number;
        ytdPrev2Gp: number;
      }
    >();

    const ly1CutoffISO = `${activePeriod.ly1Year}-${activePeriod.mtdEndISO.slice(5)}`;
    const ly2CutoffISO = `${activePeriod.ly2Year}-${activePeriod.mtdEndISO.slice(5)}`;
    const isHijri = calendarComparisonMode === 'hijriyah';

    if (dedupedPerfs.length === 0 && dedupedTxs.length > 0) {
      const scopeSet = new Set(scopedBranches.map((b) => b.id));
      dedupedTxs.forEach((tx) => {
        if (!scopeSet.has(tx.branchId) || tx.status === 'Retur') return;
        let txNs = 0;
        let txGp = 0;
        for (let i = 0; i < tx.items.length; i++) {
          const it = tx.items[i];
          const resolved = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, tx.dateISO);
          const { ns, gp } = resolveLineNsAndGp(
            it,
            resolved.costPrice,
            Boolean(resolved.hasDailyCost),
            tx.dateISO,
            defaultGmRatio
          );
          txNs += ns;
          txGp += gp;
        }
        const agg = txAggByBranch.get(tx.branchId) ?? {
          mtdCmNs: 0,
          mtdCmGp: 0,
          mtdLmNs: 0,
          mtdLmGp: 0,
          mtdLy1Ns: 0,
          mtdLy1Gp: 0,
          mtdLy2Ns: 0,
          mtdLy2Gp: 0,
          ytdCurrNs: 0,
          ytdCurrGp: 0,
          ytdPrev1Ns: 0,
          ytdPrev1Gp: 0,
          ytdPrev2Ns: 0,
          ytdPrev2Gp: 0,
        };
        const yearNum = Number(tx.dateISO.slice(0, 4));
        if (tx.dateISO >= activePeriod.mtdStartISO && tx.dateISO <= activePeriod.mtdEndISO) {
          agg.mtdCmNs += txNs;
          agg.mtdCmGp += txGp;
        }
        if (tx.dateISO >= activePeriod.lmStartISO && tx.dateISO <= activePeriod.lmEndISO) {
          agg.mtdLmNs += txNs;
          agg.mtdLmGp += txGp;
        }
        if (isHijri) {
          if (activePeriod.ly1MtdDateSet.has(tx.dateISO)) {
            agg.mtdLy1Ns += txNs;
            agg.mtdLy1Gp += txGp;
          }
          if (activePeriod.ly2MtdDateSet.has(tx.dateISO)) {
            agg.mtdLy2Ns += txNs;
            agg.mtdLy2Gp += txGp;
          }
          if (activePeriod.ly1YtdDateSet.has(tx.dateISO)) {
            agg.ytdPrev1Ns += txNs;
            agg.ytdPrev1Gp += txGp;
          }
          if (activePeriod.ly2YtdDateSet.has(tx.dateISO)) {
            agg.ytdPrev2Ns += txNs;
            agg.ytdPrev2Gp += txGp;
          }
        } else {
          if (tx.dateISO >= activePeriod.ly1MtdStartISO && tx.dateISO <= activePeriod.ly1MtdEndISO) {
            agg.mtdLy1Ns += txNs;
            agg.mtdLy1Gp += txGp;
          }
          if (tx.dateISO >= activePeriod.ly2MtdStartISO && tx.dateISO <= activePeriod.ly2MtdEndISO) {
            agg.mtdLy2Ns += txNs;
            agg.mtdLy2Gp += txGp;
          }
          if (yearNum === activePeriod.ly1Year && tx.dateISO <= ly1CutoffISO) {
            agg.ytdPrev1Ns += txNs;
            agg.ytdPrev1Gp += txGp;
          }
          if (yearNum === activePeriod.ly2Year && tx.dateISO <= ly2CutoffISO) {
            agg.ytdPrev2Ns += txNs;
            agg.ytdPrev2Gp += txGp;
          }
        }
        if (tx.dateISO >= activePeriod.ytdStartISO && tx.dateISO <= activePeriod.mtdEndISO) {
          agg.ytdCurrNs += txNs;
          agg.ytdCurrGp += txGp;
        }
        txAggByBranch.set(tx.branchId, agg);
      });
    }

    return scopedBranches.map((branch) => {
      const branchBaselines = baselinesByBranch.get(branch.id) ?? [];
      const baseLy2Ns = branchBaselines.reduce((s, h) => s + h.mtdLy2Ns, 0);
      const baseLy2Gp = branchBaselines.reduce((s, h) => s + h.mtdLy2Gp, 0);
      const baseLy1Ns = branchBaselines.reduce((s, h) => s + h.mtdLy1Ns, 0);
      const baseLy1Gp = branchBaselines.reduce((s, h) => s + h.mtdLy1Gp, 0);
      const baseYtd24Ns = branchBaselines.reduce((s, h) => s + h.ytd2024Ns, 0);
      const baseYtd24Gp = branchBaselines.reduce((s, h) => s + h.ytd2024Gp, 0);
      const baseYtd25Ns = branchBaselines.reduce((s, h) => s + h.ytd2025Ns, 0);
      const baseYtd25Gp = branchBaselines.reduce((s, h) => s + h.ytd2025Gp, 0);
      const baseYtd26PriorNs = branchBaselines.reduce((s, h) => s + h.ytd2026PriorNs, 0);
      const baseYtd26PriorGp = branchBaselines.reduce((s, h) => s + h.ytd2026PriorGp, 0);
      const baseYtd26TargetNs = branchBaselines.reduce((s, h) => s + h.ytd2026TargetNs, 0);
      const baseYtd26TargetGp = branchBaselines.reduce((s, h) => s + h.ytd2026TargetGp, 0);

      const branchGmRatio =
        baseYtd26TargetNs > 0
          ? baseYtd26TargetGp / baseYtd26TargetNs
          : baseYtd25Ns > 0
            ? baseYtd25Gp / baseYtd25Ns
            : defaultGmRatio;

      const txAgg = txAggByBranch.get(branch.id);

      // Aggregate pre-aggregated dailyPerfRecords for this branch
      // Keep exact transaction NS DPP paired with transaction GP so partial-day GP never divides by full-month NS
      let perfMtdCmNs = 0;
      let perfMtdCmDppNs = 0;
      let perfMtdCmGp = 0;
      let hasPerfMtdCmGp = false;
      let perfMtdLmColNs = 0;
      let perfMtdLmColGp = 0;
      let hasPerfMtdLmColGp = false;
      let perfMtdLmActualNs = 0;
      let perfMtdLmActualDppNs = 0;
      let perfMtdLmActualGp = 0;
      let hasPerfMtdLmActualGp = false;
      let perfMtdLy1ColNs = 0;
      let perfMtdLy1ActualNs = 0;
      let perfMtdLy1ActualDppNs = 0;
      let perfMtdLy1ActualGp = 0;
      let hasPerfMtdLy1ActualGp = false;
      let perfMtdLy2ActualNs = 0;
      let perfMtdLy2ActualDppNs = 0;
      let perfMtdLy2ActualGp = 0;
      let hasPerfMtdLy2ActualGp = false;
      let perfYtdCurrNs = 0;
      let perfYtdCurrDppNs = 0;
      let perfYtdCurrGp = 0;
      let hasPerfYtdCurrGp = false;
      let hasLiveJanMayCurrYear = false;
      let perfYtdPrev1Ns = 0;
      let perfYtdPrev1DppNs = 0;
      let perfYtdPrev1Gp = 0;
      let hasPerfYtdPrev1Gp = false;
      let perfYtdPrev2Ns = 0;
      let perfYtdPrev2DppNs = 0;
      let perfYtdPrev2Gp = 0;
      let hasPerfYtdPrev2Gp = false;
      let hasPerfMtd = false;
      let hasPerfYtd = false;

      const branchPerfs = perfByBranch.get(branch.id) ?? [];
      const perfByDateForBranch = new Map<string, typeof branchPerfs[number]>();
      for (let i = 0; i < branchPerfs.length; i++) {
        perfByDateForBranch.set(branchPerfs[i].dateISO, branchPerfs[i]);
      }

      for (let i = 0; i < branchPerfs.length; i++) {
        const rec = branchPerfs[i];
        const d = rec.dateISO;
        const yearNum = Number(d.slice(0, 4));
        const monthNum = Number(d.slice(5, 7));
        const recNs = resolvePerfNetSales(rec);
        const gpVal =
          typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
            ? rec.grossProfitActual
            : undefined;
        const dppNsVal = recNs;

        if (d >= activePeriod.mtdStartISO && d <= activePeriod.mtdEndISO) {
          hasPerfMtd = true;
          perfMtdCmNs += recNs;

          const lmMatch = perfByDateForBranch.get(shiftMonthISO(d, -1));
          const lmMatchNs = lmMatch ? resolvePerfNetSales(lmMatch) : 0;
          const resolvedDayLmNs = lmMatchNs > 0 ? lmMatchNs : rec.spdLm;
          perfMtdLmColNs += resolvedDayLmNs;
          if (resolvedDayLmNs > 0) {
            if (
              lmMatch &&
              typeof lmMatch.grossProfitActual === 'number' &&
              Number.isFinite(lmMatch.grossProfitActual)
            ) {
              hasPerfMtdLmColGp = true;
              const lmBaseNs = lmMatchNs > 0 ? lmMatchNs : lmMatch.spdActual;
              const scale = lmMatchNs <= 0 && rec.spdLm > 0 && lmBaseNs > 0 ? rec.spdLm / lmBaseNs : 1;
              perfMtdLmColGp += lmMatch.grossProfitActual * scale;
            } else {
              perfMtdLmColGp += resolvedDayLmNs * branchGmRatio;
            }
          }

          if (rec.source !== 'tx-aggregated' && rec.spdLy > 0) {
            perfMtdLy1ColNs += rec.spdLy;
          }
          if (gpVal !== undefined) {
            hasPerfMtdCmGp = true;
            perfMtdCmDppNs += dppNsVal;
            perfMtdCmGp += gpVal;
          }
        }
        if (d >= activePeriod.lmStartISO && d <= activePeriod.lmEndISO) {
          perfMtdLmActualNs += recNs;
          if (gpVal !== undefined) {
            hasPerfMtdLmActualGp = true;
            perfMtdLmActualDppNs += dppNsVal;
            perfMtdLmActualGp += gpVal;
          }
        }
        if (isHijri) {
          if (activePeriod.ly1MtdDateSet.has(d)) {
            perfMtdLy1ActualNs += recNs;
            if (gpVal !== undefined) {
              hasPerfMtdLy1ActualGp = true;
              perfMtdLy1ActualDppNs += dppNsVal;
              perfMtdLy1ActualGp += gpVal;
            }
          }
          if (activePeriod.ly2MtdDateSet.has(d)) {
            perfMtdLy2ActualNs += recNs;
            if (gpVal !== undefined) {
              hasPerfMtdLy2ActualGp = true;
              perfMtdLy2ActualDppNs += dppNsVal;
              perfMtdLy2ActualGp += gpVal;
            }
          }
          if (activePeriod.ly1YtdDateSet.has(d)) {
            perfYtdPrev1Ns += recNs;
            if (gpVal !== undefined) {
              hasPerfYtdPrev1Gp = true;
              perfYtdPrev1DppNs += dppNsVal;
              perfYtdPrev1Gp += gpVal;
            }
          }
          if (activePeriod.ly2YtdDateSet.has(d)) {
            perfYtdPrev2Ns += recNs;
            if (gpVal !== undefined) {
              hasPerfYtdPrev2Gp = true;
              perfYtdPrev2DppNs += dppNsVal;
              perfYtdPrev2Gp += gpVal;
            }
          }
        } else {
          if (d >= activePeriod.ly1MtdStartISO && d <= activePeriod.ly1MtdEndISO) {
            perfMtdLy1ActualNs += recNs;
            if (gpVal !== undefined) {
              hasPerfMtdLy1ActualGp = true;
              perfMtdLy1ActualDppNs += dppNsVal;
              perfMtdLy1ActualGp += gpVal;
            }
          }
          if (d >= activePeriod.ly2MtdStartISO && d <= activePeriod.ly2MtdEndISO) {
            perfMtdLy2ActualNs += recNs;
            if (gpVal !== undefined) {
              hasPerfMtdLy2ActualGp = true;
              perfMtdLy2ActualDppNs += dppNsVal;
              perfMtdLy2ActualGp += gpVal;
            }
          }
          if (yearNum === activePeriod.ly1Year && d <= ly1CutoffISO) {
            perfYtdPrev1Ns += recNs;
            if (gpVal !== undefined) {
              hasPerfYtdPrev1Gp = true;
              perfYtdPrev1DppNs += dppNsVal;
              perfYtdPrev1Gp += gpVal;
            }
          }
          if (yearNum === activePeriod.ly2Year && d <= ly2CutoffISO) {
            perfYtdPrev2Ns += recNs;
            if (gpVal !== undefined) {
              hasPerfYtdPrev2Gp = true;
              perfYtdPrev2DppNs += dppNsVal;
              perfYtdPrev2Gp += gpVal;
            }
          }
        }
        if (d >= activePeriod.ytdStartISO && d <= activePeriod.mtdEndISO) {
          hasPerfYtd = true;
          if (yearNum === activePeriod.currYear && monthNum >= 1 && monthNum <= 5) {
            hasLiveJanMayCurrYear = true;
          }
          perfYtdCurrNs += recNs;
          if (gpVal !== undefined) {
            hasPerfYtdCurrGp = true;
            perfYtdCurrDppNs += dppNsVal;
            perfYtdCurrGp += gpVal;
          }
        }
      }

      // Pair exact NS DPP with exact GP whenever transaction data exists so GM% = Total GP / Total NS DPP
      const mtdCmNs = hasPerfMtd
        ? hasPerfMtdCmGp && perfMtdCmDppNs > 0
          ? perfMtdCmDppNs
          : perfMtdCmNs
        : (txAgg?.mtdCmNs ?? 0);
      const mtdCmGp = hasPerfMtd
        ? hasPerfMtdCmGp
          ? perfMtdCmGp
          : Math.round(perfMtdCmNs * branchGmRatio)
        : (txAgg?.mtdCmGp ?? 0);

      // Historical monthly distributions for comparison columns when live data is outside ledger range
      const monthly2025Ns = allocateAnnualByMonth(baseYtd25Ns, 10, baseLy1Ns);
      const monthly2025Gp = allocateAnnualByMonth(baseYtd25Gp, 10, baseLy1Gp);
      const monthly2024Ns = allocateAnnualByMonth(baseYtd24Ns, 10, baseLy2Ns);
      const monthly2024Gp = allocateAnnualByMonth(baseYtd24Gp, 10, baseLy2Gp);
      const monthDayScale = Math.min(
        1,
        Math.max(0.01, activePeriod.mtdWorkingDays / activePeriod.daysInCurrMonth)
      );

      const getMonthlyBaseline = (
        year: number,
        month1Based: number
      ): { ns: number; gp: number } => {
        const idx = Math.max(0, Math.min(11, month1Based - 1));
        if (year === 2025) {
          return {
            ns: monthly2025Ns[idx] * monthDayScale,
            gp: monthly2025Gp[idx] * monthDayScale,
          };
        }
        if (year === 2024) {
          return {
            ns: monthly2024Ns[idx] * monthDayScale,
            gp: monthly2024Gp[idx] * monthDayScale,
          };
        }
        if (year === 2026 && month1Based <= 5) {
          const priorWeights = SEASONAL_MONTH_WEIGHTS.slice(0, 5);
          const pSum = priorWeights.reduce((s, w) => s + w, 0);
          const wRatio = pSum > 0 ? (SEASONAL_MONTH_WEIGHTS[idx] ?? 0) / pSum : 0;
          return {
            ns: baseYtd26PriorNs * wRatio * monthDayScale,
            gp: baseYtd26PriorGp * wRatio * monthDayScale,
          };
        }
        return { ns: 0, gp: 0 };
      };

      const lmFallback = getMonthlyBaseline(activePeriod.lmYear, activePeriod.lmMonth);

      const mtdLmNs =
        hasPerfMtdLmActualGp && perfMtdLmActualDppNs > 0
          ? perfMtdLmActualDppNs
          : hasPerfMtd && perfMtdLmColNs > 0
            ? perfMtdLmColNs
            : perfMtdLmActualNs > 0
              ? perfMtdLmActualNs
              : (txAgg?.mtdLmNs ?? 0) > 0
                ? txAgg!.mtdLmNs
                : lmFallback.ns;
      const mtdLmGp =
        hasPerfMtdLmActualGp && perfMtdLmActualDppNs > 0
          ? perfMtdLmActualGp
          : hasPerfMtd && perfMtdLmColNs > 0
            ? hasPerfMtdLmColGp
              ? perfMtdLmColGp
              : hasPerfMtdLmActualGp && perfMtdLmActualNs > 0
                ? perfMtdLmActualGp * (perfMtdLmColNs / perfMtdLmActualNs)
                : Math.round(perfMtdLmColNs * branchGmRatio)
            : perfMtdLmActualNs > 0
              ? hasPerfMtdLmActualGp
                ? perfMtdLmActualGp
                : Math.round(perfMtdLmActualNs * branchGmRatio)
              : (txAgg?.mtdLmNs ?? 0) > 0
                ? txAgg!.mtdLmGp
                : lmFallback.gp;

      const getHijriBaselineForDateSet = (dateSet: Set<string>): { ns: number; gp: number } => {
        let sumNs = 0;
        let sumGp = 0;
        dateSet.forEach((iso) => {
          const y = Number(iso.slice(0, 4));
          const m = Number(iso.slice(5, 7));
          const idx = Math.max(0, Math.min(11, m - 1));
          const dim = getDaysInMonthUTC(y, m) || 30;
          if (y === 2025) {
            sumNs += (monthly2025Ns[idx] ?? 0) / dim;
            sumGp += (monthly2025Gp[idx] ?? 0) / dim;
          } else if (y === 2024) {
            sumNs += (monthly2024Ns[idx] ?? 0) / dim;
            sumGp += (monthly2024Gp[idx] ?? 0) / dim;
          } else if (y === 2026 && m <= 5) {
            const priorWeights = SEASONAL_MONTH_WEIGHTS.slice(0, 5);
            const pSum = priorWeights.reduce((s, w) => s + w, 0);
            const wRatio = pSum > 0 ? (SEASONAL_MONTH_WEIGHTS[idx] ?? 0) / pSum : 0;
            sumNs += (baseYtd26PriorNs * wRatio) / dim;
            sumGp += (baseYtd26PriorGp * wRatio) / dim;
          }
        });
        return { ns: Math.round(sumNs), gp: Math.round(sumGp) };
      };

      const histLy1 = hasLiveLy1Anywhere
        ? { ns: 0, gp: 0 }
        : isHijri
          ? getHijriBaselineForDateSet(activePeriod.ly1MtdDateSet)
          : getMonthlyBaseline(activePeriod.ly1Year, activePeriod.currMonth);

      // Prioritize actual imported 2025 transaction NS DPP & GP before SPD-LY column or seed baseline
      const actualLy1Ns =
        hasPerfMtdLy1ActualGp && perfMtdLy1ActualDppNs > 0
          ? perfMtdLy1ActualDppNs
          : perfMtdLy1ActualNs;
      const mtdLy1Ns =
        actualLy1Ns > 0
          ? actualLy1Ns
          : (txAgg?.mtdLy1Ns ?? 0) > 0
            ? txAgg!.mtdLy1Ns
            : !isHijri && !hasLiveLy1Anywhere && hasPerfMtd && perfMtdLy1ColNs > 0
              ? perfMtdLy1ColNs
              : histLy1.ns;

      const mtdLy1Gp =
        actualLy1Ns > 0
          ? hasPerfMtdLy1ActualGp
            ? perfMtdLy1ActualGp
            : Math.round(
                actualLy1Ns * (histLy1.ns > 0 ? histLy1.gp / histLy1.ns : branchGmRatio)
              )
          : (txAgg?.mtdLy1Ns ?? 0) > 0
            ? txAgg!.mtdLy1Gp
            : !isHijri && !hasLiveLy1Anywhere && hasPerfMtd && perfMtdLy1ColNs > 0
              ? Math.round(
                  perfMtdLy1ColNs * (histLy1.ns > 0 ? histLy1.gp / histLy1.ns : branchGmRatio)
                )
              : histLy1.gp;

      const histLy2 = hasLiveLy2Anywhere
        ? { ns: 0, gp: 0 }
        : isHijri
          ? getHijriBaselineForDateSet(activePeriod.ly2MtdDateSet)
          : getMonthlyBaseline(activePeriod.ly2Year, activePeriod.currMonth);
      const actualLy2Ns =
        hasPerfMtdLy2ActualGp && perfMtdLy2ActualDppNs > 0
          ? perfMtdLy2ActualDppNs
          : perfMtdLy2ActualNs;
      const mtdLy2Ns =
        actualLy2Ns > 0
          ? actualLy2Ns
          : (txAgg?.mtdLy2Ns ?? 0) > 0
            ? txAgg!.mtdLy2Ns
            : histLy2.ns;
      const mtdLy2Gp =
        actualLy2Ns > 0
          ? hasPerfMtdLy2ActualGp
            ? perfMtdLy2ActualGp
            : Math.round(actualLy2Ns * (histLy2.ns > 0 ? histLy2.gp / histLy2.ns : branchGmRatio))
          : (txAgg?.mtdLy2Ns ?? 0) > 0
            ? txAgg!.mtdLy2Gp
            : histLy2.gp;

      // YTD Prev 2 & Prev 1 using exact paired NS DPP & GP when transactions exist
      const actualYtdPrev2Ns =
        hasPerfYtdPrev2Gp && perfYtdPrev2DppNs > 0 ? perfYtdPrev2DppNs : perfYtdPrev2Ns;
      const effectiveYtdPrev2Ns = actualYtdPrev2Ns > 0 ? actualYtdPrev2Ns : (txAgg?.ytdPrev2Ns ?? 0);
      const effectiveYtdPrev2Gp =
        actualYtdPrev2Ns > 0
          ? hasPerfYtdPrev2Gp
            ? perfYtdPrev2Gp
            : Math.round(actualYtdPrev2Ns * branchGmRatio)
          : (txAgg?.ytdPrev2Gp ?? 0);

      const ytdPrev2Ns =
        effectiveYtdPrev2Ns > 0
          ? effectiveYtdPrev2Ns
          : hasLiveLy2Anywhere
            ? 0
            : activePeriod.ly2Year === 2024
              ? baseYtd24Ns * activePeriod.ytdWeightFactor
              : activePeriod.ly2Year === 2025
                ? baseYtd25Ns * activePeriod.ytdWeightFactor
                : 0;
      const ytdPrev2Gp =
        effectiveYtdPrev2Ns > 0
          ? effectiveYtdPrev2Gp
          : hasLiveLy2Anywhere
            ? 0
            : activePeriod.ly2Year === 2024
              ? baseYtd24Gp * activePeriod.ytdWeightFactor
              : activePeriod.ly2Year === 2025
                ? baseYtd25Gp * activePeriod.ytdWeightFactor
                : 0;

      const actualYtdPrev1Ns =
        hasPerfYtdPrev1Gp && perfYtdPrev1DppNs > 0 ? perfYtdPrev1DppNs : perfYtdPrev1Ns;
      const effectiveYtdPrev1Ns = actualYtdPrev1Ns > 0 ? actualYtdPrev1Ns : (txAgg?.ytdPrev1Ns ?? 0);
      const effectiveYtdPrev1Gp =
        actualYtdPrev1Ns > 0
          ? hasPerfYtdPrev1Gp
            ? perfYtdPrev1Gp
            : Math.round(actualYtdPrev1Ns * branchGmRatio)
          : (txAgg?.ytdPrev1Gp ?? 0);

      const ytdPrev1Ns =
        effectiveYtdPrev1Ns > 0
          ? effectiveYtdPrev1Ns
          : hasLiveLy1Anywhere
            ? 0
            : activePeriod.ly1Year === 2025
              ? baseYtd25Ns * activePeriod.ytdWeightFactor
              : activePeriod.ly1Year === 2024
                ? baseYtd24Ns * activePeriod.ytdWeightFactor
                : 0;
      const ytdPrev1Gp =
        effectiveYtdPrev1Ns > 0
          ? effectiveYtdPrev1Gp
          : hasLiveLy1Anywhere
            ? 0
            : activePeriod.ly1Year === 2025
              ? baseYtd25Gp * activePeriod.ytdWeightFactor
              : activePeriod.ly1Year === 2024
                ? baseYtd24Gp * activePeriod.ytdWeightFactor
                : 0;

      // Only blend seed Jan–May 2026 baseline if NO live data exists for current year at all
      const priorScaledNs =
        hasLiveJanMayCurrYear || hasLiveCurrYearAnywhere
          ? 0
          : baseYtd26PriorNs * activePeriod.ytdPriorWeightFactor;
      const priorScaledGp =
        hasLiveJanMayCurrYear || hasLiveCurrYearAnywhere
          ? 0
          : baseYtd26PriorGp * activePeriod.ytdPriorWeightFactor;
      const liveYtdCurrNs = hasPerfYtd
        ? hasPerfYtdCurrGp && perfYtdCurrDppNs > 0
          ? perfYtdCurrDppNs
          : perfYtdCurrNs
        : (txAgg?.ytdCurrNs ?? 0);
      const liveYtdCurrGp = hasPerfYtd
        ? hasPerfYtdCurrGp
          ? perfYtdCurrGp
          : Math.round(perfYtdCurrNs * branchGmRatio)
        : (txAgg?.ytdCurrGp ?? 0);

      const ytdCurrNs =
        activePeriod.currYear === 2026
          ? priorScaledNs + liveYtdCurrNs
          : liveYtdCurrNs > 0
            ? liveYtdCurrNs
            : hasLiveCurrYearAnywhere
              ? 0
              : activePeriod.currYear === 2025
                ? baseYtd25Ns * activePeriod.ytdWeightFactor
                : activePeriod.currYear === 2024
                  ? baseYtd24Ns * activePeriod.ytdWeightFactor
                  : 0;
      const ytdCurrGp =
        activePeriod.currYear === 2026
          ? priorScaledGp + liveYtdCurrGp
          : liveYtdCurrNs > 0
            ? liveYtdCurrGp
            : hasLiveCurrYearAnywhere
              ? 0
              : activePeriod.currYear === 2025
                ? baseYtd25Gp * activePeriod.ytdWeightFactor
                : activePeriod.currYear === 2024
                  ? baseYtd24Gp * activePeriod.ytdWeightFactor
                  : 0;

      const brTarget = targetByBranch.get(branch.id);
      const currYearMasterData = masterTargetStore.years?.[String(activePeriod.currYear)];
      const isFullCurrMonthSelected =
        activePeriod.mtdStartISO <= `${activePeriod.currMonthKey}-01` &&
        activePeriod.mtdEndISO >=
          `${activePeriod.currMonthKey}-${String(activePeriod.daysInCurrMonth).padStart(2, '0')}`;
      const mtdDayRatio = isFullCurrMonthSelected
        ? 1
        : computeLyDailyContributionRatio({
            year: activePeriod.currYear,
            month1Based: activePeriod.currMonth,
            startISO: activePeriod.mtdStartISO,
            endISO: activePeriod.mtdEndISO,
            salesByDate: scopeSalesByDate,
            hijriCalendarMap,
            calendarMode: calendarComparisonMode,
            fallbackRatio: Math.min(
              1,
              Math.max(0.01, activePeriod.mtdWorkingDays / Math.max(1, activePeriod.daysInCurrMonth))
            ),
          });

      // Check whether Master Target has any budget entries configured for currYear
      const hasMasterTargetForCurrYear = Boolean(
        currYearMasterData &&
          (Object.values(currYearMasterData.branches ?? {}).some((mMap) =>
            Object.values(mMap ?? {}).some((c) => (c?.ns ?? 0) > 0 || (c?.gp ?? 0) > 0)
          ) ||
            Object.values(currYearMasterData.sameStoreExtra ?? {}).some(
              (c) => (c?.ns ?? 0) > 0 || (c?.gp ?? 0) > 0
            ) ||
            Object.values(currYearMasterData.newStoreExtra ?? {}).some(
              (c) => (c?.ns ?? 0) > 0 || (c?.gp ?? 0) > 0
            ))
      );

      const resolveBranchMonthTarget = (
        month1Based: number
      ): { ns: number; gp: number; source: 'master' | 'legacy' } | null => {
        const mc = String(month1Based).padStart(2, '0') as MonthCode;
        const mtCell = getMasterTargetBranchCell(currYearMasterData, branch, mc);
        if (mtCell && (mtCell.ns > 0 || mtCell.gp > 0)) {
          const ns = Math.max(0, Number(mtCell.ns) || 0);
          const gp = mtCell.gp > 0 ? Number(mtCell.gp) : ns * branchGmRatio;
          return { ns, gp, source: 'master' };
        }
        const mKey = `${activePeriod.currYear}-${mc}`;
        const legacyMt = brTarget?.monthlyTargets?.[mKey];
        if (legacyMt && (legacyMt.targetNs > 0 || legacyMt.targetGp > 0)) {
          const ns = Math.max(0, Number(legacyMt.targetNs) || 0);
          const gp = legacyMt.targetGp > 0 ? Number(legacyMt.targetGp) : ns * branchGmRatio;
          return { ns, gp, source: 'legacy' };
        }
        return null;
      };

      const currMonthResolved = resolveBranchMonthTarget(activePeriod.currMonth);
      const mtdTargetNs = currMonthResolved
        ? Math.round(currMonthResolved.ns * mtdDayRatio)
        : brTarget
          ? brTarget.dailySpdTarget * activePeriod.mtdWorkingDays
          : totalItemTargetNs * 0.25 * mtdDayRatio;
      const mtdTargetGp = currMonthResolved
        ? Math.round(currMonthResolved.gp * mtdDayRatio)
        : Math.round(mtdTargetNs * branchGmRatio);

      // Compute cumulative YTD Target across Jan..currMonth (full months for Jan..currMonth-1 + pro-rata MTD for currMonth)
      let ytdAccumNs = 0;
      let ytdAccumGp = 0;
      let hasExplicitMasterInYtd = false;
      let hasExplicitLegacyInYtd = false;
      const missingMonthsInYtd: number[] = [];

      for (let m = 1; m <= activePeriod.currMonth; m++) {
        const scale = m === activePeriod.currMonth ? mtdDayRatio : 1;
        const resolved = resolveBranchMonthTarget(m);
        if (resolved) {
          if (resolved.source === 'master') hasExplicitMasterInYtd = true;
          else hasExplicitLegacyInYtd = true;
          ytdAccumNs += resolved.ns * scale;
          ytdAccumGp += resolved.gp * scale;
        } else {
          missingMonthsInYtd.push(m);
        }
      }

      // If Master Target is NOT configured for this year and only partial months exist in legacy monthlyTargets
      // (e.g. only 1 month saved), fill missing YTD months from seasonal/daily target so YTD is never collapsed to 1 month
      if (!hasMasterTargetForCurrYear && hasExplicitLegacyInYtd && missingMonthsInYtd.length > 0) {
        const seasonalSum = SEASONAL_MONTH_WEIGHTS.reduce((s, w) => s + w, 0) || 1;
        for (const m of missingMonthsInYtd) {
          const scale = m === activePeriod.currMonth ? mtdDayRatio : 1;
          const mWeight = (SEASONAL_MONTH_WEIGHTS[m - 1] ?? 1 / 12) / seasonalSum;
          const fallbackNs =
            baseYtd26TargetNs > 0
              ? baseYtd26TargetNs * mWeight * scale
              : brTarget
                ? brTarget.dailySpdTarget * getDaysInMonthUTC(activePeriod.currYear, m) * scale
                : (mtdTargetNs / Math.max(0.01, mtdDayRatio)) * scale;
          const fallbackGp =
            baseYtd26TargetGp > 0 && baseYtd26TargetNs > 0
              ? baseYtd26TargetGp * mWeight * scale
              : fallbackNs * branchGmRatio;
          ytdAccumNs += fallbackNs;
          ytdAccumGp += fallbackGp;
        }
      }

      const useComputedMonthlyYtd =
        hasMasterTargetForCurrYear || hasExplicitMasterInYtd || hasExplicitLegacyInYtd;

      const ytdTargetNs = useComputedMonthlyYtd
        ? Math.round(ytdAccumNs)
        : baseYtd26TargetNs > 0
          ? Math.round(baseYtd26TargetNs * activePeriod.ytdWeightFactor)
          : Math.round(
              (brTarget ? brTarget.dailySpdTarget * 365 : mtdTargetNs * 12) *
                activePeriod.ytdWeightFactor
            );
      const ytdTargetGp = useComputedMonthlyYtd
        ? Math.round(ytdAccumGp)
        : baseYtd26TargetGp > 0
          ? Math.round(baseYtd26TargetGp * activePeriod.ytdWeightFactor)
          : Math.round(ytdTargetNs * branchGmRatio);

      return {
        branch,
        mtdLy2Ns,
        mtdLy2Gp,
        mtdLy1Ns,
        mtdLy1Gp,
        mtdLmNs,
        mtdLmGp,
        mtdCmNs,
        mtdCmGp,
        mtdTargetNs,
        mtdTargetGp,
        ytdPrev2Ns,
        ytdPrev2Gp,
        ytdPrev1Ns,
        ytdPrev1Gp,
        ytdCurrNs,
        ytdCurrGp,
        ytdTargetNs,
        ytdTargetGp,
      };
    });
  }, [
    scopedBranches,
    histBaselines,
    transactions,
    dailyPerfRecords,
    isTransactionsPartial,
    loadedTxFromDateISO,
    targets,
    itemTargets,
    masterTargetStore,
    resolveItemHierarchy,
    activePeriod,
    calendarComparisonMode,
    hijriCalendarMap,
    scopeSalesByDate,
    refreshVersion,
    refreshTick,
  ]);

  // Top Aggregate Groups: ALL STORE, SAME STORE, NEW STORE
  const storeGroupSummaries = useMemo(() => {
    const includeScopeExtras = isAllBranchesSelected(filters.selectedBranchId);
    const currYearMasterData = includeScopeExtras
      ? masterTargetStore.years?.[String(activePeriod.currYear)]
      : undefined;
    const isFullCurrMonthSelected =
      activePeriod.mtdStartISO <= `${activePeriod.currMonthKey}-01` &&
      activePeriod.mtdEndISO >=
        `${activePeriod.currMonthKey}-${String(activePeriod.daysInCurrMonth).padStart(2, '0')}`;
    const mtdDayRatio = isFullCurrMonthSelected
      ? 1
      : computeLyDailyContributionRatio({
          year: activePeriod.currYear,
          month1Based: activePeriod.currMonth,
          startISO: activePeriod.mtdStartISO,
          endISO: activePeriod.mtdEndISO,
          salesByDate: scopeSalesByDate,
          hijriCalendarMap,
          calendarMode: calendarComparisonMode,
          fallbackRatio: Math.min(
            1,
            Math.max(0.01, activePeriod.mtdWorkingDays / Math.max(1, activePeriod.daysInCurrMonth))
          ),
        });

    const sumExtraBucket = (bucket: Record<string, MonthlyTargetCell> | undefined) => {
      let mtdNs = 0;
      let mtdGp = 0;
      let ytdNs = 0;
      let ytdGp = 0;
      if (!bucket) return { mtdNs, mtdGp, ytdNs, ytdGp };
      for (let m = 1; m <= activePeriod.currMonth; m++) {
        const mc = String(m).padStart(2, '0') as MonthCode;
        const c = bucket[mc];
        if (!c) continue;
        const ns = Math.max(0, Number(c.ns) || 0);
        const gp = Number(c.gp) || 0;
        const scale = m === activePeriod.currMonth ? mtdDayRatio : 1;
        ytdNs += ns * scale;
        ytdGp += gp * scale;
        if (m === activePeriod.currMonth) {
          mtdNs += ns * scale;
          mtdGp += gp * scale;
        }
      }
      return {
        mtdNs: Math.round(mtdNs),
        mtdGp: Math.round(mtdGp),
        ytdNs: Math.round(ytdNs),
        ytdGp: Math.round(ytdGp),
      };
    };

    const sameExtra = sumExtraBucket(currYearMasterData?.sameStoreExtra);
    const newExtra = sumExtraBucket(currYearMasterData?.newStoreExtra);

    const aggregate = (
      label: string,
      rows: StoreMtdYtdMetrics[],
      extra: { mtdNs: number; mtdGp: number; ytdNs: number; ytdGp: number }
    ) => {
      const sum = (fn: (r: StoreMtdYtdMetrics) => number) =>
        rows.reduce((acc, r) => acc + fn(r), 0);

      return {
        label,
        mtdLy2Ns: sum((r) => r.mtdLy2Ns),
        mtdLy2Gp: sum((r) => r.mtdLy2Gp),
        mtdLy1Ns: sum((r) => r.mtdLy1Ns),
        mtdLy1Gp: sum((r) => r.mtdLy1Gp),
        mtdLmNs: sum((r) => r.mtdLmNs),
        mtdLmGp: sum((r) => r.mtdLmGp),
        mtdCmNs: sum((r) => r.mtdCmNs),
        mtdCmGp: sum((r) => r.mtdCmGp),
        mtdTargetNs: sum((r) => r.mtdTargetNs) + extra.mtdNs,
        mtdTargetGp: sum((r) => r.mtdTargetGp) + extra.mtdGp,
        ytdPrev2Ns: sum((r) => r.ytdPrev2Ns),
        ytdPrev2Gp: sum((r) => r.ytdPrev2Gp),
        ytdPrev1Ns: sum((r) => r.ytdPrev1Ns),
        ytdPrev1Gp: sum((r) => r.ytdPrev1Gp),
        ytdCurrNs: sum((r) => r.ytdCurrNs),
        ytdCurrGp: sum((r) => r.ytdCurrGp),
        ytdTargetNs: sum((r) => r.ytdTargetNs) + extra.ytdNs,
        ytdTargetGp: sum((r) => r.ytdTargetGp) + extra.ytdGp,
      };
    };

    const sameRows = storeMtdYtdRows.filter((r) => r.branch.storeType === 'Same Store');
    const newRows = storeMtdYtdRows.filter((r) => r.branch.storeType === 'New Store');
    const allExtra = {
      mtdNs: sameExtra.mtdNs + newExtra.mtdNs,
      mtdGp: sameExtra.mtdGp + newExtra.mtdGp,
      ytdNs: sameExtra.ytdNs + newExtra.ytdNs,
      ytdGp: sameExtra.ytdGp + newExtra.ytdGp,
    };

    return [
      aggregate('ALL STORE', storeMtdYtdRows, allExtra),
      aggregate('SAME STORE', sameRows, sameExtra),
      aggregate('NEW STORE', newRows, newExtra),
    ];
  }, [
    storeMtdYtdRows,
    filters.selectedBranchId,
    masterTargetStore,
    activePeriod.currYear,
    activePeriod.currMonth,
    activePeriod.mtdWorkingDays,
    activePeriod.daysInCurrMonth,
  ]);

  // 12-Month Jan-Dec Comparison Series (Prev Year vs Curr Year) across active branch scope
  // Uses a single deduplicated ledger per (branchId, dateISO) so no record or date is ever double-counted,
  // strictly separates live 2025 sales from seed baselines/imported LY columns, and recomputes cleanly on refresh.
  const annualComparisonData = useMemo<AnnualMonthPoint[]>(() => {
    const scopeBranchIds = new Set(scopedBranches.map((b) => b.id));

    const ledger = buildAuthoritativeSalesLedger({
      dailyPerfRecords,
      transactions,
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
      scopeBranchIds,
      currYear: activePeriod.currYear,
      currMonthKey: activePeriod.currMonthKey,
      mtdStartISO: activePeriod.mtdStartISO,
      mtdEndISO: activePeriod.mtdEndISO,
    });

    const hasLivePrevYearAnywhere = ledger.globalLiveYears.has(activePeriod.ly1Year);
    const hasLiveCurrYearAnywhere = ledger.globalLiveYears.has(activePeriod.currYear);

    // Seed baselines are ONLY used when zero live sales records exist for that year in the entire workspace
    const scopedBaselines = histBaselines.filter((h) => scopeBranchIds.has(h.branchId));
    const total2024Ns = scopedBaselines.reduce((s, h) => s + h.ytd2024Ns, 0);
    const total2025Ns = scopedBaselines.reduce((s, h) => s + h.ytd2025Ns, 0);
    const totalLy1NovNs = scopedBaselines.reduce((s, h) => s + h.mtdLy1Ns, 0);
    const totalLy2NovNs = scopedBaselines.reduce((s, h) => s + h.mtdLy2Ns, 0);
    const total2026PriorNs = scopedBaselines.reduce((s, h) => s + h.ytd2026PriorNs, 0);

    const dist2024 = allocateAnnualByMonth(total2024Ns, 10, totalLy2NovNs);
    const dist2025 = allocateAnnualByMonth(total2025Ns, 10, totalLy1NovNs);

    const priorWeights = SEASONAL_MONTH_WEIGHTS.slice(0, 5);
    const priorWeightSum = priorWeights.reduce((s, w) => s + w, 0);
    const dist2026Prior = priorWeights.map((w) =>
      priorWeightSum > 0 ? (total2026PriorNs * w) / priorWeightSum : 0
    );

    const mtdDayScale = computeLyDailyContributionRatio({
      year: activePeriod.currYear,
      month1Based: activePeriod.currMonth,
      startISO: activePeriod.mtdStartISO,
      endISO: activePeriod.mtdEndISO,
      salesByDate: ledger.salesByDate,
      hijriCalendarMap,
      calendarMode: calendarComparisonMode,
      fallbackRatio: Math.min(
        1,
        Math.max(0.01, activePeriod.mtdWorkingDays / activePeriod.daysInCurrMonth)
      ),
    });

    const sumDateRange = (sourceMap: Map<string, number>, startISO: string, endISO: string): number => {
      let sum = 0;
      sourceMap.forEach((val, iso) => {
        if (iso >= startISO && iso <= endISO) sum += val;
      });
      return sum;
    };

    const getCurrYearMonthSales = (month1Based: number, isActiveMtdCurrMonth: boolean): number => {
      const mKey = `${activePeriod.currYear}-${String(month1Based).padStart(2, '0')}`;
      const liveVal = ledger.salesByMonth.get(mKey) ?? 0;
      if (hasLiveCurrYearAnywhere) {
        return liveVal;
      }
      const scale = isActiveMtdCurrMonth ? mtdDayScale : 1;
      if (activePeriod.currYear === 2026 && month1Based <= 5) {
        return Math.round((dist2026Prior[month1Based - 1] ?? 0) * scale);
      }
      if (activePeriod.currYear === 2025) {
        return Math.round((dist2025[month1Based - 1] ?? 0) * scale);
      }
      if (activePeriod.currYear === 2024) {
        return Math.round((dist2024[month1Based - 1] ?? 0) * scale);
      }
      return 0;
    };

    const getMasehiPrevYearMonthSales = (
      month1Based: number,
      isActiveMtdCurrMonth: boolean
    ): number => {
      const prevYear = activePeriod.ly1Year;
      const mKey = `${prevYear}-${String(month1Based).padStart(2, '0')}`;

      // 1. Live actual sales for prevYear exist in workspace: strictly sum ONLY valid prevYear records
      if (hasLivePrevYearAnywhere) {
        if (isActiveMtdCurrMonth) {
          return sumDateRange(
            ledger.salesByDate,
            activePeriod.ly1MtdStartISO,
            activePeriod.ly1MtdEndISO
          );
        }
        return ledger.salesByMonth.get(mKey) ?? 0;
      }

      // 2. No live prevYear records exist anywhere: check explicit imported SPD LY column
      if (ledger.hasImportedLyInScope) {
        if (isActiveMtdCurrMonth) {
          return sumDateRange(
            ledger.importedLyByDate,
            activePeriod.mtdStartISO,
            activePeriod.mtdEndISO
          );
        }
        const currMonthKey = `${activePeriod.currYear}-${String(month1Based).padStart(2, '0')}`;
        return ledger.importedLyByMonth.get(currMonthKey) ?? 0;
      }

      // 3. Demo/seed fallback ONLY when neither live prevYear records nor imported LY columns exist
      const scale = isActiveMtdCurrMonth ? mtdDayScale : 1;
      if (prevYear === 2025) return Math.round((dist2025[month1Based - 1] ?? 0) * scale);
      if (prevYear === 2024) return Math.round((dist2024[month1Based - 1] ?? 0) * scale);
      return 0;
    };

    const getHijriPrevYearMonthSales = (
      currYear: number,
      monthNum: number,
      onlyMtdWindow: boolean
    ): number => {
      // Deduplicate mapped LY dates via Set so Hijri day-29/30 edge cases or overrides NEVER double-count a date
      const uniqueLyDates = new Set<string>();
      if (onlyMtdWindow) {
        let cur = activePeriod.mtdStartISO;
        let guard = 0;
        while (cur <= activePeriod.mtdEndISO && guard < 62) {
          uniqueLyDates.add(resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah'));
          cur = addDaysUTCISO(cur, 1);
          guard++;
        }
      } else {
        const days = getDaysInMonthUTC(currYear, monthNum);
        for (let d = 1; d <= days; d++) {
          const tyISO = `${currYear}-${String(monthNum).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
          uniqueLyDates.add(resolveMappedLyDate(tyISO, hijriCalendarMap, 'hijriyah'));
        }
      }

      // 1. Live prevYear records exist: strictly sum deduplicated mapped LY dates from authoritative ledger
      if (hasLivePrevYearAnywhere) {
        let liveSum = 0;
        uniqueLyDates.forEach((lyISO) => {
          liveSum += ledger.salesByDate.get(lyISO) ?? 0;
        });
        return liveSum;
      }

      // 2. Pure demo/seed fallback ONLY when zero live prevYear records exist in workspace
      let baselineFallbackSum = 0;
      uniqueLyDates.forEach((lyISO) => {
        const lyYear = Number(lyISO.slice(0, 4));
        const lyMonth = Number(lyISO.slice(5, 7));
        const lyDays = getDaysInMonthUTC(lyYear, lyMonth) || 30;
        if (lyYear === 2025) {
          baselineFallbackSum += (dist2025[lyMonth - 1] ?? 0) / lyDays;
        } else if (lyYear === 2024) {
          baselineFallbackSum += (dist2024[lyMonth - 1] ?? 0) / lyDays;
        } else if (lyYear === 2026 && lyMonth <= 5) {
          baselineFallbackSum += (dist2026Prior[lyMonth - 1] ?? 0) / lyDays;
        }
      });
      return Math.round(baselineFallbackSum);
    };

    const currYearMasterData = masterTargetStore.years?.[String(activePeriod.currYear)];
    const targetByBranchId = new Map(targets.map((t) => [t.branchId, t]));
    const isFullCurrMonthSelected =
      activePeriod.mtdStartISO <= `${activePeriod.currMonthKey}-01` &&
      activePeriod.mtdEndISO >=
        `${activePeriod.currMonthKey}-${String(activePeriod.daysInCurrMonth).padStart(2, '0')}`;

    const getCurrYearMonthTargetNs = (month1Based: number, isActiveMtdCurrMonth: boolean): number => {
      const mc = String(month1Based).padStart(2, '0') as MonthCode;
      const mKey = `${activePeriod.currYear}-${mc}`;
      let total = 0;
      scopedBranches.forEach((br) => {
        const mtCell = getMasterTargetBranchCell(currYearMasterData, br, mc);
        if (mtCell && mtCell.ns > 0) {
          total += mtCell.ns;
          return;
        }
        const legacyMt = targetByBranchId.get(br.id)?.monthlyTargets?.[mKey];
        if (legacyMt && legacyMt.targetNs > 0) {
          total += legacyMt.targetNs;
        }
      });
      if (isActiveMtdCurrMonth && !isFullCurrMonthSelected) {
        total = total * mtdDayScale;
      }
      return Math.round(total);
    };

    const rawPoints = ANNUAL_MONTH_CODES.map((code, idx) => {
      const monthNum = idx + 1;
      const isActiveCurrMonth = monthNum === activePeriod.currMonth;
      const prevSales =
        calendarComparisonMode === 'hijriyah'
          ? getHijriPrevYearMonthSales(activePeriod.currYear, monthNum, isActiveCurrMonth)
          : getMasehiPrevYearMonthSales(monthNum, isActiveCurrMonth);
      const isFutureInCurrYear = monthNum > activePeriod.currMonth;
      const rawCurr = isFutureInCurrYear
        ? null
        : getCurrYearMonthSales(monthNum, isActiveCurrMonth);
      const currSales =
        rawCurr === null
          ? null
          : rawCurr > 0
            ? rawCurr
            : prevSales > 0 && monthNum <= activePeriod.currMonth
              ? 0
              : null;
      const targetNs = getCurrYearMonthTargetNs(monthNum, isActiveCurrMonth);

      return {
        monthIndex: monthNum,
        code,
        shortLabel: ANNUAL_MONTH_SHORT[idx],
        prevYearSales: prevSales,
        currYearSales: currSales,
        targetNs,
      };
    });

    return rawPoints.map((pt, idx) => {
      const prevPt = idx > 0 ? rawPoints[idx - 1] : null;
      const mtmPrevPct =
        prevPt && prevPt.prevYearSales > 0 && pt.prevYearSales > 0
          ? ((pt.prevYearSales - prevPt.prevYearSales) / prevPt.prevYearSales) * 100
          : null;
      const mtmCurrPct =
        prevPt &&
        prevPt.currYearSales !== null &&
        prevPt.currYearSales > 0 &&
        pt.currYearSales !== null &&
        pt.currYearSales > 0
          ? ((pt.currYearSales - prevPt.currYearSales) / prevPt.currYearSales) * 100
          : null;
      const ytyPct =
        pt.prevYearSales > 0 && pt.currYearSales !== null
          ? ((pt.currYearSales - pt.prevYearSales) / pt.prevYearSales) * 100
          : pt.prevYearSales > 0 && pt.currYearSales === null
            ? -100
            : null;
      const achvPct =
        pt.targetNs > 0 && pt.currYearSales !== null
          ? (pt.currYearSales / pt.targetNs) * 100
          : null;

      return {
        ...pt,
        mtmPrevPct,
        mtmCurrPct,
        ytyPct,
        achvPct,
      };
    });
  }, [
    scopedBranches,
    transactions,
    dailyPerfRecords,
    isTransactionsPartial,
    loadedTxFromDateISO,
    histBaselines,
    masterTargetStore,
    targets,
    activePeriod.ly1Year,
    activePeriod.currYear,
    activePeriod.currMonth,
    activePeriod.currMonthKey,
    activePeriod.mtdStartISO,
    activePeriod.mtdEndISO,
    activePeriod.ly1MtdStartISO,
    activePeriod.ly1MtdEndISO,
    activePeriod.mtdWorkingDays,
    activePeriod.daysInCurrMonth,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
    refreshTick,
  ]);

  const splineData = useMemo<SplinePoint[]>(() => {
    const useMonthly =
      chartGranularity === 'monthly' ||
      (chartGranularity === 'auto' && dateBounds.dayCount > 45);

    const map = new Map<string, { actual: number; days: Set<string>; txCount: number }>();

    if (usingImportedDailyPerf) {
      const dedupedFiltered = deduplicateDailyPerfRecords(filteredPerfRecords);
      dedupedFiltered.forEach((rec) => {
        const key = useMonthly ? rec.dateISO.slice(0, 7) : rec.dateISO;
        const entry = map.get(key) ?? { actual: 0, days: new Set<string>(), txCount: 0 };
        entry.actual += resolvePerfNetSales(rec);
        entry.days.add(rec.dateISO);
        entry.txCount += rec.stdActual;
        map.set(key, entry);
      });
    } else {
      const dedupedValidTx = deduplicateTransactions(validTx);
      dedupedValidTx.forEach((tx) => {
        const key = useMonthly ? tx.dateISO.slice(0, 7) : tx.dateISO;
        const entry = map.get(key) ?? { actual: 0, days: new Set<string>(), txCount: 0 };
        entry.actual += resolveTransactionNetSalesDpp(tx);
        entry.days.add(tx.dateISO);
        entry.txCount += 1;
        map.set(key, entry);
      });
    }

    const sortedKeys = Array.from(map.keys()).sort();
    const slicedKeys = !useMonthly && sortedKeys.length > 14 ? sortedKeys.slice(-14) : sortedKeys;

    return slicedKeys.map((key) => {
      const entry = map.get(key)!;
      const label = useMonthly ? formatMonthYearID(key) : formatShortDateID(key);
      const target = useMonthly ? dailyTargetSum * Math.max(1, entry.days.size) : dailyTargetSum;
      return {
        label,
        actual: entry.actual,
        target,
        txCount: Math.round(entry.txCount),
      };
    });
  }, [
    usingImportedDailyPerf,
    filteredPerfRecords,
    validTx,
    chartGranularity,
    dateBounds.dayCount,
    dailyTargetSum,
    refreshVersion,
    refreshTick,
  ]);

  const allStoreSummary = storeGroupSummaries[0];

  // Resolve authoritative per-item targets for Detail Sales from Posted Target Simulation for activePeriod.currMonthKey
  const effectiveDetailItemTargets = useMemo<{
    items: ItemTarget[];
    hints: Record<
      string,
      {
        itemName?: string;
        dept?: string;
        subdept?: string;
        category?: string;
        subcategory?: string;
      }
    >;
    isAuthoritative: boolean;
  }>(() => {
    const pk = activePeriod.currMonthKey;
    if (
      postedTargetPeriodData &&
      postedTargetPeriodData.periodKey === pk &&
      Boolean(postedTargetPeriodData.postedAtISO)
    ) {
      const hasSameItems = postedTargetPeriodData.sameStore.items.length > 0;
      const hasNewItems = postedTargetPeriodData.newStore.items.length > 0;
      const allSelectedSame =
        !isAllBranchesSelected(filters.selectedBranchId) &&
        scopedBranches.length > 0 &&
        scopedBranches.every((b) => b.storeType !== 'New Store');
      const allSelectedNew =
        !isAllBranchesSelected(filters.selectedBranchId) &&
        scopedBranches.length > 0 &&
        scopedBranches.every((b) => b.storeType === 'New Store');

      let sourceRows: TargetAllocationItemRow[] = [];
      if (allSelectedSame && hasSameItems) {
        sourceRows = postedTargetPeriodData.sameStore.items;
      } else if (allSelectedNew && hasNewItems) {
        sourceRows = postedTargetPeriodData.newStore.items;
      } else if (postedTargetPeriodData.postedScope === 'same-store' && hasSameItems) {
        sourceRows = postedTargetPeriodData.sameStore.items;
      } else if (postedTargetPeriodData.postedScope === 'new-store' && hasNewItems) {
        sourceRows = postedTargetPeriodData.newStore.items;
      } else {
        sourceRows = combineSameAndNewStoreItems(
          postedTargetPeriodData.sameStore.items,
          postedTargetPeriodData.newStore.items
        );
      }

      if (sourceRows.length > 0) {
        const basis = postedTargetPeriodData.postedSummary?.postedNsBasis ?? 'dpp';
        const items: ItemTarget[] = [];
        const hints: Record<
          string,
          {
            itemName?: string;
            dept?: string;
            subdept?: string;
            category?: string;
            subcategory?: string;
          }
        > = {};

        for (let i = 0; i < sourceRows.length; i++) {
          const row = sourceRows[i];
          const resolvedRow = masterGmConfig
            ? {
                ...row,
                targetGmPct: resolveTargetGmForRow(
                  {
                    itemCode: row.itemCode,
                    subcategory: row.subcategory,
                    category: row.category,
                    subdept: row.subdept,
                    dept: row.dept,
                    productRole: row.productRole,
                    tagProduct: row.tag,
                  },
                  masterGmConfig.targetGmTotalPct,
                  masterGmConfig.rules,
                  pk
                ).targetGmPct,
                manualTargetGp: undefined,
              }
            : row;
          const derived = computeTargetItemDerived(resolvedRow);
          const itemNs = Math.round(basis === 'inc-ppn' ? derived.targetNs : derived.targetDpp);
          const itemGp = Math.round(derived.targetGp);
          if (itemNs <= 0 && itemGp === 0 && derived.targetQty <= 0) continue;
          items.push({
            id: `sim-post-${pk}-${row.itemCode}`,
            itemCode: row.itemCode,
            branchId: 'all',
            targetNs: itemNs,
            targetGp: itemGp,
            targetGmPct: Number(derived.actualTargetGmPct.toFixed(2)),
          });
          hints[row.itemCode] = {
            itemName: row.itemName,
            dept: row.dept,
            subdept: row.subdept,
            category: row.category,
            subcategory: row.subcategory,
          };
        }

        if (items.length > 0) {
          return { items, hints, isAuthoritative: true };
        }
      }
    }

    const applyLiveGmToFallback = (list: ItemTarget[]): ItemTarget[] => {
      if (!masterGmConfig) return list;
      return list.map((it) => {
        const h = resolveItemHierarchy(it.itemCode);
        const gmPct = resolveTargetGmForRow(
          {
            itemCode: it.itemCode,
            subcategory: h.subcategory,
            category: h.category,
            subdept: h.subdept,
            dept: h.dept,
            tagProduct: '',
            productRole: '',
          },
          masterGmConfig.targetGmTotalPct,
          masterGmConfig.rules,
          pk
        ).targetGmPct;
        return {
          ...it,
          targetGmPct: Number(gmPct.toFixed(2)),
          targetGp: Math.round(it.targetNs * (gmPct / 100)),
        };
      });
    };

    // Fallback 1: itemTargets in store explicitly posted for this YYYY-MM period
    const periodPrefix = `sim-post-${pk}-`;
    const matchedPosted = itemTargets.filter((it) => it.id.startsWith(periodPrefix));
    if (matchedPosted.length > 0) {
      return { items: applyLiveGmToFallback(matchedPosted), hints: {}, isAuthoritative: true };
    }

    // Fallback 2: non-sim-post manual itemTargets (avoid leaking another month's sim-post targets)
    const nonSimPost = itemTargets.filter((it) => !it.id.startsWith('sim-post-'));
    return {
      items: applyLiveGmToFallback(nonSimPost),
      hints: {},
      isAuthoritative: false,
    };
  }, [
    postedTargetPeriodData,
    activePeriod.currMonthKey,
    filters.selectedBranchId,
    scopedBranches,
    itemTargets,
    masterGmConfig,
    resolveItemHierarchy,
  ]);

  const detailSalesData = useMemo(
    () =>
      computeDetailSalesData({
        products,
        transactions,
        itemTargets: effectiveDetailItemTargets.items,
        postedTargetHints: effectiveDetailItemTargets.hints,
        hasAuthoritativeItemTargets: effectiveDetailItemTargets.isAuthoritative,
        branches: scopedBranches,
        totalBranchCount: branches.length,
        selectedBranchId: filters.selectedBranchId,
        groupBy: detailGroupBy,
        ly2MonthKey: activePeriod.ly2MonthKey,
        ly1MonthKey: activePeriod.ly1MonthKey,
        lmMonthKey: activePeriod.lmMonthKey,
        currMonthKey: activePeriod.currMonthKey,
        cmStartISO: activePeriod.mtdStartISO,
        cmEndISO: activePeriod.mtdEndISO,
        lmStartISO: activePeriod.lmStartISO,
        lmEndISO: activePeriod.lmEndISO,
        ly1StartISO: activePeriod.ly1MtdStartISO,
        ly1EndISO: activePeriod.ly1MtdEndISO,
        ly2StartISO: activePeriod.ly2MtdStartISO,
        ly2EndISO: activePeriod.ly2MtdEndISO,
        ly1DateSet: activePeriod.ly1MtdDateSet,
        ly2DateSet: activePeriod.ly2MtdDateSet,
        calendarComparisonMode,
        targetDayScale: computeLyDailyContributionRatio({
          year: activePeriod.currYear,
          month1Based: activePeriod.currMonth,
          startISO: activePeriod.mtdStartISO,
          endISO: activePeriod.mtdEndISO,
          salesByDate: scopeSalesByDate,
          hijriCalendarMap,
          calendarMode: calendarComparisonMode,
          fallbackRatio: activePeriod.mtdWorkingDays / activePeriod.daysInCurrMonth,
        }),
        authoritativeTotals: allStoreSummary
          ? {
              nsLy2: allStoreSummary.mtdLy2Ns,
              gpLy2: allStoreSummary.mtdLy2Gp,
              nsLy1: allStoreSummary.mtdLy1Ns,
              gpLy1: allStoreSummary.mtdLy1Gp,
              nsCm: allStoreSummary.mtdCmNs,
              gpCm: allStoreSummary.mtdCmGp,
              nsLm: allStoreSummary.mtdLmNs,
              gpLm: allStoreSummary.mtdLmGp,
              nsTrgt: allStoreSummary.mtdTargetNs,
              gpTrgt: allStoreSummary.mtdTargetGp,
            }
          : undefined,
        hierarchyFilters: detailHierarchyFilters,
        resolveItemHierarchy,
        selectedLabels: detailSelectedLabels,
        sortCol: detailSortCol,
        sortDir: detailSortDir,
      }),
    [
      products,
      transactions,
      effectiveDetailItemTargets,
      scopedBranches,
      branches.length,
      filters.selectedBranchId,
      detailGroupBy,
      activePeriod.ly2MonthKey,
      activePeriod.ly1MonthKey,
      activePeriod.lmMonthKey,
      activePeriod.currMonthKey,
      activePeriod.mtdStartISO,
      activePeriod.mtdEndISO,
      activePeriod.lmStartISO,
      activePeriod.lmEndISO,
      activePeriod.ly1MtdStartISO,
      activePeriod.ly1MtdEndISO,
      activePeriod.ly2MtdStartISO,
      activePeriod.ly2MtdEndISO,
      activePeriod.ly1MtdDateSet,
      activePeriod.ly2MtdDateSet,
      calendarComparisonMode,
      activePeriod.mtdWorkingDays,
      activePeriod.daysInCurrMonth,
      allStoreSummary,
      detailHierarchyFilters,
      resolveItemHierarchy,
      detailSelectedLabels,
      detailSortCol,
      detailSortDir,
    ]
  );

  const handleDetailGroupChange = (lvl: HierarchyLevel) => {
    setDetailGroupBy(lvl);
    setDetailSelectedLabels(null);
  };

  const handleDetailHierarchyFiltersChange = (next: HierarchyFilters) => {
    setDetailHierarchyFilters(next);
    setDetailSelectedLabels(null);
  };

  const handleDetailSort = (col: DetailSortColumn) => {
    if (detailSortCol === col) {
      setDetailSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setDetailSortCol(col);
      setDetailSortDir(col === 'label' ? 'asc' : 'desc');
    }
  };

  const handleExportPDF = () => {
    const activeBranchLabel = formatBranchSelectionLabel(
      branches,
      filters.selectedBranchId,
      { allLabel: `Semua Akses (${scopedBranches.length} Toko)`, maxNames: 6 }
    );

    exportSalesPerformPDF({
      brandName: settings.storeBrandName,
      branchLabel: activeBranchLabel,
      startISO: dateBounds.startISO,
      endISO: dateBounds.endISO,
      unit,
      kpi: kpiSummary,
      period: {
        mtdStartISO: activePeriod.mtdStartISO,
        mtdEndISO: activePeriod.mtdEndISO,
        currMonthLabel: activePeriod.currMonthLabel,
        lmMonthLabel: activePeriod.lmMonthLabel,
        ly1MonthLabel: activePeriod.ly1MonthLabel,
        ly2MonthLabel: activePeriod.ly2MonthLabel,
        currYearLabel: activePeriod.currYearLabel,
        ly1YearLabel: activePeriod.ly1YearLabel,
        ly2YearLabel: activePeriod.ly2YearLabel,
      },
      annualData: annualComparisonData.map((d) => ({
        code: d.code,
        prevYearSales: d.prevYearSales,
        currYearSales: d.currYearSales,
        mtmPrevPct: d.mtmPrevPct,
        mtmCurrPct: d.mtmCurrPct,
        ytyPct: d.ytyPct,
      })),
      storeGroupSummaries,
      detailSales: {
        groupBy: detailGroupBy,
        ly2MonthLabel: activePeriod.ly2MonthLabel,
        ly1MonthLabel: activePeriod.ly1MonthLabel,
        lmMonthLabel: formatMonthYY(activePeriod.lmMonthKey),
        currMonthLabel: activePeriod.currMonthLabel,
        rows: detailSalesData.rows,
        grandTotal: detailSalesData.grandTotal,
      },
    });
    pushToast('Laporan PDF Sales Perform (1 tabel/lembar) berhasil diekspor');
  };

  const renderGrowthCell = (val: number | null) => {
    if (val === null) return <span className="text-slate-400">-</span>;
    const isNeg = val < 0;
    return (
      <span
        className={`font-mono-num font-semibold ${
          isNeg ? 'text-red-600 dark:text-rose-400' : 'text-slate-900 dark:text-emerald-400'
        }`}
      >
        {formatPercent(val)}
      </span>
    );
  };

  const renderGrowthPillValue = (pct: number | null) => {
    const positive = pct !== null && pct >= 0;
    const negative = pct !== null && pct < 0;
    return (
      <div className="flex items-center gap-0.5 mt-0.5">
        {pct !== null &&
          (positive ? (
            <ArrowUpRight className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400 shrink-0" />
          ) : (
            <ArrowDownRight className="w-3.5 h-3.5 text-rose-600 dark:text-rose-400 shrink-0" />
          ))}
        <span
          className={`text-sm font-bold font-mono-num ${
            pct === null
              ? 'text-slate-400 dark:text-slate-500'
              : positive
                ? 'text-emerald-600 dark:text-emerald-400'
                : negative
                  ? 'text-rose-600 dark:text-rose-400'
                  : 'text-slate-500'
          }`}
        >
          {pct === null ? '-' : formatPercent(pct)}
        </span>
      </div>
    );
  };

  const renderKpiCard = (opts: {
    label: string;
    subtitle: string;
    icon: React.ReactNode;
    iconBgClass: string;
    mainValue: string;
    targetLabel: string;
    targetValue: string;
    lmLabel: string;
    lmValue: string;
    lyLabel: string;
    lyValue: string;
    achievementPct: number;
    hasTarget: boolean;
    growthLmPct: number | null;
    growthLyPct: number | null;
  }) => {
    const achMet = opts.hasTarget && opts.achievementPct >= 100;

    return (
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 flex flex-col justify-between gap-4 print-break-avoid">
        <div>
          <div className="flex items-center justify-between gap-3 mb-3">
            <div className="flex items-center gap-2.5 min-w-0">
              <div
                className={`w-9 h-9 rounded-full flex items-center justify-center shrink-0 ${opts.iconBgClass}`}
              >
                {opts.icon}
              </div>
              <div className="min-w-0">
                <div className="text-sm font-semibold text-slate-800 dark:text-slate-100 truncate">
                  {opts.label}
                </div>
                <div className="text-[11px] text-slate-400 dark:text-slate-500 truncate">
                  {opts.subtitle}
                </div>
              </div>
            </div>

            <div className="text-2xl sm:text-[26px] font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
              {opts.mainValue}
            </div>
          </div>

          <div className="mt-3 pt-3 border-t border-slate-100 dark:border-slate-800/80 space-y-1.5 text-xs">
            <div className="flex items-center justify-between gap-2">
              <span className="text-slate-500 dark:text-slate-400">{opts.targetLabel}</span>
              <span className="font-mono-num font-semibold text-slate-700 dark:text-slate-200">
                {opts.targetValue}
              </span>
            </div>
            <div className="flex items-center justify-between gap-2">
              <span className="text-slate-500 dark:text-slate-400">{opts.lmLabel}</span>
              <span className="font-mono-num font-semibold text-slate-700 dark:text-slate-200">
                {opts.lmValue}
              </span>
            </div>
            <div className="flex items-center justify-between gap-2">
              <span className="text-slate-500 dark:text-slate-400">{opts.lyLabel}</span>
              <span className="font-mono-num font-semibold text-slate-700 dark:text-slate-200">
                {opts.lyValue}
              </span>
            </div>
          </div>
        </div>

        {/* Bottom 3 columns side-by-side: Target, LM, LY */}
        <div className="pt-3 border-t border-slate-100 dark:border-slate-800 grid grid-cols-3 gap-2">
          <div>
            <div className="text-[11px] text-slate-400 dark:text-slate-500">Achievement</div>
            <div
              className={`text-sm font-bold font-mono-num mt-0.5 ${
                !opts.hasTarget
                  ? 'text-slate-400 dark:text-slate-500'
                  : achMet
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-rose-600 dark:text-rose-400'
              }`}
            >
              {opts.hasTarget ? formatPercent(opts.achievementPct, false) : '-'}
            </div>
            <div className="text-[10px] font-medium text-slate-400 dark:text-slate-500 mt-0.5">
              VS Target
            </div>
          </div>

          <div className="border-l border-slate-100 dark:border-slate-800 pl-3">
            <div className="text-[11px] text-slate-400 dark:text-slate-500">Pertumbuhan</div>
            {renderGrowthPillValue(opts.growthLmPct)}
            <div className="text-[10px] font-medium text-slate-400 dark:text-slate-500 mt-0.5">
              VS LM
            </div>
          </div>

          <div className="border-l border-slate-100 dark:border-slate-800 pl-3">
            <div className="text-[11px] text-slate-400 dark:text-slate-500">Pertumbuhan</div>
            {renderGrowthPillValue(opts.growthLyPct)}
            <div className="text-[10px] font-medium text-slate-400 dark:text-slate-500 mt-0.5">
              VS LY
            </div>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="space-y-4">
      {/* Clean Minimalist Header */}
      <div>
        <h1 className="text-xl sm:text-2xl font-bold text-slate-900 dark:text-white tracking-tight">
          Sales Perform
        </h1>
      </div>

      {/* Unified Filter & Action Toolbar (Left: Store/Period/LY · Right: Unit/Slideshow/Export) */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <WorkspaceFilterBar showStore showPeriod showLySwitch align="left" />

        <div className="no-print flex flex-wrap items-center gap-2 ml-auto pl-3 border-l border-slate-200/80 dark:border-slate-800">
          {/* Penuh / Jutaan / Miliyaran Switch */}
          <div className="flex items-center p-1 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-xs">
            {(
              [
                { id: 'full', label: 'Penuh (Rp)' },
                { id: 'million', label: 'Jutaan (Jt)' },
                { id: 'billion', label: 'Miliyaran (M)' },
              ] as Array<{ id: DisplayUnit; label: string }>
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setDisplayUnit(opt.id)}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                  unit === opt.id
                    ? 'bg-[#F9A602] text-white shadow-sm'
                    : 'text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-200'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />

          <TableRefreshButton />

          {canExport && (
            <button
              type="button"
              onClick={handleExportPDF}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs font-semibold transition-colors whitespace-nowrap"
            >
              <FileDown className="w-3.5 h-3.5 text-[#F9A602]" />
              <span>Ekspor PDF</span>
            </button>
          )}
        </div>
      </div>

      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="Sales Perform"
        reportSubtitle={`Periode ${formatDateID(dateBounds.startISO)} — ${formatDateID(dateBounds.endISO)} · ${kpiSummary.storeCount} toko · ${kpiSummary.workingDays} hari kerja`}
      >
      <ReportSlide
        id="kpi-utama"
        title="KPI Utama Penjualan"
        subtitle="Ringkasan Net Sales, SPD, STD & APC beserta pencapaian Target, LM, dan LY"
      >
      {/* Top 2x2 Grid: Row 1 (Net Sales, SPD) · Row 2 (STD, APC) */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {renderKpiCard({
          label: 'Total Net Sales',
          subtitle: `${kpiSummary.totalTransactions.toLocaleString('id-ID')} transaksi (${kpiSummary.storeCount} toko · ${kpiSummary.workingDays} hari)`,
          icon: <Wallet className="w-4 h-4" />,
          iconBgClass:
            'bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400',
          mainValue: formatMillionIDR(kpiSummary.netSales, unit),
          targetLabel: 'NS Target',
          targetValue: formatMillionIDR(kpiSummary.targetNetSales, unit),
          lmLabel: 'NS LM',
          lmValue:
            kpiSummary.lmNetSales > 0
              ? formatMillionIDR(kpiSummary.lmNetSales, unit)
              : '-',
          lyLabel: 'NS LY',
          lyValue:
            kpiSummary.lyNetSales > 0
              ? formatMillionIDR(kpiSummary.lyNetSales, unit)
              : '-',
          achievementPct: kpiSummary.nsAchPct,
          hasTarget: kpiSummary.targetNetSales > 0,
          growthLmPct: kpiSummary.nsGrowthLmPct,
          growthLyPct: kpiSummary.nsGrowthLyPct,
        })}

        {renderKpiCard({
          label: 'SPD',
          subtitle: 'Net Sales ÷ Jumlah Toko ÷ Hari Kerja (STD × APC)',
          icon: <TrendingUp className="w-4 h-4" />,
          iconBgClass:
            'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-600 dark:text-emerald-400',
          mainValue: formatIDR(kpiSummary.spd),
          targetLabel: 'SPD Target',
          targetValue: formatIDR(kpiSummary.targetSpd),
          lmLabel: 'SPD LM',
          lmValue: kpiSummary.lmSpd > 0 ? formatIDR(kpiSummary.lmSpd) : '-',
          lyLabel: 'SPD LY',
          lyValue: kpiSummary.lySpd > 0 ? formatIDR(kpiSummary.lySpd) : '-',
          achievementPct: kpiSummary.spdAchPct,
          hasTarget: kpiSummary.targetSpd > 0,
          growthLmPct: kpiSummary.spdGrowthLmPct,
          growthLyPct: kpiSummary.spdGrowthLyPct,
        })}

        {renderKpiCard({
          label: 'STD',
          subtitle: 'Total Transaksi ÷ Jumlah Toko ÷ Hari Kerja',
          icon: <ShoppingBag className="w-4 h-4" />,
          iconBgClass:
            'bg-violet-50 dark:bg-violet-950/60 text-violet-600 dark:text-violet-400',
          mainValue: formatNumber(kpiSummary.std, 1),
          targetLabel: 'STD Target',
          targetValue: formatNumber(kpiSummary.targetStd, 1),
          lmLabel: 'STD LM',
          lmValue: kpiSummary.lmStd > 0 ? formatNumber(kpiSummary.lmStd, 1) : '-',
          lyLabel: 'STD LY',
          lyValue: kpiSummary.lyStd > 0 ? formatNumber(kpiSummary.lyStd, 1) : '-',
          achievementPct: kpiSummary.stdAchPct,
          hasTarget: kpiSummary.targetStd > 0,
          growthLmPct: kpiSummary.stdGrowthLmPct,
          growthLyPct: kpiSummary.stdGrowthLyPct,
        })}

        {renderKpiCard({
          label: 'APC',
          subtitle: 'Rata-rata belanja per struk (Net Sales ÷ Transaksi)',
          icon: <ReceiptText className="w-4 h-4" />,
          iconBgClass: 'bg-sky-50 dark:bg-sky-950/60 text-sky-600 dark:text-sky-400',
          mainValue: formatIDR(kpiSummary.apc),
          targetLabel: 'APC Target',
          targetValue: formatIDR(kpiSummary.targetApc),
          lmLabel: 'APC LM',
          lmValue: kpiSummary.lmApc > 0 ? formatIDR(kpiSummary.lmApc) : '-',
          lyLabel: 'APC LY',
          lyValue: kpiSummary.lyApc > 0 ? formatIDR(kpiSummary.lyApc) : '-',
          achievementPct: kpiSummary.apcAchPct,
          hasTarget: kpiSummary.targetApc > 0,
          growthLmPct: kpiSummary.apcGrowthLmPct,
          growthLyPct: kpiSummary.apcGrowthLyPct,
        })}
      </div>
      </ReportSlide>

      <ReportSlide
        id="overall-sales"
        title="Overall Sales & Tren Periode"
        subtitle={`Perbandingan penjualan tahunan (${activePeriod.ly1YearLabel} vs ${activePeriod.currYearLabel}) & tren periode aktif`}
      >
      {/* 2. OVERALL SALES: 1-YEAR JAN-DEC COMPARISON CHART + ATTACHED MATRIX */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
        <div className="flex flex-wrap items-start justify-between gap-4 mb-4">
          <div>
            <div className="text-sm font-medium text-slate-500 dark:text-slate-400">
              Overall Sales
            </div>
            <div className="flex flex-wrap items-baseline gap-3 mt-1">
              <span className="text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
                {formatIDR(kpiSummary.netSales)}
              </span>
              <span className="text-xs font-semibold font-mono-num text-[#F9A602] dark:text-indigo-400">
                SPD {formatIDR(kpiSummary.spd)}/hari/toko
              </span>
            </div>
          </div>

          <div className="no-print flex flex-wrap items-center gap-3">
            <div className="flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
              <button
                type="button"
                onClick={() => setOverallChartMode('annual')}
                className={`px-3 py-1 rounded-lg font-medium transition-colors whitespace-nowrap ${
                  overallChartMode === 'annual'
                    ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-500 dark:text-slate-400 hover:text-slate-800'
                }`}
              >
                Tahunan (Jan–Des)
              </button>
              <button
                type="button"
                onClick={() => setOverallChartMode('period')}
                className={`px-3 py-1 rounded-lg font-medium transition-colors whitespace-nowrap ${
                  overallChartMode === 'period'
                    ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-500 dark:text-slate-400 hover:text-slate-800'
                }`}
              >
                Tren Periode Aktif
              </button>
            </div>

            {overallChartMode === 'period' && (
              <>
                <div className="flex items-center gap-3 text-xs text-slate-600 dark:text-slate-300">
                  <span className="flex items-center gap-1.5">
                    <span className="w-2.5 h-2.5 rounded-full bg-[#F9A602]" />
                    Sales Aktual
                  </span>
                  <span className="flex items-center gap-1.5">
                    <span className="w-2.5 h-2.5 rounded-full bg-purple-500" />
                    Target
                  </span>
                </div>

                <div className="flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                  {(['auto', 'daily', 'monthly'] as const).map((mode) => (
                    <button
                      key={mode}
                      type="button"
                      onClick={() => setChartGranularity(mode)}
                      className={`px-2.5 py-1 rounded-lg font-medium transition-colors whitespace-nowrap ${
                        chartGranularity === mode
                          ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-sm'
                          : 'text-slate-500 dark:text-slate-400 hover:text-slate-800'
                      }`}
                    >
                      {mode === 'auto' ? 'Otomatis' : mode === 'daily' ? 'Harian' : 'Bulanan'}
                    </button>
                  ))}
                </div>
              </>
            )}
          </div>
        </div>

        {overallChartMode === 'annual' ? (
          <AnnualSalesComparisonChart
            data={annualComparisonData}
            prevYearLabel={activePeriod.ly1YearLabel}
            currYearLabel={activePeriod.currYearLabel}
            displayUnit={unit}
            activeMonthNumber={activePeriod.currMonth}
            periodBadgeText={`MTD ${formatDateID(activePeriod.mtdStartISO)}–${formatDateID(activePeriod.mtdEndISO)}`}
          />
        ) : (
          <SplineSalesChart data={splineData} actualLabel="Net Sales" targetLabel="Target" />
        )}
      </div>
      </ReportSlide>

      <ReportSlide
        id="ringkasan-mtd-ytd"
        title="Ringkasan Totalan MTD & YTD"
        subtitle={`All Store, Same Store & New Store · ${activePeriod.currMonthLabel} (${activePeriod.currYearLabel})`}
      >
      {/* 3. RINGKASAN TOTALAN ALL STORE / SAME STORE / NEW STORE (MTD & YTD DINAMIS) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div>
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Ringkasan Totalan MTD &amp; YTD (All / Same / New Store)
            </h2>
          </div>
          <TableRefreshButton size="xs" />
        </div>

        <div className="overflow-auto max-h-[calc(100vh-260px)]">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="sticky top-0 z-20">
              <tr className="bg-amber-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 font-semibold border-y border-slate-200 dark:border-slate-700">
                <th rowSpan={2} className="py-2.5 px-3 w-[116px] min-w-[116px] max-w-[116px] sticky left-0 z-40 bg-amber-50 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  KETERANGAN
                </th>
                <th rowSpan={2} className="py-2.5 px-2.5 w-[64px] min-w-[64px] text-center sticky left-[116px] z-40 bg-amber-50 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.18)] whitespace-nowrap">
                  DESC
                </th>
                <th colSpan={8} className="py-2 px-3 text-center border-b border-r border-slate-200 dark:border-slate-700">
                  MTD (Month-to-Date · {activePeriod.currMonthLabel})
                </th>
                <th colSpan={6} className="py-2 px-3 text-center border-b border-slate-200 dark:border-slate-700">
                  YTD (Year-to-Date · {activePeriod.currYearLabel} s.d. {activePeriod.currMonthLabel})
                </th>
              </tr>
              <tr className="bg-amber-50/60 dark:bg-slate-800/70 text-slate-600 dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                <th className="py-2 px-2.5 text-right">{activePeriod.ly2MonthLabel}</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.ly1MonthLabel}</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.lmMonthLabel}</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.currMonthLabel}</th>
                <th className="py-2 px-2.5 text-right">Target</th>
                <th className="py-2 px-2.5 text-right">%ACH</th>
                <th className="py-2 px-2.5 text-right">Grt LM</th>
                <th className="py-2 px-2.5 text-right border-r border-slate-200 dark:border-slate-700">Grt LY</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.ly2YearLabel}</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.ly1YearLabel}</th>
                <th className="py-2 px-2.5 text-right">{activePeriod.currYearLabel}</th>
                <th className="py-2 px-2.5 text-right">Target</th>
                <th className="py-2 px-2.5 text-right">%ACH</th>
                <th className="py-2 px-2.5 text-right">Grt LY</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {storeGroupSummaries.map((grp) => {
                const gmLy2 = calcGmPct(grp.mtdLy2Gp, grp.mtdLy2Ns);
                const gmLy1 = calcGmPct(grp.mtdLy1Gp, grp.mtdLy1Ns);
                const gmLm = calcGmPct(grp.mtdLmGp, grp.mtdLmNs);
                const gmCm = calcGmPct(grp.mtdCmGp, grp.mtdCmNs);
                const gmTgt = calcGmPct(grp.mtdTargetGp, grp.mtdTargetNs);

                const ytdGmPrev2 = calcGmPct(grp.ytdPrev2Gp, grp.ytdPrev2Ns);
                const ytdGmPrev1 = calcGmPct(grp.ytdPrev1Gp, grp.ytdPrev1Ns);
                const ytdGmCurr = calcGmPct(grp.ytdCurrGp, grp.ytdCurrNs);
                const ytdGmTgt = calcGmPct(grp.ytdTargetGp, grp.ytdTargetNs);

                return (
                  <React.Fragment key={grp.label}>
                    {/* Row 1: NS */}
                    <tr className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40 border-t-2 border-slate-200/80 dark:border-slate-700">
                      <td
                        rowSpan={3}
                        className="py-2.5 px-3 w-[116px] min-w-[116px] max-w-[116px] font-bold text-slate-900 dark:text-white align-middle sticky left-0 z-10 bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-800 whitespace-nowrap"
                      >
                        {grp.label}
                      </td>
                      <td className="py-2 px-2.5 w-[64px] min-w-[64px] text-center font-semibold text-slate-600 dark:text-slate-300 sticky left-[116px] z-10 bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-700 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.18)] whitespace-nowrap">
                        NS
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy2Ns > 0 ? formatReportAmount(grp.mtdLy2Ns, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy1Ns > 0 ? formatReportAmount(grp.mtdLy1Ns, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {formatReportAmount(grp.mtdLmNs, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white">
                        {formatReportAmount(grp.mtdCmNs, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {formatReportAmount(grp.mtdTargetNs, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                        {calcAchPct(grp.mtdCmNs, grp.mtdTargetNs).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(calcGrowthPct(grp.mtdCmNs, grp.mtdLmNs))}
                      </td>
                      <td className="py-2 px-2.5 text-right border-r border-slate-100 dark:border-slate-800">
                        {renderGrowthCell(calcGrowthPct(grp.mtdCmNs, grp.mtdLy1Ns))}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev2Ns > 0 ? formatReportAmount(grp.ytdPrev2Ns, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev1Ns > 0 ? formatReportAmount(grp.ytdPrev1Ns, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white">
                        {formatReportAmount(grp.ytdCurrNs, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {formatReportAmount(grp.ytdTargetNs, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                        {calcAchPct(grp.ytdCurrNs, grp.ytdTargetNs).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(calcGrowthPct(grp.ytdCurrNs, grp.ytdPrev1Ns))}
                      </td>
                    </tr>

                    {/* Row 2: GP */}
                    <tr className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                      <td className="py-2 px-2.5 w-[64px] min-w-[64px] text-center font-semibold text-slate-600 dark:text-slate-300 sticky left-[116px] z-10 bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-700 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.18)] whitespace-nowrap">
                        GP
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy2Gp > 0 ? formatReportAmount(grp.mtdLy2Gp, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy1Gp > 0 ? formatReportAmount(grp.mtdLy1Gp, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {formatReportAmount(grp.mtdLmGp, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white">
                        {formatReportAmount(grp.mtdCmGp, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {formatReportAmount(grp.mtdTargetGp, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                        {calcAchPct(grp.mtdCmGp, grp.mtdTargetGp).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(calcGrowthPct(grp.mtdCmGp, grp.mtdLmGp))}
                      </td>
                      <td className="py-2 px-2.5 text-right border-r border-slate-100 dark:border-slate-800">
                        {renderGrowthCell(calcGrowthPct(grp.mtdCmGp, grp.mtdLy1Gp))}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev2Gp > 0 ? formatReportAmount(grp.ytdPrev2Gp, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev1Gp > 0 ? formatReportAmount(grp.ytdPrev1Gp, unit) : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white">
                        {formatReportAmount(grp.ytdCurrGp, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {formatReportAmount(grp.ytdTargetGp, unit)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                        {calcAchPct(grp.ytdCurrGp, grp.ytdTargetGp).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(calcGrowthPct(grp.ytdCurrGp, grp.ytdPrev1Gp))}
                      </td>
                    </tr>

                    {/* Row 3: %GM */}
                    <tr className="bg-slate-50/60 dark:bg-slate-800/30 font-semibold">
                      <td className="py-2 px-2.5 w-[64px] min-w-[64px] text-center text-slate-700 dark:text-slate-200 sticky left-[116px] z-10 bg-slate-50 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.18)] whitespace-nowrap">
                        %GM
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy2Ns > 0 ? `${gmLy2.toFixed(2)}%` : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.mtdLy1Ns > 0 ? `${gmLy1.toFixed(2)}%` : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">{gmLm.toFixed(2)}%</td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-[#F9A602] dark:text-indigo-400">
                        {gmCm.toFixed(2)}%
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {gmTgt.toFixed(2)}%
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {calcAchPct(gmCm, gmTgt).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(gmLm > 0 ? gmCm - gmLm : null)}
                      </td>
                      <td className="py-2 px-2.5 text-right border-r border-slate-100 dark:border-slate-800">
                        {renderGrowthCell(gmLy1 > 0 ? gmCm - gmLy1 : null)}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev2Ns > 0 ? `${ytdGmPrev2.toFixed(2)}%` : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {grp.ytdPrev1Ns > 0 ? `${ytdGmPrev1.toFixed(2)}%` : '-'}
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-[#F9A602] dark:text-indigo-400">
                        {ytdGmCurr.toFixed(2)}%
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num text-slate-500">
                        {ytdGmTgt.toFixed(2)}%
                      </td>
                      <td className="py-2 px-2.5 text-right font-mono-num">
                        {calcAchPct(ytdGmCurr, ytdGmTgt).toFixed(1)}%
                      </td>
                      <td className="py-2 px-2.5 text-right">
                        {renderGrowthCell(ytdGmPrev1 > 0 ? ytdGmCurr - ytdGmPrev1 : null)}
                      </td>
                    </tr>
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
      </ReportSlide>

      <ReportSlide
        id="detail-sales"
        title="Detail Sales per Hierarki & Item"
        subtitle={`Breakdown ${detailGroupBy.toUpperCase()} · ${formatMonthYY(activePeriod.lmMonthKey)} vs ${activePeriod.currMonthLabel}`}
      >
      {/* 4. DETAIL SALES */}
      <SalesDetailReportSection
        groupBy={detailGroupBy}
        onChangeGroupBy={handleDetailGroupChange}
        selectedLabels={detailSelectedLabels}
        onChangeSelectedLabels={setDetailSelectedLabels}
        hierarchyFilters={detailHierarchyFilters}
        hierarchyOptions={detailSalesData.hierarchyOptions}
        onChangeHierarchyFilters={handleDetailHierarchyFiltersChange}
        sortCol={detailSortCol}
        sortDir={detailSortDir}
        onSort={handleDetailSort}
        allLabels={detailSalesData.allLabels}
        detailRows={detailSalesData.rows}
        leafRecords={detailSalesData.leafRecords}
        grandTotal={detailSalesData.grandTotal}
        ly2MonthLabel={activePeriod.ly2MonthLabel}
        ly1MonthLabel={activePeriod.ly1MonthLabel}
        lmMonthLabel={formatMonthYY(activePeriod.lmMonthKey)}
        currMonthLabel={activePeriod.currMonthLabel}
        onExportPdf={handleExportPDF}
      />
      </ReportSlide>
      </ReportSlideDeck>
    </div>
  );
};
