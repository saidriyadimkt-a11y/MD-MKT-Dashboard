import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  Download,
  Percent,
  TrendingUp,
  Users,
  ShoppingCart,
  Target,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { WorkspaceFilterBar } from '../common/WorkspaceFilterBar';
import {
  MASTER_TARGET_UPDATED_EVENT,
  MasterTargetStoreData,
  MonthCode,
  getCalendarDaysInMonth,
  hydrateMasterTargetFromApi,
  readMasterTargetStore,
} from '../../utils/masterTargetStorage';
import {
  exportToCSV,
  formatDateID,
  formatIDR,
  formatPercent,
} from '../../utils/formatters';
import { filterBranchesBySelection } from '../../utils/branchFilter';
import { resolveMappedLyDate } from '../../utils/hijriCalendar';
import {
  buildCanonicalDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
  resolveTransactionNetSalesDpp,
} from '../../utils/salesDedup';
import { computeWeightedGmPct, resolveLineNsAndGp } from '../../utils/gmMetrics';
import {
  OutletComparisonMetric,
  SpdComparisonItem,
  SpdStdApcComboChart,
} from '../charts/InteractiveCharts';
import {
  ReportSlide,
  ReportSlideDeck,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';
import { DailySalesMarginReportCard } from './DailySalesMarginReportCard';

const SHORT_MONTH_3 = [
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
] as const;

function formatShortMonthYear(iso: string): string {
  const [y, m] = iso.split('-').map(Number);
  if (!y || !m || m < 1 || m > 12) return iso;
  return `${SHORT_MONTH_3[m - 1]} ${String(y).slice(-2)}`;
}

function shiftMonthDateISO(baseISO: string, deltaMonths: number): string {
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

function shiftYearDateISO(baseISO: string, deltaYears: number): string {
  return shiftMonthDateISO(baseISO, deltaYears * 12);
}

function normalizeStoreMatchKey(raw: string): string {
  return String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/^(outlet|cabang|toko|store)\s+/i, '')
    .replace(/[^a-z0-9]+/g, '');
}

/**
 * Resolve SPD, STD, APC target for a branch over [startISO..endISO] directly from
 * Merchandising > Target & Pricing > Master Target (store channel).
 * Returns null if Master Target has no budget data for this branch & period.
 */
function lookupMasterTargetSpdStdApcForRange(
  storeData: MasterTargetStoreData,
  branch: { id: string; code?: string; name: string },
  startISO: string,
  endISO: string
): {
  targetSpd: number;
  targetStd: number;
  targetApc: number;
  targetGmPct: number;
  sumNs: number;
  sumGp: number;
} | null {
  if (!startISO || !endISO || startISO > endISO) return null;
  const startY = Number(startISO.slice(0, 4));
  const startM = Number(startISO.slice(5, 7));
  const endY = Number(endISO.slice(0, 4));
  const endM = Number(endISO.slice(5, 7));
  if (!startY || !startM || !endY || !endM) return null;

  const targetNameNorm = normalizeStoreMatchKey(branch.name);
  const targetCodeNorm = normalizeStoreMatchKey(branch.code ?? '');

  let sumNs = 0;
  let sumGp = 0;
  let sumStruk = 0;
  let sumJhk = 0;
  let matchedAny = false;

  let curY = startY;
  let curM = startM;
  let guard = 0;
  while ((curY < endY || (curY === endY && curM <= endM)) && guard < 120) {
    guard++;
    const yearData = storeData.years?.[String(curY)];
    const monthCode = String(curM).padStart(2, '0') as MonthCode;
    const daysInMo = getCalendarDaysInMonth(curY, curM) || 30;
    const monthStartISO = `${curY}-${monthCode}-01`;
    const monthEndISO = `${curY}-${monthCode}-${String(daysInMo).padStart(2, '0')}`;
    const effStart = startISO > monthStartISO ? startISO : monthStartISO;
    const effEnd = endISO < monthEndISO ? endISO : monthEndISO;
    const startDay = Number(effStart.slice(8, 10)) || 1;
    const endDay = Number(effEnd.slice(8, 10)) || daysInMo;
    const overlapDays = Math.max(0, endDay - startDay + 1);
    const weightFrac = overlapDays / daysInMo;

    if (yearData?.branches && overlapDays > 0) {
      let cell = yearData.branches[branch.id]?.[monthCode];
      if (!cell) {
        const keys = Object.keys(yearData.branches);
        for (let i = 0; i < keys.length; i++) {
          const kNorm = normalizeStoreMatchKey(keys[i]);
          if (kNorm && (kNorm === targetNameNorm || (targetCodeNorm && kNorm === targetCodeNorm))) {
            cell = yearData.branches[keys[i]]?.[monthCode];
            if (cell) break;
          }
        }
      }
      if (cell && (cell.ns > 0 || cell.struk > 0 || cell.gp > 0)) {
        const storeCnt = Number.isFinite(cell.storeCount) && cell.storeCount > 0 ? cell.storeCount : 1;
        const hk = Number.isFinite(cell.hk) && cell.hk > 0 ? cell.hk : daysInMo;
        const jhk = storeCnt * hk;
        sumNs += Math.max(0, Number(cell.ns) || 0) * weightFrac;
        sumGp += (Number(cell.gp) || 0) * weightFrac;
        sumStruk += Math.max(0, Number(cell.struk) || 0) * weightFrac;
        sumJhk += jhk * weightFrac;
        matchedAny = true;
      }
    }

    curM += 1;
    if (curM > 12) {
      curM = 1;
      curY += 1;
    }
  }

  if (!matchedAny || sumJhk <= 0) return null;
  const targetSpd = sumNs / sumJhk;
  const targetStd = sumStruk / sumJhk;
  const targetApc = sumStruk > 0 ? sumNs / sumStruk : 0;
  const targetGmPct = sumNs > 0 ? (sumGp / sumNs) * 100 : 0;
  return {
    targetSpd: Number.isFinite(targetSpd) ? targetSpd : 0,
    targetStd: Number.isFinite(targetStd) ? targetStd : 0,
    targetApc: Number.isFinite(targetApc) ? targetApc : 0,
    targetGmPct: Number.isFinite(targetGmPct) ? targetGmPct : 0,
    sumNs,
    sumGp,
  };
}

type DailyTreeLevel = 'year' | 'quarter' | 'month' | 'week' | 'date' | 'store';

const DAILY_LEVEL_DEPTH: Record<DailyTreeLevel, number> = {
  year: 0,
  quarter: 1,
  month: 2,
  week: 3,
  date: 4,
  store: 5,
};

interface DailyLeafRecord {
  key: string;
  dateISO: string;
  dayLabel: string;
  branchId: string;
  branchName: string;
  totalSalesDay: number;
  spd: number;
  spdLm: number;
  spdLy: number;
  targetSpd: number;
  std: number;
  stdLm: number;
  stdLy: number;
  targetStd: number;
  apc: number;
  apcLm: number;
  apcLy: number;
  targetApc: number;
}

interface DailyTreeNode {
  key: string;
  level: DailyTreeLevel;
  depth: number;
  label: string;
  subLabel?: string;
  sortKey: string;
  dayCount: number;
  storeCount: number;
  totalSalesDay: number;
  spd: number;
  spdLm: number;
  spdLy: number;
  targetSpd: number;
  spdGrowthLyPct: number | null;
  spdGrowthLmPct: number | null;
  spdAchvPct: number | null;
  std: number;
  stdLm: number;
  stdLy: number;
  targetStd: number;
  stdGrowthLyPct: number | null;
  stdGrowthLmPct: number | null;
  stdAchvPct: number | null;
  apc: number;
  apcLm: number;
  apcLy: number;
  targetApc: number;
  apcGrowthLyPct: number | null;
  apcGrowthLmPct: number | null;
  apcAchvPct: number | null;
  children: DailyTreeNode[];
}

function getWeekOfMonthMeta(dateISO: string): { weekNum: number; rangeStr: string } {
  const [y, m, d] = dateISO.split('-').map(Number);
  const weekNum = Math.min(5, Math.floor((Math.max(1, d || 1) - 1) / 7) + 1);
  const startDay = (weekNum - 1) * 7 + 1;
  const daysInMonth = y && m ? new Date(Date.UTC(y, m, 0)).getUTCDate() : 31;
  const endDay = Math.min(daysInMonth, weekNum * 7);
  const monthShort = m && m >= 1 && m <= 12 ? SHORT_MONTH_3[m - 1] : '';
  const rangeStr = `${String(startDay).padStart(2, '0')}–${String(endDay).padStart(2, '0')}${
    monthShort ? ` ${monthShort}` : ''
  }`;
  return { weekNum, rangeStr };
}

function formatWeekSubRange(dateISO: string): string {
  return getWeekOfMonthMeta(dateISO).rangeStr;
}

function collectExpandedKeysUpToDepth(
  nodes: DailyTreeNode[],
  maxExpandedDepth: number,
  acc: Set<string> = new Set()
): Set<string> {
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.children.length > 0 && n.depth <= maxExpandedDepth) {
      acc.add(n.key);
      collectExpandedKeysUpToDepth(n.children, maxExpandedDepth, acc);
    }
  }
  return acc;
}

function isExcludedUubBranch(branch: { code?: string; name?: string }): boolean {
  const code = (branch.code ?? '').trim().toUpperCase();
  const name = (branch.name ?? '').trim().toUpperCase();
  return (
    code === 'UUB' ||
    name === 'UUB' ||
    /\bUUB\b/.test(code) ||
    /\bUUB\b/.test(name) ||
    name.includes('USAHA UTAMA BERSAUDARA')
  );
}

export const ReportSpdStdApcView: React.FC = () => {
  const {
    accessibleBranches,
    targets,
    histBaselines,
    filters,
    kpiSummary,
    branchPerformance,
    dailyPerfRecords,
    transactions,
    isTransactionsPartial,
    loadedTxFromDateISO,
    filteredTransactions,
    filteredPerfRecords,
    usingImportedDailyPerf,
    hasExplicitImportedPerf,
    calendarComparisonMode,
    hijriCalendarMap,
    dateBounds,
    currentUser,
    refreshVersion,
    resolveItemHierarchy,
    selectNavNode,
    pushToast,
  } = useRetailStore();

  // Live Master Target (Merchandising > Target & Pricing > Master Target — Store channel)
  const [masterTargetStore, setMasterTargetStore] = useState<MasterTargetStoreData>(() =>
    readMasterTargetStore('store')
  );
  useEffect(() => {
    let active = true;
    const syncMasterTarget = () => {
      if (active) setMasterTargetStore(readMasterTargetStore('store'));
    };
    void hydrateMasterTargetFromApi('store').then(() => {
      if (active) setMasterTargetStore(readMasterTargetStore('store'));
    });
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, syncMasterTarget);
    window.addEventListener('mdmkt:cross-module-sync', syncMasterTarget);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, syncMasterTarget);
      window.removeEventListener('mdmkt:cross-module-sync', syncMasterTarget);
    };
  }, [refreshVersion]);

  const reportBranches = useMemo(
    () => accessibleBranches.filter((b) => !isExcludedUubBranch(b)),
    [accessibleBranches]
  );

  const canEditTarget =
    (currentUser?.permissions.allowedMenus.includes('master') ?? false) &&
    (currentUser?.permissions.canEditMaster ?? false);
  const canExport = currentUser?.permissions.canExport ?? false;

  const [sortBy, setSortBy] = useState<'spd' | 'std' | 'apc' | 'achievement'>('achievement');
  const [chartMetric, setChartMetric] = useState<OutletComparisonMetric>('spd');
  // Default open down to Tgl (expand year=0, quarter=1, month=2, week=3 -> Tgl rows visible; click Tgl to expand Nama toko)
  const [dailyExpandLevel, setDailyExpandLevel] = useState<number>(3);
  const [expandedDailyKeys, setExpandedDailyKeys] = useState<Set<string>>(() => new Set());
  const [slideshowOpen, setSlideshowOpen] = useState(false);

  // Chart period automatically follows global TopBar header dateBounds
  const chartPeriodMeta = useMemo(() => {
    const endISO = dateBounds.endISO || '2026-12-31';
    const startISO = dateBounds.startISO || endISO;
    const yearNum = Number(endISO.slice(0, 4)) || 2026;
    const isFullYear =
      startISO.slice(0, 4) === endISO.slice(0, 4) &&
      startISO.slice(5, 10) === '01-01' &&
      endISO.slice(5, 10) === '12-31';
    const isSameMonth = startISO.slice(0, 7) === endISO.slice(0, 7);
    const monthNum = isFullYear ? 0 : Number(endISO.slice(5, 7)) || 1;
    const lastDayOfEndMonth =
      monthNum >= 1 && monthNum <= 12
        ? new Date(Date.UTC(yearNum, monthNum, 0)).getUTCDate()
        : 31;
    const isFullSingleMonth =
      !isFullYear &&
      isSameMonth &&
      startISO.slice(8, 10) === '01' &&
      Number(endISO.slice(8, 10)) === lastDayOfEndMonth;

    let label: string;
    if (isFullYear) {
      label = `Semua Bulan ${yearNum}`;
    } else if (isFullSingleMonth && monthNum >= 1 && monthNum <= 12) {
      label = `${SHORT_MONTH_3[monthNum - 1]} ${yearNum}`;
    } else {
      label = `${formatDateID(startISO)} — ${formatDateID(endISO)}`;
    }

    return {
      startISO,
      endISO,
      yearNum,
      monthNum,
      isFullYear,
      isSameMonth,
      label,
    };
  }, [dateBounds.startISO, dateBounds.endISO]);

  const outletChartItems = useMemo<SpdComparisonItem[]>(() => {
    const { startISO, endISO, yearNum, monthNum, isFullYear } = chartPeriodMeta;

    const activeBranches = filterBranchesBySelection(
      reportBranches,
      filters.selectedBranchId
    );

    if (activeBranches.length === 0) return [];

    const targetByBranchId = new Map(targets.map((t) => [t.branchId, t]));

    const lmStartISO = shiftMonthDateISO(startISO, -1);
    const lmEndISO = shiftMonthDateISO(endISO, -1);
    const lyStartISO = shiftYearDateISO(startISO, -1);
    const lyEndISO = shiftYearDateISO(endISO, -1);
    const nextYearStartISO = shiftYearDateISO(startISO, 1);
    const nextYearEndISO = shiftYearDateISO(endISO, 1);

    const inRange = (iso: string, s: string, e: string) => iso >= s && iso <= e;

    const dedupedPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });
    const dedupedTxs = deduplicateTransactions(transactions);
    const hasPerfDataset = dedupedPerfs.length > 0;
    const globalLiveYears = new Set<number>();

    // Pre-index canonical deduplicated records by branchId for fast lookup
    const perfByBranch = new Map<string, typeof dailyPerfRecords>();
    if (hasPerfDataset) {
      dedupedPerfs.forEach((r) => {
        const ns = resolvePerfNetSales(r);
        if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
        const yr = Number(r.dateISO.slice(0, 4));
        if (yr > 2000 && ns > 0) globalLiveYears.add(yr);
        const list = perfByBranch.get(r.branchId);
        if (list) list.push(r);
        else perfByBranch.set(r.branchId, [r]);
      });
    }

    // Pre-index deduplicated non-Retur transactions by branchId and dateISO as fallback when perf records absent
    const txByBranchDate = new Map<string, Map<string, { sales: number; tx: number }>>();
    if (!hasPerfDataset) {
      dedupedTxs.forEach((tx) => {
        if (tx.status === 'Retur') return;
        const txNs = resolveTransactionNetSalesDpp(tx);
        const yr = Number(tx.dateISO.slice(0, 4));
        if (yr > 2000 && txNs > 0) globalLiveYears.add(yr);
        let dateMap = txByBranchDate.get(tx.branchId);
        if (!dateMap) {
          dateMap = new Map();
          txByBranchDate.set(tx.branchId, dateMap);
        }
        const curr = dateMap.get(tx.dateISO) ?? { sales: 0, tx: 0 };
        curr.sales += txNs;
        curr.tx += 1;
        dateMap.set(tx.dateISO, curr);
      });
    }

    const items = activeBranches.map((branch) => {
      let spdAct = 0;
      let stdAct = 0;
      let apcAct = 0;
      let spdLm = 0;
      let stdLm = 0;
      let apcLm = 0;
      let spdLy = 0;
      let stdLy = 0;
      let apcLy = 0;

      if (hasPerfDataset) {
        const allRecs = perfByBranch.get(branch.id) ?? [];
        const recByDate = new Map<string, (typeof allRecs)[number]>();
        allRecs.forEach((r) => recByDate.set(r.dateISO, r));

        const actRecs = allRecs.filter((r) => inRange(r.dateISO, startISO, endISO));
        const actDates = Array.from(new Set(actRecs.map((r) => r.dateISO))).sort();
        const actDays = Math.max(1, actDates.length);

        let actSales = 0;
        let actTx = 0;
        let actApcSum = 0;
        let actApcCount = 0;

        let lmSales = 0;
        let lmTx = 0;
        let lmApcSum = 0;
        let lmApcCount = 0;
        const lmSalesDates = new Set<string>();
        const lmTxDates = new Set<string>();

        let lySales = 0;
        let lyTx = 0;
        let lyApcSum = 0;
        let lyApcCount = 0;
        const lyExplicitDates = new Set<string>();

        actRecs.forEach((r) => {
          const recNs = resolvePerfNetSales(r);
          actSales += recNs;
          actTx += r.stdActual;
          if (r.apcActual > 0) {
            actApcSum += r.apcActual;
            actApcCount += 1;
          }

          const shiftedLmISO = shiftMonthDateISO(r.dateISO, -1);
          const lmRec = recByDate.get(shiftedLmISO);
          const lmRecNs = lmRec ? resolvePerfNetSales(lmRec) : 0;
          const recLmSales = lmRecNs > 0 ? lmRecNs : r.spdLm;
          const recLmTx = (lmRec?.stdActual ?? 0) > 0 ? lmRec!.stdActual : r.stdLm;
          const recLmApc = (lmRec?.apcActual ?? 0) > 0 ? lmRec!.apcActual : r.apcLm;
          if (recLmSales > 0) {
            lmSales += recLmSales;
            lmSalesDates.add(lmRecNs > 0 ? shiftedLmISO : r.dateISO);
          }
          if (recLmTx > 0) {
            lmTx += recLmTx;
            lmTxDates.add((lmRec?.stdActual ?? 0) > 0 ? shiftedLmISO : r.dateISO);
          }
          if (recLmApc > 0) {
            lmApcSum += recLmApc;
            lmApcCount += 1;
          }

          if (r.source !== 'tx-aggregated' && (r.spdLy > 0 || r.stdLy > 0 || r.apcLy > 0)) {
            lySales += r.spdLy;
            lyTx += r.stdLy;
            if (r.apcLy > 0) {
              lyApcSum += r.apcLy;
              lyApcCount += 1;
            }
            lyExplicitDates.add(r.dateISO);
          }
        });

        if (actRecs.length > 0) {
          spdAct = actSales / actDays;
          stdAct = actTx / actDays;
          apcAct =
            actTx > 0
              ? actSales / actTx
              : actApcCount > 0
                ? actApcSum / actApcCount
                : 0;
        } else if (!globalLiveYears.has(yearNum)) {
          // Only fallback to next-year explicit LY column when no live history exists for yearNum anywhere
          const nextYearRecs = allRecs.filter(
            (r) =>
              r.source !== 'tx-aggregated' &&
              inRange(r.dateISO, nextYearStartISO, nextYearEndISO) &&
              (r.spdLy > 0 || r.stdLy > 0)
          );
          if (nextYearRecs.length > 0) {
            const nextDates = new Set(nextYearRecs.map((r) => r.dateISO));
            const sumLyS = nextYearRecs.reduce((s, r) => s + r.spdLy, 0);
            const sumLyT = nextYearRecs.reduce((s, r) => s + r.stdLy, 0);
            const validLyA = nextYearRecs.filter((r) => r.apcLy > 0);
            spdAct = sumLyS / Math.max(1, nextDates.size);
            stdAct = sumLyT / Math.max(1, nextDates.size);
            apcAct =
              sumLyT > 0
                ? sumLyS / sumLyT
                : validLyA.length > 0
                  ? validLyA.reduce((s, r) => s + r.apcLy, 0) / validLyA.length
                  : 0;
          }
        }

        // LM fallback: if specific range is chosen and LM still 0, read shifted previous month range
        let lmSalesDays = lmSalesDates.size > 0 ? lmSalesDates.size : actDays;
        let lmTxDays = lmTxDates.size > 0 ? lmTxDates.size : actDays;
        if ((lmSales === 0 || lmTx === 0) && !isFullYear) {
          const prevMonthRecs = allRecs.filter((r) => inRange(r.dateISO, lmStartISO, lmEndISO));
          const prevMonthDates = new Set(prevMonthRecs.map((r) => r.dateISO));
          const prevSales = prevMonthRecs.reduce((s, r) => s + resolvePerfNetSales(r), 0);
          const prevTx = prevMonthRecs.reduce((s, r) => s + r.stdActual, 0);
          const prevApcValid = prevMonthRecs.filter((r) => r.apcActual > 0);
          if (lmSales === 0 && prevSales > 0) {
            lmSales = prevSales;
            lmSalesDays = Math.max(1, prevMonthDates.size);
          }
          if (lmTx === 0 && prevTx > 0) {
            lmTx = prevTx;
            lmTxDays = Math.max(1, prevMonthDates.size);
          }
          if (lmApcCount === 0 && prevApcValid.length > 0) {
            lmApcSum = prevApcValid.reduce((s, r) => s + r.apcActual, 0);
            lmApcCount = prevApcValid.length;
          }
        }

        spdLm = lmSales > 0 ? lmSales / Math.max(1, lmSalesDays) : 0;
        stdLm = lmTx > 0 ? lmTx / Math.max(1, lmTxDays) : 0;
        apcLm =
          stdLm > 0 && spdLm > 0
            ? spdLm / stdLm
            : lmTx > 0
              ? lmSales / lmTx
              : lmApcCount > 0
                ? lmApcSum / lmApcCount
                : 0;

        // LY calculation (respects Hijriyah mode when mapped dates exist, else actual History Sales / Masehi)
        let lyDays = lyExplicitDates.size > 0 ? lyExplicitDates.size : actDays;
        if (calendarComparisonMode === 'hijriyah' && actDates.length > 0) {
          const lyDateSet = new Set<string>();
          actDates.forEach((d) => {
            lyDateSet.add(resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'));
          });
          const hijriFound = new Set<string>();
          let hijriSales = 0;
          let hijriTx = 0;
          let hijriApcSum = 0;
          let hijriApcCnt = 0;
          allRecs.forEach((r) => {
            if (lyDateSet.has(r.dateISO)) {
              hijriSales += resolvePerfNetSales(r);
              hijriTx += r.stdActual;
              if (r.apcActual > 0) {
                hijriApcSum += r.apcActual;
                hijriApcCnt += 1;
              }
              hijriFound.add(r.dateISO);
            }
          });
          if (hijriFound.size > 0) {
            lySales = hijriSales;
            lyTx = hijriTx;
            lyApcSum = hijriApcSum;
            lyApcCount = hijriApcCnt;
            lyDays = hijriFound.size;
          } else if (globalLiveYears.has(yearNum - 1)) {
            lySales = 0;
            lyTx = 0;
          }
        } else {
          const lyRecs = allRecs.filter((r) => inRange(r.dateISO, lyStartISO, lyEndISO));
          const lyFoundDates = new Set(lyRecs.map((r) => r.dateISO));
          if (lyFoundDates.size > 0) {
            lySales = lyRecs.reduce((s, r) => s + resolvePerfNetSales(r), 0);
            lyTx = lyRecs.reduce((s, r) => s + r.stdActual, 0);
            const validLyApc = lyRecs.filter((r) => r.apcActual > 0);
            lyApcSum = validLyApc.reduce((s, r) => s + r.apcActual, 0);
            lyApcCount = validLyApc.length;
            lyDays = lyFoundDates.size;
          } else if (globalLiveYears.has(yearNum - 1)) {
            lySales = 0;
            lyTx = 0;
          }
        }

        spdLy = lySales > 0 ? lySales / Math.max(1, lyDays) : 0;
        stdLy = lyTx > 0 ? lyTx / Math.max(1, lyDays) : 0;
        apcLy =
          stdLy > 0 && spdLy > 0
            ? spdLy / stdLy
            : lyTx > 0
              ? lySales / lyTx
              : lyApcCount > 0
                ? lyApcSum / lyApcCount
                : 0;
      } else {
        const dateMap = txByBranchDate.get(branch.id) ?? new Map();
        const aggRange = (sISO: string, eISO: string) => {
          let sales = 0;
          let tx = 0;
          let days = 0;
          const dates: string[] = [];
          dateMap.forEach((v, d) => {
            if (inRange(d, sISO, eISO)) {
              sales += v.sales;
              tx += v.tx;
              days += 1;
              dates.push(d);
            }
          });
          return {
            sales,
            tx,
            days,
            dates,
            spd: days > 0 ? sales / days : 0,
            std: days > 0 ? tx / days : 0,
            apc: tx > 0 ? sales / tx : 0,
          };
        };

        const actAgg = aggRange(startISO, endISO);
        spdAct = actAgg.spd;
        stdAct = actAgg.std;
        apcAct = actAgg.apc;

        if (!isFullYear) {
          const lmAgg = aggRange(lmStartISO, lmEndISO);
          spdLm = lmAgg.spd;
          stdLm = lmAgg.std;
          apcLm = lmAgg.apc;
        } else if (actAgg.dates.length > 0) {
          let lmSales = 0;
          let lmTx = 0;
          let lmDays = 0;
          const seenLm = new Set<string>();
          actAgg.dates.forEach((d) => {
            const lmISO = shiftMonthDateISO(d, -1);
            if (seenLm.has(lmISO)) return;
            const rec = dateMap.get(lmISO);
            if (rec) {
              seenLm.add(lmISO);
              lmSales += rec.sales;
              lmTx += rec.tx;
              lmDays += 1;
            }
          });
          if (lmDays > 0) {
            spdLm = lmSales / lmDays;
            stdLm = lmTx / lmDays;
            apcLm = lmTx > 0 ? lmSales / lmTx : 0;
          }
        }

        if (calendarComparisonMode === 'hijriyah' && actAgg.dates.length > 0) {
          let lySales = 0;
          let lyTx = 0;
          let lyDays = 0;
          const seenLy = new Set<string>();
          actAgg.dates.forEach((d) => {
            const lyISO = resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah');
            if (seenLy.has(lyISO)) return;
            const rec = dateMap.get(lyISO);
            if (rec) {
              seenLy.add(lyISO);
              lySales += rec.sales;
              lyTx += rec.tx;
              lyDays += 1;
            }
          });
          if (lyDays > 0) {
            spdLy = lySales / lyDays;
            stdLy = lyTx / lyDays;
            apcLy = lyTx > 0 ? lySales / lyTx : 0;
          }
        }

        if (spdLy === 0 && stdLy === 0) {
          const lyAgg = aggRange(lyStartISO, lyEndISO);
          spdLy = lyAgg.spd;
          stdLy = lyAgg.std;
          apcLy = lyAgg.apc;
        }
      }

      // Safe historical baseline fallback ONLY when no live sales exist for that year anywhere in workspace
      const hasLiveActYear = globalLiveYears.has(yearNum);
      const hasLiveLyYear = globalLiveYears.has(yearNum - 1);
      if (histBaselines.length > 0) {
        const bHist = histBaselines.filter((h) => h.branchId === branch.id);
        if (bHist.length > 0) {
          const denomDays = isFullYear
            ? 365
            : new Date(Date.UTC(yearNum, monthNum, 0)).getUTCDate() || 30;
          if (yearNum === 2025 && !hasLiveActYear && spdAct === 0 && stdAct === 0) {
            const act25Ns = isFullYear
              ? bHist.reduce((s, h) => s + h.ytd2025Ns, 0)
              : bHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
            const act25Tx = isFullYear
              ? bHist.reduce(
                  (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
                  0
                )
              : bHist.reduce(
                  (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
                  0
                );
            if (act25Ns > 0) {
              spdAct = act25Ns / denomDays;
              stdAct = act25Tx > 0 ? act25Tx / denomDays : 0;
              apcAct = act25Tx > 0 ? act25Ns / act25Tx : 0;
            }
          }

          if (!hasLiveLyYear && spdLy === 0 && stdLy === 0) {
            const useLy2 = yearNum <= 2025;
            const baseNs = useLy2
              ? isFullYear
                ? bHist.reduce((s, h) => s + h.ytd2024Ns, 0)
                : bHist.reduce((s, h) => s + h.mtdLy2Ns, 0)
              : isFullYear
                ? bHist.reduce((s, h) => s + h.ytd2025Ns, 0)
                : bHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
            const baseTx = useLy2
              ? Math.round(baseNs / 258000)
              : isFullYear
                ? bHist.reduce(
                    (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
                    0
                  )
                : bHist.reduce(
                    (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
                    0
                  );
            if (baseNs > 0) {
              spdLy = baseNs / denomDays;
              stdLy = baseTx > 0 ? baseTx / denomDays : 0;
              apcLy = baseTx > 0 ? baseNs / baseTx : 0;
            }
          }
        }
      }

      // Resolve Branch Targets: Priority 1 from Merchandising > Target & Pricing > Master Target (exact period & store)
      const masterTargetHit = lookupMasterTargetSpdStdApcForRange(
        masterTargetStore,
        branch,
        startISO,
        endISO
      );
      const target = targetByBranchId.get(branch.id);
      let resolvedMonthlySpd: number | null = null;
      if (!masterTargetHit && target?.monthlyTargets) {
        if (!isFullYear && monthNum >= 1 && monthNum <= 12) {
          const mKey = `${yearNum}-${String(monthNum).padStart(2, '0')}`;
          const mt = target.monthlyTargets[mKey];
          if (mt && mt.targetNs > 0) {
            const daysInMo = new Date(Date.UTC(yearNum, monthNum, 0)).getUTCDate() || 30;
            resolvedMonthlySpd = mt.targetNs / daysInMo;
          }
        } else {
          let sumNs = 0;
          let sumDays = 0;
          for (let m = 1; m <= 12; m++) {
            const mKey = `${yearNum}-${String(m).padStart(2, '0')}`;
            const mt = target.monthlyTargets[mKey];
            if (mt && mt.targetNs > 0) {
              sumNs += mt.targetNs;
              sumDays += new Date(Date.UTC(yearNum, m, 0)).getUTCDate() || 30;
            }
          }
          if (sumNs > 0 && sumDays > 0) {
            resolvedMonthlySpd = sumNs / sumDays;
          }
        }
      }
      const targetSpd = masterTargetHit
        ? masterTargetHit.targetSpd
        : (resolvedMonthlySpd ?? target?.dailySpdTarget ?? 3000000);
      const targetApc = masterTargetHit
        ? masterTargetHit.targetApc
        : target?.apcTarget && target.apcTarget > 0
          ? target.apcTarget
          : target?.dailyStdTarget && target.dailyStdTarget > 0
            ? targetSpd / target.dailyStdTarget
            : 200000;
      const targetStd = masterTargetHit
        ? masterTargetHit.targetStd
        : resolvedMonthlySpd !== null && targetApc > 0
          ? targetSpd / targetApc
          : target?.dailyStdTarget && target.dailyStdTarget > 0
            ? target.dailyStdTarget
            : targetApc > 0
              ? targetSpd / targetApc
              : 15;

      const selectedSeries =
        chartMetric === 'std'
          ? { ly: stdLy, lm: stdLm, act: stdAct, trgt: targetStd }
          : chartMetric === 'apc'
            ? { ly: apcLy, lm: apcLm, act: apcAct, trgt: targetApc }
            : { ly: spdLy, lm: spdLm, act: spdAct, trgt: targetSpd };

      return {
        id: branch.id,
        label: branch.name.replace(/^Cabang\s+/i, '').replace(/^Outlet\s+/i, ''),
        fullName: branch.name,
        ly: selectedSeries.ly,
        lm: selectedSeries.lm,
        act: selectedSeries.act,
        trgt: selectedSeries.trgt,
        spd: spdAct,
        targetSpd,
        std: stdAct,
        apc: apcAct,
        _spdLy: spdLy,
        _spdLm: spdLm,
        _stdLy: stdLy,
        _stdLm: stdLm,
        _targetStd: targetStd,
      };
    });

    items.sort((a, b) => {
      const achA = a.trgt > 0 ? a.act / a.trgt : 0;
      const achB = b.trgt > 0 ? b.act / b.trgt : 0;
      if (achB !== achA) return achB - achA;
      if (b.act !== a.act) return b.act - a.act;
      return a.label.localeCompare(b.label);
    });

    const resultItems: SpdComparisonItem[] = items.map(
      ({ _spdLy: _1, _spdLm: _2, _stdLy: _3, _stdLm: _4, _targetStd: _5, ...rest }) => rest
    );

    // Append rightmost Average/Toko summary column
    if (items.length > 0) {
      const count = items.length;
      const avgAll = (vals: number[]) => vals.reduce((s, v) => s + v, 0) / count;
      const avgPos = (vals: number[]) => {
        const pos = vals.filter((v) => v > 0);
        return pos.length > 0 ? pos.reduce((s, v) => s + v, 0) / pos.length : 0;
      };

      const avgSpdAct = avgAll(items.map((i) => i.spd));
      const avgSpdTrgt = avgAll(items.map((i) => i.targetSpd));
      const avgSpdLy = avgPos(items.map((i) => i._spdLy));
      const avgSpdLm = avgPos(items.map((i) => i._spdLm));

      const avgStdAct = avgAll(items.map((i) => i.std));
      const avgStdTrgt = avgAll(items.map((i) => i._targetStd));
      const avgStdLy = avgPos(items.map((i) => i._stdLy));
      const avgStdLm = avgPos(items.map((i) => i._stdLm));

      const avgApcAct =
        avgStdAct > 0 && avgSpdAct > 0 ? avgSpdAct / avgStdAct : avgPos(items.map((i) => i.apc));
      const avgApcTrgt =
        avgStdTrgt > 0 && avgSpdTrgt > 0
          ? avgSpdTrgt / avgStdTrgt
          : avgPos(items.map((i) => i.trgt));
      const avgApcLy =
        avgStdLy > 0 && avgSpdLy > 0 ? avgSpdLy / avgStdLy : avgPos(items.map((i) => i.ly));
      const avgApcLm =
        avgStdLm > 0 && avgSpdLm > 0 ? avgSpdLm / avgStdLm : avgPos(items.map((i) => i.lm));

      const avgSeries =
        chartMetric === 'std'
          ? { ly: avgStdLy, lm: avgStdLm, act: avgStdAct, trgt: avgStdTrgt }
          : chartMetric === 'apc'
            ? { ly: avgApcLy, lm: avgApcLm, act: avgApcAct, trgt: avgApcTrgt }
            : { ly: avgSpdLy, lm: avgSpdLm, act: avgSpdAct, trgt: avgSpdTrgt };

      resultItems.push({
        id: '__avg_per_toko__',
        label: 'AVERAGE/TOKO',
        fullName: `Average / Toko (${count} Toko)`,
        ly: avgSeries.ly,
        lm: avgSeries.lm,
        act: avgSeries.act,
        trgt: avgSeries.trgt,
        spd: avgSpdAct,
        targetSpd: avgSpdTrgt,
        std: avgStdAct,
        apc: avgApcAct,
        isSummary: true,
      });
    }

    return resultItems;
  }, [
    chartPeriodMeta,
    chartMetric,
    filters.selectedBranchId,
    reportBranches,
    targets,
    masterTargetStore,
    dailyPerfRecords,
    transactions,
    isTransactionsPartial,
    loadedTxFromDateISO,
    histBaselines,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
  ]);

  const sortedBranches = useMemo(() => {
    const startISO = dateBounds.startISO || '2026-12-01';
    const endISO = dateBounds.endISO || startISO;
    const copy = branchPerformance
      .filter((item) => !isExcludedUubBranch(item.branch))
      .map((item) => {
        const mt = lookupMasterTargetSpdStdApcForRange(
          masterTargetStore,
          item.branch,
          startISO,
          endISO
        );
        if (!mt) return item;
        const nextAchievementPct = mt.targetSpd > 0 ? (item.spd / mt.targetSpd) * 100 : 0;
        return {
          ...item,
          targetSpd: mt.targetSpd,
          targetStd: mt.targetStd,
          targetApc: mt.targetApc,
          achievementPct: nextAchievementPct,
        };
      });
    copy.sort((a, b) => {
      if (sortBy === 'spd') return b.spd - a.spd;
      if (sortBy === 'std') return b.std - a.std;
      if (sortBy === 'apc') return b.apc - a.apc;
      return b.achievementPct - a.achievementPct;
    });
    return copy;
  }, [branchPerformance, masterTargetStore, dateBounds.startISO, dateBounds.endISO, sortBy]);

  const periodHeaders = useMemo(() => {
    const endISO = dateBounds.endISO || '2026-11-20';
    const startISO = dateBounds.startISO || endISO;
    const isFullYear =
      startISO.slice(0, 4) === endISO.slice(0, 4) &&
      startISO.slice(5, 10) === '01-01' &&
      endISO.slice(5, 10) === '12-31';

    if (isFullYear) {
      const yr = Number(endISO.slice(0, 4)) || 2026;
      return {
        ly: String(yr - 1),
        lm: 'LM',
        act: String(yr),
      };
    }

    const [y, m, d] = endISO.split('-').map(Number);
    const lyISO = y && m && d ? `${y - 1}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}` : endISO;
    const lmISO = shiftMonthDateISO(endISO, -1);

    return {
      ly: formatShortMonthYear(lyISO),
      lm: formatShortMonthYear(lmISO),
      act: formatShortMonthYear(endISO),
    };
  }, [dateBounds.startISO, dateBounds.endISO]);

  // 6-Level Collapsible Hierarchy: Tahun -> Qrt -> Bulan -> Week -> Tgl -> Nama toko
  const { dailyTreeRoots, dailyDistinctDateCount, dailyMatrixSummary } = useMemo(() => {
    const scopedBranches = filterBranchesBySelection(
      reportBranches,
      filters.selectedBranchId
    );
    const scopeBranchIds = new Set(scopedBranches.map((b) => b.id));
    const branchNameById = new Map(reportBranches.map((b) => [b.id, b.name]));
    const branchById = new Map(reportBranches.map((b) => [b.id, b]));
    const targetByBranchId = new Map(targets.map((t) => [t.branchId, t]));

    const resolveBranchTarget = (branchId: string, dateISO?: string) => {
      const br = branchById.get(branchId);
      if (br && dateISO && dateISO.length >= 10) {
        const mt = lookupMasterTargetSpdStdApcForRange(
          masterTargetStore,
          br,
          dateISO,
          dateISO
        );
        if (mt) return mt;
      }
      const t = targetByBranchId.get(branchId);
      let monthlySpd: number | null = null;
      if (dateISO && dateISO.length >= 7 && t?.monthlyTargets) {
        const mKey = dateISO.slice(0, 7);
        const mt = t.monthlyTargets[mKey];
        if (mt && mt.targetNs > 0) {
          const [yr, mo] = mKey.split('-').map(Number);
          const daysInMo = yr && mo ? new Date(Date.UTC(yr, mo, 0)).getUTCDate() || 30 : 30;
          monthlySpd = mt.targetNs / daysInMo;
        }
      }
      const targetSpd = monthlySpd ?? t?.dailySpdTarget ?? 3000000;
      const targetApc =
        t?.apcTarget && t.apcTarget > 0
          ? t.apcTarget
          : t?.dailyStdTarget && t.dailyStdTarget > 0
            ? targetSpd / t.dailyStdTarget
            : 200000;
      const targetStd =
        monthlySpd !== null && targetApc > 0
          ? targetSpd / targetApc
          : t?.dailyStdTarget && t.dailyStdTarget > 0
            ? t.dailyStdTarget
            : targetApc > 0
              ? targetSpd / targetApc
              : 15;
      return { targetSpd, targetStd, targetApc };
    };

    const canonicalAllPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });
    const perfByBranchDate = new Map<string, { spd: number; std: number; apc: number }>();
    canonicalAllPerfs.forEach((rec) => {
      if (!scopeBranchIds.has(rec.branchId)) return;
      const recNs = resolvePerfNetSales(rec);
      if (recNs <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) return;
      const key = `${rec.branchId}::${rec.dateISO}`;
      perfByBranchDate.set(key, {
        spd: recNs,
        std: rec.stdActual,
        apc: rec.stdActual > 0 ? recNs / rec.stdActual : rec.apcActual,
      });
    });

    const txByBranchDate = new Map<string, { sales: number; tx: number }>();
    if (!usingImportedDailyPerf || canonicalAllPerfs.length === 0) {
      deduplicateTransactions(transactions).forEach((tx) => {
        if (tx.status === 'Retur' || !scopeBranchIds.has(tx.branchId)) return;
        const key = `${tx.branchId}::${tx.dateISO}`;
        const curr = txByBranchDate.get(key) ?? { sales: 0, tx: 0 };
        curr.sales += resolveTransactionNetSalesDpp(tx);
        curr.tx += 1;
        txByBranchDate.set(key, curr);
      });
    }

    const lookupBranchDateMetrics = (branchId: string, targetDateISO: string) => {
      const p = perfByBranchDate.get(`${branchId}::${targetDateISO}`);
      if (p && (p.spd > 0 || p.std > 0)) {
        return {
          spd: p.spd,
          std: p.std,
          apc: p.std > 0 ? p.spd / p.std : p.apc,
        };
      }
      const t = txByBranchDate.get(`${branchId}::${targetDateISO}`);
      if (t && (t.sales > 0 || t.tx > 0)) {
        return {
          spd: t.sales,
          std: t.tx,
          apc: t.tx > 0 ? t.sales / t.tx : 0,
        };
      }
      return { spd: 0, std: 0, apc: 0 };
    };

    const pctGrowth = (act: number, base: number): number | null =>
      base > 0 ? ((act - base) / base) * 100 : null;
    const pctAchv = (act: number, target: number): number | null =>
      target > 0 ? (act / target) * 100 : null;

    const leaves: DailyLeafRecord[] = [];

    if (usingImportedDailyPerf) {
      const grouped = new Map<
        string,
        {
          dateISO: string;
          dayLabel: string;
          branchId: string;
          branchName: string;
          spd: number;
          std: number;
          apcSum: number;
          apcCnt: number;
          spdLm: number;
          stdLm: number;
          apcLmSum: number;
          apcLmCnt: number;
          spdLy: number;
          stdLy: number;
          apcLySum: number;
          apcLyCnt: number;
        }
      >();

      filteredPerfRecords.forEach((rec) => {
        if (!scopeBranchIds.has(rec.branchId)) return;
        const key = `${rec.dateISO}::${rec.branchId}`;
        const curr = grouped.get(key) ?? {
          dateISO: rec.dateISO,
          dayLabel: rec.dayLabel,
          branchId: rec.branchId,
          branchName: branchNameById.get(rec.branchId) || rec.siteName || rec.branchId,
          spd: 0,
          std: 0,
          apcSum: 0,
          apcCnt: 0,
          spdLm: 0,
          stdLm: 0,
          apcLmSum: 0,
          apcLmCnt: 0,
          spdLy: 0,
          stdLy: 0,
          apcLySum: 0,
          apcLyCnt: 0,
        };
        if (!curr.dayLabel && rec.dayLabel) curr.dayLabel = rec.dayLabel;
        curr.spd += resolvePerfNetSales(rec);
        curr.std += rec.stdActual;
        if (rec.apcActual > 0) {
          curr.apcSum += rec.apcActual;
          curr.apcCnt += 1;
        }

        if (rec.spdLm > 0) curr.spdLm += rec.spdLm;
        if (rec.stdLm > 0) curr.stdLm += rec.stdLm;
        if (rec.apcLm > 0) {
          curr.apcLmSum += rec.apcLm;
          curr.apcLmCnt += 1;
        }
        if (rec.spdLy > 0) curr.spdLy += rec.spdLy;
        if (rec.stdLy > 0) curr.stdLy += rec.stdLy;
        if (rec.apcLy > 0) {
          curr.apcLySum += rec.apcLy;
          curr.apcLyCnt += 1;
        }

        grouped.set(key, curr);
      });

      grouped.forEach((val) => {
        const lmLookup = lookupBranchDateMetrics(val.branchId, shiftMonthDateISO(val.dateISO, -1));
        const spdLm = val.spdLm > 0 ? val.spdLm : lmLookup.spd;
        const stdLm = val.stdLm > 0 ? val.stdLm : lmLookup.std;
        const apcLm =
          stdLm > 0 && spdLm > 0
            ? spdLm / stdLm
            : val.apcLmCnt > 0
              ? val.apcLmSum / val.apcLmCnt
              : lmLookup.apc;

        const lyDateISO = resolveMappedLyDate(val.dateISO, hijriCalendarMap, calendarComparisonMode);
        const lyLookup = lookupBranchDateMetrics(val.branchId, lyDateISO);
        const spdLy =
          calendarComparisonMode === 'hijriyah'
            ? lyLookup.spd
            : val.spdLy > 0
              ? val.spdLy
              : lyLookup.spd;
        const stdLy =
          calendarComparisonMode === 'hijriyah'
            ? lyLookup.std
            : val.stdLy > 0
              ? val.stdLy
              : lyLookup.std;
        const apcLy =
          calendarComparisonMode === 'hijriyah'
            ? lyLookup.apc
            : stdLy > 0 && spdLy > 0
              ? spdLy / stdLy
              : val.apcLyCnt > 0
                ? val.apcLySum / val.apcLyCnt
                : lyLookup.apc;

        const apc =
          val.std > 0 && val.spd > 0
            ? val.spd / val.std
            : val.apcCnt > 0
              ? val.apcSum / val.apcCnt
              : 0;
        const { targetSpd, targetStd, targetApc } = resolveBranchTarget(val.branchId, val.dateISO);

        leaves.push({
          key: `S:${val.dateISO}::${val.branchId}`,
          dateISO: val.dateISO,
          dayLabel: val.dayLabel,
          branchId: val.branchId,
          branchName: val.branchName,
          totalSalesDay: val.spd,
          spd: val.spd,
          spdLm,
          spdLy,
          targetSpd,
          std: val.std,
          stdLm,
          stdLy,
          targetStd,
          apc,
          apcLm,
          apcLy,
          targetApc,
        });
      });
    } else {
      const grouped = new Map<
        string,
        { dateISO: string; branchId: string; sales: number; tx: number }
      >();
      deduplicateTransactions(filteredTransactions)
        .filter((t) => t.status !== 'Retur' && scopeBranchIds.has(t.branchId))
        .forEach((tx) => {
          const key = `${tx.dateISO}::${tx.branchId}`;
          const curr = grouped.get(key) ?? {
            dateISO: tx.dateISO,
            branchId: tx.branchId,
            sales: 0,
            tx: 0,
          };
          curr.sales += resolveTransactionNetSalesDpp(tx);
          curr.tx += 1;
          grouped.set(key, curr);
        });

      grouped.forEach((val) => {
        const lm = lookupBranchDateMetrics(val.branchId, shiftMonthDateISO(val.dateISO, -1));
        const lyDateISO = resolveMappedLyDate(val.dateISO, hijriCalendarMap, calendarComparisonMode);
        const ly = lookupBranchDateMetrics(val.branchId, lyDateISO);
        const { targetSpd, targetStd, targetApc } = resolveBranchTarget(val.branchId, val.dateISO);
        const apc = val.tx > 0 ? val.sales / val.tx : 0;

        leaves.push({
          key: `S:${val.dateISO}::${val.branchId}`,
          dateISO: val.dateISO,
          dayLabel: '',
          branchId: val.branchId,
          branchName: branchNameById.get(val.branchId) || val.branchId,
          totalSalesDay: val.sales,
          spd: val.sales,
          spdLm: lm.spd,
          spdLy: ly.spd,
          targetSpd,
          std: val.tx,
          stdLm: lm.std,
          stdLy: ly.std,
          targetStd,
          apc,
          apcLm: lm.apc,
          apcLy: ly.apc,
          targetApc,
        });
      });
    }

    const aggregateLeaves = (
      leafList: DailyLeafRecord[],
      meta: {
        key: string;
        level: DailyTreeLevel;
        label: string;
        subLabel?: string;
        sortKey: string;
        children: DailyTreeNode[];
      }
    ): DailyTreeNode => {
      const cnt = Math.max(1, leafList.length);
      const distinctDates = new Set<string>();
      const distinctStores = new Set<string>();

      let totalSalesDay = 0;
      let spdSum = 0;
      let spdLmSum = 0;
      let spdLmCnt = 0;
      let spdLySum = 0;
      let spdLyCnt = 0;
      let targetSpdSum = 0;

      let stdSum = 0;
      let stdLmSum = 0;
      let stdLmCnt = 0;
      let stdLySum = 0;
      let stdLyCnt = 0;
      let targetStdSum = 0;

      let apcSum = 0;
      let apcCnt = 0;
      let apcLmSum = 0;
      let apcLmCnt = 0;
      let apcLySum = 0;
      let apcLyCnt = 0;
      let targetApcSum = 0;
      let targetApcCnt = 0;

      for (let i = 0; i < leafList.length; i++) {
        const l = leafList[i];
        distinctDates.add(l.dateISO);
        distinctStores.add(l.branchId);
        totalSalesDay += l.totalSalesDay;
        spdSum += l.spd;
        targetSpdSum += l.targetSpd;
        if (l.spdLm > 0) {
          spdLmSum += l.spdLm;
          spdLmCnt += 1;
        }
        if (l.spdLy > 0) {
          spdLySum += l.spdLy;
          spdLyCnt += 1;
        }

        stdSum += l.std;
        targetStdSum += l.targetStd;
        if (l.stdLm > 0) {
          stdLmSum += l.stdLm;
          stdLmCnt += 1;
        }
        if (l.stdLy > 0) {
          stdLySum += l.stdLy;
          stdLyCnt += 1;
        }

        if (l.apc > 0) {
          apcSum += l.apc;
          apcCnt += 1;
        }
        if (l.apcLm > 0) {
          apcLmSum += l.apcLm;
          apcLmCnt += 1;
        }
        if (l.apcLy > 0) {
          apcLySum += l.apcLy;
          apcLyCnt += 1;
        }
        if (l.targetApc > 0) {
          targetApcSum += l.targetApc;
          targetApcCnt += 1;
        }
      }

      const spd = spdSum / cnt;
      const spdLm = spdLmCnt > 0 ? spdLmSum / spdLmCnt : 0;
      const spdLy = spdLyCnt > 0 ? spdLySum / spdLyCnt : 0;
      const targetSpd = targetSpdSum / cnt;

      const std = stdSum / cnt;
      const stdLm = stdLmCnt > 0 ? stdLmSum / stdLmCnt : 0;
      const stdLy = stdLyCnt > 0 ? stdLySum / stdLyCnt : 0;
      const targetStd = targetStdSum / cnt;

      const apc = std > 0 && spd > 0 ? spd / std : apcCnt > 0 ? apcSum / apcCnt : 0;
      const apcLm = stdLm > 0 && spdLm > 0 ? spdLm / stdLm : apcLmCnt > 0 ? apcLmSum / apcLmCnt : 0;
      const apcLy = stdLy > 0 && spdLy > 0 ? spdLy / stdLy : apcLyCnt > 0 ? apcLySum / apcLyCnt : 0;
      const targetApc =
        targetStd > 0 && targetSpd > 0
          ? targetSpd / targetStd
          : targetApcCnt > 0
            ? targetApcSum / targetApcCnt
            : 0;

      return {
        key: meta.key,
        level: meta.level,
        depth: DAILY_LEVEL_DEPTH[meta.level],
        label: meta.label,
        subLabel: meta.subLabel,
        sortKey: meta.sortKey,
        dayCount: distinctDates.size,
        storeCount: distinctStores.size,
        totalSalesDay,
        spd,
        spdLm,
        spdLy,
        targetSpd,
        spdGrowthLyPct: pctGrowth(spd, spdLy),
        spdGrowthLmPct: pctGrowth(spd, spdLm),
        spdAchvPct: pctAchv(spd, targetSpd),
        std,
        stdLm,
        stdLy,
        targetStd,
        stdGrowthLyPct: pctGrowth(std, stdLy),
        stdGrowthLmPct: pctGrowth(std, stdLm),
        stdAchvPct: pctAchv(std, targetStd),
        apc,
        apcLm,
        apcLy,
        targetApc,
        apcGrowthLyPct: pctGrowth(apc, apcLy),
        apcGrowthLmPct: pctGrowth(apc, apcLm),
        apcAchvPct: pctAchv(apc, targetApc),
        children: meta.children,
      };
    };

    // Bucket leaves into Tahun -> Qrt -> Bulan -> Week -> Tgl -> Nama toko
    const yearMap = new Map<string, DailyLeafRecord[]>();
    leaves.forEach((leaf) => {
      const yr = leaf.dateISO.slice(0, 4);
      const list = yearMap.get(yr);
      if (list) list.push(leaf);
      else yearMap.set(yr, [leaf]);
    });

    const roots: DailyTreeNode[] = Array.from(yearMap.entries())
      .sort((a, b) => b[0].localeCompare(a[0]))
      .map(([yr, yrLeaves]) => {
        const qrtMap = new Map<number, DailyLeafRecord[]>();
        yrLeaves.forEach((l) => {
          const m = Number(l.dateISO.slice(5, 7)) || 1;
          const q = Math.ceil(m / 3);
          const list = qrtMap.get(q);
          if (list) list.push(l);
          else qrtMap.set(q, [l]);
        });

        const qrtNodes: DailyTreeNode[] = Array.from(qrtMap.entries())
          .sort((a, b) => b[0] - a[0])
          .map(([q, qLeaves]) => {
            const monthMap = new Map<string, DailyLeafRecord[]>();
            qLeaves.forEach((l) => {
              const ym = l.dateISO.slice(0, 7);
              const list = monthMap.get(ym);
              if (list) list.push(l);
              else monthMap.set(ym, [l]);
            });

            const monthNodes: DailyTreeNode[] = Array.from(monthMap.entries())
              .sort((a, b) => b[0].localeCompare(a[0]))
              .map(([ym, mLeaves]) => {
                const weekMap = new Map<number, DailyLeafRecord[]>();
                mLeaves.forEach((l) => {
                  const { weekNum } = getWeekOfMonthMeta(l.dateISO);
                  const list = weekMap.get(weekNum);
                  if (list) list.push(l);
                  else weekMap.set(weekNum, [l]);
                });

                const weekNodes: DailyTreeNode[] = Array.from(weekMap.entries())
                  .sort((a, b) => b[0] - a[0])
                  .map(([wNum, wLeaves]) => {
                    const dateMap = new Map<string, DailyLeafRecord[]>();
                    wLeaves.forEach((l) => {
                      const list = dateMap.get(l.dateISO);
                      if (list) list.push(l);
                      else dateMap.set(l.dateISO, [l]);
                    });

                    const dateNodes: DailyTreeNode[] = Array.from(dateMap.entries())
                      .sort((a, b) => b[0].localeCompare(a[0]))
                      .map(([dISO, dLeaves]) => {
                        const storeNodes: DailyTreeNode[] = [...dLeaves]
                          .sort((a, b) =>
                            b.spd !== a.spd
                              ? b.spd - a.spd
                              : a.branchName.localeCompare(b.branchName)
                          )
                          .map((leaf) =>
                            aggregateLeaves([leaf], {
                              key: leaf.key,
                              level: 'store',
                              label: leaf.branchName,
                              sortKey: leaf.branchName,
                              children: [],
                            })
                          );

                        const firstDayLabel = dLeaves.find((l) => l.dayLabel)?.dayLabel ?? '';
                        const subText = firstDayLabel
                          ? `${firstDayLabel} · ${storeNodes.length} toko`
                          : `${storeNodes.length} toko`;

                        return aggregateLeaves(dLeaves, {
                          key: `D:${dISO}`,
                          level: 'date',
                          label: formatDateID(dISO),
                          subLabel: subText,
                          sortKey: dISO,
                          children: storeNodes,
                        });
                      });

                    const sampleISO = wLeaves[0]?.dateISO ?? `${ym}-01`;
                    const weekRange = formatWeekSubRange(sampleISO);
                    return aggregateLeaves(wLeaves, {
                      key: `W:${ym}-W${wNum}`,
                      level: 'week',
                      label: `Week ${wNum} (${weekRange})`,
                      subLabel: `${dateNodes.length} hari`,
                      sortKey: `${ym}-W${wNum}`,
                      children: dateNodes,
                    });
                  });

                const monthIdx = (Number(ym.slice(5, 7)) || 1) - 1;
                const monthLabel = `${SHORT_MONTH_3[Math.max(0, Math.min(11, monthIdx))]} ${yr}`;
                const distinctMonthDays = new Set(mLeaves.map((l) => l.dateISO)).size;
                return aggregateLeaves(mLeaves, {
                  key: `M:${ym}`,
                  level: 'month',
                  label: monthLabel,
                  subLabel: `${distinctMonthDays} hari`,
                  sortKey: ym,
                  children: weekNodes,
                });
              });

            const distinctQDays = new Set(qLeaves.map((l) => l.dateISO)).size;
            return aggregateLeaves(qLeaves, {
              key: `Q:${yr}-Q${q}`,
              level: 'quarter',
              label: `Q${q} ${yr}`,
              subLabel: `${distinctQDays} hari`,
              sortKey: `${yr}-Q${q}`,
              children: monthNodes,
            });
          });

        const distinctYrDays = new Set(yrLeaves.map((l) => l.dateISO)).size;
        return aggregateLeaves(yrLeaves, {
          key: `Y:${yr}`,
          level: 'year',
          label: `Tahun ${yr}`,
          subLabel: `${distinctYrDays} hari`,
          sortKey: yr,
          children: qrtNodes,
        });
      });

    const allDistinctDates = new Set(leaves.map((l) => l.dateISO)).size;
    if (leaves.length === 0) {
      return {
        dailyTreeRoots: roots,
        dailyDistinctDateCount: 0,
        dailyMatrixSummary: null,
      };
    }

    const totalAgg = aggregateLeaves(leaves, {
      key: 'TOTAL',
      level: 'year',
      label: 'Total',
      sortKey: 'TOTAL',
      children: [],
    });

    return {
      dailyTreeRoots: roots,
      dailyDistinctDateCount: allDistinctDates,
      dailyMatrixSummary: {
        count: allDistinctDates,
        totalSales: totalAgg.totalSalesDay,
        spd: {
          ly: totalAgg.spdLy,
          lm: totalAgg.spdLm,
          act: totalAgg.spd,
          trgt: totalAgg.targetSpd,
          grthLy: totalAgg.spdGrowthLyPct,
          grthLm: totalAgg.spdGrowthLmPct,
          achv: totalAgg.spdAchvPct,
        },
        std: {
          ly: totalAgg.stdLy,
          lm: totalAgg.stdLm,
          act: totalAgg.std,
          trgt: totalAgg.targetStd,
          grthLy: totalAgg.stdGrowthLyPct,
          grthLm: totalAgg.stdGrowthLmPct,
          achv: totalAgg.stdAchvPct,
        },
        apc: {
          ly: totalAgg.apcLy,
          lm: totalAgg.apcLm,
          act: totalAgg.apc,
          trgt: totalAgg.targetApc,
          grthLy: totalAgg.apcGrowthLyPct,
          grthLm: totalAgg.apcGrowthLmPct,
          achv: totalAgg.apcAchvPct,
        },
      },
    };
  }, [
    reportBranches,
    filters.selectedBranchId,
    targets,
    masterTargetStore,
    dailyPerfRecords,
    transactions,
    isTransactionsPartial,
    loadedTxFromDateISO,
    usingImportedDailyPerf,
    filteredPerfRecords,
    filteredTransactions,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
  ]);

  // Synchronize default expanded keys when dataset or preset level changes
  useEffect(() => {
    setExpandedDailyKeys(collectExpandedKeysUpToDepth(dailyTreeRoots, dailyExpandLevel));
  }, [dailyTreeRoots, dailyExpandLevel]);

  const handleToggleDailyNode = (nodeKey: string) => {
    setExpandedDailyKeys((prev) => {
      const next = new Set(prev);
      if (next.has(nodeKey)) next.delete(nodeKey);
      else next.add(nodeKey);
      return next;
    });
  };

  const handleSetDailyExpandDepth = (maxExpandedDepth: number) => {
    setDailyExpandLevel(maxExpandedDepth);
    setExpandedDailyKeys(collectExpandedKeysUpToDepth(dailyTreeRoots, maxExpandedDepth));
  };

  const visibleDailyTreeRows = useMemo<DailyTreeNode[]>(() => {
    const out: DailyTreeNode[] = [];
    const walk = (nodes: DailyTreeNode[]) => {
      for (let i = 0; i < nodes.length; i++) {
        const node = nodes[i];
        out.push(node);
        if (node.children.length > 0 && expandedDailyKeys.has(node.key)) {
          walk(node.children);
        }
      }
    };
    walk(dailyTreeRoots);
    return out;
  }, [dailyTreeRoots, expandedDailyKeys]);

  const calcPctGrowth = (act: number, base?: number): number | null =>
    base !== undefined && base > 0 ? ((act - base) / base) * 100 : null;

  const calcPctAchv = (act: number, target: number): number | null =>
    target > 0 ? (act / target) * 100 : null;

  const outletMatrixSummary = useMemo(() => {
    const count = sortedBranches.length;
    if (count === 0) return null;

    let spdLySum = 0;
    let spdLyCnt = 0;
    let spdLmSum = 0;
    let spdLmCnt = 0;
    let spdActSum = 0;
    let spdTrgtSum = 0;

    let stdLySum = 0;
    let stdLyCnt = 0;
    let stdLmSum = 0;
    let stdLmCnt = 0;
    let stdActSum = 0;
    let stdTrgtSum = 0;

    let apcLySum = 0;
    let apcLyCnt = 0;
    let apcLmSum = 0;
    let apcLmCnt = 0;
    let apcActSum = 0;
    let apcActCnt = 0;
    let apcTrgtSum = 0;
    let apcTrgtCnt = 0;

    sortedBranches.forEach((b) => {
      spdActSum += b.spd;
      spdTrgtSum += b.targetSpd;
      if (b.lySpd && b.lySpd > 0) {
        spdLySum += b.lySpd;
        spdLyCnt += 1;
      }
      if (b.lmSpd && b.lmSpd > 0) {
        spdLmSum += b.lmSpd;
        spdLmCnt += 1;
      }

      stdActSum += b.std;
      stdTrgtSum += b.targetStd;
      if (b.lyStd && b.lyStd > 0) {
        stdLySum += b.lyStd;
        stdLyCnt += 1;
      }
      if (b.lmStd && b.lmStd > 0) {
        stdLmSum += b.lmStd;
        stdLmCnt += 1;
      }

      if (b.apc > 0) {
        apcActSum += b.apc;
        apcActCnt += 1;
      }
      if (b.targetApc > 0) {
        apcTrgtSum += b.targetApc;
        apcTrgtCnt += 1;
      }
      if (b.lyApc && b.lyApc > 0) {
        apcLySum += b.lyApc;
        apcLyCnt += 1;
      }
      if (b.lmApc && b.lmApc > 0) {
        apcLmSum += b.lmApc;
        apcLmCnt += 1;
      }
    });

    const spdLy = spdLyCnt > 0 ? spdLySum / spdLyCnt : 0;
    const spdLm = spdLmCnt > 0 ? spdLmSum / spdLmCnt : 0;
    const spdAct = spdActSum / count;
    const spdTrgt = spdTrgtSum / count;

    const stdLy = stdLyCnt > 0 ? stdLySum / stdLyCnt : 0;
    const stdLm = stdLmCnt > 0 ? stdLmSum / stdLmCnt : 0;
    const stdAct = stdActSum / count;
    const stdTrgt = stdTrgtSum / count;

    const apcLy = stdLy > 0 && spdLy > 0 ? spdLy / stdLy : apcLyCnt > 0 ? apcLySum / apcLyCnt : 0;
    const apcLm = stdLm > 0 && spdLm > 0 ? spdLm / stdLm : apcLmCnt > 0 ? apcLmSum / apcLmCnt : 0;
    const apcAct = stdAct > 0 && spdAct > 0 ? spdAct / stdAct : apcActCnt > 0 ? apcActSum / apcActCnt : 0;
    const apcTrgt =
      stdTrgt > 0 && spdTrgt > 0 ? spdTrgt / stdTrgt : apcTrgtCnt > 0 ? apcTrgtSum / apcTrgtCnt : 0;

    return {
      count,
      spd: {
        ly: spdLy,
        lm: spdLm,
        act: spdAct,
        trgt: spdTrgt,
        grthLy: calcPctGrowth(spdAct, spdLy),
        grthLm: calcPctGrowth(spdAct, spdLm),
        achv: calcPctAchv(spdAct, spdTrgt),
      },
      std: {
        ly: stdLy,
        lm: stdLm,
        act: stdAct,
        trgt: stdTrgt,
        grthLy: calcPctGrowth(stdAct, stdLy),
        grthLm: calcPctGrowth(stdAct, stdLm),
        achv: calcPctAchv(stdAct, stdTrgt),
      },
      apc: {
        ly: apcLy,
        lm: apcLm,
        act: apcAct,
        trgt: apcTrgt,
        grthLy: calcPctGrowth(apcAct, apcLy),
        grthLm: calcPctGrowth(apcAct, apcLm),
        achv: calcPctAchv(apcAct, apcTrgt),
      },
    };
  }, [sortedBranches]);

  const effectiveKpiTargetSpd =
    outletMatrixSummary && outletMatrixSummary.spd.trgt > 0
      ? outletMatrixSummary.spd.trgt
      : kpiSummary.targetSpd;
  const effectiveKpiTargetStd =
    outletMatrixSummary && outletMatrixSummary.std.trgt > 0
      ? outletMatrixSummary.std.trgt
      : 0;
  const effectiveKpiTargetApc =
    outletMatrixSummary && outletMatrixSummary.apc.trgt > 0
      ? outletMatrixSummary.apc.trgt
      : kpiSummary.targetApc;
  const overallAch =
    effectiveKpiTargetSpd > 0
      ? (kpiSummary.spd / effectiveKpiTargetSpd) * 100
      : kpiSummary.spdAchPct;

  const handleExportCSV = () => {
    const headers = [
      'Kode Toko',
      'Toko',
      'Kota',
      'SPD LY',
      'SPD LM',
      'SPD ACT',
      'SPD Trgt',
      'SPD Grth LY (%)',
      'SPD Grth LM (%)',
      'SPD Achv. (%)',
      'STD LY',
      'STD LM',
      'STD ACT',
      'STD Trgt',
      'STD Grth LY (%)',
      'STD Grth LM (%)',
      'STD Achv. (%)',
      'APC LY',
      'APC LM',
      'APC ACT',
      'APC Trgt',
      'APC Grth LY (%)',
      'APC Grth LM (%)',
      'APC Achv. (%)',
    ];
    const rows = sortedBranches.map((b) => {
      const spdGrthLy = b.spdGrowthLyPct ?? calcPctGrowth(b.spd, b.lySpd);
      const spdGrthLm = b.spdGrowthLmPct ?? calcPctGrowth(b.spd, b.lmSpd);
      const stdGrthLy = calcPctGrowth(b.std, b.lyStd);
      const stdGrthLm = calcPctGrowth(b.std, b.lmStd);
      const stdAchv = calcPctAchv(b.std, b.targetStd);
      const apcGrthLy = calcPctGrowth(b.apc, b.lyApc);
      const apcGrthLm = calcPctGrowth(b.apc, b.lmApc);
      const apcAchv = calcPctAchv(b.apc, b.targetApc);
      return [
        b.branch.code,
        b.branch.name,
        b.branch.city,
        Math.round(b.lySpd ?? 0),
        Math.round(b.lmSpd ?? 0),
        Math.round(b.spd),
        Math.round(b.targetSpd),
        spdGrthLy !== null ? spdGrthLy.toFixed(2) : '-',
        spdGrthLm !== null ? spdGrthLm.toFixed(2) : '-',
        b.achievementPct.toFixed(1),
        (b.lyStd ?? 0).toFixed(1),
        (b.lmStd ?? 0).toFixed(1),
        b.std.toFixed(1),
        b.targetStd.toFixed(1),
        stdGrthLy !== null ? stdGrthLy.toFixed(2) : '-',
        stdGrthLm !== null ? stdGrthLm.toFixed(2) : '-',
        stdAchv !== null ? stdAchv.toFixed(1) : '-',
        Math.round(b.lyApc ?? 0),
        Math.round(b.lmApc ?? 0),
        Math.round(b.apc),
        Math.round(b.targetApc),
        apcGrthLy !== null ? apcGrthLy.toFixed(2) : '-',
        apcGrthLm !== null ? apcGrthLm.toFixed(2) : '-',
        apcAchv !== null ? apcAchv.toFixed(1) : '-',
      ];
    });
    exportToCSV(`report-spd-std-apc-${dateBounds.startISO}_${dateBounds.endISO}.csv`, headers, rows);
    pushToast('Report SPD, STD, APC berhasil diekspor ke CSV');
  };

  const gmKpiSummary = useMemo(() => {
    const { startISO, endISO } = chartPeriodMeta;
    const activeBranches = filterBranchesBySelection(reportBranches, filters.selectedBranchId);
    const branchIdSet = new Set(activeBranches.map((b) => b.id));
    if (branchIdSet.size === 0 || !startISO || !endISO) {
      return {
        actualGmPct: 0,
        targetGmPct: 0,
        lmGmPct: 0,
        lyGmPct: 0,
        gmDiffLm: null as number | null,
        gmDiffLy: null as number | null,
      };
    }

    const lmStartISO = shiftMonthDateISO(startISO, -1);
    const lmEndISO = shiftMonthDateISO(endISO, -1);
    const lyStartISO = shiftYearDateISO(startISO, -1);
    const lyEndISO = shiftYearDateISO(endISO, -1);

    const lyHijriSet = new Set<string>();
    if (calendarComparisonMode === 'hijriyah') {
      const [sy, sm, sd] = startISO.split('-').map(Number);
      const [ey, em, ed] = endISO.split('-').map(Number);
      if (sy && sm && sd && ey && em && ed) {
        const cur = new Date(Date.UTC(sy, sm - 1, sd));
        const end = new Date(Date.UTC(ey, em - 1, ed));
        let guard = 0;
        while (cur <= end && guard < 400) {
          guard++;
          const iso = `${cur.getUTCFullYear()}-${String(cur.getUTCMonth() + 1).padStart(2, '0')}-${String(
            cur.getUTCDate()
          ).padStart(2, '0')}`;
          lyHijriSet.add(resolveMappedLyDate(iso, hijriCalendarMap, 'hijriyah'));
          cur.setUTCDate(cur.getUTCDate() + 1);
        }
      }
    }

    const inLy = (iso: string) =>
      calendarComparisonMode === 'hijriyah'
        ? lyHijriSet.has(iso)
        : iso >= lyStartISO && iso <= lyEndISO;

    const dedupedPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });
    const dedupedTxs = deduplicateTransactions(transactions);

    const aggWindow = (matchDate: (iso: string) => boolean) => {
      let perfNs = 0;
      let perfGp = 0;
      let hasPerfGp = false;
      for (const r of dedupedPerfs) {
        if (!branchIdSet.has(r.branchId) || !matchDate(r.dateISO)) continue;
        const ns = resolvePerfNetSales(r);
        const gp = Number(r.grossProfitActual ?? 0);
        if (ns > 0 && gp !== 0) {
          perfNs += ns;
          perfGp += gp;
          hasPerfGp = true;
        }
      }
      if (hasPerfGp && perfNs > 0) {
        return computeWeightedGmPct(perfGp, perfNs);
      }

      let txNs = 0;
      let txGp = 0;
      for (const tx of dedupedTxs) {
        if (tx.status === 'Retur' || !branchIdSet.has(tx.branchId) || !matchDate(tx.dateISO)) continue;
        for (const it of tx.items) {
          const resolved = resolveItemHierarchy(
            it.itemCode,
            it.productName,
            it.unitPrice,
            it,
            tx.dateISO
          );
          const { ns, gp } = resolveLineNsAndGp(it, resolved.costPrice, Boolean(resolved.hasDailyCost));
          txNs += ns;
          txGp += gp;
        }
      }
      return txNs > 0 ? computeWeightedGmPct(txGp, txNs) : 0;
    };

    const actualGmPct = aggWindow((iso) => iso >= startISO && iso <= endISO);
    const lmGmPct = aggWindow((iso) => iso >= lmStartISO && iso <= lmEndISO);
    let lyGmPct = aggWindow(inLy);

    if (lyGmPct <= 0 && histBaselines.length > 0) {
      const scopedHist = histBaselines.filter((h) => branchIdSet.has(h.branchId));
      const lyNs = scopedHist.reduce((s, h) => s + (h.mtdLy1Ns || 0), 0);
      const lyGp = scopedHist.reduce((s, h) => s + (h.mtdLy1Gp || 0), 0);
      if (lyNs > 0 && lyGp !== 0) {
        lyGmPct = computeWeightedGmPct(lyGp, lyNs);
      }
    }

    // Target GM% from Master Target (weighted sumGp / sumNs across active branches)
    let tgtNsSum = 0;
    let tgtGpSum = 0;
    const targetByBranchId = new Map(targets.map((t) => [t.branchId, t]));
    const endMonthKey = endISO.slice(0, 7);
    for (const branch of activeBranches) {
      const hit = lookupMasterTargetSpdStdApcForRange(masterTargetStore, branch, startISO, endISO);
      if (hit && hit.sumNs > 0 && hit.sumGp !== 0) {
        tgtNsSum += hit.sumNs;
        tgtGpSum += hit.sumGp;
        continue;
      }
      const mt = targetByBranchId.get(branch.id)?.monthlyTargets?.[endMonthKey];
      if (mt && mt.targetNs > 0 && mt.targetGp !== 0) {
        tgtNsSum += mt.targetNs;
        tgtGpSum += mt.targetGp;
      }
    }
    const targetGmPct = tgtNsSum > 0 ? computeWeightedGmPct(tgtGpSum, tgtNsSum) : 0;

    return {
      actualGmPct,
      targetGmPct,
      lmGmPct,
      lyGmPct,
      gmDiffLm: actualGmPct > 0 && lmGmPct > 0 ? actualGmPct - lmGmPct : null,
      gmDiffLy: actualGmPct > 0 && lyGmPct > 0 ? actualGmPct - lyGmPct : null,
    };
  }, [
    chartPeriodMeta,
    reportBranches,
    filters.selectedBranchId,
    calendarComparisonMode,
    hijriCalendarMap,
    dailyPerfRecords,
    transactions,
    isTransactionsPartial,
    loadedTxFromDateISO,
    resolveItemHierarchy,
    histBaselines,
    masterTargetStore,
    targets,
  ]);

  const renderGrowth = (val: number | null | undefined) => {
    if (val === null || val === undefined) {
      return <span className="text-slate-400">-</span>;
    }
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

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-xl sm:text-2xl font-bold text-slate-900 dark:text-white tracking-tight">
            Report SPD, STD, APC
          </h1>
        </div>

        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton />
          <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
          {canEditTarget && (
            <button
              type="button"
              onClick={() => selectNavNode('merchandising', 'tgt-master-target-store')}
              className="px-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs sm:text-sm font-medium transition-colors"
            >
              Import / Ubah Target
            </button>
          )}
          {canExport && (
            <button
              type="button"
              onClick={handleExportCSV}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs sm:text-sm font-medium transition-colors"
            >
              <Download className="w-4 h-4" />
              <span>Ekspor CSV</span>
            </button>
          )}
        </div>
      </div>

      {/* Inline Store, Period & LY Filter Strip */}
      <WorkspaceFilterBar showStore showPeriod showLySwitch align="left" />

      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="Report SPD, STD, APC"
        reportSubtitle={`Periode ${formatDateID(dateBounds.startISO)} — ${formatDateID(dateBounds.endISO)} · ${kpiSummary.storeCount} toko · ${kpiSummary.workingDays} hari kerja`}
      >
      <ReportSlide
        id="kpi-spd-std-apc"
        title="KPI SPD, STD, APC & Pencapaian Target"
        subtitle="Ringkasan performa harian per toko beserta Growth LM dan LY"
      >
      {/* 5 Retail Metric Cards (1 Row on Desktop: SPD, STD, APC, GM%, Pencapaian Target SPD) */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
            <span className="truncate">SPD (Sales Per Day)</span>
            <TrendingUp className="w-4 h-4 text-[#F9A602] shrink-0" />
          </div>
          <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
            {formatIDR(kpiSummary.spd)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 font-mono-num space-y-0.5">
            <div className="truncate">Target: {formatIDR(effectiveKpiTargetSpd)}</div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LM : {kpiSummary.lmSpd > 0 ? formatIDR(kpiSummary.lmSpd) : '-'}</span>
              {kpiSummary.spdGrowthLmPct !== null && renderGrowth(kpiSummary.spdGrowthLmPct)}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LY : {kpiSummary.lySpd > 0 ? formatIDR(kpiSummary.lySpd) : '-'}</span>
              {kpiSummary.spdGrowthLyPct !== null && renderGrowth(kpiSummary.spdGrowthLyPct)}
            </div>
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
            <span className="truncate">STD (Struk Per Day)</span>
            <Users className="w-4 h-4 text-violet-500 shrink-0" />
          </div>
          <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
            {kpiSummary.std.toFixed(1)}{' '}
            <span className="text-xs font-normal text-slate-400">struk/hr/toko</span>
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 font-mono-num space-y-0.5">
            <div className="truncate">
              {effectiveKpiTargetStd > 0
                ? `Target: ${effectiveKpiTargetStd.toFixed(1)} · ${kpiSummary.totalTransactions.toLocaleString('id-ID')} struk`
                : `Total ${kpiSummary.totalTransactions.toLocaleString('id-ID')} struk`}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LM : {kpiSummary.lmStd > 0 ? kpiSummary.lmStd.toFixed(1) : '-'}</span>
              {kpiSummary.stdGrowthLmPct !== null && renderGrowth(kpiSummary.stdGrowthLmPct)}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LY : {kpiSummary.lyStd > 0 ? kpiSummary.lyStd.toFixed(1) : '-'}</span>
              {kpiSummary.stdGrowthLyPct !== null && renderGrowth(kpiSummary.stdGrowthLyPct)}
            </div>
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
            <span className="truncate">APC (Avg Purchase)</span>
            <ShoppingCart className="w-4 h-4 text-sky-500 shrink-0" />
          </div>
          <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
            {formatIDR(kpiSummary.apc)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 font-mono-num space-y-0.5">
            <div className="truncate">Target: {formatIDR(effectiveKpiTargetApc)}</div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LM : {kpiSummary.lmApc > 0 ? formatIDR(kpiSummary.lmApc) : '-'}</span>
              {kpiSummary.apcGrowthLmPct !== null && renderGrowth(kpiSummary.apcGrowthLmPct)}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LY : {kpiSummary.lyApc > 0 ? formatIDR(kpiSummary.lyApc) : '-'}</span>
              {kpiSummary.apcGrowthLyPct !== null && renderGrowth(kpiSummary.apcGrowthLyPct)}
            </div>
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
            <span className="truncate">GM% (Gross Margin)</span>
            <Percent className="w-4 h-4 text-indigo-500 shrink-0" />
          </div>
          <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
            {gmKpiSummary.actualGmPct.toFixed(2)}%
          </div>
          <div className="text-[11px] text-slate-400 mt-1.5 font-mono-num space-y-0.5">
            <div className="truncate">
              Target: {gmKpiSummary.targetGmPct > 0 ? `${gmKpiSummary.targetGmPct.toFixed(2)}%` : '-'}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LM : {gmKpiSummary.lmGmPct > 0 ? `${gmKpiSummary.lmGmPct.toFixed(2)}%` : '-'}</span>
              {gmKpiSummary.gmDiffLm !== null && renderGrowth(gmKpiSummary.gmDiffLm)}
            </div>
            <div className="flex items-center gap-2 whitespace-nowrap">
              <span>LY : {gmKpiSummary.lyGmPct > 0 ? `${gmKpiSummary.lyGmPct.toFixed(2)}%` : '-'}</span>
              {gmKpiSummary.gmDiffLy !== null && renderGrowth(gmKpiSummary.gmDiffLy)}
            </div>
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
            <span className="truncate">Pencapaian Target SPD</span>
            <Target className="w-4 h-4 text-emerald-500 shrink-0" />
          </div>
          <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num tracking-tight whitespace-nowrap">
            {overallAch.toFixed(1)}%
          </div>
          <div className="w-full h-1.5 rounded-full bg-slate-100 dark:bg-slate-800 mt-3 overflow-hidden">
            <div
              style={{ width: `${Math.min(100, overallAch)}%` }}
              className={`h-full rounded-full ${
                overallAch >= 100 ? 'bg-emerald-500' : 'bg-[#F9A602]'
              }`}
            />
          </div>
        </div>
      </div>
      </ReportSlide>

      <ReportSlide
        id="grafik-spd-outlet"
        title={`Grafik ${chartMetric.toUpperCase()} Perbandingan per Toko`}
        subtitle={`Perbandingan LY, LM, Act, dan Target per toko (${chartPeriodMeta.label})`}
      >
      {/* Interactive Branch Comparison Chart (LY, LM, Act, Trgt) + Attached Numeric Table */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
        <div className="flex flex-wrap items-start justify-between gap-3 mb-4">
          <div>
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Perbandingan {chartMetric.toUpperCase()} Aktual vs Target per Toko
            </h2>
          </div>

          {/* Pilihan Metrik: SPD / STD / APC (periode mengikuti header paling atas) */}
          <div className="flex flex-wrap items-center gap-2">
            <div
              role="group"
              aria-label="Pilihan Metrik Grafik Outlet"
              className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700 text-xs"
            >
              {(
                [
                  { id: 'spd', label: 'SPD' },
                  { id: 'std', label: 'STD' },
                  { id: 'apc', label: 'APC' },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setChartMetric(opt.id)}
                  className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                    chartMetric === opt.id
                      ? 'bg-[#F9A602] text-white shadow-sm'
                      : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          </div>
        </div>

        <SpdStdApcComboChart
          items={outletChartItems}
          metric={chartMetric}
          periodLabel={chartPeriodMeta.label}
          lyModeLabel={calendarComparisonMode === 'hijriyah' ? 'Hijriyah' : 'Masehi'}
        />
      </div>
      </ReportSlide>

      <ReportSlide
        id="matriks-outlet"
        title="Matriks Performa Toko"
        subtitle="Komparasi SPD Aktual, LM, LY, Target, Pencapaian %, STD, dan APC per toko"
      >
      {/* Branch Achievement Matrix */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Matriks Performa Toko
          </h2>
          <div className="no-print flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" />
            <div className="flex items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
            {(
              [
                { id: 'achievement', label: 'Pencapaian %' },
                { id: 'spd', label: 'SPD' },
                { id: 'std', label: 'STD' },
                { id: 'apc', label: 'APC' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setSortBy(opt.id)}
                className={`px-2.5 py-1 rounded-lg font-medium transition-colors whitespace-nowrap ${
                  sortBy === opt.id
                    ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-500 dark:text-slate-400'
                }`}
              >
                Urut {opt.label}
              </button>
            ))}
            </div>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-amber-50/90 dark:bg-slate-800/90 text-slate-700 dark:text-slate-200 font-semibold border-y border-slate-200 dark:border-slate-700">
                <th
                  rowSpan={2}
                  className="py-2.5 px-3 text-center align-middle sticky left-0 bg-amber-50/95 dark:bg-slate-800 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap"
                >
                  Toko
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  SPD
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  STD
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  APC
                </th>
              </tr>
              <tr className="bg-amber-50/60 dark:bg-slate-800/70 text-slate-600 dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                {/* SPD Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle border-r border-slate-200 dark:border-slate-700">
                  Achv.
                </th>
                {/* STD Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle border-r border-slate-200 dark:border-slate-700">
                  Achv.
                </th>
                {/* APC Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle">Achv.</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
              {sortedBranches.map((item) => {
                const spdGrthLy = item.spdGrowthLyPct ?? calcPctGrowth(item.spd, item.lySpd);
                const spdGrthLm = item.spdGrowthLmPct ?? calcPctGrowth(item.spd, item.lmSpd);
                const spdAchv = item.achievementPct;

                const stdGrthLy = calcPctGrowth(item.std, item.lyStd);
                const stdGrthLm = calcPctGrowth(item.std, item.lmStd);
                const stdAchv = calcPctAchv(item.std, item.targetStd);

                const apcGrthLy = calcPctGrowth(item.apc, item.lyApc);
                const apcGrthLm = calcPctGrowth(item.apc, item.lmApc);
                const apcAchv = calcPctAchv(item.apc, item.targetApc);

                const achvColor = (val: number | null) =>
                  val === null
                    ? 'text-slate-400'
                    : val >= 100
                      ? 'text-slate-900 dark:text-emerald-400'
                      : 'text-slate-900 dark:text-white';

                return (
                  <tr
                    key={item.branch.id}
                    className="group hover:bg-slate-50/80 dark:hover:bg-slate-800/40 transition-colors"
                  >
                    <td className="py-2.5 px-3 sticky left-0 bg-white dark:bg-slate-900 group-hover:bg-slate-50/90 dark:group-hover:bg-slate-800/80 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                      <span className="font-semibold text-slate-900 dark:text-white">
                        {item.branch.name}
                      </span>
                    </td>

                    {/* SPD Group */}
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lySpd && item.lySpd > 0 ? formatIDR(item.lySpd) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lmSpd && item.lmSpd > 0 ? formatIDR(item.lmSpd) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {formatIDR(item.spd)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {item.targetSpd > 0 ? formatIDR(item.targetSpd) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(spdGrthLy)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(spdGrthLm)}
                    </td>
                    <td
                      className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${achvColor(
                        spdAchv
                      )}`}
                    >
                      {spdAchv.toFixed(1)}%
                    </td>

                    {/* STD Group */}
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lyStd && item.lyStd > 0 ? item.lyStd.toFixed(1) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lmStd && item.lmStd > 0 ? item.lmStd.toFixed(1) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {item.std.toFixed(1)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {item.targetStd > 0 ? item.targetStd.toFixed(1) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(stdGrthLy)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(stdGrthLm)}
                    </td>
                    <td
                      className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${achvColor(
                        stdAchv
                      )}`}
                    >
                      {stdAchv !== null ? `${stdAchv.toFixed(1)}%` : '-'}
                    </td>

                    {/* APC Group */}
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lyApc && item.lyApc > 0 ? formatIDR(item.lyApc) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {item.lmApc && item.lmApc > 0 ? formatIDR(item.lmApc) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {formatIDR(item.apc)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {item.targetApc > 0 ? formatIDR(item.targetApc) : '-'}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(apcGrthLy)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(apcGrthLm)}
                    </td>
                    <td
                      className={`py-2.5 px-2.5 text-right font-mono-num font-bold whitespace-nowrap ${achvColor(
                        apcAchv
                      )}`}
                    >
                      {apcAchv !== null ? `${apcAchv.toFixed(1)}%` : '-'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
            {outletMatrixSummary && (
              <tfoot>
                <tr className="bg-amber-50/70 dark:bg-slate-800/80 border-t border-slate-200 dark:border-slate-700 font-semibold">
                  <td className="py-2.5 px-3 sticky left-0 bg-amber-50/95 dark:bg-slate-800 z-10 border-r border-slate-200 dark:border-slate-700 text-slate-900 dark:text-white whitespace-nowrap">
                    Rata-rata ({outletMatrixSummary.count} Toko)
                  </td>
                  {/* SPD Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.spd.ly > 0 ? formatIDR(outletMatrixSummary.spd.ly) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.spd.lm > 0 ? formatIDR(outletMatrixSummary.spd.lm) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {formatIDR(outletMatrixSummary.spd.act)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {outletMatrixSummary.spd.trgt > 0 ? formatIDR(outletMatrixSummary.spd.trgt) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.spd.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.spd.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      outletMatrixSummary.spd.achv !== null && outletMatrixSummary.spd.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {outletMatrixSummary.spd.achv !== null
                      ? `${outletMatrixSummary.spd.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                  {/* STD Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.std.ly > 0 ? outletMatrixSummary.std.ly.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.std.lm > 0 ? outletMatrixSummary.std.lm.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {outletMatrixSummary.std.act.toFixed(1)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {outletMatrixSummary.std.trgt > 0 ? outletMatrixSummary.std.trgt.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.std.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.std.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      outletMatrixSummary.std.achv !== null && outletMatrixSummary.std.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {outletMatrixSummary.std.achv !== null
                      ? `${outletMatrixSummary.std.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                  {/* APC Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.apc.ly > 0 ? formatIDR(outletMatrixSummary.apc.ly) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {outletMatrixSummary.apc.lm > 0 ? formatIDR(outletMatrixSummary.apc.lm) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {formatIDR(outletMatrixSummary.apc.act)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {outletMatrixSummary.apc.trgt > 0 ? formatIDR(outletMatrixSummary.apc.trgt) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.apc.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(outletMatrixSummary.apc.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold whitespace-nowrap ${
                      outletMatrixSummary.apc.achv !== null && outletMatrixSummary.apc.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {outletMatrixSummary.apc.achv !== null
                      ? `${outletMatrixSummary.apc.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
      </ReportSlide>

      <ReportSlide
        id="perkembangan-penjualan-gm"
        title="Laporan Perkembangan Penjualan & Gross Margin"
        subtitle="Rincian HPP, Sales Net, Qty, STD, APC, dan Gross Margin harian & akumulasi s/d hari ini"
      >
        <DailySalesMarginReportCard
          accessibleBranches={reportBranches}
          globalSelectedBranchId={filters.selectedBranchId}
          dateBounds={dateBounds}
          transactions={transactions}
          dailyPerfRecords={dailyPerfRecords}
          isTransactionsPartial={isTransactionsPartial}
          loadedTxFromDateISO={loadedTxFromDateISO}
          canExport={canExport}
          resolveProductHierarchy={resolveItemHierarchy}
          onNotify={(title, type) => pushToast(title, type)}
        />
      </ReportSlide>

      <ReportSlide
        id="rincian-harian"
        title="Rincian Harian SPD, STD & APC"
        subtitle={`Rekap performa harian (${dailyDistinctDateCount} hari kerja)`}
      >
      {/* Daily Log Breakdown — 6-Level Collapsible Hierarchy (Tahun -> Qrt -> Bulan -> Week -> Tgl -> Nama toko) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div>
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Rincian Harian SPD, STD &amp; APC ({dailyDistinctDateCount} Hari Kerja)
            </h2>
          </div>
          <div className="no-print flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" />
            <div className="flex flex-wrap items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
            {(
              [
                { depth: -1, label: 'Tahun' },
                { depth: 0, label: 'Qrt' },
                { depth: 1, label: 'Bulan' },
                { depth: 2, label: 'Week' },
                { depth: 3, label: 'Tgl' },
                { depth: 4, label: 'Toko' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.label}
                type="button"
                onClick={() => handleSetDailyExpandDepth(opt.depth)}
                className={`px-2.5 py-1 rounded-lg font-medium transition-colors whitespace-nowrap ${
                  dailyExpandLevel === opt.depth
                    ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-sm'
                    : 'text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-200'
                }`}
              >
                {opt.label}
              </button>
            ))}
            </div>
          </div>
        </div>
        <div className="overflow-x-auto max-h-[680px]">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="sticky top-0 z-20">
              <tr className="bg-amber-50/95 dark:bg-slate-800 text-slate-700 dark:text-slate-200 font-semibold border-y border-slate-200 dark:border-slate-700">
                <th
                  rowSpan={2}
                  className="py-2.5 px-3 text-center align-middle sticky left-0 bg-amber-50 dark:bg-slate-800 z-30 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap min-w-[230px]"
                >
                  Periode / Toko
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-3 text-center align-middle border-r border-slate-200 dark:border-slate-700 whitespace-nowrap"
                >
                  Total Net Sales
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  SPD
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  STD
                </th>
                <th
                  colSpan={7}
                  className="py-2 px-3 text-center align-middle border-b border-slate-200 dark:border-slate-700 tracking-wide"
                >
                  APC
                </th>
              </tr>
              <tr className="bg-amber-50/90 dark:bg-slate-800/95 text-slate-600 dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                {/* SPD Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle border-r border-slate-200 dark:border-slate-700">
                  Achv.
                </th>
                {/* STD Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle border-r border-slate-200 dark:border-slate-700">
                  Achv.
                </th>
                {/* APC Sub-headers */}
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.ly}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.lm}</th>
                <th className="py-2 px-2.5 text-center align-middle">{periodHeaders.act}</th>
                <th className="py-2 px-2.5 text-center align-middle">Trgt</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LY</th>
                <th className="py-2 px-2.5 text-center align-middle">Grth LM</th>
                <th className="py-2 px-2.5 text-center align-middle">Achv.</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
              {visibleDailyTreeRows.map((node) => {
                const hasChildren = node.children.length > 0;
                const isExpanded = expandedDailyKeys.has(node.key);
                const achvColor = (val: number | null) =>
                  val === null
                    ? 'text-slate-400'
                    : val >= 100
                      ? 'text-slate-900 dark:text-emerald-400'
                      : 'text-slate-900 dark:text-white';

                const rowBgClass =
                  node.level === 'year'
                    ? 'bg-indigo-50/75 dark:bg-[#19223B] hover:bg-indigo-50 dark:hover:bg-[#1E2A4A]'
                    : node.level === 'quarter'
                      ? 'bg-amber-50/60 dark:bg-[#151E33] hover:bg-amber-50 dark:hover:bg-[#1B2640]'
                      : node.level === 'month'
                        ? 'bg-slate-100/80 dark:bg-[#121A2C] hover:bg-slate-100 dark:hover:bg-[#182238]'
                        : node.level === 'week'
                          ? 'bg-slate-50/70 dark:bg-[#0F1727] hover:bg-slate-100/80 dark:hover:bg-[#162033]'
                          : node.level === 'date'
                            ? 'bg-white dark:bg-slate-900 hover:bg-slate-50/90 dark:hover:bg-slate-800/60'
                            : 'bg-white dark:bg-slate-900/95 hover:bg-slate-50/80 dark:hover:bg-slate-800/40';

                const stickyBgClass =
                  node.level === 'year'
                    ? 'bg-indigo-50 dark:bg-[#19223B] group-hover:bg-indigo-100/70 dark:group-hover:bg-[#1E2A4A]'
                    : node.level === 'quarter'
                      ? 'bg-amber-50 dark:bg-[#151E33] group-hover:bg-amber-100/60 dark:group-hover:bg-[#1B2640]'
                      : node.level === 'month'
                        ? 'bg-slate-100 dark:bg-[#121A2C] group-hover:bg-slate-200/70 dark:group-hover:bg-[#182238]'
                        : node.level === 'week'
                          ? 'bg-slate-50 dark:bg-[#0F1727] group-hover:bg-slate-100 dark:group-hover:bg-[#162033]'
                          : 'bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800/80';

                const indentStyle = { paddingLeft: `${12 + node.depth * 14}px` };

                return (
                  <tr
                    key={node.key}
                    onClick={hasChildren ? () => handleToggleDailyNode(node.key) : undefined}
                    className={`group transition-colors ${rowBgClass} ${
                      hasChildren ? 'cursor-pointer select-none' : ''
                    }`}
                  >
                    <td
                      style={indentStyle}
                      className={`py-2 pr-3 sticky left-0 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${stickyBgClass}`}
                    >
                      <div className="flex items-center gap-1.5">
                        {hasChildren ? (
                          <span className="w-4 h-4 rounded border border-slate-300/90 dark:border-slate-600 bg-white/90 dark:bg-slate-800 inline-flex items-center justify-center shrink-0 text-slate-600 dark:text-slate-300">
                            {isExpanded ? (
                              <ChevronDown className="w-3 h-3" />
                            ) : (
                              <ChevronRight className="w-3 h-3" />
                            )}
                          </span>
                        ) : (
                          <span className="w-4 h-4 inline-flex items-center justify-center shrink-0">
                            <span className="w-1.5 h-1.5 rounded-full bg-indigo-400/80 dark:bg-indigo-400" />
                          </span>
                        )}
                        <div className="min-w-0">
                          <div
                            className={
                              node.level === 'year'
                                ? 'font-bold text-indigo-900 dark:text-indigo-200'
                                : node.level === 'quarter'
                                  ? 'font-bold text-slate-900 dark:text-white'
                                  : node.level === 'month' || node.level === 'week'
                                    ? 'font-semibold text-slate-800 dark:text-slate-100'
                                    : node.level === 'date'
                                      ? 'font-semibold text-slate-800 dark:text-slate-100'
                                      : 'font-medium text-slate-700 dark:text-slate-200'
                            }
                          >
                            {node.label}
                          </div>
                          {node.subLabel && (
                            <div className="text-[10px] font-normal text-slate-400 dark:text-slate-400 leading-tight">
                              {node.subLabel}
                            </div>
                          )}
                        </div>
                      </div>
                    </td>

                    <td
                      className={`py-2 px-3 text-right font-mono-num border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                        node.level === 'store'
                          ? 'font-medium text-slate-700 dark:text-slate-200'
                          : 'font-semibold text-slate-900 dark:text-white'
                      }`}
                    >
                      {formatIDR(node.totalSalesDay)}
                    </td>

                    {/* SPD Group */}
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.spdLy > 0 ? formatIDR(node.spdLy) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.spdLm > 0 ? formatIDR(node.spdLm) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {formatIDR(node.spd)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {node.targetSpd > 0 ? formatIDR(node.targetSpd) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.spdGrowthLyPct)}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.spdGrowthLmPct)}
                    </td>
                    <td
                      className={`py-2 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${achvColor(
                        node.spdAchvPct
                      )}`}
                    >
                      {node.spdAchvPct !== null ? `${node.spdAchvPct.toFixed(1)}%` : '-'}
                    </td>

                    {/* STD Group */}
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.stdLy > 0 ? node.stdLy.toFixed(1) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.stdLm > 0 ? node.stdLm.toFixed(1) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {node.std.toFixed(1)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {node.targetStd > 0 ? node.targetStd.toFixed(1) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.stdGrowthLyPct)}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.stdGrowthLmPct)}
                    </td>
                    <td
                      className={`py-2 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${achvColor(
                        node.stdAchvPct
                      )}`}
                    >
                      {node.stdAchvPct !== null ? `${node.stdAchvPct.toFixed(1)}%` : '-'}
                    </td>

                    {/* APC Group */}
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.apcLy > 0 ? formatIDR(node.apcLy) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                      {node.apcLm > 0 ? formatIDR(node.apcLm) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                      {formatIDR(node.apc)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {node.targetApc > 0 ? formatIDR(node.targetApc) : '-'}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.apcGrowthLyPct)}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      {renderGrowth(node.apcGrowthLmPct)}
                    </td>
                    <td
                      className={`py-2 px-2.5 text-right font-mono-num font-bold whitespace-nowrap ${achvColor(
                        node.apcAchvPct
                      )}`}
                    >
                      {node.apcAchvPct !== null ? `${node.apcAchvPct.toFixed(1)}%` : '-'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
            {dailyMatrixSummary && (
              <tfoot className="sticky bottom-0 z-20">
                <tr className="bg-amber-50 dark:bg-slate-800 border-t border-slate-200 dark:border-slate-700 font-semibold">
                  <td className="py-2.5 px-3 sticky left-0 bg-amber-50 dark:bg-slate-800 z-30 border-r border-slate-200 dark:border-slate-700 text-slate-900 dark:text-white whitespace-nowrap">
                    Rata-rata ({dailyMatrixSummary.count} Hari)
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-white border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                    {formatIDR(dailyMatrixSummary.totalSales)}
                  </td>
                  {/* SPD Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.spd.ly > 0 ? formatIDR(dailyMatrixSummary.spd.ly) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.spd.lm > 0 ? formatIDR(dailyMatrixSummary.spd.lm) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {formatIDR(dailyMatrixSummary.spd.act)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {dailyMatrixSummary.spd.trgt > 0 ? formatIDR(dailyMatrixSummary.spd.trgt) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.spd.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.spd.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      dailyMatrixSummary.spd.achv !== null && dailyMatrixSummary.spd.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {dailyMatrixSummary.spd.achv !== null
                      ? `${dailyMatrixSummary.spd.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                  {/* STD Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.std.ly > 0 ? dailyMatrixSummary.std.ly.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.std.lm > 0 ? dailyMatrixSummary.std.lm.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {dailyMatrixSummary.std.act.toFixed(1)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {dailyMatrixSummary.std.trgt > 0 ? dailyMatrixSummary.std.trgt.toFixed(1) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.std.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.std.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      dailyMatrixSummary.std.achv !== null && dailyMatrixSummary.std.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {dailyMatrixSummary.std.achv !== null
                      ? `${dailyMatrixSummary.std.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                  {/* APC Summary */}
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.apc.ly > 0 ? formatIDR(dailyMatrixSummary.apc.ly) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {dailyMatrixSummary.apc.lm > 0 ? formatIDR(dailyMatrixSummary.apc.lm) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                    {formatIDR(dailyMatrixSummary.apc.act)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400 whitespace-nowrap">
                    {dailyMatrixSummary.apc.trgt > 0 ? formatIDR(dailyMatrixSummary.apc.trgt) : '-'}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.apc.grthLy)}
                  </td>
                  <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                    {renderGrowth(dailyMatrixSummary.apc.grthLm)}
                  </td>
                  <td
                    className={`py-2.5 px-2.5 text-right font-mono-num font-bold whitespace-nowrap ${
                      dailyMatrixSummary.apc.achv !== null && dailyMatrixSummary.apc.achv >= 100
                        ? 'text-slate-900 dark:text-emerald-400'
                        : 'text-slate-900 dark:text-white'
                    }`}
                  >
                    {dailyMatrixSummary.apc.achv !== null
                      ? `${dailyMatrixSummary.apc.achv.toFixed(1)}%`
                      : '-'}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
      </ReportSlide>
      </ReportSlideDeck>
    </div>
  );
};

