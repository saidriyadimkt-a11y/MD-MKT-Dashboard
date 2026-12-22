import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Calendar,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  Send,
  Store,
  Zap,
} from 'lucide-react';
import type { TargetChannel } from '../../data/erpNavigation';
import { useRetailStore } from '../../context/RetailStoreContext';
import { Branch, CalendarComparisonMode, DisplayUnit } from '../../types/retail';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { formatIDR } from '../../utils/formatters';
import { resolveMappedLyDate } from '../../utils/hijriCalendar';
import { idbGet, idbSet } from '../../utils/indexedDb';
import { apiFetch, isDbConnected } from '../../lib/apiClient';
import {
  buildCanonicalDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
  resolveTransactionNetSalesDpp,
} from '../../utils/salesDedup';
import { resolveLineNsAndGp } from '../../utils/gmMetrics';
import {
  MARKETPLACE_PLATFORM_BRANCHES,
  MASTER_TARGET_UPDATED_EVENT,
  MONTH_SHORT_EN,
  MasterTargetStoreData,
  MonthCode,
  TargetScopeKey,
  computeBudgetMonthColumn,
  createEmptyYearData,
  getActiveRetailBranches,
  getCalendarDaysInMonth,
  writeMasterTargetStore,
} from '../../utils/masterTargetStorage';

const MONTH_NAMES_ID = [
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

export type DailyTargetViewMode = 'monthly' | 'daily';

export interface DailyTargetDayRow {
  dateISO: string;
  lyDateISO: string;
  lyContribPct: number;
  targetNs: number;
  targetGp: number;
  targetStruk: number;
  histNs: number;
  histGp: number;
  histStruk: number;
}

export interface DailyTargetBucket {
  key: string; // `${channel}::${periodKey}::${branchScope}`
  channel: TargetChannel;
  periodKey: string; // YYYY-MM
  branchScope: string; // 'all' | 'same' | 'new' | branchId
  calendarMode: CalendarComparisonMode;
  storeCount: number;
  generatedAtISO: string;
  postedAtISO?: string;
  rows: DailyTargetDayRow[];
}

type DailyTargetStoreMap = Record<string, DailyTargetBucket>;

const LS_DAILY_TARGET_KEY = 'mdmkt_daily_target_store_v1';
const API_DAILY_TARGET_KEY = 'daily_target_store';
const DAILY_TARGET_SYNC_EVENT = 'mdmkt:daily-target-updated';

const SHORT_DAYS_ID = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

function readDailyTargetStoreLocal(): DailyTargetStoreMap {
  try {
    const raw = localStorage.getItem(LS_DAILY_TARGET_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

async function hydrateDailyTargetStore(): Promise<DailyTargetStoreMap> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: DailyTargetStoreMap | null }>(
        `/api/reports/config/${API_DAILY_TARGET_KEY}`,
        { silent: true }
      );
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        void idbSet(LS_DAILY_TARGET_KEY, res.data.data).catch(() => {});
        try {
          localStorage.setItem(LS_DAILY_TARGET_KEY, JSON.stringify(res.data.data));
        } catch {
          // ignore
        }
        return res.data.data;
      }
    } catch {
      // fall back to IDB/localStorage
    }
  }
  const idbVal = await idbGet<DailyTargetStoreMap>(LS_DAILY_TARGET_KEY).catch(() => null);
  if (idbVal && typeof idbVal === 'object') return idbVal;
  return readDailyTargetStoreLocal();
}

async function saveDailyTargetStore(next: DailyTargetStoreMap): Promise<void> {
  try {
    localStorage.setItem(LS_DAILY_TARGET_KEY, JSON.stringify(next));
  } catch {
    // ignore quota
  }
  await idbSet(LS_DAILY_TARGET_KEY, next).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_DAILY_TARGET_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: next }),
      silent: true,
    }).catch(() => {});
  }
  window.dispatchEvent(new CustomEvent(DAILY_TARGET_SYNC_EVENT, { detail: next }));
}

function fmtMoney(val: number, unit: DisplayUnit, isSpdOrApc = false): string {
  if (!Number.isFinite(val)) return '0';
  let divisor = 1;
  if (!isSpdOrApc) {
    if (unit === 'billion') divisor = 1_000_000_000;
    else if (unit === 'million') divisor = 1_000_000;
  } else if (unit === 'million') {
    divisor = 1_000_000;
  }
  return Math.round(val / divisor).toLocaleString('id-ID');
}

function fmtPct(val: number): string {
  if (!Number.isFinite(val)) return '0,00%';
  return `${val.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function fmtNum(val: number, decimals = 0): string {
  if (!Number.isFinite(val)) return '0';
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

interface DailyTargetPanelProps {
  channel: TargetChannel;
  storeData: MasterTargetStoreData;
  onUpdateStoreData: (next: MasterTargetStoreData) => void;
  displayUnit: DisplayUnit;
}

export const DailyTargetPanel: React.FC<DailyTargetPanelProps> = ({
  channel,
  storeData,
  onUpdateStoreData,
  displayUnit,
}) => {
  const {
    accessibleBranches: branches,
    dailyPerfRecords,
    transactions,
    hijriCalendarMap,
    calendarComparisonMode,
    dateBounds,
    pushToast,
  } = useRetailStore();

  const isMarketplace = channel === 'marketplace';
  const retailBranches = useMemo<Branch[]>(
    () =>
      isMarketplace
        ? MARKETPLACE_PLATFORM_BRANCHES
        : getActiveRetailBranches(branches),
    [isMarketplace, branches]
  );

  const initialPeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedYear, setSelectedYear] = useState<number>(initialPeriod.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialPeriod.month);
  const [branchScope, setBranchScope] = useState<string>('all');
  const [viewMode, setViewMode] = useState<DailyTargetViewMode>('monthly');
  const [calendarMode, setCalendarMode] = useState<CalendarComparisonMode>(calendarComparisonMode);

  const [dailyStore, setDailyStore] = useState<DailyTargetStoreMap>(() =>
    readDailyTargetStoreLocal()
  );
  const [isPosting, setIsPosting] = useState(false);

  useEffect(() => {
    let active = true;
    void hydrateDailyTargetStore().then((loaded) => {
      if (active) setDailyStore(loaded);
    });
    const onSync = (ev: Event) => {
      const detail = (ev as CustomEvent<DailyTargetStoreMap>)?.detail;
      if (detail && typeof detail === 'object') setDailyStore(detail);
    };
    window.addEventListener(DAILY_TARGET_SYNC_EVENT, onSync);
    return () => {
      active = false;
      window.removeEventListener(DAILY_TARGET_SYNC_EVENT, onSync);
    };
  }, []);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const monthCode = String(selectedMonth).padStart(2, '0') as MonthCode;
  const daysInMonth = getCalendarDaysInMonth(selectedYear, selectedMonth);
  const bucketKey = `${channel}::${periodKey}::${branchScope}`;

  // Resolve target branches in selected scope
  const scopedBranches = useMemo(() => {
    if (branchScope === 'all') return retailBranches;
    if (branchScope === 'same') return retailBranches.filter((b) => b.storeType !== 'New Store');
    if (branchScope === 'new') return retailBranches.filter((b) => b.storeType === 'New Store');
    const found = retailBranches.find((b) => b.id === branchScope);
    return found ? [found] : retailBranches;
  }, [retailBranches, branchScope]);

  // Read monthly budget from Master Target (Target Tahunan) for selected Year/Month/Store
  const annualMonthBudget = useMemo(() => {
    const yd = storeData.years[String(selectedYear)];
    if (!yd) {
      return {
        ns: 0,
        gp: 0,
        struk: 0,
        storeCount: Math.max(1, scopedBranches.length),
      };
    }
    const scopeArg: TargetScopeKey | { branchId: string } =
      branchScope === 'all' || branchScope === 'same' || branchScope === 'new'
        ? branchScope
        : { branchId: branchScope };
    const col = computeBudgetMonthColumn({
      yearData: yd,
      year: selectedYear,
      monthCode,
      branches: retailBranches,
      scope: scopeArg,
      channel,
    });
    return {
      ns: col.ns,
      gp: col.gp,
      struk: col.struk,
      storeCount: Math.max(1, col.storeCount || scopedBranches.length),
    };
  }, [storeData, selectedYear, monthCode, branchScope, retailBranches, channel, scopedBranches.length]);

  // Build daily Last Year (LY) sales map across scoped branches (or all retail branches fallback for New Store)
  const lyDailyMetricsMap = useMemo(() => {
    const scopeIds = new Set(scopedBranches.map((b) => b.id));
    const allIds = new Set(retailBranches.map((b) => b.id));
    const perfRecords = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions);

    const buildByIds = (ids: Set<string>) => {
      const byDate = new Map<string, { ns: number; gp: number; struk: number }>();
      perfRecords.forEach((r) => {
        if (!ids.has(r.branchId)) return;
        const ns = resolvePerfNetSales(r);
        if (ns <= 0 && r.stdActual <= 0) return;
        const cur = byDate.get(r.dateISO) ?? { ns: 0, gp: 0, struk: 0 };
        cur.ns += ns;
        cur.gp += r.grossProfitActual ?? 0;
        cur.struk += r.stdActual ?? 0;
        byDate.set(r.dateISO, cur);
      });

      const txList = deduplicateTransactions(transactions);
      const txByDate = new Map<string, { ns: number; gp: number; struk: number }>();
      txList.forEach((tx) => {
        if (tx.status === 'Retur' || !ids.has(tx.branchId)) return;
        let txNs = 0;
        let txGp = 0;
        tx.items.forEach((it) => {
          const { ns, gp } = resolveLineNsAndGp(it, 0, false, tx.dateISO);
          txNs += ns;
          txGp += gp;
        });
        if (txNs <= 0) txNs = resolveTransactionNetSalesDpp(tx);
        const cur = txByDate.get(tx.dateISO) ?? { ns: 0, gp: 0, struk: 0 };
        cur.ns += txNs;
        cur.gp += txGp;
        cur.struk += 1;
        txByDate.set(tx.dateISO, cur);
      });

      txByDate.forEach((txVal, dateISO) => {
        const cur = byDate.get(dateISO);
        if (!cur) {
          byDate.set(dateISO, txVal);
        } else {
          if (cur.gp <= 0 && txVal.gp > 0) cur.gp = txVal.gp;
          if (cur.struk <= 0 && txVal.struk > 0) cur.struk = txVal.struk;
        }
      });

      return byDate;
    };

    const scopedMap = buildByIds(scopeIds);
    const fallbackMap = branchScope === 'all' ? scopedMap : buildByIds(allIds);
    return { scopedMap, fallbackMap };
  }, [scopedBranches, retailBranches, dailyPerfRecords, transactions, branchScope]);

  // Compute live baseline rows from Annual Target + LY Daily Contribution (used when not yet generated or as reference)
  const buildGeneratedRows = useMemo(() => {
    const rawDays: Array<{
      dateISO: string;
      lyDateISO: string;
      histNs: number;
      histGp: number;
      histStruk: number;
      weightNs: number;
      weightGp: number;
      weightStruk: number;
    }> = [];

    let sumScopeHistNs = 0;
    for (let d = 1; d <= daysInMonth; d++) {
      const dISO = `${periodKey}-${String(d).padStart(2, '0')}`;
      const lyDateISO = resolveMappedLyDate(dISO, hijriCalendarMap, calendarMode);
      const rec = lyDailyMetricsMap.scopedMap.get(lyDateISO);
      sumScopeHistNs += rec?.ns ?? 0;
    }

    const useFallbackCurve = sumScopeHistNs <= 0;
    let totalWeightNs = 0;
    let totalWeightGp = 0;
    let totalWeightStruk = 0;

    for (let d = 1; d <= daysInMonth; d++) {
      const dISO = `${periodKey}-${String(d).padStart(2, '0')}`;
      const lyDateISO = resolveMappedLyDate(dISO, hijriCalendarMap, calendarMode);
      const masehiLyDateISO = resolveMappedLyDate(dISO, hijriCalendarMap, 'masehi');
      const ownRec = lyDailyMetricsMap.scopedMap.get(lyDateISO);
      const primaryCurveRec = useFallbackCurve
        ? lyDailyMetricsMap.fallbackMap.get(lyDateISO)
        : ownRec;
      // If Hijri-shifted LY date falls outside available history (e.g. Jan 2026), fallback to same-month Masehi LY date
      const curveRec =
        primaryCurveRec && primaryCurveRec.ns > 0
          ? primaryCurveRec
          : (useFallbackCurve
              ? lyDailyMetricsMap.fallbackMap.get(masehiLyDateISO)
              : lyDailyMetricsMap.scopedMap.get(masehiLyDateISO)) ?? primaryCurveRec;

      const histNs = Math.round(ownRec?.ns ?? 0);
      const histGp = Math.round(ownRec?.gp ?? 0);
      const histStruk = Math.round(ownRec?.struk ?? 0);

      const wNs = Math.max(0, curveRec?.ns ?? 0);
      const wGp = Math.max(0, curveRec?.gp ?? 0);
      const wStruk = Math.max(0, curveRec?.struk ?? 0);

      totalWeightNs += wNs;
      totalWeightGp += wGp;
      totalWeightStruk += wStruk;

      rawDays.push({
        dateISO: dISO,
        lyDateISO,
        histNs,
        histGp,
        histStruk,
        weightNs: wNs,
        weightGp: wGp,
        weightStruk: wStruk,
      });
    }

    // Ensure every day in the 1-month table receives a positive weight even if a subset of days lacks LY data
    const posDays = rawDays.filter((r) => r.weightNs > 0);
    if (posDays.length > 0 && posDays.length < rawDays.length) {
      const avgNsW = totalWeightNs / posDays.length;
      const avgGpW = totalWeightGp > 0 ? totalWeightGp / posDays.length : avgNsW;
      const avgStrukW = totalWeightStruk > 0 ? totalWeightStruk / posDays.length : avgNsW;
      rawDays.forEach((r) => {
        if (r.weightNs <= 0) {
          r.weightNs = avgNsW;
          r.weightGp = avgGpW;
          r.weightStruk = avgStrukW;
          totalWeightNs += avgNsW;
          totalWeightGp += avgGpW;
          totalWeightStruk += avgStrukW;
        }
      });
    }

    const uniform = 1 / Math.max(1, daysInMonth);
    const rows: DailyTargetDayRow[] = rawDays.map((r) => {
      const contribNs = totalWeightNs > 0 ? r.weightNs / totalWeightNs : uniform;
      const contribGp = totalWeightGp > 0 ? r.weightGp / totalWeightGp : contribNs;
      const contribStruk = totalWeightStruk > 0 ? r.weightStruk / totalWeightStruk : contribNs;

      return {
        dateISO: r.dateISO,
        lyDateISO: r.lyDateISO,
        lyContribPct: contribNs * 100,
        targetNs: Math.round(annualMonthBudget.ns * contribNs),
        targetGp: Math.round(annualMonthBudget.gp * contribGp),
        targetStruk: Math.round(annualMonthBudget.struk * contribStruk),
        histNs: r.histNs,
        histGp: r.histGp,
        histStruk: r.histStruk,
      };
    });

    // Reconcile rounding difference onto the largest day so sum matches Master Target exactly
    if (rows.length > 0) {
      let peakIdx = 0;
      for (let i = 1; i < rows.length; i++) {
        if (rows[i].targetNs > rows[peakIdx].targetNs) peakIdx = i;
      }
      const sumNs = rows.reduce((s, x) => s + x.targetNs, 0);
      const sumGp = rows.reduce((s, x) => s + x.targetGp, 0);
      const sumStruk = rows.reduce((s, x) => s + x.targetStruk, 0);
      rows[peakIdx].targetNs += Math.round(annualMonthBudget.ns - sumNs);
      rows[peakIdx].targetGp += Math.round(annualMonthBudget.gp - sumGp);
      rows[peakIdx].targetStruk += Math.round(annualMonthBudget.struk - sumStruk);
    }

    return rows;
  }, [daysInMonth, periodKey, hijriCalendarMap, calendarMode, lyDailyMetricsMap, annualMonthBudget]);

  const savedBucket = dailyStore[bucketKey];
  const activeRows = savedBucket?.rows ?? buildGeneratedRows;
  const activeStoreCount = savedBucket?.storeCount || annualMonthBudget.storeCount || 1;

  const totals = useMemo(() => {
    let targetNs = 0;
    let targetGp = 0;
    let targetStruk = 0;
    let histNs = 0;
    let histGp = 0;
    let histStruk = 0;

    for (const r of activeRows) {
      targetNs += r.targetNs;
      targetGp += r.targetGp;
      targetStruk += r.targetStruk;
      histNs += r.histNs;
      histGp += r.histGp;
      histStruk += r.histStruk;
    }

    const days = Math.max(1, activeRows.length);
    const sc = Math.max(1, activeStoreCount);

    return {
      targetNs,
      targetGp,
      targetGmPct: targetNs > 0 ? (targetGp / targetNs) * 100 : 0,
      targetStruk,
      avgTargetSpd: targetNs / days / sc,
      avgTargetStd: targetStruk / days / sc,
      targetApc: targetStruk > 0 ? targetNs / targetStruk : 0,
      histNs,
      histGp,
      histGmPct: histNs > 0 ? (histGp / histNs) * 100 : 0,
      histStruk,
      avgHistSpd: histNs / days / sc,
      avgHistStd: histStruk / days / sc,
      histApc: histStruk > 0 ? histNs / histStruk : 0,
    };
  }, [activeRows, activeStoreCount]);

  const handleGenerateTarget = async () => {
    const bucket: DailyTargetBucket = {
      key: bucketKey,
      channel,
      periodKey,
      branchScope,
      calendarMode,
      storeCount: annualMonthBudget.storeCount,
      generatedAtISO: new Date().toISOString(),
      rows: buildGeneratedRows,
    };
    const nextStore = { ...dailyStore, [bucketKey]: bucket };
    setDailyStore(nextStore);
    await saveDailyTargetStore(nextStore);
    pushToast(
      `Target Bulanan ${MONTH_SHORT_EN[selectedMonth - 1]} ${selectedYear} berhasil di-generate dari Target Tahunan (${formatIDR(annualMonthBudget.ns)}).`,
      'success'
    );
  };

  const handleInlineEditDay = (
    dateISO: string,
    patch: Partial<Pick<DailyTargetDayRow, 'targetNs' | 'targetGp' | 'targetStruk'>>
  ) => {
    const baseRows = savedBucket?.rows ?? buildGeneratedRows;
    const nextRows = baseRows.map((r) => (r.dateISO === dateISO ? { ...r, ...patch } : r));
    const bucket: DailyTargetBucket = {
      key: bucketKey,
      channel,
      periodKey,
      branchScope,
      calendarMode,
      storeCount: activeStoreCount,
      generatedAtISO: savedBucket?.generatedAtISO ?? new Date().toISOString(),
      rows: nextRows,
    };
    const nextStore = { ...dailyStore, [bucketKey]: bucket };
    setDailyStore(nextStore);
    void saveDailyTargetStore(nextStore);
  };

  const handlePostingTarget = async () => {
    if (isPosting) return;
    setIsPosting(true);
    try {
      const nowISO = new Date().toISOString();
      const bucket: DailyTargetBucket = {
        key: bucketKey,
        channel,
        periodKey,
        branchScope,
        calendarMode,
        storeCount: activeStoreCount,
        generatedAtISO: savedBucket?.generatedAtISO ?? nowISO,
        postedAtISO: nowISO,
        rows: activeRows,
      };
      const nextDailyStore = { ...dailyStore, [bucketKey]: bucket };
      setDailyStore(nextDailyStore);
      await saveDailyTargetStore(nextDailyStore);

      // Sync summed monthly Target NS, GP, STRUK into Master Target (Target Tahunan)
      const nextMaster: MasterTargetStoreData = {
        version: 1,
        years: { ...storeData.years },
      };
      const yearKey = String(selectedYear);
      const prevYd = nextMaster.years[yearKey] ?? createEmptyYearData();
      const nextYd = {
        ...prevYd,
        branches: { ...prevYd.branches },
        updatedAtISO: nowISO,
      };

      if (scopedBranches.length === 1) {
        const bId = scopedBranches[0].id;
        nextYd.branches[bId] = { ...(nextYd.branches[bId] ?? {}) };
        const existing = nextYd.branches[bId][monthCode];
        nextYd.branches[bId][monthCode] = {
          storeCount: existing?.storeCount ?? 1,
          hk: existing?.hk ?? daysInMonth,
          struk: Math.round(totals.targetStruk),
          ns: Math.round(totals.targetNs),
          gp: Math.round(totals.targetGp),
        };
      } else {
        // Distribute across scoped branches proportionally to existing monthly target
        const curNsList = scopedBranches.map((b) =>
          Math.max(0, nextYd.branches[b.id]?.[monthCode]?.ns ?? 0)
        );
        const curNsSum = curNsList.reduce((s, v) => s + v, 0);
        scopedBranches.forEach((b, idx) => {
          const w = curNsSum > 0 ? curNsList[idx] / curNsSum : 1 / Math.max(1, scopedBranches.length);
          nextYd.branches[b.id] = { ...(nextYd.branches[b.id] ?? {}) };
          const existing = nextYd.branches[b.id][monthCode];
          nextYd.branches[b.id][monthCode] = {
            storeCount: existing?.storeCount ?? 1,
            hk: existing?.hk ?? daysInMonth,
            struk: Math.round(totals.targetStruk * w),
            ns: Math.round(totals.targetNs * w),
            gp: Math.round(totals.targetGp * w),
          };
        });
      }

      nextMaster.years[yearKey] = nextYd;
      onUpdateStoreData(nextMaster);
      await writeMasterTargetStore(nextMaster, channel);
      window.dispatchEvent(new CustomEvent(MASTER_TARGET_UPDATED_EVENT, { detail: { channel } }));
      window.dispatchEvent(new CustomEvent('mdmkt:cross-module-sync'));
      window.dispatchEvent(new CustomEvent('mdmkt:remote-sync'));

      pushToast(
        `Daily Target ${MONTH_SHORT_EN[selectedMonth - 1]} ${selectedYear} berhasil diposting & disinkronkan ke seluruh Report.`,
        'success'
      );
    } finally {
      setIsPosting(false);
    }
  };

  const handleExportExcel = () => {
    const sc = Math.max(1, activeStoreCount);
    const exportRows = activeRows.map((r) => {
      const targetGm = r.targetNs > 0 ? (r.targetGp / r.targetNs) * 100 : 0;
      const histGm = r.histNs > 0 ? (r.histGp / r.histNs) * 100 : 0;
      if (viewMode === 'monthly') {
        return {
          Tanggal: r.dateISO,
          'Tgl Pembanding LY': r.lyDateISO,
          'Kontrib. LY (%)': Number(r.lyContribPct.toFixed(2)),
          'Target NS': Math.round(r.targetNs),
          'Target GP': Math.round(r.targetGp),
          'Target GM%': Number(targetGm.toFixed(2)),
          'Hist. NS': Math.round(r.histNs),
          'Hist. GP': Math.round(r.histGp),
          'Hist. GM%': Number(histGm.toFixed(2)),
        };
      }
      const targetSpd = r.targetNs / sc;
      const targetStd = r.targetStruk / sc;
      const targetApc = r.targetStruk > 0 ? r.targetNs / r.targetStruk : 0;
      const histSpd = r.histNs / sc;
      const histStd = r.histStruk / sc;
      const histApc = r.histStruk > 0 ? r.histNs / r.histStruk : 0;
      return {
        Tanggal: r.dateISO,
        'Tgl Pembanding LY': r.lyDateISO,
        'Kontrib. LY (%)': Number(r.lyContribPct.toFixed(2)),
        'Target SPD': Math.round(targetSpd),
        'Target STD': Number(targetStd.toFixed(1)),
        'Target APC': Math.round(targetApc),
        'Target GM%': Number(targetGm.toFixed(2)),
        'Hist. SPD': Math.round(histSpd),
        'Hist. STD': Number(histStd.toFixed(1)),
        'Hist. APC': Math.round(histApc),
        'Hist. GM%': Number(histGm.toFixed(2)),
      };
    });
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, viewMode === 'monthly' ? 'Monthly_Target' : 'Daily_Target');
    XLSX.writeFile(wb, `Daily_Target_${channel}_${periodKey}_${viewMode}.xlsx`);
  };

  const shiftMonth = (delta: number) => {
    const dt = new Date(selectedYear, selectedMonth - 1 + delta, 1);
    setSelectedYear(dt.getFullYear());
    setSelectedMonth(dt.getMonth() + 1);
  };

  const yearOptions = useMemo(() => {
    const years = new Set<number>([2024, 2025, 2026, 2027, selectedYear]);
    return Array.from(years).sort((a, b) => a - b);
  }, [selectedYear]);

  return (
    <div className="space-y-4">
      {/* Control Bar: Periode Bulanan, Store, Kalender LY, Mode Monthly/Daily, Generate & Posting */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="inline-flex items-center gap-1 px-2 py-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            <Calendar className="w-3.5 h-3.5 ml-1 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
            <span className="font-bold text-[#7A6A22] dark:text-slate-400 mr-0.5">Periode:</span>
            <button
              type="button"
              onClick={() => shiftMonth(-1)}
              className="p-1 rounded-lg hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
              title="Bulan sebelumnya"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(Number(e.target.value))}
              className="bg-transparent font-bold text-[#5C4E0E] dark:text-white outline-none cursor-pointer px-1 py-0.5"
              aria-label="Pilih Bulan"
            >
              {MONTH_NAMES_ID.map((label, idx) => (
                <option key={label} value={idx + 1} className="bg-white dark:bg-slate-900">
                  {label}
                </option>
              ))}
            </select>
            <select
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
              className="bg-transparent font-bold text-[#5C4E0E] dark:text-white outline-none cursor-pointer px-1 py-0.5"
              aria-label="Pilih Tahun"
            >
              {yearOptions.map((yr) => (
                <option key={yr} value={yr} className="bg-white dark:bg-slate-900">
                  {yr}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => shiftMonth(1)}
              className="p-1 rounded-lg hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
              title="Bulan berikutnya"
            >
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>

          <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
            <select
              value={branchScope}
              onChange={(e) => setBranchScope(e.target.value)}
              className="bg-transparent font-semibold text-[#5C4E0E] dark:text-white outline-none cursor-pointer"
            >
              <option value="all" className="bg-white dark:bg-slate-900">
                {isMarketplace ? 'All Platform' : 'All Store'}
              </option>
              {!isMarketplace && (
                <>
                  <option value="same" className="bg-white dark:bg-slate-900">Same Store</option>
                  <option value="new" className="bg-white dark:bg-slate-900">New Store</option>
                </>
              )}
              {retailBranches.map((b) => (
                <option key={b.id} value={b.id} className="bg-white dark:bg-slate-900">
                  {b.name}
                </option>
              ))}
            </select>
          </div>

          <div className="inline-flex p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            {(['masehi', 'hijriyah'] as CalendarComparisonMode[]).map((cm) => (
              <button
                key={cm}
                type="button"
                onClick={() => setCalendarMode(cm)}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors cursor-pointer ${
                  calendarMode === cm
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {cm === 'masehi' ? 'LY Masehi' : 'LY Hijriyah'}
              </button>
            ))}
          </div>

          <div className="inline-flex p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            {(
              [
                { id: 'monthly', label: 'Monthly' },
                { id: 'daily', label: 'Daily' },
              ] as Array<{ id: DailyTargetViewMode; label: string }>
            ).map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setViewMode(m.id)}
                className={`px-3 py-1 rounded-lg font-bold transition-colors cursor-pointer ${
                  viewMode === m.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {m.label}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 ml-auto">
          <button
            type="button"
            onClick={() => void handleGenerateTarget()}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-[#F9A602] hover:bg-amber-500 text-slate-950 text-xs font-bold shadow-xs transition-colors cursor-pointer"
          >
            <Zap className="w-3.5 h-3.5" />
            Generate Target
          </button>

          <button
            type="button"
            onClick={() => void handlePostingTarget()}
            disabled={isPosting}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white text-xs font-bold shadow-xs transition-colors cursor-pointer"
          >
            <Send className="w-3.5 h-3.5" />
            {isPosting ? 'Memposting...' : 'Posting Target'}
          </button>

          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            Export
          </button>
        </div>
      </div>

      {/* KPI Summary Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3">
        {[
          {
            label: 'Target NS (Master Tahunan)',
            value: formatIDR(totals.targetNs),
            sub: `Hist. LY: ${formatIDR(totals.histNs)}`,
          },
          {
            label: 'Target GP',
            value: formatIDR(totals.targetGp),
            sub: `Hist. GP: ${formatIDR(totals.histGp)}`,
          },
          {
            label: 'Target GM%',
            value: fmtPct(totals.targetGmPct),
            sub: `Hist. GM%: ${fmtPct(totals.histGmPct)}`,
          },
          {
            label: `Avg Target SPD / STD / APC (${activeStoreCount} toko)`,
            value: `${formatIDR(Math.round(totals.avgTargetSpd))} · ${fmtNum(totals.avgTargetStd, 1)}`,
            sub: `APC: ${formatIDR(Math.round(totals.targetApc))} (Hist: ${formatIDR(Math.round(totals.histApc))})`,
          },
        ].map((k) => (
          <div
            key={k.label}
            className="bg-white dark:bg-[#151C2C] rounded-xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 shadow-2xs"
          >
            <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
              {k.label}
            </div>
            <div className="mt-1 text-base font-bold font-mono-num text-[#3B2314] dark:text-white truncate">
              {k.value}
            </div>
            <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate mt-0.5">
              {k.sub}
            </div>
          </div>
        ))}
      </div>

      {/* Status Badge Bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-[#7A6A22] dark:text-slate-400 px-1">
        <div className="inline-flex items-center gap-2">
          <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
          <span>
            {savedBucket
              ? `Data tersimpan (${new Date(savedBucket.generatedAtISO).toLocaleString('id-ID')})`
              : 'Preview otomatis dari Master Target Tahunan × Kontribusi Harian LY'}
          </span>
          {savedBucket?.postedAtISO && (
            <span className="px-2 py-0.5 rounded-full bg-emerald-50 dark:bg-emerald-950/60 border border-emerald-200 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300 font-bold">
              POSTED
            </span>
          )}
        </div>
        <span>Klik nilai Target untuk penyesuaian manual per tanggal</span>
      </div>

      {/* Daily / Monthly Table */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
        <div className="overflow-auto max-h-[60vh]">
          <table className="w-full border-separate border-spacing-0 text-xs">
            <thead>
              {viewMode === 'monthly' ? (
                <tr className="bg-[#DDD5B8] dark:bg-[#1b2434] text-[#3B2314] dark:text-white font-bold">
                  <th className="sticky top-0 left-0 z-30 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-left whitespace-nowrap">
                    Tanggal
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-left whitespace-nowrap">
                    Tgl LY ({calendarMode === 'hijriyah' ? 'Hijri' : 'Masehi'})
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Kontrib. LY
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Target NS
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Target GP
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Target GM%
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Hist. NS
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Hist. GP
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Hist. GM%
                  </th>
                </tr>
              ) : (
                <tr className="bg-[#DDD5B8] dark:bg-[#1b2434] text-[#3B2314] dark:text-white font-bold">
                  <th className="sticky top-0 left-0 z-30 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-left whitespace-nowrap">
                    Tanggal
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-left whitespace-nowrap">
                    Tgl LY ({calendarMode === 'hijriyah' ? 'Hijri' : 'Masehi'})
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Kontrib. LY
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Target SPD
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Target STD
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Target APC
                  </th>
                  <th className="sticky top-0 z-20 bg-amber-100/80 dark:bg-amber-950/50 border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Target GM%
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Hist. SPD
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Hist. STD
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-r border-[#C9BE98] dark:border-slate-700/70 px-3 py-2.5 text-right whitespace-nowrap">
                    Hist. APC
                  </th>
                  <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-[#1b2434] border-b border-[#C9BE98] dark:border-slate-700/70 px-2.5 py-2.5 text-right whitespace-nowrap">
                    Hist. GM%
                  </th>
                </tr>
              )}
            </thead>

            <tbody className="divide-y divide-[#EFE8D5] dark:divide-slate-800 font-mono-num">
              {activeRows.map((r) => {
                const dayName =
                  SHORT_DAYS_ID[new Date(`${r.dateISO}T00:00:00Z`).getUTCDay()] ?? '';
                const sc = Math.max(1, activeStoreCount);
                const targetGm = r.targetNs > 0 ? (r.targetGp / r.targetNs) * 100 : 0;
                const histGm = r.histNs > 0 ? (r.histGp / r.histNs) * 100 : 0;

                const targetSpd = r.targetNs / sc;
                const targetStd = r.targetStruk / sc;
                const targetApc = r.targetStruk > 0 ? r.targetNs / r.targetStruk : 0;

                const histSpd = r.histNs / sc;
                const histStd = r.histStruk / sc;
                const histApc = r.histStruk > 0 ? r.histNs / r.histStruk : 0;

                return (
                  <tr
                    key={r.dateISO}
                    className="hover:bg-[#FDF9EE] dark:hover:bg-slate-800/60 transition-colors"
                  >
                    <td className="sticky left-0 z-10 bg-white dark:bg-[#151C2C] border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 font-semibold text-[#3B2314] dark:text-slate-100 whitespace-nowrap">
                      {r.dateISO}{' '}
                      <span className="text-[10px] font-normal text-[#7A6A22] dark:text-slate-400 ml-1">
                        ({dayName})
                      </span>
                    </td>
                    <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                      {r.lyDateISO}
                    </td>
                    <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right text-amber-700 dark:text-amber-400 font-semibold whitespace-nowrap">
                      {fmtPct(r.lyContribPct)}
                    </td>

                    {viewMode === 'monthly' ? (
                      <>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2 py-1 text-right bg-amber-50/25 dark:bg-amber-950/10">
                          <input
                            type="text"
                            inputMode="numeric"
                            value={Math.round(r.targetNs).toLocaleString('id-ID')}
                            onChange={(e) => {
                              const val = Number(e.target.value.replace(/[^\d]/g, '')) || 0;
                              handleInlineEditDay(r.dateISO, { targetNs: val });
                            }}
                            className="w-28 px-2 py-0.5 rounded bg-transparent hover:bg-white dark:hover:bg-slate-900 border border-transparent focus:border-[#F59E0B] text-right font-bold text-[#3B2314] dark:text-white outline-none"
                          />
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2 py-1 text-right bg-amber-50/25 dark:bg-amber-950/10">
                          <input
                            type="text"
                            inputMode="numeric"
                            value={Math.round(r.targetGp).toLocaleString('id-ID')}
                            onChange={(e) => {
                              const val = Number(e.target.value.replace(/[^\d]/g, '')) || 0;
                              handleInlineEditDay(r.dateISO, { targetGp: val });
                            }}
                            className="w-28 px-2 py-0.5 rounded bg-transparent hover:bg-white dark:hover:bg-slate-900 border border-transparent focus:border-[#F59E0B] text-right font-semibold text-emerald-700 dark:text-emerald-400 outline-none"
                          />
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right font-bold text-amber-700 dark:text-amber-300 bg-amber-50/25 dark:bg-amber-950/10 whitespace-nowrap">
                          {fmtPct(targetGm)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 text-right text-slate-700 dark:text-slate-300 whitespace-nowrap">
                          {fmtMoney(r.histNs, displayUnit)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 text-right text-slate-700 dark:text-slate-300 whitespace-nowrap">
                          {fmtMoney(r.histGp, displayUnit)}
                        </td>
                        <td className="border-b border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right text-slate-600 dark:text-slate-400 whitespace-nowrap">
                          {fmtPct(histGm)}
                        </td>
                      </>
                    ) : (
                      <>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2 py-1 text-right bg-amber-50/25 dark:bg-amber-950/10">
                          <input
                            type="text"
                            inputMode="numeric"
                            value={Math.round(targetSpd).toLocaleString('id-ID')}
                            onChange={(e) => {
                              const spdVal = Number(e.target.value.replace(/[^\d]/g, '')) || 0;
                              handleInlineEditDay(r.dateISO, { targetNs: Math.round(spdVal * sc) });
                            }}
                            className="w-28 px-2 py-0.5 rounded bg-transparent hover:bg-white dark:hover:bg-slate-900 border border-transparent focus:border-[#F59E0B] text-right font-bold text-[#3B2314] dark:text-white outline-none"
                          />
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2 py-1 text-right bg-amber-50/25 dark:bg-amber-950/10">
                          <input
                            type="text"
                            inputMode="numeric"
                            value={Math.round(targetStd).toLocaleString('id-ID')}
                            onChange={(e) => {
                              const stdVal = Number(e.target.value.replace(/[^\d]/g, '')) || 0;
                              handleInlineEditDay(r.dateISO, { targetStruk: Math.round(stdVal * sc) });
                            }}
                            className="w-20 px-2 py-0.5 rounded bg-transparent hover:bg-white dark:hover:bg-slate-900 border border-transparent focus:border-[#F59E0B] text-right font-semibold text-indigo-700 dark:text-indigo-300 outline-none"
                          />
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 text-right font-semibold text-[#3B2314] dark:text-slate-100 bg-amber-50/25 dark:bg-amber-950/10 whitespace-nowrap">
                          {fmtMoney(targetApc, displayUnit, true)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right font-bold text-amber-700 dark:text-amber-300 bg-amber-50/25 dark:bg-amber-950/10 whitespace-nowrap">
                          {fmtPct(targetGm)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 text-right text-slate-700 dark:text-slate-300 whitespace-nowrap">
                          {fmtMoney(histSpd, displayUnit, true)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right text-slate-700 dark:text-slate-300 whitespace-nowrap">
                          {fmtNum(histStd, 1)}
                        </td>
                        <td className="border-b border-r border-[#EFE8D5] dark:border-slate-800 px-3 py-1.5 text-right text-slate-700 dark:text-slate-300 whitespace-nowrap">
                          {fmtMoney(histApc, displayUnit, true)}
                        </td>
                        <td className="border-b border-[#EFE8D5] dark:border-slate-800 px-2.5 py-1.5 text-right text-slate-600 dark:text-slate-400 whitespace-nowrap">
                          {fmtPct(histGm)}
                        </td>
                      </>
                    )}
                  </tr>
                );
              })}
            </tbody>

            <tfoot className="sticky bottom-0 z-20 font-mono-num">
              <tr className="bg-[#FAF5E4] dark:bg-slate-800 font-bold text-[#3B2314] dark:text-white">
                <td className="sticky left-0 z-30 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 whitespace-nowrap">
                  {viewMode === 'monthly' ? 'TOTAL' : 'RATA-RATA / AVG'}
                </td>
                <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 whitespace-nowrap">
                  {activeRows.length} hari
                </td>
                <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right text-amber-700 dark:text-amber-400 whitespace-nowrap">
                  100,00%
                </td>

                {viewMode === 'monthly' ? (
                  <>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.targetNs, displayUnit)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                      {fmtMoney(totals.targetGp, displayUnit)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right text-amber-700 dark:text-amber-300 whitespace-nowrap">
                      {fmtPct(totals.targetGmPct)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.histNs, displayUnit)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.histGp, displayUnit)}
                    </td>
                    <td className="border-t-2 border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right whitespace-nowrap">
                      {fmtPct(totals.histGmPct)}
                    </td>
                  </>
                ) : (
                  <>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.avgTargetSpd, displayUnit, true)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right whitespace-nowrap">
                      {fmtNum(totals.avgTargetStd, 1)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.targetApc, displayUnit, true)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right text-amber-700 dark:text-amber-300 whitespace-nowrap">
                      {fmtPct(totals.targetGmPct)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.avgHistSpd, displayUnit, true)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right whitespace-nowrap">
                      {fmtNum(totals.avgHistStd, 1)}
                    </td>
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2.5 text-right whitespace-nowrap">
                      {fmtMoney(totals.histApc, displayUnit, true)}
                    </td>
                    <td className="border-t-2 border-[#C9BE98] dark:border-slate-600 px-2.5 py-2.5 text-right whitespace-nowrap">
                      {fmtPct(totals.histGmPct)}
                    </td>
                  </>
                )}
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );
};
