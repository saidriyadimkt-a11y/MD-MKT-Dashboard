import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ChevronDown,
  ChevronRight,
  Download,
  Eye,
  ShoppingCart,
  Store,
  Target,
  TrendingUp,
  Upload,
  Users,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserImportData } from '../../utils/permissionUtils';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import {
  ReportSlide,
  ReportSlideDeck,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';
import {
  OutletComparisonMetric,
  SpdComparisonItem,
  SpdStdApcComboChart,
} from '../charts/InteractiveCharts';
import {
  exportToCSV,
  formatDateID,
  formatIDR,
} from '../../utils/formatters';
import { getDefaultMtdH1Range, getYesterdayISO } from '../../utils/currentDate';
import { resolveMappedLyDate } from '../../utils/hijriCalendar';
import {
  MARKETPLACE_PLATFORM_BRANCHES,
  MASTER_TARGET_UPDATED_EVENT,
  MONTH_CODES,
  MasterTargetStoreData,
  MonthCode,
  computeBudgetMonthColumn,
  hydrateMasterTargetFromApi,
  readMasterTargetStore,
} from '../../utils/masterTargetStorage';
import {
  MARKETPLACE_CHANNELS,
  MarketplaceCalendarMode,
  MarketplaceChannel,
  MarketplaceChannelFilter,
  MarketplaceDailyRecord,
  MarketplaceHourlyRecord,
  MarketplaceSalesDataset,
  formatMarketplaceChannelLabel,
  hydrateMarketplaceSalesDatasetFromApi,
  MARKETPLACE_SALES_UPDATED_EVENT,
  normalizeMarketplaceChannel,
  parseShopeeExportSheets,
  parseTokopediaTikTokSheets,
  readMarketplaceSalesDataset,
  upsertMarketplaceImport,
  writeMarketplaceSalesDataset,
} from '../../utils/marketplaceSalesEngine';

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
];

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

interface MarketplaceDailySalesViewProps {
  embedded?: boolean;
}

interface MetricBlock {
  spd: number;
  tcd: number;
  std: number;
  apc: number;
  totalSales: number;
  totalVisitors: number;
  totalBuyers: number;
  dayCount: number;
}

function addDaysISO(dateISO: string, deltaDays: number): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, (m || 1) - 1, (d || 1) + deltaDays));
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(
    dt.getUTCDate()
  ).padStart(2, '0')}`;
}

function shiftMonthISO(dateISO: string, deltaMonths: number): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  const targetMonthIdx = (m || 1) - 1 + deltaMonths;
  const targetYear = y + Math.floor(targetMonthIdx / 12);
  const normMonth = ((targetMonthIdx % 12) + 12) % 12;
  const maxDay = new Date(Date.UTC(targetYear, normMonth + 1, 0)).getUTCDate();
  const clampedDay = Math.min(d || 1, maxDay);
  return `${targetYear}-${String(normMonth + 1).padStart(2, '0')}-${String(clampedDay).padStart(2, '0')}`;
}

function formatPeriodHeaderLabel(startISO: string, endISO: string): string {
  if (!startISO || !endISO) return '-';
  const [sy, sm] = startISO.split('-').map(Number);
  const [ey, em] = endISO.split('-').map(Number);
  const sLabel = `${SHORT_MONTH_3[(sm || 1) - 1] ?? ''} '${String(sy).slice(-2)}`;
  const eLabel = `${SHORT_MONTH_3[(em || 1) - 1] ?? ''} '${String(ey).slice(-2)}`;
  return sLabel === eLabel ? sLabel : `${sLabel}–${eLabel}`;
}

function calcPctGrowth(act: number, prev: number): number | null {
  if (!Number.isFinite(prev) || prev <= 0) return null;
  return ((act - prev) / prev) * 100;
}

function calcPctAchv(act: number, target: number): number | null {
  if (!Number.isFinite(target) || target <= 0) return null;
  return (act / target) * 100;
}

function renderGrowth(pct: number | null) {
  if (pct === null || !Number.isFinite(pct)) {
    return <span className="text-slate-400">-</span>;
  }
  const positive = pct >= 0;
  return (
    <span
      className={`font-semibold ${
        positive ? 'text-emerald-600 dark:text-emerald-400' : 'text-rose-600 dark:text-rose-400'
      }`}
    >
      {positive ? '+' : ''}
      {pct.toFixed(1).replace('.', ',')}%
    </span>
  );
}

function achvColor(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return 'text-slate-400';
  if (val >= 100) return 'text-emerald-600 dark:text-emerald-400 font-semibold';
  if (val >= 85) return 'text-amber-600 dark:text-amber-400 font-semibold';
  return 'text-rose-600 dark:text-rose-400 font-semibold';
}

function getRecordSpdAmount(r: MarketplaceDailyRecord): number {
  return r.readySales && r.readySales > 0 ? r.readySales : r.netSales;
}

function getRecordStdCount(r: MarketplaceDailyRecord): number {
  if (r.buyers > 0) return r.buyers;
  if (r.readyOrders && r.readyOrders > 0) return r.readyOrders;
  return r.paidOrders;
}

function getRecordApcAmount(r: MarketplaceDailyRecord): number {
  if (r.apcOverride && r.apcOverride > 0) return r.apcOverride;
  const std = getRecordStdCount(r);
  const spd = getRecordSpdAmount(r);
  return std > 0 ? Math.round(spd / std) : 0;
}

function aggregateMetrics(rows: MarketplaceDailyRecord[]): MetricBlock {
  if (rows.length === 0) {
    return {
      spd: 0,
      tcd: 0,
      std: 0,
      apc: 0,
      totalSales: 0,
      totalVisitors: 0,
      totalBuyers: 0,
      dayCount: 0,
    };
  }
  const distinctDays = new Set<string>();
  let totalSales = 0;
  let totalVisitors = 0;
  let totalBuyers = 0;
  let weightedApcNum = 0;
  let weightedApcDen = 0;

  for (const r of rows) {
    distinctDays.add(r.dateISO);
    const spdVal = getRecordSpdAmount(r);
    const stdVal = getRecordStdCount(r);
    totalSales += spdVal;
    totalVisitors += r.visitors || 0;
    totalBuyers += stdVal;
    if (r.apcOverride && r.apcOverride > 0 && stdVal > 0) {
      weightedApcNum += r.apcOverride * stdVal;
      weightedApcDen += stdVal;
    } else if (stdVal > 0) {
      weightedApcNum += spdVal;
      weightedApcDen += stdVal;
    }
  }

  const dayCount = Math.max(1, distinctDays.size);
  const spd = totalSales / dayCount;
  const tcd = totalVisitors / dayCount;
  const std = totalBuyers / dayCount;
  const apc = weightedApcDen > 0 ? Math.round(weightedApcNum / weightedApcDen) : 0;

  return {
    spd,
    tcd,
    std,
    apc,
    totalSales,
    totalVisitors,
    totalBuyers,
    dayCount: distinctDays.size,
  };
}

export const MarketplaceDailySalesView: React.FC<MarketplaceDailySalesViewProps> = ({
  embedded = false,
}) => {
  const { pushToast, currentUser, hijriCalendarMap } = useRetailStore();
  const canEdit = canUserImportData(currentUser?.permissions);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [dataset, setDataset] = useState<MarketplaceSalesDataset>(() =>
    readMarketplaceSalesDataset()
  );
  const [targetStore, setTargetStore] = useState<MasterTargetStoreData>(() =>
    readMasterTargetStore('marketplace')
  );

  // Hydrate latest data from API & keep synced across devices
  useEffect(() => {
    let active = true;
    const syncLatest = () => {
      void hydrateMarketplaceSalesDatasetFromApi().then((loaded) => {
        if (active && loaded) setDataset(loaded);
      });
      void hydrateMasterTargetFromApi('marketplace').then(() => {
        if (active) setTargetStore(readMasterTargetStore('marketplace'));
      });
    };
    syncLatest();
    const onTargetUpdate = () => {
      if (active) setTargetStore(readMasterTargetStore('marketplace'));
    };
    const onSalesUpdate = () => {
      if (active) setDataset(readMarketplaceSalesDataset());
    };
    const onFocusOrVisible = () => {
      if (document.visibilityState === 'visible') syncLatest();
    };
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, onTargetUpdate);
    window.addEventListener(MARKETPLACE_SALES_UPDATED_EVENT, onSalesUpdate);
    window.addEventListener('mdmkt:global-refresh', syncLatest);
    window.addEventListener('mdmkt:remote-sync', onSalesUpdate);
    window.addEventListener('focus', onFocusOrVisible);
    document.addEventListener('visibilitychange', onFocusOrVisible);
    const poll = window.setInterval(onFocusOrVisible, 30000);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, onTargetUpdate);
      window.removeEventListener(MARKETPLACE_SALES_UPDATED_EVENT, onSalesUpdate);
      window.removeEventListener('mdmkt:global-refresh', syncLatest);
      window.removeEventListener('mdmkt:remote-sync', onSalesUpdate);
      window.removeEventListener('focus', onFocusOrVisible);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
      window.clearInterval(poll);
    };
  }, []);

  // Derive date bounds from dataset
  const dateBounds = useMemo(() => {
    const dates = dataset.dailyRecords.map((r) => r.dateISO).filter(Boolean).sort();
    if (dates.length === 0) {
      const today = new Date().toISOString().slice(0, 10);
      return { min: today, max: today };
    }
    return { min: dates[0], max: dates[dates.length - 1] };
  }, [dataset.dailyRecords]);

  // Filter states
  const [selectedChannel, setSelectedChannel] = useState<MarketplaceChannelFilter>('all');
  const [channelMenuOpen, setChannelMenuOpen] = useState(false);
  const channelMenuRef = useRef<HTMLDivElement | null>(null);

  const [startDate, setStartDate] = useState<string>(() => {
    const yesterdayISO = getYesterdayISO();
    const dates = dataset.dailyRecords.map((r) => r.dateISO).filter(Boolean).sort();
    let maxD = dates[dates.length - 1] || yesterdayISO;
    if (maxD > yesterdayISO && maxD.slice(0, 7) === yesterdayISO.slice(0, 7)) {
      maxD = yesterdayISO;
    }
    const monthStart = `${maxD.slice(0, 7)}-01`;
    return monthStart < (dates[0] || monthStart) ? dates[0] || monthStart : monthStart;
  });
  const [endDate, setEndDate] = useState<string>(() => {
    const yesterdayISO = getYesterdayISO();
    const dates = dataset.dailyRecords.map((r) => r.dateISO).filter(Boolean).sort();
    let maxD = dates[dates.length - 1] || getDefaultMtdH1Range().endISO;
    if (maxD > yesterdayISO && maxD.slice(0, 7) === yesterdayISO.slice(0, 7)) {
      maxD = yesterdayISO;
    }
    return maxD;
  });
  const [calendarMode, setCalendarMode] = useState<MarketplaceCalendarMode>('masehi');

  // UI states
  const [chartMetric, setChartMetric] = useState<OutletComparisonMetric>('spd');
  const [sortBy, setSortBy] = useState<'achievement' | 'spd' | 'tcd' | 'std' | 'apc'>('achievement');
  const [dailyExpandLevel, setDailyExpandLevel] = useState<number>(2); // 0: Tahun, 1: Bulan, 2: Tgl, 3: Jam
  const [expandedNodes, setExpandedNodes] = useState<Set<string>>(new Set());
  const [slideshowOpen, setSlideshowOpen] = useState(false);
  const [importing, setImporting] = useState(false);

  // Close channel menu on outside click
  useEffect(() => {
    if (!channelMenuOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (channelMenuRef.current && !channelMenuRef.current.contains(e.target as Node)) {
        setChannelMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [channelMenuOpen]);

  // Sync default range when dataset updates from import and endDate is still sample
  const handleRangeChange = useCallback((s: string, e: string) => {
    setStartDate(s);
    setEndDate(e);
  }, []);

  // Resolve active channels list (Shopee, Tokped / TikTok)
  const activeChannelList = useMemo(() => {
    if (selectedChannel === 'all') {
      return MARKETPLACE_CHANNELS;
    }
    const norm = normalizeMarketplaceChannel(selectedChannel);
    return MARKETPLACE_CHANNELS.filter((c) => c.id === norm);
  }, [selectedChannel]);

  // Target lookup from Master Target (Marketplace) for active period
  const targetLookup = useMemo(() => {
    const [endY, endM] = (endDate || dateBounds.max).split('-').map(Number);
    const yearData = targetStore.years[String(endY)];
    const mc = String(endM || 1).padStart(2, '0') as MonthCode;
    if (!yearData || !MONTH_CODES.includes(mc)) {
      return { spd: 0, std: 0, apc: 0, ns: 0 };
    }
    const scopeParam =
      selectedChannel === 'shopee'
        ? { branchId: 'mp-shopee' }
        : selectedChannel === 'all'
          ? ('all' as const)
          : { branchId: 'mp-tiktok-tokped' };
    const col = computeBudgetMonthColumn({
      yearData,
      year: endY,
      monthCode: mc,
      branches: MARKETPLACE_PLATFORM_BRANCHES,
      scope: scopeParam,
      channel: 'marketplace',
    });
    return {
      spd: Math.max(0, Math.round(col.spd || 0)),
      std: Math.max(0, Number((col.std || 0).toFixed(1))),
      apc: Math.max(0, Math.round(col.apc || 0)),
      ns: Math.max(0, Math.round(col.ns || 0)),
    };
  }, [targetStore, endDate, dateBounds.max, selectedChannel]);

  // Helper to filter records by channel & date range
  const getRecordsInRange = useCallback(
    (sISO: string, eISO: string, chFilter: MarketplaceChannelFilter) => {
      return dataset.dailyRecords.filter((r) => {
        if (r.dateISO < sISO || r.dateISO > eISO) return false;
        if (chFilter !== 'all') {
          return normalizeMarketplaceChannel(r.channel) === normalizeMarketplaceChannel(chFilter);
        }
        return true;
      });
    },
    [dataset.dailyRecords]
  );

  // Compute LM and LY mapped ranges
  const comparisonRanges = useMemo(() => {
    const lmStart = shiftMonthISO(startDate, -1);
    const lmEnd = shiftMonthISO(endDate, -1);
    const lyStart = resolveMappedLyDate(startDate, hijriCalendarMap, calendarMode);
    const lyEnd = resolveMappedLyDate(endDate, hijriCalendarMap, calendarMode);
    return { lmStart, lmEnd, lyStart, lyEnd };
  }, [startDate, endDate, calendarMode, hijriCalendarMap]);

  const periodHeaders = useMemo(
    () => ({
      ly: formatPeriodHeaderLabel(comparisonRanges.lyStart, comparisonRanges.lyEnd),
      lm: formatPeriodHeaderLabel(comparisonRanges.lmStart, comparisonRanges.lmEnd),
      act: formatPeriodHeaderLabel(startDate, endDate),
    }),
    [comparisonRanges, startDate, endDate]
  );

  // KPI Summary
  const kpiSummary = useMemo(() => {
    const actRows = getRecordsInRange(startDate, endDate, selectedChannel);
    const lmRows = getRecordsInRange(comparisonRanges.lmStart, comparisonRanges.lmEnd, selectedChannel);
    const lyRows = getRecordsInRange(comparisonRanges.lyStart, comparisonRanges.lyEnd, selectedChannel);

    const act = aggregateMetrics(actRows);
    const lm = aggregateMetrics(lmRows);
    const ly = aggregateMetrics(lyRows);

    return {
      ...act,
      lmSpd: lm.spd,
      lySpd: ly.spd,
      spdGrowthLmPct: calcPctGrowth(act.spd, lm.spd),
      spdGrowthLyPct: calcPctGrowth(act.spd, ly.spd),

      lmTcd: lm.tcd,
      lyTcd: ly.tcd,
      tcdGrowthLmPct: calcPctGrowth(act.tcd, lm.tcd),
      tcdGrowthLyPct: calcPctGrowth(act.tcd, ly.tcd),

      lmStd: lm.std,
      lyStd: ly.std,
      stdGrowthLmPct: calcPctGrowth(act.std, lm.std),
      stdGrowthLyPct: calcPctGrowth(act.std, ly.std),

      lmApc: lm.apc,
      lyApc: ly.apc,
      apcGrowthLmPct: calcPctGrowth(act.apc, lm.apc),
      apcGrowthLyPct: calcPctGrowth(act.apc, ly.apc),
    };
  }, [getRecordsInRange, startDate, endDate, comparisonRanges, selectedChannel]);

  const overallAch = useMemo(() => {
    if (targetLookup.spd <= 0) return 0;
    return (kpiSummary.spd / targetLookup.spd) * 100;
  }, [kpiSummary.spd, targetLookup.spd]);

  // Per-channel Matrix rows
  const channelMatrixRows = useMemo(() => {
    const channelCount = Math.max(1, MARKETPLACE_CHANNELS.length);
    const rows = activeChannelList.map((ch) => {
      const act = aggregateMetrics(getRecordsInRange(startDate, endDate, ch.id));
      const lm = aggregateMetrics(
        getRecordsInRange(comparisonRanges.lmStart, comparisonRanges.lmEnd, ch.id)
      );
      const ly = aggregateMetrics(
        getRecordsInRange(comparisonRanges.lyStart, comparisonRanges.lyEnd, ch.id)
      );
      // Proportional split of Master Target if multiple channels exist and no per-channel split configured
      const chTargetSpd =
        selectedChannel === 'all' ? Math.round(targetLookup.spd / channelCount) : targetLookup.spd;
      const chTargetStd =
        selectedChannel === 'all'
          ? Number((targetLookup.std / channelCount).toFixed(1))
          : targetLookup.std;
      const chTargetApc = targetLookup.apc;

      const achievementPct = calcPctAchv(act.spd, chTargetSpd) ?? 0;

      return {
        id: ch.id,
        label: ch.label,
        act,
        lm,
        ly,
        targetSpd: chTargetSpd,
        targetStd: chTargetStd,
        targetApc: chTargetApc,
        achievementPct,
      };
    });

    return rows.sort((a, b) => {
      if (sortBy === 'spd') return b.act.spd - a.act.spd;
      if (sortBy === 'tcd') return b.act.tcd - a.act.tcd;
      if (sortBy === 'std') return b.act.std - a.act.std;
      if (sortBy === 'apc') return b.act.apc - a.act.apc;
      return b.achievementPct - a.achievementPct;
    });
  }, [
    activeChannelList,
    getRecordsInRange,
    startDate,
    endDate,
    comparisonRanges,
    selectedChannel,
    targetLookup,
    sortBy,
  ]);

  // Chart Items for SpdStdApcComboChart
  const chartItems: SpdComparisonItem[] = useMemo(() => {
    const pickMetric = (m: MetricBlock, trgtSpd: number, trgtStd: number, trgtApc: number) => {
      if (chartMetric === 'tcd') return { val: m.tcd, trgt: 0 };
      if (chartMetric === 'std') return { val: m.std, trgt: trgtStd };
      if (chartMetric === 'apc') return { val: m.apc, trgt: trgtApc };
      return { val: m.spd, trgt: trgtSpd };
    };

    const items: SpdComparisonItem[] = channelMatrixRows.map((row) => {
      const a = pickMetric(row.act, row.targetSpd, row.targetStd, row.targetApc);
      const l = pickMetric(row.lm, row.targetSpd, row.targetStd, row.targetApc);
      const y = pickMetric(row.ly, row.targetSpd, row.targetStd, row.targetApc);
      return {
        id: row.id,
        label: row.label,
        fullName: row.label,
        ly: y.val,
        lm: l.val,
        act: a.val,
        trgt: a.trgt,
        spd: row.act.spd,
        targetSpd: row.targetSpd,
        std: row.act.std,
        apc: row.act.apc,
      };
    });

    if (items.length > 1) {
      const actTotal = {
        spd: kpiSummary.spd,
        tcd: kpiSummary.tcd,
        std: kpiSummary.std,
        apc: kpiSummary.apc,
        totalSales: kpiSummary.totalSales,
        totalVisitors: kpiSummary.totalVisitors,
        totalBuyers: kpiSummary.totalBuyers,
        dayCount: kpiSummary.dayCount,
      };
      const a =
        chartMetric === 'tcd'
          ? { val: kpiSummary.tcd, trgt: 0 }
          : chartMetric === 'std'
          ? { val: kpiSummary.std, trgt: targetLookup.std }
          : chartMetric === 'apc'
          ? { val: kpiSummary.apc, trgt: targetLookup.apc }
          : { val: kpiSummary.spd, trgt: targetLookup.spd };
      const lmVal =
        chartMetric === 'tcd'
          ? kpiSummary.lmTcd
          : chartMetric === 'std'
          ? kpiSummary.lmStd
          : chartMetric === 'apc'
          ? kpiSummary.lmApc
          : kpiSummary.lmSpd;
      const lyVal =
        chartMetric === 'tcd'
          ? kpiSummary.lyTcd
          : chartMetric === 'std'
          ? kpiSummary.lyStd
          : chartMetric === 'apc'
          ? kpiSummary.lyApc
          : kpiSummary.lySpd;
      items.push({
        id: 'total',
        label: 'TOTAL',
        fullName: 'Semua Marketplace',
        ly: lyVal,
        lm: lmVal,
        act: a.val,
        trgt: a.trgt,
        spd: actTotal.spd,
        targetSpd: targetLookup.spd,
        std: actTotal.std,
        apc: actTotal.apc,
        isSummary: true,
      });
    }

    return items;
  }, [channelMatrixRows, chartMetric, kpiSummary, targetLookup]);

  // Index hourly records by channel::dateISO and dateISO
  const hourlyByDateMap = useMemo(() => {
    const map = new Map<string, MarketplaceHourlyRecord[]>();
    for (const h of dataset.hourlyRecords ?? []) {
      if (selectedChannel !== 'all') {
        if (normalizeMarketplaceChannel(h.channel) !== normalizeMarketplaceChannel(selectedChannel)) {
          continue;
        }
      }
      const list = map.get(h.dateISO) ?? [];
      list.push(h);
      map.set(h.dateISO, list);
    }
    // Sort hours chronologically
    for (const [k, list] of map.entries()) {
      list.sort((a, b) => a.hourStr.localeCompare(b.hourStr));
      map.set(k, list);
    }
    return map;
  }, [dataset.hourlyRecords, selectedChannel]);

  // Build Daily Hierarchy: Tahun -> Bulan -> Tanggal -> Jam (00:00..23:00)
  const dailyTree = useMemo(() => {
    const actRows = getRecordsInRange(startDate, endDate, selectedChannel);
    const byDate = new Map<string, MarketplaceDailyRecord[]>();
    for (const r of actRows) {
      const list = byDate.get(r.dateISO) ?? [];
      list.push(r);
      byDate.set(r.dateISO, list);
    }

    // Group into Year -> Month -> Dates (descending date order)
    const sortedDates = Array.from(byDate.keys()).sort((a, b) => b.localeCompare(a));

    interface DateNode {
      dateISO: string;
      label: string;
      act: MetricBlock;
      lm: MetricBlock;
      ly: MetricBlock;
      hours: MarketplaceHourlyRecord[];
    }
    interface MonthNode {
      key: string;
      label: string;
      act: MetricBlock;
      lm: MetricBlock;
      ly: MetricBlock;
      dates: DateNode[];
    }
    interface YearNode {
      key: string;
      label: string;
      act: MetricBlock;
      lm: MetricBlock;
      ly: MetricBlock;
      months: MonthNode[];
    }

    const yearMap = new Map<string, Map<string, string[]>>();
    for (const d of sortedDates) {
      const y = d.slice(0, 4);
      const ym = d.slice(0, 7);
      if (!yearMap.has(y)) yearMap.set(y, new Map());
      const mMap = yearMap.get(y)!;
      if (!mMap.has(ym)) mMap.set(ym, []);
      mMap.get(ym)!.push(d);
    }

    const years: YearNode[] = [];
    for (const [y, mMap] of Array.from(yearMap.entries()).sort((a, b) => b[0].localeCompare(a[0]))) {
      const months: MonthNode[] = [];
      const yearActRows: MarketplaceDailyRecord[] = [];
      const yearLmRows: MarketplaceDailyRecord[] = [];
      const yearLyRows: MarketplaceDailyRecord[] = [];

      for (const [ym, dList] of Array.from(mMap.entries()).sort((a, b) => b[0].localeCompare(a[0]))) {
        const monthIdx = Number(ym.slice(5, 7)) - 1;
        const monthLabel = `${MONTH_NAMES_ID[monthIdx] ?? ym} ${y}`;
        const dates: DateNode[] = [];
        const mActRows: MarketplaceDailyRecord[] = [];
        const mLmRows: MarketplaceDailyRecord[] = [];
        const mLyRows: MarketplaceDailyRecord[] = [];

        for (const dISO of dList) {
          const dActRows = byDate.get(dISO) ?? [];
          const dLmISO = shiftMonthISO(dISO, -1);
          const dLyISO = resolveMappedLyDate(dISO, hijriCalendarMap, calendarMode);
          const dLmRows = getRecordsInRange(dLmISO, dLmISO, selectedChannel);
          const dLyRows = getRecordsInRange(dLyISO, dLyISO, selectedChannel);

          mActRows.push(...dActRows);
          mLmRows.push(...dLmRows);
          mLyRows.push(...dLyRows);

          dates.push({
            dateISO: dISO,
            label: formatDateID(dISO),
            act: aggregateMetrics(dActRows),
            lm: aggregateMetrics(dLmRows),
            ly: aggregateMetrics(dLyRows),
            hours: hourlyByDateMap.get(dISO) ?? [],
          });
        }

        yearActRows.push(...mActRows);
        yearLmRows.push(...mLmRows);
        yearLyRows.push(...mLyRows);

        months.push({
          key: ym,
          label: monthLabel,
          act: aggregateMetrics(mActRows),
          lm: aggregateMetrics(mLmRows),
          ly: aggregateMetrics(mLyRows),
          dates,
        });
      }

      years.push({
        key: y,
        label: `Tahun ${y}`,
        act: aggregateMetrics(yearActRows),
        lm: aggregateMetrics(yearLmRows),
        ly: aggregateMetrics(yearLyRows),
        months,
      });
    }

    return {
      years,
      distinctDateCount: sortedDates.length,
    };
  }, [getRecordsInRange, startDate, endDate, selectedChannel, calendarMode, hijriCalendarMap, hourlyByDateMap]);

  // Apply depth expand preset
  const handleSetDailyExpandDepth = useCallback(
    (depth: number) => {
      setDailyExpandLevel(depth);
      const next = new Set<string>();
      for (const y of dailyTree.years) {
        if (depth >= 1) next.add(`y:${y.key}`);
        for (const m of y.months) {
          if (depth >= 2) next.add(`m:${m.key}`);
          for (const d of m.dates) {
            if (depth >= 3) next.add(`d:${d.dateISO}`);
          }
        }
      }
      setExpandedNodes(next);
    },
    [dailyTree]
  );

  // Initialize expanded nodes on first load / tree change
  useEffect(() => {
    handleSetDailyExpandDepth(dailyExpandLevel);
  }, [dailyTree.years.length, dailyExpandLevel, handleSetDailyExpandDepth]);

  const toggleNode = (nodeId: string) => {
    setExpandedNodes((prev) => {
      const next = new Set(prev);
      if (next.has(nodeId)) next.delete(nodeId);
      else next.add(nodeId);
      return next;
    });
  };

  // Import Shopee Tinjauan Penjualan / Tokped Excel
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setImporting(true);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: false });
      const sheetNames = wb.SheetNames;
      const sheets: Array<{ sheetName: string; rows: unknown[][] }> = sheetNames.map((sheetName) => ({
        sheetName,
        rows: XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null }) as unknown[][],
      }));

      // Try Shopee parser first (supports Tinjauan Penjualan & Summary), fallback to Tokopedia/TikTok
      let preview = parseShopeeExportSheets(sheets, file.name);
      if (preview.dailyRecords.length === 0 && (preview.hourlyRecords?.length ?? 0) === 0) {
        const tokPreview = parseTokopediaTikTokSheets(sheets, 'tokopedia', file.name);
        if (tokPreview.dailyRecords.length > 0) {
          preview = tokPreview;
        }
      }

      if (preview.dailyRecords.length === 0 && (preview.hourlyRecords?.length ?? 0) === 0) {
        pushToast(
          'Tidak ditemukan data harian/per jam yang valid pada file ini. Pastikan sheet Tinjauan Penjualan Shopee atau export Marketplace valid.',
          'warning'
        );
        return;
      }

      const merged = upsertMarketplaceImport(dataset, preview);
      await writeMarketplaceSalesDataset(merged);
      setDataset(merged);

      // Focus range onto newly imported dates if available
      const importedDates = preview.dailyRecords.map((r) => r.dateISO).filter(Boolean).sort();
      if (importedDates.length > 0) {
        const minImp = importedDates[0];
        const maxImp = importedDates[importedDates.length - 1];
        setStartDate(minImp);
        setEndDate(maxImp);
      }

      pushToast(
        `Berhasil import ${preview.dailyRecords.length} hari & ${preview.hourlyRecords?.length ?? 0} baris per-jam (${file.name}).`,
        'success'
      );
    } catch (err) {
      pushToast(
        `Gagal membaca file Excel: ${err instanceof Error ? err.message : 'Format tidak didukung'}`,
        'warning'
      );
    } finally {
      setImporting(false);
    }
  };

  // Export CSV
  const handleExportCsv = () => {
    const headers = [
      'Tanggal',
      'Marketplace',
      'Total Net Sales (IDR)',
      'SPD Act (IDR)',
      'SPD LM (IDR)',
      'SPD LY (IDR)',
      'TCD Act (Pengunjung)',
      'TCD LM (Pengunjung)',
      'TCD LY (Pengunjung)',
      'STD Act (Pembeli)',
      'STD LM (Pembeli)',
      'STD LY (Pembeli)',
      'APC Act (IDR)',
      'APC LM (IDR)',
      'APC LY (IDR)',
    ];
    const mpLabel =
      selectedChannel === 'all'
        ? 'Semua Marketplace'
        : formatMarketplaceChannelLabel(selectedChannel);
    const rows: Array<Array<string | number>> = [];
    for (const y of dailyTree.years) {
      for (const m of y.months) {
        for (const d of m.dates) {
          rows.push([
            d.dateISO,
            mpLabel,
            Math.round(d.act.totalSales),
            Math.round(d.act.spd),
            Math.round(d.lm.spd),
            Math.round(d.ly.spd),
            Math.round(d.act.tcd),
            Math.round(d.lm.tcd),
            Math.round(d.ly.tcd),
            Number(d.act.std.toFixed(1)),
            Number(d.lm.std.toFixed(1)),
            Number(d.ly.std.toFixed(1)),
            Math.round(d.act.apc),
            Math.round(d.lm.apc),
            Math.round(d.ly.apc),
          ]);
        }
      }
    }
    exportToCSV(`Marketplace_Daily_SPD_TCD_STD_APC_${startDate}_${endDate}.csv`, headers, rows);
    pushToast('CSV Report SPD, TCD, STD, APC Marketplace berhasil diunduh.', 'success');
  };

  const selectedChannelLabel =
    selectedChannel === 'all'
      ? 'Semua Marketplace'
      : formatMarketplaceChannelLabel(selectedChannel);

  const renderMetricCells = (
    actVal: number,
    lmVal: number,
    lyVal: number,
    targetVal: number,
    formatter: (v: number) => string,
    includeTarget: boolean,
    isLastGroup = false
  ) => {
    const grthLy = calcPctGrowth(actVal, lyVal);
    const grthLm = calcPctGrowth(actVal, lmVal);
    const achv = includeTarget ? calcPctAchv(actVal, targetVal) : null;
    const borderCls = isLastGroup ? '' : 'border-r border-slate-200 dark:border-slate-700';

    return (
      <>
        <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400">
          {lyVal > 0 ? formatter(lyVal) : '-'}
        </td>
        <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500 dark:text-slate-400">
          {lmVal > 0 ? formatter(lmVal) : '-'}
        </td>
        <td className="py-2.5 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white">
          {actVal > 0 ? formatter(actVal) : '-'}
        </td>
        {includeTarget && (
          <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-600 dark:text-slate-300">
            {targetVal > 0 ? formatter(targetVal) : '-'}
          </td>
        )}
        <td className="py-2.5 px-2.5 text-right font-mono-num">{renderGrowth(grthLy)}</td>
        <td
          className={`py-2.5 px-2.5 text-right font-mono-num ${
            !includeTarget ? borderCls : ''
          }`}
        >
          {renderGrowth(grthLm)}
        </td>
        {includeTarget && (
          <td className={`py-2.5 px-2.5 text-right font-mono-num ${borderCls} ${achvColor(achv)}`}>
            {achv !== null ? `${achv.toFixed(1).replace('.', ',')}%` : '-'}
          </td>
        )}
      </>
    );
  };

  return (
    <div className="space-y-5">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleImportFile}
        className="hidden"
      />

      {/* Header */}
      {!embedded && (
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-xl sm:text-2xl font-bold text-slate-900 dark:text-white tracking-tight">
              Report SPD, TCD, STD, APC
            </h1>
          </div>
          <div className="no-print flex flex-wrap items-center gap-2">
            <TableRefreshButton />
            <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
            {canEdit && (
              <button
                type="button"
                disabled={importing}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-xs font-semibold transition-colors disabled:opacity-60"
              >
                <Upload className="w-4 h-4 text-[#F9A602]" />
                <span>{importing ? 'Mengimpor...' : 'Import Tinjauan Penjualan'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={handleExportCsv}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-[#e09502] text-slate-950 font-semibold text-xs transition-colors shadow-sm"
            >
              <Download className="w-4 h-4" />
              <span>Ekspor CSV</span>
            </button>
          </div>
        </div>
      )}

      {/* Filter Bar */}
      <div className="no-print flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2">
          {/* Channel Filter */}
          <div ref={channelMenuRef} className="relative">
            <button
              type="button"
              onClick={() => setChannelMenuOpen((v) => !v)}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 text-xs font-semibold hover:border-[#5C4E0E]/40 dark:hover:border-slate-600 transition-colors"
            >
              <Store className="w-3.5 h-3.5 text-[#5C4E0E] dark:text-amber-400" />
              <span>{selectedChannelLabel}</span>
              <ChevronDown className="w-3.5 h-3.5 text-slate-400" />
            </button>
            {channelMenuOpen && (
              <div className="absolute left-0 mt-1.5 w-52 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg z-40 py-1">
                {[
                  { id: 'all' as const, label: 'Semua Marketplace' },
                  ...MARKETPLACE_CHANNELS.map((c) => ({ id: c.id, label: c.label })),
                ].map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => {
                      setSelectedChannel(opt.id);
                      setChannelMenuOpen(false);
                    }}
                    className={`w-full text-left px-3.5 py-2 text-xs font-medium transition-colors flex items-center justify-between ${
                      selectedChannel === opt.id
                        ? 'bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-amber-400 font-semibold'
                        : 'text-slate-700 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                    }`}
                  >
                    <span>{opt.label}</span>
                  </button>
                ))}
              </div>
            )}
          </div>

          {/* Date Range Picker */}
          <SingleCalendarRangePicker
            startDate={startDate}
            endDate={endDate}
            onChangeRange={handleRangeChange}
            locale="id"
          />

          {/* LY Mode Toggle (Masehi / Hijriyah) */}
          <div className="inline-flex items-center rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 p-0.5 text-xs">
            <span className="px-2.5 py-1 text-[11px] font-semibold text-slate-400">LY</span>
            {(
              [
                { id: 'masehi', label: 'Masehi' },
                { id: 'hijriyah', label: 'Hijriyah' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setCalendarMode(opt.id)}
                className={`px-3 py-1 rounded-lg font-semibold transition-colors ${
                  calendarMode === opt.id
                    ? 'bg-emerald-600 text-white shadow-sm'
                    : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        {embedded && (
          <div className="flex flex-wrap items-center gap-2">
            {canEdit && (
              <button
                type="button"
                disabled={importing}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-xs font-semibold transition-colors"
              >
                <Upload className="w-3.5 h-3.5 text-[#F9A602]" />
                <span>{importing ? 'Mengimpor...' : 'Import Tinjauan Penjualan'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={handleExportCsv}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-[#F9A602] hover:bg-[#e09502] text-slate-950 font-semibold text-xs transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Ekspor CSV</span>
            </button>
          </div>
        )}
      </div>

      {/* Slideshow Deck wrapping all ReportSlides */}
      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="Report SPD, TCD, STD, APC Marketplace"
        reportSubtitle={`${selectedChannelLabel} · ${formatDateID(startDate)} – ${formatDateID(endDate)}`}
      >
      {/* 5 KPI Cards (SPD, TCD, STD, APC, Pencapaian Target SPD) */}
      <ReportSlide
        id="mp-kpi-ringkasan"
        title="Ringkasan KPI SPD, TCD, STD & APC Marketplace"
        subtitle={`Periode ${formatDateID(startDate)} – ${formatDateID(endDate)}`}
      >
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
          {/* 1. SPD */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
            <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
              <span>SPD (Sales Per Day)</span>
              <TrendingUp className="w-4 h-4 text-[#F9A602]" />
            </div>
            <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
              {formatIDR(kpiSummary.spd)}
            </div>
            <div className="text-xs text-slate-400 mt-1.5 font-mono-num space-y-0.5">
              <div>Target: {targetLookup.spd > 0 ? formatIDR(targetLookup.spd) : '-'}</div>
              <div className="flex items-center gap-2">
                <span>LM : {kpiSummary.lmSpd > 0 ? formatIDR(kpiSummary.lmSpd) : '-'}</span>
                {kpiSummary.spdGrowthLmPct !== null && renderGrowth(kpiSummary.spdGrowthLmPct)}
              </div>
              <div className="flex items-center gap-2">
                <span>LY : {kpiSummary.lySpd > 0 ? formatIDR(kpiSummary.lySpd) : '-'}</span>
                {kpiSummary.spdGrowthLyPct !== null && renderGrowth(kpiSummary.spdGrowthLyPct)}
              </div>
            </div>
          </div>

          {/* 2. TCD (Marketplace Traffic Customer Day) */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
            <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
              <span>TCD (Traffic Customer Day)</span>
              <Eye className="w-4 h-4 text-amber-500" />
            </div>
            <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
              {Math.round(kpiSummary.tcd).toLocaleString('id-ID')}{' '}
              <span className="text-xs font-normal text-slate-400">visit/hr</span>
            </div>
            <div className="text-xs text-slate-400 mt-1.5 font-mono-num space-y-0.5">
              <div>Total {kpiSummary.totalVisitors.toLocaleString('id-ID')} kunjungan</div>
              <div className="flex items-center gap-2">
                <span>
                  LM : {kpiSummary.lmTcd > 0 ? Math.round(kpiSummary.lmTcd).toLocaleString('id-ID') : '-'}
                </span>
                {kpiSummary.tcdGrowthLmPct !== null && renderGrowth(kpiSummary.tcdGrowthLmPct)}
              </div>
              <div className="flex items-center gap-2">
                <span>
                  LY : {kpiSummary.lyTcd > 0 ? Math.round(kpiSummary.lyTcd).toLocaleString('id-ID') : '-'}
                </span>
                {kpiSummary.tcdGrowthLyPct !== null && renderGrowth(kpiSummary.tcdGrowthLyPct)}
              </div>
            </div>
          </div>

          {/* 3. STD */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
            <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
              <span>STD (Struk Per Day)</span>
              <Users className="w-4 h-4 text-violet-500" />
            </div>
            <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
              {kpiSummary.std.toFixed(1)}{' '}
              <span className="text-xs font-normal text-slate-400">pembeli/hr</span>
            </div>
            <div className="text-xs text-slate-400 mt-1.5 font-mono-num space-y-0.5">
              <div>
                {targetLookup.std > 0
                  ? `Target: ${targetLookup.std.toFixed(1)} · Total ${kpiSummary.totalBuyers.toLocaleString('id-ID')}`
                  : `Total ${kpiSummary.totalBuyers.toLocaleString('id-ID')} pembeli`}
              </div>
              <div className="flex items-center gap-2">
                <span>LM : {kpiSummary.lmStd > 0 ? kpiSummary.lmStd.toFixed(1) : '-'}</span>
                {kpiSummary.stdGrowthLmPct !== null && renderGrowth(kpiSummary.stdGrowthLmPct)}
              </div>
              <div className="flex items-center gap-2">
                <span>LY : {kpiSummary.lyStd > 0 ? kpiSummary.lyStd.toFixed(1) : '-'}</span>
                {kpiSummary.stdGrowthLyPct !== null && renderGrowth(kpiSummary.stdGrowthLyPct)}
              </div>
            </div>
          </div>

          {/* 4. APC */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
            <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
              <span>APC (Avg Purchase)</span>
              <ShoppingCart className="w-4 h-4 text-sky-500" />
            </div>
            <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
              {formatIDR(kpiSummary.apc)}
            </div>
            <div className="text-xs text-slate-400 mt-1.5 font-mono-num space-y-0.5">
              <div>Target: {targetLookup.apc > 0 ? formatIDR(targetLookup.apc) : '-'}</div>
              <div className="flex items-center gap-2">
                <span>LM : {kpiSummary.lmApc > 0 ? formatIDR(kpiSummary.lmApc) : '-'}</span>
                {kpiSummary.apcGrowthLmPct !== null && renderGrowth(kpiSummary.apcGrowthLmPct)}
              </div>
              <div className="flex items-center gap-2">
                <span>LY : {kpiSummary.lyApc > 0 ? formatIDR(kpiSummary.lyApc) : '-'}</span>
                {kpiSummary.apcGrowthLyPct !== null && renderGrowth(kpiSummary.apcGrowthLyPct)}
              </div>
            </div>
          </div>

          {/* 5. Pencapaian Target SPD */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
            <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
              <span>Pencapaian Target SPD</span>
              <Target className="w-4 h-4 text-emerald-500" />
            </div>
            <div className="text-xl xl:text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
              {targetLookup.spd > 0 ? `${overallAch.toFixed(1)}%` : '-'}
            </div>
            <div className="w-full h-1.5 rounded-full bg-slate-100 dark:bg-slate-800 mt-3 overflow-hidden">
              <div
                style={{ width: `${Math.min(100, overallAch)}%` }}
                className={`h-full rounded-full ${
                  overallAch >= 100 ? 'bg-emerald-500' : 'bg-[#F9A602]'
                }`}
              />
            </div>
            <div className="text-[11px] text-slate-400 mt-2 font-mono-num">
              {kpiSummary.dayCount} hari data aktif
            </div>
          </div>
        </div>
      </ReportSlide>

      {/* Comparison Chart */}
      <ReportSlide
        id="mp-grafik-perbandingan"
        title={`Perbandingan ${chartMetric.toUpperCase()} Aktual vs Target per Marketplace`}
        subtitle={`${periodHeaders.act} (${calendarMode === 'hijriyah' ? 'Hijriyah' : 'Masehi'})`}
      >
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
          <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Perbandingan {chartMetric.toUpperCase()} Aktual vs Target per Marketplace
            </h2>
            <div
              role="group"
              aria-label="Pilihan Metrik Grafik Marketplace"
              className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700 text-xs"
            >
              {(
                [
                  { id: 'spd', label: 'SPD' },
                  { id: 'tcd', label: 'TCD' },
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

          <SpdStdApcComboChart
            items={chartItems}
            metric={chartMetric}
            periodLabel={periodHeaders.act}
            lyModeLabel={calendarMode === 'hijriyah' ? 'Hijriyah' : 'Masehi'}
          />
        </div>
      </ReportSlide>

      {/* Matrix Table: Matriks Performa Marketplace (SPD, TCD, STD, APC) */}
      <ReportSlide
        id="mp-matriks-channel"
        title="Matriks Performa Marketplace"
        subtitle="Komparasi SPD, TCD, STD, dan APC per platform marketplace"
      >
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
          <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Matriks Performa Marketplace
            </h2>
            <div className="no-print flex flex-wrap items-center gap-2">
              <TableRefreshButton size="xs" />
              <div className="flex items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                {(
                  [
                    { id: 'achievement', label: 'Pencapaian %' },
                    { id: 'spd', label: 'SPD' },
                    { id: 'tcd', label: 'TCD' },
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
                <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-semibold border-y border-slate-200 dark:border-slate-700">
                  <th
                    rowSpan={2}
                    className="py-2.5 px-3 text-center align-middle sticky left-0 bg-[#FDF9EC] dark:bg-slate-800 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap"
                  >
                    Marketplace
                  </th>
                  <th
                    colSpan={7}
                    className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                  >
                    SPD
                  </th>
                  <th
                    colSpan={5}
                    className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                  >
                    TCD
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
                <tr className="bg-[#FDF9EC]/90 dark:bg-slate-800/70 text-[#5C4E0E] dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  {/* SPD */}
                  <th className="py-2 px-2.5 text-center">{periodHeaders.ly}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.lm}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.act}</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Achv.
                  </th>
                  {/* TCD */}
                  <th className="py-2 px-2.5 text-center">{periodHeaders.ly}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.lm}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.act}</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Grth LM
                  </th>
                  {/* STD */}
                  <th className="py-2 px-2.5 text-center">{periodHeaders.ly}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.lm}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.act}</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Achv.
                  </th>
                  {/* APC */}
                  <th className="py-2 px-2.5 text-center">{periodHeaders.ly}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.lm}</th>
                  <th className="py-2 px-2.5 text-center">{periodHeaders.act}</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center">Achv.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
                {channelMatrixRows.map((row) => (
                  <tr
                    key={row.id}
                    className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/50 transition-colors"
                  >
                    <td className="py-2.5 px-3 font-semibold text-slate-900 dark:text-white sticky left-0 bg-white dark:bg-slate-900 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                      {row.label}
                    </td>
                    {renderMetricCells(
                      row.act.spd,
                      row.lm.spd,
                      row.ly.spd,
                      row.targetSpd,
                      (v) => formatIDR(Math.round(v)),
                      true
                    )}
                    {renderMetricCells(
                      row.act.tcd,
                      row.lm.tcd,
                      row.ly.tcd,
                      0,
                      (v) => Math.round(v).toLocaleString('id-ID'),
                      false
                    )}
                    {renderMetricCells(
                      row.act.std,
                      row.lm.std,
                      row.ly.std,
                      row.targetStd,
                      (v) => v.toFixed(1),
                      true
                    )}
                    {renderMetricCells(
                      row.act.apc,
                      row.lm.apc,
                      row.ly.apc,
                      row.targetApc,
                      (v) => formatIDR(Math.round(v)),
                      true,
                      true
                    )}
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-[#DDD5B8]/40 dark:bg-slate-800/90 font-bold text-slate-900 dark:text-white border-t-2 border-slate-300 dark:border-slate-700">
                  <td className="py-2.5 px-3 sticky left-0 bg-[#FDF9EC] dark:bg-slate-800 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                    TOTAL ({channelMatrixRows.length} Channel)
                  </td>
                  {renderMetricCells(
                    kpiSummary.spd,
                    kpiSummary.lmSpd,
                    kpiSummary.lySpd,
                    targetLookup.spd,
                    (v) => formatIDR(Math.round(v)),
                    true
                  )}
                  {renderMetricCells(
                    kpiSummary.tcd,
                    kpiSummary.lmTcd,
                    kpiSummary.lyTcd,
                    0,
                    (v) => Math.round(v).toLocaleString('id-ID'),
                    false
                  )}
                  {renderMetricCells(
                    kpiSummary.std,
                    kpiSummary.lmStd,
                    kpiSummary.lyStd,
                    targetLookup.std,
                    (v) => v.toFixed(1),
                    true
                  )}
                  {renderMetricCells(
                    kpiSummary.apc,
                    kpiSummary.lmApc,
                    kpiSummary.lyApc,
                    targetLookup.apc,
                    (v) => formatIDR(Math.round(v)),
                    true,
                    true
                  )}
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      </ReportSlide>

      {/* Daily & Hourly Breakdown Table */}
      <ReportSlide
        id="mp-rincian-harian"
        title="Rincian Harian SPD, TCD, STD & APC"
        subtitle={`Rekap performa harian (${dailyTree.distinctDateCount} hari aktif)`}
      >
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
          <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">
              Rincian Harian SPD, TCD, STD &amp; APC ({dailyTree.distinctDateCount} Hari)
            </h2>
            <div className="no-print flex flex-wrap items-center gap-2">
              <TableRefreshButton size="xs" />
              <div className="flex flex-wrap items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                {(
                  [
                    { depth: 0, label: 'Tahun' },
                    { depth: 1, label: 'Bulan' },
                    { depth: 2, label: 'Tgl' },
                    { depth: 3, label: 'Jam' },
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
                <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-semibold border-y border-slate-200 dark:border-slate-700">
                  <th
                    rowSpan={2}
                    className="py-2.5 px-3 text-center align-middle sticky left-0 bg-[#FDF9EC] dark:bg-slate-800 z-30 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap min-w-[210px]"
                  >
                    Periode / Jam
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
                    colSpan={5}
                    className="py-2 px-3 text-center align-middle border-b border-r border-slate-200 dark:border-slate-700 tracking-wide"
                  >
                    TCD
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
                <tr className="bg-[#FDF9EC] dark:bg-slate-800/80 text-[#5C4E0E] dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  {/* SPD */}
                  <th className="py-2 px-2.5 text-center">LY</th>
                  <th className="py-2 px-2.5 text-center">LM</th>
                  <th className="py-2 px-2.5 text-center">Act</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Achv.
                  </th>
                  {/* TCD */}
                  <th className="py-2 px-2.5 text-center">LY</th>
                  <th className="py-2 px-2.5 text-center">LM</th>
                  <th className="py-2 px-2.5 text-center">Act</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Grth LM
                  </th>
                  {/* STD */}
                  <th className="py-2 px-2.5 text-center">LY</th>
                  <th className="py-2 px-2.5 text-center">LM</th>
                  <th className="py-2 px-2.5 text-center">Act</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center border-r border-slate-200 dark:border-slate-700">
                    Achv.
                  </th>
                  {/* APC */}
                  <th className="py-2 px-2.5 text-center">LY</th>
                  <th className="py-2 px-2.5 text-center">LM</th>
                  <th className="py-2 px-2.5 text-center">Act</th>
                  <th className="py-2 px-2.5 text-center">Trgt</th>
                  <th className="py-2 px-2.5 text-center">Grth LY</th>
                  <th className="py-2 px-2.5 text-center">Grth LM</th>
                  <th className="py-2 px-2.5 text-center">Achv.</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
                {dailyTree.years.length === 0 && (
                  <tr>
                    <td colSpan={28} className="py-8 text-center text-slate-400">
                      Belum ada data pada rentang tanggal ini. Gunakan tombol{' '}
                      <strong>Import Tinjauan Penjualan</strong> untuk mengunggah file Shopee.
                    </td>
                  </tr>
                )}

                {dailyTree.years.map((y) => {
                  const yOpen = expandedNodes.has(`y:${y.key}`);
                  return (
                    <React.Fragment key={y.key}>
                      <tr
                        onClick={() => toggleNode(`y:${y.key}`)}
                        className="bg-slate-50/90 dark:bg-slate-800/60 font-bold text-slate-900 dark:text-white cursor-pointer hover:bg-[#FDF9EC] dark:hover:bg-slate-800"
                      >
                        <td className="py-2.5 px-3 sticky left-0 bg-slate-50 dark:bg-slate-800 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                          <span className="inline-flex items-center gap-1.5">
                            {yOpen ? (
                              <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                            )}
                            {y.label}
                          </span>
                        </td>
                        <td className="py-2.5 px-2.5 text-right font-mono-num border-r border-slate-200 dark:border-slate-700">
                          {formatIDR(Math.round(y.act.totalSales))}
                        </td>
                        {renderMetricCells(
                          y.act.spd,
                          y.lm.spd,
                          y.ly.spd,
                          targetLookup.spd,
                          (v) => formatIDR(Math.round(v)),
                          true
                        )}
                        {renderMetricCells(
                          y.act.tcd,
                          y.lm.tcd,
                          y.ly.tcd,
                          0,
                          (v) => Math.round(v).toLocaleString('id-ID'),
                          false
                        )}
                        {renderMetricCells(
                          y.act.std,
                          y.lm.std,
                          y.ly.std,
                          targetLookup.std,
                          (v) => v.toFixed(1),
                          true
                        )}
                        {renderMetricCells(
                          y.act.apc,
                          y.lm.apc,
                          y.ly.apc,
                          targetLookup.apc,
                          (v) => formatIDR(Math.round(v)),
                          true,
                          true
                        )}
                      </tr>

                      {yOpen &&
                        y.months.map((m) => {
                          const mOpen = expandedNodes.has(`m:${m.key}`);
                          return (
                            <React.Fragment key={m.key}>
                              <tr
                                onClick={() => toggleNode(`m:${m.key}`)}
                                className="bg-white dark:bg-slate-900 font-semibold text-slate-800 dark:text-slate-100 cursor-pointer hover:bg-[#FDF9EC]/80 dark:hover:bg-slate-800/40"
                              >
                                <td className="py-2 px-3 pl-6 sticky left-0 bg-white dark:bg-slate-900 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                                  <span className="inline-flex items-center gap-1.5">
                                    {mOpen ? (
                                      <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                    ) : (
                                      <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                    )}
                                    {m.label}
                                  </span>
                                </td>
                                <td className="py-2 px-2.5 text-right font-mono-num border-r border-slate-200 dark:border-slate-700">
                                  {formatIDR(Math.round(m.act.totalSales))}
                                </td>
                                {renderMetricCells(
                                  m.act.spd,
                                  m.lm.spd,
                                  m.ly.spd,
                                  targetLookup.spd,
                                  (v) => formatIDR(Math.round(v)),
                                  true
                                )}
                                {renderMetricCells(
                                  m.act.tcd,
                                  m.lm.tcd,
                                  m.ly.tcd,
                                  0,
                                  (v) => Math.round(v).toLocaleString('id-ID'),
                                  false
                                )}
                                {renderMetricCells(
                                  m.act.std,
                                  m.lm.std,
                                  m.ly.std,
                                  targetLookup.std,
                                  (v) => v.toFixed(1),
                                  true
                                )}
                                {renderMetricCells(
                                  m.act.apc,
                                  m.lm.apc,
                                  m.ly.apc,
                                  targetLookup.apc,
                                  (v) => formatIDR(Math.round(v)),
                                  true,
                                  true
                                )}
                              </tr>

                              {mOpen &&
                                m.dates.map((d) => {
                                  const dOpen = expandedNodes.has(`d:${d.dateISO}`);
                                  const hasHours = d.hours.length > 0;
                                  return (
                                    <React.Fragment key={d.dateISO}>
                                      <tr
                                        onClick={() => hasHours && toggleNode(`d:${d.dateISO}`)}
                                        className={`bg-white dark:bg-slate-900/60 text-slate-700 dark:text-slate-200 ${
                                          hasHours
                                            ? 'cursor-pointer hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40'
                                            : ''
                                        }`}
                                      >
                                        <td className="py-2 px-3 pl-10 sticky left-0 bg-white dark:bg-slate-900 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                                          <span className="inline-flex items-center gap-1.5">
                                            {hasHours ? (
                                              dOpen ? (
                                                <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                              ) : (
                                                <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                              )
                                            ) : (
                                              <span className="w-3.5 inline-block" />
                                            )}
                                            <span>{d.label}</span>
                                            {hasHours && (
                                              <span className="text-[10px] px-1.5 py-0.5 rounded bg-amber-100/80 dark:bg-amber-900/30 text-amber-700 dark:text-amber-300 font-semibold">
                                                {d.hours.length} jam
                                              </span>
                                            )}
                                          </span>
                                        </td>
                                        <td className="py-2 px-2.5 text-right font-mono-num border-r border-slate-200 dark:border-slate-700">
                                          {formatIDR(Math.round(d.act.totalSales))}
                                        </td>
                                        {renderMetricCells(
                                          d.act.spd,
                                          d.lm.spd,
                                          d.ly.spd,
                                          targetLookup.spd,
                                          (v) => formatIDR(Math.round(v)),
                                          true
                                        )}
                                        {renderMetricCells(
                                          d.act.tcd,
                                          d.lm.tcd,
                                          d.ly.tcd,
                                          0,
                                          (v) => Math.round(v).toLocaleString('id-ID'),
                                          false
                                        )}
                                        {renderMetricCells(
                                          d.act.std,
                                          d.lm.std,
                                          d.ly.std,
                                          targetLookup.std,
                                          (v) => v.toFixed(1),
                                          true
                                        )}
                                        {renderMetricCells(
                                          d.act.apc,
                                          d.lm.apc,
                                          d.ly.apc,
                                          targetLookup.apc,
                                          (v) => formatIDR(Math.round(v)),
                                          true,
                                          true
                                        )}
                                      </tr>

                                      {hasHours &&
                                        dOpen &&
                                        d.hours.map((h) => (
                                          <tr
                                            key={h.id}
                                            className="bg-slate-50/50 dark:bg-slate-950/40 text-slate-600 dark:text-slate-400 text-[11px]"
                                          >
                                            <td className="py-1.5 px-3 pl-16 sticky left-0 bg-slate-50/90 dark:bg-slate-950/90 z-10 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap font-mono-num">
                                              Jam {h.hourStr} ({formatMarketplaceChannelLabel(h.channel)})
                                            </td>
                                            <td className="py-1.5 px-2.5 text-right font-mono-num border-r border-slate-200 dark:border-slate-700">
                                              {formatIDR(Math.round(h.spd))}
                                            </td>
                                            {renderMetricCells(
                                              h.spd,
                                              0,
                                              0,
                                              0,
                                              (v) => formatIDR(Math.round(v)),
                                              true
                                            )}
                                            {renderMetricCells(
                                              h.tcd,
                                              0,
                                              0,
                                              0,
                                              (v) => Math.round(v).toLocaleString('id-ID'),
                                              false
                                            )}
                                            {renderMetricCells(
                                              h.std,
                                              0,
                                              0,
                                              0,
                                              (v) => v.toFixed(1),
                                              true
                                            )}
                                            {renderMetricCells(
                                              h.apc,
                                              0,
                                              0,
                                              0,
                                              (v) => formatIDR(Math.round(v)),
                                              true,
                                              true
                                            )}
                                          </tr>
                                        ))}
                                    </React.Fragment>
                                  );
                                })}
                            </React.Fragment>
                          );
                        })}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </ReportSlide>
      </ReportSlideDeck>
    </div>
  );
};
