import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { getCurrentYearMonth, getDefaultMtdH1Range, getMonthStartEndISO, getYesterdayISO } from '../../utils/currentDate';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { MarketplaceDailySalesView } from './MarketplaceDailySalesView';
import {
  AlertTriangle,
  ArrowDown,
  ArrowDownRight,
  ArrowUp,
  ArrowUpDown,
  ArrowUpRight,
  Calendar,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Info,
  Layers,
  MousePointerClick,
  Package,
  Pencil,
  Percent,
  Radio,
  Receipt,
  RotateCcw,
  Save,
  Search,
  ShoppingBag,
  SlidersHorizontal,
  Store,
  Trash2,
  TrendingDown,
  TrendingUp,
  Upload,
  Video,
  Wallet,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserImportData } from '../../utils/permissionUtils';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { useLanguage } from '../../context/LanguageContext';
import { formatCompactIDR, formatIDR } from '../../utils/formatters';
import { globalLoading } from '../../utils/globalLoading';
import {
  DEFAULT_YEARLY_FEE_RATES,
  MARKETPLACE_CHANNELS,
  MarketplaceCalendarMode,
  MarketplaceChannel,
  MarketplaceChannelFilter,
  MarketplaceContentType,
  MarketplaceCostRow,
  MarketplaceFeeRateConfig,
  MarketplaceImportPreview,
  MarketplaceOrderStatusMode,
  MarketplacePeriodPreset,
  MarketplaceSalesDataset,
  MarketplaceTrendMode,
  MarketplaceYearFeeRate,
  computeMarketplaceSalesAnalytics,
  deleteMarketplaceRecordsByFilter,
  downloadMarketplaceTemplateXLSX,
  exportMarketplaceReportXLSX,
  generateMarketplaceDemoDataset,
  getFeeRateForChannelYear,
  hydrateMarketplaceSalesDatasetFromApi,
  MARKETPLACE_SALES_UPDATED_EVENT,
  parseMarketplaceReportFile,
  readMarketplaceSalesDataset,
  upsertManualActualPeriodCosts,
  upsertMarketplaceImport,
  writeMarketplaceSalesDataset,
} from '../../utils/marketplaceSalesEngine';
import { MarketplaceSalesCharts } from './MarketplaceSalesCharts';
import { TablePagination } from '../common/TablePagination';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import {
  computeBudgetMonthColumn,
  hydrateMasterTargetFromApi,
  MARKETPLACE_PLATFORM_BRANCHES,
  MASTER_TARGET_UPDATED_EVENT,
  MasterTargetStoreData,
  MonthCode,
  readMasterTargetStore,
} from '../../utils/masterTargetStorage';
import {
  computeMpTargetRow,
  loadMpTargetStore,
  MP_TARGET_SYNC_EVENT,
  MpTargetStoreMap,
} from '../../utils/marketplaceTargetEngine';

type DetailTabKey = 'sales' | 'daily' | 'costs' | 'sku' | 'content';

const PAGE_SIZE = 20;

const CHANNEL_BADGE_MAP: Record<MarketplaceChannel, { label: string; className: string }> = {
  shopee: {
    label: 'Shopee',
    className:
      'bg-orange-50 text-orange-700 border-orange-200 dark:bg-orange-950/60 dark:text-orange-300 dark:border-orange-800/70',
  },
  tokopedia: {
    label: 'Tokped / TikTok',
    className:
      'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70',
  },
  tiktok: {
    label: 'Tokped / TikTok',
    className:
      'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70',
  },
};

function renderYoYBadge(yoyPct: number | null, lowerIsBetter = false): React.ReactNode {
  if (yoyPct === null || !Number.isFinite(yoyPct)) {
    return (
      <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-mono-num font-semibold bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-400">
        N/A
      </span>
    );
  }
  const isPositiveOutcome = lowerIsBetter ? yoyPct <= 0 : yoyPct >= 0;
  const Icon = yoyPct >= 0 ? TrendingUp : TrendingDown;
  return (
    <span
      className={`inline-flex items-center gap-0.5 px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold ${
        isPositiveOutcome
          ? 'bg-slate-100 text-slate-900 border border-slate-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70'
          : 'bg-red-50 text-red-600 border border-red-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800/70'
      }`}
    >
      <Icon className="w-3 h-3" />
      {yoyPct >= 0 ? '+' : ''}
      {yoyPct.toFixed(1)}%
    </span>
  );
}

export const MarketplaceReportSalesView: React.FC<{ initialTab?: DetailTabKey }> = ({
  initialTab,
}) => {
  const { currentUser, hijriCalendarMap, pushToast } = useRetailStore();
  const { language } = useLanguage();
  const isEn = language === 'en';
  const canImport = canUserImportData(currentUser?.permissions);
  const canExport = currentUser?.permissions.canExport ?? false;

  // Persistent Dataset
  const [dataset, setDataset] = useState<MarketplaceSalesDataset>(() =>
    readMarketplaceSalesDataset()
  );

  useEffect(() => {
    let active = true;
    const syncLatest = () => {
      void hydrateMarketplaceSalesDatasetFromApi().then((loaded) => {
        if (active) setDataset(loaded);
      });
    };
    syncLatest();
    const onLocalUpdate = () => {
      if (active) setDataset(readMarketplaceSalesDataset());
    };
    const onFocusOrVisible = () => {
      if (document.visibilityState === 'visible') syncLatest();
    };
    window.addEventListener(MARKETPLACE_SALES_UPDATED_EVENT, onLocalUpdate);
    window.addEventListener('mdmkt:global-refresh', syncLatest);
    window.addEventListener('mdmkt:remote-sync', onLocalUpdate);
    window.addEventListener('focus', onFocusOrVisible);
    document.addEventListener('visibilitychange', onFocusOrVisible);
    const poll = window.setInterval(onFocusOrVisible, 30000);
    return () => {
      active = false;
      window.removeEventListener(MARKETPLACE_SALES_UPDATED_EVENT, onLocalUpdate);
      window.removeEventListener('mdmkt:global-refresh', syncLatest);
      window.removeEventListener('mdmkt:remote-sync', onLocalUpdate);
      window.removeEventListener('focus', onFocusOrVisible);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
      window.clearInterval(poll);
    };
  }, []);

  // Global Filter States: Per-Date Range + MTD (H-1) Preset + Chart MtM/DtD Mode
  const defaultMtdH1 = useMemo(() => getDefaultMtdH1Range(), []);
  const [calendarMode, setCalendarMode] = useState<MarketplaceCalendarMode>('masehi');
  const [periodPreset, setPeriodPreset] = useState<MarketplacePeriodPreset>('mtd');
  const [startDateISO, setStartDateISO] = useState<string>(defaultMtdH1.startISO);
  const [endDateISO, setEndDateISO] = useState<string>(defaultMtdH1.endISO);
  const [trendMode, setTrendMode] = useState<MarketplaceTrendMode>('mtm');
  const [channelFilter, setChannelFilter] = useState<MarketplaceChannelFilter>('all');
  const [orderStatusMode, setOrderStatusMode] = useState<MarketplaceOrderStatusMode>('paid');
  const didInitDatesRef = useRef(false);

  useEffect(() => {
    if (didInitDatesRef.current || dataset.dailyRecords.length === 0) return;
    didInitDatesRef.current = true;
    const yesterdayISO = getYesterdayISO();
    const latest = dataset.dailyRecords.reduce(
      (max, r) => (r.dateISO > max ? r.dateISO : max),
      ''
    );
    if (!latest) return;
    const y = Number(latest.slice(0, 4));
    const m = Number(latest.slice(5, 7));
    const d = Number(latest.slice(8, 10));
    const ym = latest.slice(0, 7);
    const recsInLatestMonth = dataset.dailyRecords.filter((r) => r.dateISO.slice(0, 7) === ym);
    const isSingleRowMonth = recsInLatestMonth.length === 1 && d === 1;
    const lastDayOfMon = new Date(Date.UTC(y, m, 0)).getUTCDate();
    let resolvedEnd = isSingleRowMonth
      ? `${ym}-${String(lastDayOfMon).padStart(2, '0')}`
      : latest;
    if (resolvedEnd > yesterdayISO && resolvedEnd.slice(0, 7) === yesterdayISO.slice(0, 7)) {
      resolvedEnd = yesterdayISO;
    }
    setEndDateISO(resolvedEnd);
    setStartDateISO(`${resolvedEnd.slice(0, 7)}-01`);
    setPeriodPreset('mtd');
  }, [dataset.dailyRecords]);

  // Active Detail Table Tab + Search / Sort / Pagination
  const [channelMenuOpen, setChannelMenuOpen] = useState(false);
  const [masterTargetStore, setMasterTargetStore] = useState<MasterTargetStoreData>(() =>
    readMasterTargetStore('marketplace')
  );
  const [mpTargetStore, setMpTargetStore] = useState<MpTargetStoreMap>({});

  useEffect(() => {
    void hydrateMasterTargetFromApi('marketplace').then(() => {
      setMasterTargetStore(readMasterTargetStore('marketplace'));
    });
    void loadMpTargetStore().then((s) => setMpTargetStore(s));

    const onMasterUpdate = () => setMasterTargetStore(readMasterTargetStore('marketplace'));
    const onMpTargetUpdate = () => {
      void loadMpTargetStore().then((s) => setMpTargetStore(s));
    };
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, onMasterUpdate);
    window.addEventListener(MP_TARGET_SYNC_EVENT, onMpTargetUpdate);
    return () => {
      window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, onMasterUpdate);
      window.removeEventListener(MP_TARGET_SYNC_EVENT, onMpTargetUpdate);
    };
  }, []);
  const channelTriggerRef = useRef<HTMLButtonElement | null>(null);
  const channelPopoverRef = useRef<HTMLDivElement | null>(null);
  const [channelMenuPos, setChannelMenuPos] = useState<{ top: number; left: number; width: number }>({
    top: 0,
    left: 0,
    width: 240,
  });

  useEffect(() => {
    if (!channelMenuOpen) return;
    const onDown = (e: MouseEvent) => {
      const t = e.target as Node;
      if (
        channelPopoverRef.current &&
        !channelPopoverRef.current.contains(t) &&
        channelTriggerRef.current &&
        !channelTriggerRef.current.contains(t)
      ) {
        setChannelMenuOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setChannelMenuOpen(false);
    };
    window.addEventListener('mousedown', onDown);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onDown);
      window.removeEventListener('keydown', onKey);
    };
  }, [channelMenuOpen]);

  const [activeTab, setActiveTab] = useState<DetailTabKey>(initialTab ?? 'sales');
  useEffect(() => {
    if (initialTab) setActiveTab(initialTab);
  }, [initialTab]);
  const [tableSearch, setTableSearch] = useState('');
  const [skuStatusFilter, setSkuStatusFilter] = useState<'all' | 'Normal' | 'Diarsipkan'>('all');
  const [contentTypeFilter, setContentTypeFilter] = useState<'all' | MarketplaceContentType>('all');
  const [sortCol, setSortCol] = useState<string>('sortKey');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [page, setPage] = useState<number>(1);

  // Import Modal State
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [showImportModal, setShowImportModal] = useState(false);
  const [importChannel, setImportChannel] = useState<MarketplaceChannel>('shopee');
  const [importPreviews, setImportPreviews] = useState<MarketplaceImportPreview[]>([]);
  const [isApplyingImport, setIsApplyingImport] = useState(false);

  // Delete Revision Modal State
  const [showDeleteModal, setShowDeleteModal] = useState(false);
  const [deleteChannel, setDeleteChannel] = useState<MarketplaceChannelFilter>('all');
  const defaultDelRange = (() => {
    const { year, month } = getCurrentYearMonth();
    return getMonthStartEndISO(year, month);
  })();
  const [deleteStartISO, setDeleteStartISO] = useState(defaultDelRange.startISO);
  const [deleteEndISO, setDeleteEndISO] = useState(defaultDelRange.endISO);
  const [isDeleting, setIsDeleting] = useState(false);

  // Fee Rate Policy Modal State (Custom Yearly Reference Rates: 2024 / 2025 / 2026 per Channel)
  const [showFeeRateModal, setShowFeeRateModal] = useState(false);
  const [feeRateChannel, setFeeRateChannel] = useState<MarketplaceChannel>('shopee');
  const [feeRateDraft, setFeeRateDraft] = useState<Record<number, MarketplaceYearFeeRate>>({});
  const [isSavingFeeRate, setIsSavingFeeRate] = useState(false);

  // Actual Monthly Cost Edit Modal State (Direct Input/Correction per Period & Channel)
  const [editCostTarget, setEditCostTarget] = useState<{
    channel: MarketplaceChannel;
    monthNum: number;
    label: string;
    lyYear: number;
    tyYear: number;
    netSalesLy: number;
    netSalesTy: number;
  } | null>(null);
  const [editCostYearMode, setEditCostYearMode] = useState<'ty' | 'ly'>('ty');
  const [editCostForm, setEditCostForm] = useState({
    ty: { adminFee: 0, shippingServiceFee: 0, promoVoucherFee: 0, adsFee: 0, otherFee: 0 },
    ly: { adminFee: 0, shippingServiceFee: 0, promoVoucherFee: 0, adsFee: 0, otherFee: 0 },
  });
  const [isSavingManualCost, setIsSavingManualCost] = useState(false);
  const [selectedDailyHourlyDate, setSelectedDailyHourlyDate] = useState<string>('');

  // Toggle Gregorian (Masehi) <-> Hijriyah LY comparison (matches Report Sales Perform:
  // keeps Gregorian TY dates & converts LY comparison dates via Master > Kalender)
  const handleSwitchCalendarMode = (nextMode: MarketplaceCalendarMode) => {
    if (nextMode === calendarMode) return;
    setCalendarMode(nextMode);
    setPage(1);
  };

  // Switch MTD vs YTD preset cleanly anchored to selected endDateISO
  const handleSelectPeriodPreset = (preset: 'mtd' | 'ytd') => {
    setPeriodPreset(preset);
    const anchorEnd = endDateISO || '2026-11-30';
    if (preset === 'mtd') {
      setStartDateISO(`${anchorEnd.slice(0, 7)}-01`);
    } else {
      setStartDateISO(`${anchorEnd.slice(0, 4)}-01-01`);
      setTrendMode('mtm');
    }
    setPage(1);
  };

  const handleChangeDateRange = (nextStart: string, nextEnd: string) => {
    if (!nextStart || !nextEnd) return;
    const [safeStart, safeEnd] =
      nextStart <= nextEnd ? [nextStart, nextEnd] : [nextEnd, nextStart];
    setStartDateISO(safeStart);
    setEndDateISO(safeEnd);
    if (safeStart === `${safeEnd.slice(0, 7)}-01`) {
      setPeriodPreset('mtd');
    } else if (safeStart === `${safeEnd.slice(0, 4)}-01-01`) {
      setPeriodPreset('ytd');
    } else {
      setPeriodPreset('custom');
    }
    setPage(1);
  };

  // Core Memoized Analytics (Masehi / Hijriyah via Master > Kalender + Per-Date MTD / YTD + MtM / DtD)
  const analytics = useMemo(
    () =>
      computeMarketplaceSalesAnalytics({
        dataset,
        calendarMode,
        periodPreset,
        startDateISO,
        endDateISO,
        channelFilter,
        orderStatusMode,
        language,
        hijriCalendarMap,
      }),
    [
      dataset,
      calendarMode,
      periodPreset,
      startDateISO,
      endDateISO,
      channelFilter,
      orderStatusMode,
      language,
      hijriCalendarMap,
    ]
  );

  // Daily Sales (SPD, TCD, STD, APC) + Hourly Tinjauan Penjualan memoized data
  const dailySalesBundle = useMemo(() => {
    const hourlyByDate = new Map<string, NonNullable<MarketplaceSalesDataset['hourlyRecords']>>();
    for (const h of dataset.hourlyRecords ?? []) {
      if (channelFilter !== 'all') {
        const norm = h.channel === 'shopee' ? 'shopee' : 'tokopedia';
        const filtNorm = channelFilter === 'shopee' ? 'shopee' : 'tokopedia';
        if (norm !== filtNorm) continue;
      }
      const list = hourlyByDate.get(h.dateISO) ?? [];
      list.push(h);
      hourlyByDate.set(h.dateISO, list);
    }

    const rows = (dataset.dailyRecords ?? [])
      .filter((r) => {
        if (r.dateISO < startDateISO || r.dateISO > endDateISO) return false;
        if (channelFilter !== 'all') {
          const norm = r.channel === 'shopee' ? 'shopee' : 'tokopedia';
          const filtNorm = channelFilter === 'shopee' ? 'shopee' : 'tokopedia';
          if (norm !== filtNorm) return false;
        }
        return true;
      })
      .map((r) => {
        const tcd = r.visitors || 0;
        const std = r.readyOrders ?? (r.buyers > 0 ? r.buyers : r.paidOrders) ?? 0;
        const spd = r.readySales ?? r.netSales ?? 0;
        const apc = r.apcOverride ?? (std > 0 ? Math.round(spd / std) : 0);
        const cvrPct = tcd > 0 ? (std / tcd) * 100 : r.conversionRatePct || 0;
        const hList = hourlyByDate.get(r.dateISO) ?? [];
        return {
          id: r.id,
          dateISO: r.dateISO,
          channel: r.channel,
          tcd,
          std,
          spd,
          apc,
          cvrPct,
          ordersCreated: r.grossOrders || 0,
          grossSales: r.grossSales || 0,
          hourlyCount: hList.length,
        };
      })
      .sort((a, b) => b.dateISO.localeCompare(a.dateISO));

    let totalTcd = 0;
    let totalStd = 0;
    let totalSpd = 0;
    let totalCreated = 0;
    for (const r of rows) {
      totalTcd += r.tcd;
      totalStd += r.std;
      totalSpd += r.spd;
      totalCreated += r.ordersCreated;
    }
    const dayCount = Math.max(1, rows.length);
    const avgApc = totalStd > 0 ? Math.round(totalSpd / totalStd) : 0;
    const avgCvr = totalTcd > 0 ? (totalStd / totalTcd) * 100 : 0;

    const availableHourlyDates = Array.from(hourlyByDate.keys()).sort().reverse();
    const activeHourlyDate =
      selectedDailyHourlyDate && hourlyByDate.has(selectedDailyHourlyDate)
        ? selectedDailyHourlyDate
        : availableHourlyDates[0] || '';
    const hourlyRows = (hourlyByDate.get(activeHourlyDate) ?? [])
      .slice()
      .sort((a, b) => a.hourStr.localeCompare(b.hourStr));
    const maxHourlySpd = Math.max(1, ...hourlyRows.map((h) => h.spd));

    return {
      rows,
      totalTcd,
      totalStd,
      totalSpd,
      totalCreated,
      avgApc,
      avgCvr,
      avgSpdPerDay: Math.round(totalSpd / dayCount),
      avgTcdPerDay: Math.round(totalTcd / dayCount),
      activeHourlyDate,
      hourlyRows,
      maxHourlySpd,
    };
  }, [dataset.dailyRecords, dataset.hourlyRecords, startDateISO, endDateISO, channelFilter, selectedDailyHourlyDate]);

  // Reset pagination & sort on tab/filter changes
  useEffect(() => {
    setPage(1);
    if (activeTab === 'sales' || activeTab === 'costs') {
      setSortCol('sortKey');
      setSortDir('asc');
    } else if (activeTab === 'sku') {
      setSortCol('netSalesTy');
      setSortDir('desc');
    } else {
      setSortCol('revenueTy');
      setSortDir('desc');
    }
  }, [activeTab, calendarMode, periodPreset, startDateISO, endDateISO, channelFilter, orderStatusMode]);

  const toggleSort = (col: string) => {
    if (sortCol === col) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortCol(col);
      setSortDir(col === 'label' || col === 'sortKey' || col === 'productName' || col === 'skuCode' ? 'asc' : 'desc');
    }
  };

  const renderSortIcon = (col: string) => {
    if (sortCol !== col) return <ArrowUpDown className="w-3 h-3 opacity-40" />;
    return sortDir === 'asc' ? (
      <ArrowUp className="w-3 h-3 text-[#3B2314] dark:text-indigo-400" />
    ) : (
      <ArrowDown className="w-3 h-3 text-[#3B2314] dark:text-indigo-400" />
    );
  };

  // Filtered & Sorted Rows per Tab
  const filteredSalesRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    const list = q
      ? analytics.salesRows.filter(
          (r) => r.label.toLowerCase().includes(q) || r.channel.toLowerCase().includes(q)
        )
      : analytics.salesRows;
    return [...list].sort((a, b) => {
      const av = (a as unknown as Record<string, unknown>)[sortCol];
      const bv = (b as unknown as Record<string, unknown>)[sortCol];
      const cmp =
        typeof av === 'number' && typeof bv === 'number'
          ? av - bv
          : String(av ?? '').localeCompare(String(bv ?? ''));
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [analytics.salesRows, tableSearch, sortCol, sortDir]);

  const filteredCostRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    const list = q
      ? analytics.costRows.filter(
          (r) => r.label.toLowerCase().includes(q) || r.channel.toLowerCase().includes(q)
        )
      : analytics.costRows;
    return [...list].sort((a, b) => {
      const av = (a as unknown as Record<string, unknown>)[sortCol];
      const bv = (b as unknown as Record<string, unknown>)[sortCol];
      const cmp =
        typeof av === 'number' && typeof bv === 'number'
          ? av - bv
          : String(av ?? '').localeCompare(String(bv ?? ''));
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [analytics.costRows, tableSearch, sortCol, sortDir]);

  const filteredSkuRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    const list = analytics.skuRows.filter((r) => {
      if (skuStatusFilter !== 'all' && r.status !== skuStatusFilter) return false;
      if (!q) return true;
      return (
        r.skuCode.toLowerCase().includes(q) ||
        r.productName.toLowerCase().includes(q) ||
        r.channel.toLowerCase().includes(q)
      );
    });
    return [...list].sort((a, b) => {
      const av = (a as unknown as Record<string, unknown>)[sortCol];
      const bv = (b as unknown as Record<string, unknown>)[sortCol];
      const cmp =
        typeof av === 'number' && typeof bv === 'number'
          ? av - bv
          : String(av ?? '').localeCompare(String(bv ?? ''));
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [analytics.skuRows, tableSearch, skuStatusFilter, sortCol, sortDir]);

  const filteredContentRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    const list = analytics.contentRows.filter((r) => {
      if (contentTypeFilter !== 'all' && r.contentType !== contentTypeFilter) return false;
      if (!q) return true;
      return (
        r.title.toLowerCase().includes(q) ||
        r.contentType.toLowerCase().includes(q) ||
        r.channel.toLowerCase().includes(q)
      );
    });
    return [...list].sort((a, b) => {
      const av = (a as unknown as Record<string, unknown>)[sortCol];
      const bv = (b as unknown as Record<string, unknown>)[sortCol];
      const cmp =
        typeof av === 'number' && typeof bv === 'number'
          ? av - bv
          : String(av ?? '').localeCompare(String(bv ?? ''));
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [analytics.contentRows, tableSearch, contentTypeFilter, sortCol, sortDir]);

  const [expandedSalesPeriods, setExpandedSalesPeriods] = useState<Set<string>>(() => new Set());
  const toggleSalesPeriod = (periodKey: string) => {
    setExpandedSalesPeriods((prev) => {
      const next = new Set(prev);
      if (next.has(periodKey)) next.delete(periodKey);
      else next.add(periodKey);
      return next;
    });
  };

  // Grouped Period Totals (Shopee + Tokped / TikTok) with expandable per-platform children
  const groupedSalesRows = useMemo(() => {
    type SalesRowItem = (typeof filteredSalesRows)[number];
    const map = new Map<
      string,
      {
        periodKey: string;
        sortKey: string;
        label: string;
        isActiveMtd: boolean;
        lyRangeLabel?: string;
        children: SalesRowItem[];
      }
    >();

    for (const r of filteredSalesRows) {
      const ymMatch = String(r.sortKey || '').match(/^\d{4}-\d{2}/);
      const pk = (r.label || '').trim() || (ymMatch ? ymMatch[0] : r.sortKey);
      let grp = map.get(pk);
      if (!grp) {
        grp = {
          periodKey: pk,
          sortKey: ymMatch ? ymMatch[0] : r.sortKey,
          label: r.label,
          isActiveMtd: Boolean(r.isActiveMtd),
          lyRangeLabel: r.lyRangeLabel,
          children: [],
        };
        map.set(pk, grp);
      } else {
        if (r.isActiveMtd) grp.isActiveMtd = true;
        if (!grp.lyRangeLabel && r.lyRangeLabel) grp.lyRangeLabel = r.lyRangeLabel;
      }
      grp.children.push(r);
    }

    const combined = Array.from(map.values()).map((grp) => {
      // Order children consistently: Shopee first, then Tokped / TikTok
      const children = [...grp.children].sort((a, b) => {
        if (a.channel === b.channel) return 0;
        if (a.channel === 'shopee') return -1;
        if (b.channel === 'shopee') return 1;
        return a.channel.localeCompare(b.channel);
      });

      const grossSalesTy = children.reduce((s, r) => s + r.grossSalesTy, 0);
      const netSalesTy = children.reduce((s, r) => s + r.netSalesTy, 0);
      const netSalesLy = children.reduce((s, r) => s + r.netSalesLy, 0);
      const salesYoYPct =
        netSalesLy > 0
          ? ((netSalesTy - netSalesLy) / netSalesLy) * 100
          : netSalesTy > 0
            ? 100
            : null;
      const cancelReturnTy = children.reduce((s, r) => s + r.cancelReturnTy, 0);
      const cancelReturnLy = children.reduce((s, r) => s + r.cancelReturnLy, 0);
      const ordersTy = children.reduce((s, r) => s + r.ordersTy, 0);
      const ordersLy = children.reduce((s, r) => s + r.ordersLy, 0);
      const visitorsTy = children.reduce((s, r) => s + r.visitorsTy, 0);
      const visitorsLy = children.reduce((s, r) => s + r.visitorsLy, 0);
      const conversionTy = visitorsTy > 0 ? (ordersTy / visitorsTy) * 100 : 0;
      const conversionLy = visitorsLy > 0 ? (ordersLy / visitorsLy) * 100 : 0;
      const aovTy = ordersTy > 0 ? netSalesTy / ordersTy : 0;
      const aovLy = ordersLy > 0 ? netSalesLy / ordersLy : 0;
      const repeatRateTy =
        ordersTy > 0
          ? children.reduce((s, r) => s + r.repeatRateTy * r.ordersTy, 0) / ordersTy
          : 0;
      const repeatRateLy =
        ordersLy > 0
          ? children.reduce((s, r) => s + r.repeatRateLy * r.ordersLy, 0) / ordersLy
          : 0;

      return {
        key: `grp::${grp.periodKey}`,
        periodKey: grp.periodKey,
        sortKey: grp.sortKey,
        label: grp.label,
        channel: 'all',
        isActiveMtd: grp.isActiveMtd,
        lyRangeLabel: grp.lyRangeLabel,
        grossSalesTy,
        netSalesTy,
        netSalesLy,
        salesYoYPct,
        cancelReturnTy,
        cancelReturnLy,
        ordersTy,
        ordersLy,
        visitorsTy,
        visitorsLy,
        conversionTy,
        conversionLy,
        aovTy,
        aovLy,
        repeatRateTy,
        repeatRateLy,
        children,
      };
    });

    return combined.sort((a, b) => {
      const av = (a as unknown as Record<string, unknown>)[sortCol];
      const bv = (b as unknown as Record<string, unknown>)[sortCol];
      const cmp =
        typeof av === 'number' && typeof bv === 'number'
          ? av - bv
          : String(av ?? '').localeCompare(String(bv ?? ''));
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [filteredSalesRows, sortCol, sortDir]);

  const allSalesPeriodsExpanded =
    groupedSalesRows.length > 0 &&
    groupedSalesRows.every((g) => expandedSalesPeriods.has(g.periodKey));
  const toggleAllSalesPeriods = () => {
    if (allSalesPeriodsExpanded) {
      setExpandedSalesPeriods(new Set());
    } else {
      setExpandedSalesPeriods(new Set(groupedSalesRows.map((g) => g.periodKey)));
    }
  };

  const activeTotalCount =
    activeTab === 'sales'
      ? groupedSalesRows.length
      : activeTab === 'costs'
        ? filteredCostRows.length
        : activeTab === 'sku'
          ? filteredSkuRows.length
          : filteredContentRows.length;

  const pagedSales = useMemo(
    () => groupedSalesRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [groupedSalesRows, page]
  );
  const pagedCosts = useMemo(
    () => filteredCostRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filteredCostRows, page]
  );
  const pagedSkus = useMemo(
    () => filteredSkuRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filteredSkuRows, page]
  );
  const pagedContent = useMemo(
    () => filteredContentRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filteredContentRows, page]
  );

  // SKU & Content Grand Totals
  const skuGrandTotal = useMemo(() => {
    let views = 0;
    let clicks = 0;
    let qtyTy = 0;
    let qtyLy = 0;
    let netTy = 0;
    let netLy = 0;
    filteredSkuRows.forEach((r) => {
      views += r.views;
      clicks += r.clicks;
      qtyTy += r.qtyTy;
      qtyLy += r.qtyLy;
      netTy += r.netSalesTy;
      netLy += r.netSalesLy;
    });
    return {
      views,
      clicks,
      ctrPct: views > 0 ? (clicks / views) * 100 : 0,
      qtyTy,
      qtyLy,
      netTy,
      netLy,
      yoyPct: netLy > 0 ? ((netTy - netLy) / netLy) * 100 : netTy > 0 ? 100 : null,
    };
  }, [filteredSkuRows]);

  const contentGrandTotal = useMemo(() => {
    let views = 0;
    let clicks = 0;
    let atc = 0;
    let orders = 0;
    let revTy = 0;
    let revLy = 0;
    filteredContentRows.forEach((r) => {
      views += r.views;
      clicks += r.clicks;
      atc += r.addToCart;
      orders += r.orders;
      revTy += r.revenueTy;
      revLy += r.revenueLy;
    });
    return {
      views,
      clicks,
      atc,
      orders,
      revTy,
      revLy,
      yoyPct: revLy > 0 ? ((revTy - revLy) / revLy) * 100 : revTy > 0 ? 100 : null,
    };
  }, [filteredContentRows]);

  // Handlers: Upload, Apply Upsert, Delete, Export
  const handleSelectFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const parsedList: MarketplaceImportPreview[] = [];
    for (let i = 0; i < files.length; i++) {
      try {
        const res = await parseMarketplaceReportFile(files[i], importChannel);
        if (
          res.dailyRecords.length === 0 &&
          res.skuRecords.length === 0 &&
          res.contentRecords.length === 0
        ) {
          pushToast(
            `${files[i].name}: ${isEn ? 'No recognizable marketplace sales rows found.' : 'Tidak ditemukan baris data penjualan marketplace yang valid.'}`,
            'warning'
          );
          continue;
        }
        parsedList.push(res);
      } catch (err) {
        pushToast(
          `${files[i].name}: ${err instanceof Error ? err.message : 'Format file tidak valid'}`,
          'warning'
        );
      }
    }
    if (parsedList.length > 0) {
      setImportPreviews((prev) => [...prev, ...parsedList]);
    }
  };

  const handleApplyImports = async () => {
    if (importPreviews.length === 0 || isApplyingImport) return;
    setIsApplyingImport(true);
    try {
      await globalLoading.track('Memproses Data...', async (setProgress) => {
        setProgress(25);
        let working = dataset;
        let totalDaily = 0;
        let totalSkus = 0;
        let totalContent = 0;
        for (let i = 0; i < importPreviews.length; i++) {
          working = upsertMarketplaceImport(working, importPreviews[i]);
          totalDaily += importPreviews[i].dailyRecords.length;
          totalSkus += importPreviews[i].skuRecords.length;
          totalContent += importPreviews[i].contentRecords.length;
        }
        setProgress(70);
        const saveRes = await writeMarketplaceSalesDataset(working);
        setDataset(working);

        // Auto-sync active date range & channel filter so newly uploaded records immediately appear in the report tables
        const importedChannels = new Set<MarketplaceChannel>();
        let importedMinISO = '';
        let importedMaxISO = '';
        for (const pv of importPreviews) {
          for (const d of pv.dailyRecords) {
            importedChannels.add(d.channel);
            if (!importedMinISO || d.dateISO < importedMinISO) importedMinISO = d.dateISO;
            if (!importedMaxISO || d.dateISO > importedMaxISO) importedMaxISO = d.dateISO;
          }
        }
        if (importedMaxISO) {
          const isOutsideCurrentRange =
            importedMaxISO < startDateISO || importedMinISO > endDateISO;
          const isNewerThanCurrentEnd = importedMaxISO > endDateISO;
          if (isOutsideCurrentRange || isNewerThanCurrentEnd) {
            const yr = importedMaxISO.slice(0, 4);
            setEndDateISO(importedMaxISO);
            setStartDateISO(`${yr}-01-01`);
            setPeriodPreset('ytd');
          }
        }
        if (importedChannels.size > 0 && channelFilter !== 'all') {
          if (importedChannels.size > 1 || !importedChannels.has(channelFilter)) {
            setChannelFilter(
              importedChannels.size === 1 ? Array.from(importedChannels)[0] : 'all'
            );
          }
        }
        setTableSearch('');
        setPage(1);

        setImportPreviews([]);
        setShowImportModal(false);
        setProgress(100);
        pushToast(
          isEn
            ? `Imported ${totalDaily} daily rows, ${totalSkus} SKUs, ${totalContent} content rows (${saveRes.syncedToDb ? 'PostgreSQL synced' : 'saved locally'}).`
            : `Import berhasil: ${totalDaily} data harian, ${totalSkus} SKU, ${totalContent} konten (Upsert deduplikasi aktif · ${saveRes.syncedToDb ? 'tersinkron ke PostgreSQL' : 'tersimpan lokal'}).`,
          'success'
        );
      });
    } finally {
      setIsApplyingImport(false);
    }
  };

  const handleConfirmDelete = async () => {
    if (isDeleting) return;
    setIsDeleting(true);
    try {
      await globalLoading.track('Memproses Data...', async (setProgress) => {
        setProgress(40);
        const { nextDataset, deletedDailyCount } = deleteMarketplaceRecordsByFilter(dataset, {
          channel: deleteChannel,
          startISO: deleteStartISO,
          endISO: deleteEndISO,
        });
        await writeMarketplaceSalesDataset(nextDataset);
        setDataset(nextDataset);
        setShowDeleteModal(false);
        setProgress(100);
        pushToast(
          isEn
            ? `Deleted ${deletedDailyCount} daily records for selected filter.`
            : `${deletedDailyCount} baris data harian pada rentang & channel terpilih berhasil dihapus.`,
          'info'
        );
      });
    } finally {
      setIsDeleting(false);
    }
  };

  const handleRestoreDemoData = async () => {
    await globalLoading.track('Memproses Data...', async (setProgress) => {
      setProgress(45);
      const demo = generateMarketplaceDemoDataset();
      await writeMarketplaceSalesDataset(demo);
      setDataset(demo);
      setProgress(100);
      pushToast(
        isEn ? 'Sample marketplace dataset restored.' : 'Data simulasi demo marketplace berhasil dimuat ulang.',
        'info'
      );
    });
  };

  const handleOpenFeeRateModal = (ch: MarketplaceChannel = channelFilter === 'all' ? 'shopee' : channelFilter) => {
    setFeeRateChannel(ch);
    setFeeRateDraft({
      2024: { ...getFeeRateForChannelYear(ch, 2024, dataset.feeRateConfig) },
      2025: { ...getFeeRateForChannelYear(ch, 2025, dataset.feeRateConfig) },
      2026: { ...getFeeRateForChannelYear(ch, 2026, dataset.feeRateConfig) },
    });
    setShowFeeRateModal(true);
  };

  const handleSwitchFeeRateChannel = (ch: MarketplaceChannel) => {
    setFeeRateChannel(ch);
    setFeeRateDraft({
      2024: { ...getFeeRateForChannelYear(ch, 2024, dataset.feeRateConfig) },
      2025: { ...getFeeRateForChannelYear(ch, 2025, dataset.feeRateConfig) },
      2026: { ...getFeeRateForChannelYear(ch, 2026, dataset.feeRateConfig) },
    });
  };

  const handleSaveFeeRateConfig = async () => {
    if (isSavingFeeRate) return;
    setIsSavingFeeRate(true);
    try {
      const nextCfg: MarketplaceFeeRateConfig = {
        ...(dataset.feeRateConfig ?? {}),
        [feeRateChannel]: {
          ...(dataset.feeRateConfig?.[feeRateChannel] ?? {}),
          '2024': feeRateDraft[2024],
          '2025': feeRateDraft[2025],
          '2026': feeRateDraft[2026],
        },
      };
      const nextDataset: MarketplaceSalesDataset = {
        ...dataset,
        updatedAtISO: new Date().toISOString(),
        feeRateConfig: nextCfg,
      };
      await writeMarketplaceSalesDataset(nextDataset);
      setDataset(nextDataset);
      setShowFeeRateModal(false);
      pushToast(
        isEn
          ? `Fee rates for ${feeRateChannel === 'shopee' ? 'Shopee' : 'Tokped / TikTok'} saved & applied to estimated periods.`
          : `Tarif referensi biaya ${feeRateChannel === 'shopee' ? 'Shopee' : 'Tokped / TikTok'} (2024–2026) berhasil disimpan ke database.`,
        'success'
      );
    } finally {
      setIsSavingFeeRate(false);
    }
  };

  const handleResetFeeRateDefaults = () => {
    const def = DEFAULT_YEARLY_FEE_RATES[feeRateChannel];
    setFeeRateDraft({
      2024: { ...def[2024] },
      2025: { ...def[2025] },
      2026: { ...def[2026] },
    });
  };

  const handleOpenEditCostModal = (row: MarketplaceCostRow) => {
    if (row.channel === 'all' || !row.periodMonthNum) return;
    setEditCostTarget({
      channel: row.channel,
      monthNum: row.periodMonthNum,
      label: row.label,
      lyYear: analytics.effectiveYear - 1,
      tyYear: analytics.effectiveYear,
      netSalesLy: row.netSalesLy,
      netSalesTy: row.netSalesTy,
    });
    setEditCostYearMode('ty');
    setEditCostForm({
      ty: {
        adminFee: Math.round(row.adminFee),
        shippingServiceFee: Math.round(row.shippingServiceFee),
        promoVoucherFee: Math.round(row.promoVoucherFee),
        adsFee: Math.round(row.adsFee),
        otherFee: Math.round(row.otherFee),
      },
      ly: {
        adminFee: Math.round(row.adminFeeLy),
        shippingServiceFee: Math.round(row.shippingServiceFeeLy),
        promoVoucherFee: Math.round(row.promoVoucherFeeLy),
        adsFee: Math.round(row.adsFeeLy),
        otherFee: Math.round(row.otherFeeLy),
      },
    });
  };

  const handleSaveManualActualCost = async () => {
    if (!editCostTarget || isSavingManualCost) return;
    setIsSavingManualCost(true);
    try {
      const mm = String(editCostTarget.monthNum).padStart(2, '0');
      let working = dataset;
      if (editCostTarget.netSalesTy > 0 || Object.values(editCostForm.ty).some((v) => v > 0)) {
        working = upsertManualActualPeriodCosts(working, {
          channel: editCostTarget.channel,
          periodYM: `${editCostTarget.tyYear}-${mm}`,
          ...editCostForm.ty,
        });
      }
      if (editCostTarget.netSalesLy > 0 || Object.values(editCostForm.ly).some((v) => v > 0)) {
        working = upsertManualActualPeriodCosts(working, {
          channel: editCostTarget.channel,
          periodYM: `${editCostTarget.lyYear}-${mm}`,
          ...editCostForm.ly,
        });
      }
      await writeMarketplaceSalesDataset(working);
      setDataset(working);
      setEditCostTarget(null);
      pushToast(
        isEn
          ? `Actual fees for ${editCostTarget.label} saved to database.`
          : `Biaya aktual periode ${editCostTarget.label} (${editCostTarget.channel.toUpperCase()}) berhasil disimpan sebagai data Aktual.`,
        'success'
      );
    } finally {
      setIsSavingManualCost(false);
    }
  };

  const handleExportReport = async () => {
    if (!canExport) {
      pushToast(isEn ? 'Export permission required.' : 'Akun Anda tidak memiliki izin export.', 'warning');
      return;
    }
    const modeLbl = periodPreset === 'mtd' ? 'MTD' : periodPreset === 'ytd' ? 'YTD' : 'Custom';
    const meta = `Kalender: ${calendarMode === 'hijriyah' ? 'Hijriyah' : 'Masehi'} | Periode (${modeLbl}): ${analytics.effectiveStartISO} s.d. ${analytics.effectiveEndISO} | Channel: ${channelFilter.toUpperCase()} | Status: ${orderStatusMode === 'paid' ? 'Pesanan Dibayar (Net)' : 'Pesanan Dibuat (Gross)'}`;
    await exportMarketplaceReportXLSX(analytics, meta);
    pushToast(
      isEn ? 'Marketplace Sales Report (.xlsx) exported.' : 'Laporan Marketplace Sales (.xlsx) berhasil diexport.',
      'success'
    );
  };

  const { kpis } = analytics;
  const TH_STICKY =
    'sticky top-0 z-20 px-3 py-2.5 font-bold whitespace-nowrap bg-[#DDD5B8]/80 dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-[#C9BE98] dark:border-slate-700';

  const kpiTargets = useMemo(() => {
    const startISO = analytics.effectiveStartISO;
    const endISO = analytics.effectiveEndISO;
    if (!startISO || !endISO || startISO > endISO) {
      return { ns: 0, orders: 0, fees: 0, settlement: 0, visitors: 0 };
    }
    const sY = Number(startISO.slice(0, 4));
    const sM = Number(startISO.slice(5, 7));
    const eY = Number(endISO.slice(0, 4));
    const eM = Number(endISO.slice(5, 7));
    let totalNs = 0;
    let totalOrders = 0;
    let totalFees = 0;
    let totalSettlement = 0;
    let totalVisitors = 0;

    let cy = sY;
    let cm = sM;
    let guard = 0;
    while ((cy < eY || (cy === eY && cm <= eM)) && guard < 48) {
      guard += 1;
      const ym = `${String(cy).padStart(4, '0')}-${String(cm).padStart(2, '0')}`;
      const daysInMon = new Date(Date.UTC(cy, cm, 0)).getUTCDate();
      const monStart = `${ym}-01`;
      const monEnd = `${ym}-${String(daysInMon).padStart(2, '0')}`;
      const overlapStart = startISO > monStart ? startISO : monStart;
      const overlapEnd = endISO < monEnd ? endISO : monEnd;
      const activeDays =
        overlapStart <= overlapEnd
          ? Math.round(
              (Date.parse(`${overlapEnd}T00:00:00Z`) - Date.parse(`${overlapStart}T00:00:00Z`)) /
                86400000
            ) + 1
          : 0;
      const ratio = daysInMon > 0 ? Math.min(1, Math.max(0, activeDays / daysInMon)) : 0;

      if (ratio > 0) {
        const yearData = masterTargetStore.years[String(cy)];
        if (yearData) {
          const scope =
            channelFilter === 'all'
              ? 'all'
              : channelFilter === 'shopee'
                ? { branchId: 'mp-shopee' }
                : { branchId: 'mp-tiktok' };
          const col = computeBudgetMonthColumn({
            yearData,
            year: cy,
            monthCode: String(cm).padStart(2, '0') as MonthCode,
            branches: MARKETPLACE_PLATFORM_BRANCHES,
            scope,
            channel: 'marketplace',
          });
          totalNs += col.ns * ratio;
          totalOrders += col.struk * ratio;
        }

        const periodData = mpTargetStore[ym];
        if (periodData) {
          const rawRows =
            channelFilter === 'all'
              ? [...(periodData.shopee || []), ...(periodData.tokpedTiktok || [])]
              : channelFilter === 'shopee'
                ? periodData.shopee || []
                : periodData.tokpedTiktok || [];
          let monFees = 0;
          let monSales = 0;
          let monVisitors = 0;
          for (const raw of rawRows) {
            const c = computeMpTargetRow(raw);
            monFees += c.totalCost;
            monSales += c.targetSales;
            monVisitors += c.targetVisitor;
          }
          totalFees += monFees * ratio;
          totalSettlement += Math.max(0, monSales - monFees) * ratio;
          totalVisitors += monVisitors * ratio;
        }
      }

      cm += 1;
      if (cm > 12) {
        cm = 1;
        cy += 1;
      }
    }

    return {
      ns: Math.round(totalNs),
      orders: Math.round(totalOrders),
      fees: Math.round(totalFees),
      settlement: Math.round(totalSettlement),
      visitors: Math.round(totalVisitors),
    };
  }, [analytics.effectiveStartISO, analytics.effectiveEndISO, masterTargetStore, mpTargetStore, channelFilter]);

  const formatGrowthPctSigned = (pct: number | null | undefined): string => {
    if (pct === null || pct === undefined || !Number.isFinite(pct)) return '-';
    const sign = pct > 0 ? '+' : '';
    return `${sign}${pct.toFixed(1).replace('.', ',')}%`;
  };

  const renderMarketplaceKpiCard = (opts: {
    label: string;
    subtitle: string;
    icon: React.ReactNode;
    iconBgClass: string;
    mainValue: string;
    mainValueClass?: string;
    targetLabel: string;
    targetValue: string;
    lmLabel: string;
    lmValue: string;
    lyLabel: string;
    lyValue: string;
    achievementPct: number | null;
    hasTarget: boolean;
    growthLmPct: number | null | undefined;
    growthLyPct: number | null | undefined;
    inverseColor?: boolean;
  }) => {
    const achMet =
      opts.hasTarget &&
      opts.achievementPct !== null &&
      (opts.inverseColor ? opts.achievementPct <= 100 : opts.achievementPct >= 100);

    const renderGrowthBlock = (pct: number | null | undefined, vsLabel: string) => {
      const hasVal = pct !== null && pct !== undefined && Number.isFinite(pct);
      const isUp = hasVal && pct >= 0;
      const isGood = hasVal ? (opts.inverseColor ? pct <= 0 : pct >= 0) : false;
      const textColor = !hasVal
        ? 'text-slate-400 dark:text-slate-500'
        : isGood
          ? 'text-emerald-600 dark:text-emerald-400'
          : 'text-rose-600 dark:text-rose-400';

      return (
        <div className="border-l border-[#EFE9D4] dark:border-slate-800 pl-3">
          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
            {isEn ? 'Growth' : 'Pertumbuhan'}
          </div>
          <div className="flex items-center gap-0.5 mt-0.5">
            {hasVal &&
              (isUp ? (
                <ArrowUpRight className={`w-3.5 h-3.5 shrink-0 ${textColor}`} />
              ) : (
                <ArrowDownRight className={`w-3.5 h-3.5 shrink-0 ${textColor}`} />
              ))}
            <span className={`text-sm font-bold font-mono-num tabular-nums ${textColor}`}>
              {formatGrowthPctSigned(pct)}
            </span>
          </div>
          <div className="text-[10px] font-medium text-[#7A6A22]/80 dark:text-slate-500 mt-0.5">
            {vsLabel}
          </div>
        </div>
      );
    };

    return (
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs flex flex-col justify-between gap-3.5">
        <div>
          <div className="flex items-center justify-between gap-3 mb-3">
            <div className="flex items-center gap-2.5 min-w-0">
              <div
                className={`w-9 h-9 rounded-full flex items-center justify-center shrink-0 border ${opts.iconBgClass}`}
              >
                {opts.icon}
              </div>
              <div className="min-w-0">
                <div className="text-xs sm:text-sm font-semibold text-[#3B2314] dark:text-slate-100 truncate">
                  {opts.label}
                </div>
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-500 truncate">
                  {opts.subtitle}
                </div>
              </div>
            </div>

            <div
              className={`text-xl sm:text-2xl font-bold font-mono-num tabular-nums tracking-tight whitespace-nowrap ${
                opts.mainValueClass ?? 'text-[#3B2314] dark:text-white'
              }`}
            >
              {opts.mainValue}
            </div>
          </div>

          <div className="mt-3 pt-3 border-t border-[#EFE9D4] dark:border-slate-800/80 space-y-1.5 text-xs">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[#7A6A22] dark:text-slate-400">{opts.targetLabel}</span>
              <span className="font-mono-num tabular-nums font-semibold text-[#3B2314] dark:text-slate-200">
                {opts.targetValue}
              </span>
            </div>
            <div className="flex items-center justify-between gap-2">
              <span className="text-[#7A6A22] dark:text-slate-400">{opts.lmLabel}</span>
              <span className="font-mono-num tabular-nums font-semibold text-[#3B2314] dark:text-slate-200">
                {opts.lmValue}
              </span>
            </div>
            <div className="flex items-center justify-between gap-2">
              <span className="text-[#7A6A22] dark:text-slate-400">{opts.lyLabel}</span>
              <span className="font-mono-num tabular-nums font-semibold text-[#3B2314] dark:text-slate-200">
                {opts.lyValue}
              </span>
            </div>
          </div>
        </div>

        <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 grid grid-cols-3 gap-2">
          <div>
            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">Achievement</div>
            <div
              className={`text-sm font-bold font-mono-num tabular-nums mt-0.5 ${
                !opts.hasTarget || opts.achievementPct === null
                  ? 'text-slate-400 dark:text-slate-500'
                  : achMet
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-rose-600 dark:text-rose-400'
              }`}
            >
              {opts.hasTarget && opts.achievementPct !== null
                ? `${opts.achievementPct.toFixed(1).replace('.', ',')}%`
                : '-'}
            </div>
            <div className="text-[10px] font-medium text-[#7A6A22]/80 dark:text-slate-500 mt-0.5">
              VS Target
            </div>
          </div>

          {renderGrowthBlock(opts.growthLmPct, 'VS LM')}
          {renderGrowthBlock(opts.growthLyPct, 'VS LY')}
        </div>
      </div>
    );
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Page Header & Action Bar */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h1 className="font-display text-xl sm:text-2xl font-bold text-[#3B2314] dark:text-white tracking-tight">
                {isEn ? 'Marketplace Sales Report' : 'Report Sales Marketplace'}
              </h1>
              <span
                className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${
                  dataset.isSampleData
                    ? 'bg-amber-50 border-amber-200 text-amber-800 dark:bg-amber-950/50 dark:border-amber-800 dark:text-amber-300'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-700 dark:bg-emerald-950/50 dark:border-emerald-800 dark:text-emerald-300'
                }`}
              >
                <CheckCircle2 className="w-3 h-3" />
                {dataset.isSampleData
                  ? isEn
                    ? 'Sample Data (2025–2026)'
                    : 'Data Simulasi (2025–2026)'
                  : isEn
                    ? `Live Data (${dataset.dailyRecords.length} rows)`
                    : `Data Aktual (${dataset.dailyRecords.length} baris)`}
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <TableRefreshButton />
            {canImport && (
              <button
                type="button"
                onClick={() => {
                  setImportPreviews([]);
                  setShowImportModal(true);
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold shadow-xs transition-colors"
              >
                <Upload className="w-3.5 h-3.5 text-[#D4A017] dark:text-white" />
                + Import Report Marketplace (.xlsx / .csv)
              </button>
            )}

            <button
              type="button"
              onClick={() =>
                void downloadMarketplaceTemplateXLSX(
                  channelFilter === 'all' ? 'shopee' : channelFilter
                )
              }
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {isEn ? 'Download Template' : 'Download Template'}
            </button>

            {canImport && (
              <button
                type="button"
                onClick={() => setShowDeleteModal(true)}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-rose-200 dark:border-rose-800/70 bg-rose-50/70 hover:bg-rose-100 dark:bg-rose-950/40 dark:hover:bg-rose-900/50 text-xs font-semibold text-rose-700 dark:text-rose-300 transition-colors"
              >
                <Trash2 className="w-3.5 h-3.5" />
                {isEn ? 'Delete Data' : 'Hapus Data'}
              </button>
            )}

            <button
              type="button"
              onClick={() => void handleExportReport()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-emerald-600 dark:hover:bg-emerald-500 text-white text-xs font-semibold transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              {isEn ? 'Export Report (.xlsx)' : 'Export Laporan (.xlsx)'}
            </button>
          </div>
        </div>

        {/* Global Control Bar: Masehi|Hijriyah, Year/Month, Granularity, Channel, Status */}
        <div className="pt-3.5 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2.5">
            {/* Switcher Masehi | Hijriyah */}
            <div className="inline-flex p-0.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold">
              <button
                type="button"
                onClick={() => handleSwitchCalendarMode('masehi')}
                className={`inline-flex items-center gap-1 px-3 py-1.5 rounded-lg transition-colors ${
                  calendarMode === 'masehi'
                    ? 'bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                <Calendar className="w-3.5 h-3.5" />
                {isEn ? 'Gregorian' : 'Masehi'}
              </button>
              <button
                type="button"
                onClick={() => handleSwitchCalendarMode('hijriyah')}
                className={`inline-flex items-center gap-1 px-3 py-1.5 rounded-lg transition-colors ${
                  calendarMode === 'hijriyah'
                    ? 'bg-[#3B2314] text-[#D4A017] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                Hijriyah
              </button>
            </div>

            {/* Single-Button Date Range Picker (1 Klik Pilih Periode Awal & Akhir) */}
            <SingleCalendarRangePicker
              startDate={analytics.effectiveStartISO}
              endDate={analytics.effectiveEndISO}
              onChangeRange={handleChangeDateRange}
              prefixLabel={isEn ? 'Period:' : 'Periode:'}
              align="left"
              locale={isEn ? 'en' : 'id'}
              buttonClassName="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-xs font-bold text-[#3B2314] dark:text-white hover:border-[#7A6A22] dark:hover:border-[#F9A602] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            />

            {/* Mode Pilihan: Month to Date (MTD) | Year to Date (YTD) */}
            <div
              className="inline-flex p-0.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold"
              role="group"
              aria-label="Mode Periode MTD atau YTD"
            >
              <button
                type="button"
                onClick={() => handleSelectPeriodPreset('mtd')}
                title={
                  isEn
                    ? 'Month to Date: 1st of selected month up to selected end date'
                    : 'Month to Date: Tanggal 1 bulan terpilih s.d. tanggal periode yang dipilih'
                }
                className={`px-3 py-1.5 rounded-lg transition-colors cursor-pointer ${
                  periodPreset === 'mtd'
                    ? 'bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-[#111111] font-bold shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                Month to Date
              </button>
              <button
                type="button"
                onClick={() => handleSelectPeriodPreset('ytd')}
                title={
                  isEn
                    ? 'Year to Date: Jan 1st up to selected end date'
                    : 'Year to Date: Otomatis 1 Januari s.d. tanggal periode yang dipilih'
                }
                className={`px-3 py-1.5 rounded-lg transition-colors cursor-pointer ${
                  periodPreset === 'ytd'
                    ? 'bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-[#111111] font-bold shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                Year to Date
              </button>
            </div>

            {calendarMode === 'hijriyah' && (
              <span
                title={
                  isEn
                    ? 'LY comparison dates are mapped via Master > Calendar (Hijriyah LY conversion)'
                    : 'Tanggal pembanding LY dikonversi ke Hijriyah dari menu Master > Kalender'
                }
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-800/70 text-[11px] font-semibold text-amber-800 dark:text-amber-300 font-mono-num"
              >
                <Calendar className="w-3.5 h-3.5 shrink-0" />
                <span>
                  {isEn ? 'LY Hijri Range:' : 'Pembanding LY (H):'} {analytics.lyComparisonRangeText}
                </span>
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            {/* Channel Filter (Custom Theme-Aware Portal Popover) */}
            <button
              ref={channelTriggerRef}
              type="button"
              onClick={() => {
                if (channelTriggerRef.current) {
                  const rect = channelTriggerRef.current.getBoundingClientRect();
                  const width = Math.max(rect.width, 232);
                  setChannelMenuPos({
                    top: rect.bottom + 6,
                    left: Math.max(12, Math.min(rect.left, window.innerWidth - width - 12)),
                    width,
                  });
                }
                setChannelMenuOpen((v) => !v);
              }}
              aria-label="Filter Channel Marketplace"
              aria-expanded={channelMenuOpen}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-white transition-colors cursor-pointer whitespace-nowrap"
            >
              <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
              <span>
                {channelFilter === 'all'
                  ? isEn
                    ? 'All Marketplaces (Combined)'
                    : 'Semua Marketplace (Gabungan)'
                  : MARKETPLACE_CHANNELS.find((c) => c.id === channelFilter)?.label ??
                    channelFilter}
              </span>
              <ChevronDown
                className={`w-3.5 h-3.5 opacity-70 transition-transform ${
                  channelMenuOpen ? 'rotate-180' : ''
                }`}
              />
            </button>

            {channelMenuOpen &&
              typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={channelPopoverRef}
                  style={{
                    position: 'fixed',
                    top: channelMenuPos.top,
                    left: channelMenuPos.left,
                    width: channelMenuPos.width,
                    zIndex: 9999,
                  }}
                  className="rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-1.5 space-y-0.5"
                >
                  {[
                    {
                      id: 'all' as MarketplaceChannelFilter,
                      label: isEn ? 'All Marketplaces (Combined)' : 'Semua Marketplace (Gabungan)',
                      colorHex: '#F9A602',
                    },
                    ...MARKETPLACE_CHANNELS.map((c) => ({
                      id: c.id as MarketplaceChannelFilter,
                      label: c.label,
                      colorHex: c.colorHex,
                    })),
                  ].map((opt) => {
                    const isSelected = channelFilter === opt.id;
                    return (
                      <button
                        key={opt.id}
                        type="button"
                        onClick={() => {
                          setChannelFilter(opt.id);
                          setChannelMenuOpen(false);
                        }}
                        className={`w-full flex items-center justify-between gap-2 px-2.5 py-2 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                          isSelected
                            ? 'bg-[#FAF5E4] dark:bg-[#F9A602]/20 text-[#3B2314] dark:text-[#F9A602]'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                        }`}
                      >
                        <span className="inline-flex items-center gap-2 truncate">
                          <span
                            className="w-2 h-2 rounded-full shrink-0"
                            style={{ backgroundColor: opt.colorHex }}
                          />
                          <span className="truncate">{opt.label}</span>
                        </span>
                        {isSelected && <Check className="w-3.5 h-3.5 shrink-0" />}
                      </button>
                    );
                  })}
                </div>,
                document.body
              )}

            {/* Order Status Toggle */}
            <div className="inline-flex p-0.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold">
              <button
                type="button"
                onClick={() => setOrderStatusMode('paid')}
                className={`px-2.5 py-1.5 rounded-lg transition-colors ${
                  orderStatusMode === 'paid'
                    ? 'bg-[#DDD5B8] text-[#3B2314] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                {isEn ? 'Paid (Net)' : 'Pesanan Dibayar (Net)'}
              </button>
              <button
                type="button"
                onClick={() => setOrderStatusMode('created')}
                className={`px-2.5 py-1.5 rounded-lg transition-colors ${
                  orderStatusMode === 'created'
                    ? 'bg-[#DDD5B8] text-[#3B2314] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                {isEn ? 'Created (Gross)' : 'Pesanan Dibuat (Gross)'}
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* 6 KPI Cards with Target, LM, LY, Achievement & Growth (%) */}
      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
        {/* KPI 1: Net Sales */}
        {renderMarketplaceKpiCard({
          label:
            orderStatusMode === 'created'
              ? isEn
                ? 'Gross Sales (Created)'
                : 'Gross Sales (Pesanan Dibuat)'
              : isEn
                ? 'Net Sales (Paid Orders)'
                : 'Net Sales (Pesanan Dibayar)',
          subtitle: `Net/Gross: ${kpis.sales.netToGrossPct.toFixed(1)}% · ${analytics.periodSubtitle}`,
          icon: <ShoppingBag className="w-4 h-4 text-[#D4A017] dark:text-indigo-400" />,
          iconBgClass: 'bg-[#FAF6EF] dark:bg-indigo-950/60 border-[#E8E2CC] dark:border-indigo-800/60',
          mainValue: formatIDR(Math.round(kpis.sales.ty)),
          targetLabel: 'NS Target',
          targetValue: kpiTargets.ns > 0 ? formatIDR(kpiTargets.ns) : '-',
          lmLabel: 'NS LM',
          lmValue: (kpis.sales.lm ?? 0) > 0 ? formatIDR(Math.round(kpis.sales.lm ?? 0)) : '-',
          lyLabel: 'NS LY',
          lyValue: kpis.sales.ly > 0 ? formatIDR(Math.round(kpis.sales.ly)) : '-',
          achievementPct: kpiTargets.ns > 0 ? (kpis.sales.ty / kpiTargets.ns) * 100 : null,
          hasTarget: kpiTargets.ns > 0,
          growthLmPct: kpis.sales.momPct,
          growthLyPct: kpis.sales.yoyPct,
        })}

        {/* KPI 2: Net Settlement */}
        {renderMarketplaceKpiCard({
          label: isEn ? 'Net Settlement (Payout)' : 'Dana Cair Bersih (Net Settlement)',
          subtitle: `Settlement Rate: ${kpis.netSettlement.settlementRatePct.toFixed(1)}%`,
          icon: <Wallet className="w-4 h-4 text-emerald-700 dark:text-emerald-400" />,
          iconBgClass: 'bg-emerald-50 dark:bg-emerald-950/50 border-emerald-200 dark:border-emerald-800/60',
          mainValue: formatIDR(Math.round(kpis.netSettlement.ty)),
          mainValueClass: 'text-emerald-700 dark:text-emerald-400',
          targetLabel: 'Settlement Target',
          targetValue: kpiTargets.settlement > 0 ? formatIDR(kpiTargets.settlement) : '-',
          lmLabel: 'Settlement LM',
          lmValue:
            (kpis.netSettlement.lm ?? 0) > 0
              ? formatIDR(Math.round(kpis.netSettlement.lm ?? 0))
              : '-',
          lyLabel: 'Settlement LY',
          lyValue: kpis.netSettlement.ly > 0 ? formatIDR(Math.round(kpis.netSettlement.ly)) : '-',
          achievementPct:
            kpiTargets.settlement > 0 ? (kpis.netSettlement.ty / kpiTargets.settlement) * 100 : null,
          hasTarget: kpiTargets.settlement > 0,
          growthLmPct: kpis.netSettlement.momPct,
          growthLyPct: kpis.netSettlement.yoyPct,
        })}

        {/* KPI 3: Total Marketplace Fees (lower is better!) */}
        {renderMarketplaceKpiCard({
          label: isEn ? 'Total Marketplace Fees' : 'Total Biaya Marketplace',
          subtitle: `Ratio: ${kpis.totalCost.costRatioPct.toFixed(1)}%${
            kpis.totalCost.costRatioLyPct > 0
              ? ` (${kpis.totalCost.costRatioPct - kpis.totalCost.costRatioLyPct >= 0 ? '+' : ''}${(
                  kpis.totalCost.costRatioPct - kpis.totalCost.costRatioLyPct
                ).toFixed(1)} pp vs LY)`
              : ''
          }`,
          icon: <Percent className="w-4 h-4 text-rose-600 dark:text-rose-400" />,
          iconBgClass: 'bg-rose-50 dark:bg-rose-950/50 border-rose-200 dark:border-rose-800/60',
          mainValue: formatIDR(Math.round(kpis.totalCost.ty)),
          mainValueClass: 'text-rose-600 dark:text-rose-400',
          targetLabel: 'Fees Target',
          targetValue: kpiTargets.fees > 0 ? formatIDR(kpiTargets.fees) : '-',
          lmLabel: 'Fees LM',
          lmValue:
            (kpis.totalCost.lm ?? 0) > 0
              ? `${formatIDR(Math.round(kpis.totalCost.lm ?? 0))} (${(
                  kpis.totalCost.costRatioLmPct ?? 0
                ).toFixed(1)}%)`
              : '-',
          lyLabel: 'Fees LY',
          lyValue:
            kpis.totalCost.ly > 0
              ? `${formatIDR(Math.round(kpis.totalCost.ly))} (${kpis.totalCost.costRatioLyPct.toFixed(1)}%)`
              : '-',
          achievementPct: kpiTargets.fees > 0 ? (kpis.totalCost.ty / kpiTargets.fees) * 100 : null,
          hasTarget: kpiTargets.fees > 0,
          growthLmPct: kpis.totalCost.momPct,
          growthLyPct: kpis.totalCost.yoyPct,
          inverseColor: true,
        })}

        {/* KPI 4: Cancellations & Returns (lower is better!) */}
        {renderMarketplaceKpiCard({
          label: isEn ? 'Cancelled & Returned Orders' : 'Pesanan Batal & Retur',
          subtitle: `${kpis.cancelReturn.cancelOrdersTy.toLocaleString('id-ID')} ${
            isEn ? 'orders' : 'pesanan'
          } · Cancel Rate: ${kpis.cancelReturn.cancelRatePct.toFixed(1)}%`,
          icon: <AlertTriangle className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
          iconBgClass: 'bg-amber-50 dark:bg-amber-950/50 border-amber-200 dark:border-amber-800/60',
          mainValue: formatIDR(Math.round(kpis.cancelReturn.ty)),
          targetLabel: 'Batal/Retur Target',
          targetValue: '-',
          lmLabel: 'Batal/Retur LM',
          lmValue:
            (kpis.cancelReturn.lm ?? 0) > 0
              ? formatIDR(Math.round(kpis.cancelReturn.lm ?? 0))
              : '-',
          lyLabel: 'Batal/Retur LY',
          lyValue: kpis.cancelReturn.ly > 0 ? formatIDR(Math.round(kpis.cancelReturn.ly)) : '-',
          achievementPct: null,
          hasTarget: false,
          growthLmPct: kpis.cancelReturn.momPct,
          growthLyPct: kpis.cancelReturn.yoyPct,
          inverseColor: true,
        })}

        {/* KPI 5: Total Orders & AOV */}
        {renderMarketplaceKpiCard({
          label: isEn ? 'Total Orders & Basket Size (AOV)' : 'Total Pesanan & Basket Size (AOV)',
          subtitle: `AOV: ${formatIDR(Math.round(kpis.ordersAov.aovTy))} (${
            isEn ? 'Paid/Created' : 'Per Pesanan'
          })`,
          icon: <Receipt className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />,
          iconBgClass: 'bg-[#FAF6EF] dark:bg-indigo-950/50 border-[#E8E2CC] dark:border-indigo-800/60',
          mainValue: kpis.ordersAov.ty.toLocaleString('id-ID'),
          targetLabel: 'Orders Target',
          targetValue: kpiTargets.orders > 0 ? kpiTargets.orders.toLocaleString('id-ID') : '-',
          lmLabel: 'Orders LM',
          lmValue:
            (kpis.ordersAov.lm ?? 0) > 0
              ? `${Math.round(kpis.ordersAov.lm ?? 0).toLocaleString('id-ID')} (AOV: ${formatIDR(
                  Math.round(kpis.ordersAov.aovLm ?? 0)
                )})`
              : '-',
          lyLabel: 'Orders LY',
          lyValue:
            kpis.ordersAov.ly > 0
              ? `${kpis.ordersAov.ly.toLocaleString('id-ID')} (AOV: ${formatIDR(
                  Math.round(kpis.ordersAov.aovLy)
                )})`
              : '-',
          achievementPct: kpiTargets.orders > 0 ? (kpis.ordersAov.ty / kpiTargets.orders) * 100 : null,
          hasTarget: kpiTargets.orders > 0,
          growthLmPct: kpis.ordersAov.momPct,
          growthLyPct: kpis.ordersAov.yoyPct,
        })}

        {/* KPI 6: Visitors & Conversion Rate */}
        {renderMarketplaceKpiCard({
          label: isEn ? 'Visitors & Conversion Rate (%)' : 'Pengunjung & Tingkat Konversi (%)',
          subtitle: `CVR: ${kpis.visitorsConv.convTy.toFixed(2)}% · ${
            isEn ? 'Clicks' : 'Diklik'
          }: ${kpis.visitorsConv.clicksTy.toLocaleString('id-ID')}`,
          icon: <MousePointerClick className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
          iconBgClass: 'bg-sky-50 dark:bg-sky-950/50 border-sky-200 dark:border-sky-800/60',
          mainValue: kpis.visitorsConv.ty.toLocaleString('id-ID'),
          targetLabel: 'Visitors Target',
          targetValue: kpiTargets.visitors > 0 ? kpiTargets.visitors.toLocaleString('id-ID') : '-',
          lmLabel: 'Visitors LM',
          lmValue:
            (kpis.visitorsConv.lm ?? 0) > 0
              ? `${Math.round(kpis.visitorsConv.lm ?? 0).toLocaleString('id-ID')} (CVR: ${(
                  kpis.visitorsConv.convLm ?? 0
                ).toFixed(2)}%)`
              : '-',
          lyLabel: 'Visitors LY',
          lyValue:
            kpis.visitorsConv.ly > 0
              ? `${kpis.visitorsConv.ly.toLocaleString('id-ID')} (CVR: ${kpis.visitorsConv.convLy.toFixed(
                  2
                )}%)`
              : '-',
          achievementPct:
            kpiTargets.visitors > 0 ? (kpis.visitorsConv.ty / kpiTargets.visitors) * 100 : null,
          hasTarget: kpiTargets.visitors > 0,
          growthLmPct: kpis.visitorsConv.momPct,
          growthLyPct: kpis.visitorsConv.yoyPct,
        })}
      </div>

      {/* 2-Column Charts Grid */}
      <MarketplaceSalesCharts
        trendPoints={analytics.trendPoints}
        trendPointsMtM={analytics.trendPointsMtM}
        trendPointsDtD={analytics.trendPointsDtD}
        trendMtMSubtitle={analytics.trendMtMSubtitle}
        trendDtDSubtitle={analytics.trendDtDSubtitle}
        trendMode={trendMode}
        onTrendModeChange={setTrendMode}
        sourceBreakdown={analytics.sourceBreakdown}
        costBreakdown={analytics.costBreakdown}
        totalNetSalesTy={analytics.scopeSummary.netSalesTy}
        totalCostTy={analytics.scopeSummary.totalCostTy}
        totalSettlementTy={analytics.scopeSummary.netSettlementTy}
        periodSubtitle={analytics.periodSubtitle}
        language={language}
      />

      {/* 4 Sub-Tab Detail Tables */}
      <section className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          {/* 4 Sub-Tabs */}
          <div className="inline-flex flex-wrap p-1 rounded-xl bg-[#FAF6EF] dark:bg-slate-800/90 border border-[#E8E2CC] dark:border-slate-700 gap-1">
            {(
              [
                {
                  id: 'sales',
                  icon: Layers,
                  label: isEn ? '1. Sales Summary' : '1. Rekap Penjualan',
                },
                {
                  id: 'daily',
                  icon: Calendar,
                  label: isEn ? '2. Daily Sales' : '2. Daily Sales',
                },
                {
                  id: 'costs',
                  icon: Wallet,
                  label: isEn ? '3. Fees & Net Settlement' : '3. Biaya & Net Settlement',
                },
                {
                  id: 'sku',
                  icon: Package,
                  label: isEn ? '4. Product / SKU' : '4. Performa SKU',
                },
                {
                  id: 'content',
                  icon: Video,
                  label: isEn ? '5. Live, Video & Affiliate' : '5. Live, Video & Affiliate',
                },
              ] as const
            ).map((tab) => {
              const Icon = tab.icon;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveTab(tab.id)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                    activeTab === tab.id
                      ? 'bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-white shadow-xs'
                      : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" />
                  {tab.label}
                </button>
              );
            })}
          </div>

          {/* Table Search & Tab-Specific Filters */}
          <div className="flex flex-wrap items-center gap-2">
            {activeTab === 'sku' && (
              <ExcelColumnFilter
                variant="pill"
                label={isEn ? 'Status' : 'Status'}
                shortLabel="Status"
                options={[
                  { value: 'Normal', label: 'Normal' },
                  { value: 'Diarsipkan', label: isEn ? 'Archived' : 'Diarsipkan' },
                ]}
                selectedValues={skuStatusFilter === 'all' ? [] : [skuStatusFilter]}
                onApply={(vals, isAll) => {
                  setSkuStatusFilter(
                    isAll || vals.length !== 1
                      ? 'all'
                      : (vals[0] as 'Normal' | 'Diarsipkan')
                  );
                  setPage(1);
                }}
              />
            )}

            {activeTab === 'content' && (
              <ExcelColumnFilter
                variant="pill"
                label={isEn ? 'Content Channel' : 'Kanal Konten'}
                shortLabel={isEn ? 'Channel' : 'Kanal'}
                options={[
                  { value: 'live', label: 'Live Streaming' },
                  { value: 'video', label: 'Short Video' },
                  { value: 'affiliate', label: 'Affiliate' },
                ]}
                selectedValues={contentTypeFilter === 'all' ? [] : [contentTypeFilter]}
                onApply={(vals, isAll) => {
                  setContentTypeFilter(
                    isAll || vals.length !== 1 ? 'all' : (vals[0] as MarketplaceContentType)
                  );
                  setPage(1);
                }}
              />
            )}

            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={tableSearch}
                onChange={(e) => {
                  setTableSearch(e.target.value);
                  setPage(1);
                }}
                placeholder={
                  activeTab === 'sku'
                    ? isEn
                      ? 'Search SKU / product...'
                      : 'Cari kode / nama produk...'
                    : isEn
                      ? 'Search period / channel...'
                      : 'Cari periode / channel...'
                }
                className="pl-8 pr-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-white w-52 outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
              />
            </div>
          </div>
        </div>

        {/* TAB 1 — Rekap Penjualan (Harian / Mingguan / Bulanan / YTD) */}
        {activeTab === 'sales' && (
          <div className="max-h-[520px] overflow-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-left border-separate border-spacing-0 text-xs">
              <thead>
                <tr>
                  {[
                    { key: 'sortKey', label: isEn ? 'Period' : 'Periode', align: 'left' },
                    { key: 'channel', label: 'Channel', align: 'left' },
                    { key: 'grossSalesTy', label: 'Gross Sales (TY)', align: 'right' },
                    { key: 'netSalesTy', label: 'Net Sales (TY)', align: 'right' },
                    { key: 'netSalesLy', label: 'Net Sales (LY)', align: 'right' },
                    { key: 'salesYoYPct', label: 'Growth YoY (%)', align: 'right' },
                    { key: 'cancelReturnTy', label: 'Batal & Retur (TY / LY)', align: 'right' },
                    { key: 'ordersTy', label: 'Order (TY / LY)', align: 'right' },
                    { key: 'visitorsTy', label: isEn ? 'Visitors (TY / LY)' : 'Pengunjung (TY / LY)', align: 'right' },
                    { key: 'conversionTy', label: isEn ? 'CVR % (TY / LY)' : 'Konversi % (TY / LY)', align: 'right' },
                    { key: 'aovTy', label: 'AOV (TY / LY)', align: 'right' },
                    { key: 'repeatRateTy', label: 'Repeat Buyer % (TY / LY)', align: 'right' },
                  ].map((col) => (
                      <th
                      key={col.key}
                      className={`${TH_STICKY} ${col.align === 'right' ? 'text-right' : 'text-left'}`}
                    >
                      <div
                        className={`inline-flex items-center gap-1.5 ${
                          col.align === 'right' ? 'ml-auto justify-end w-full' : ''
                        }`}
                      >
                        {col.key === 'sortKey' && groupedSalesRows.length > 0 && (
                          <button
                            type="button"
                            onClick={toggleAllSalesPeriods}
                            title={
                              allSalesPeriodsExpanded
                                ? 'Tutup semua detail platform'
                                : 'Buka semua detail platform'
                            }
                            className="p-0.5 rounded hover:bg-[#DDD5B8]/80 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-300 transition-colors cursor-pointer"
                          >
                            {allSalesPeriodsExpanded ? (
                              <ChevronDown className="w-3.5 h-3.5" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5" />
                            )}
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => toggleSort(col.key)}
                          className={`inline-flex items-center gap-1 ${col.align === 'right' ? 'flex-row-reverse' : ''}`}
                        >
                          <span>{col.label}</span>
                          {renderSortIcon(col.key)}
                        </button>
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {pagedSales.map((grp) => {
                  const isExpanded = expandedSalesPeriods.has(grp.periodKey);
                  return (
                    <React.Fragment key={grp.key}>
                      <tr
                        onClick={() => toggleSalesPeriod(grp.periodKey)}
                        className={`cursor-pointer transition-colors ${
                          grp.isActiveMtd
                            ? 'bg-amber-50/70 dark:bg-amber-950/20 hover:bg-amber-100/60 dark:hover:bg-amber-950/35'
                            : 'hover:bg-[#FAF6EF] dark:hover:bg-slate-800/50'
                        }`}
                      >
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                          <div className="flex items-center gap-1.5">
                            <span className="inline-flex items-center justify-center w-4 h-4 rounded text-[#7A6A22] dark:text-amber-400 shrink-0">
                              {isExpanded ? (
                                <ChevronDown className="w-3.5 h-3.5" />
                              ) : (
                                <ChevronRight className="w-3.5 h-3.5" />
                              )}
                            </span>
                            <span>{grp.label}</span>
                            {grp.isActiveMtd && (
                              <span
                                title={`MTD: ${analytics.effectiveStartISO} s/d ${analytics.effectiveEndISO}`}
                                className="px-1.5 py-0.2 rounded text-[9px] font-bold uppercase bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-[#111111]"
                              >
                                MTD
                              </span>
                            )}
                          </div>
                          {calendarMode === 'hijriyah' && grp.lyRangeLabel && (
                            <div className="pl-5 text-[10px] font-normal font-mono-num text-amber-700 dark:text-amber-400">
                              LY (H): {grp.lyRangeLabel}
                            </div>
                          )}
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 whitespace-nowrap">
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-bold bg-[#DDD5B8]/60 text-[#5C4E0E] border-[#C9BE98] dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800/80">
                            All Platform ({grp.children.length})
                          </span>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-semibold whitespace-nowrap">
                          {formatIDR(Math.round(grp.grossSalesTy))}
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                          {formatIDR(Math.round(grp.netSalesTy))}
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                          {formatIDR(Math.round(grp.netSalesLy))}
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right whitespace-nowrap">
                          {renderYoYBadge(grp.salesYoYPct)}
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold text-amber-700 dark:text-amber-400">
                            {formatCompactIDR(grp.cancelReturnTy)}
                          </div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {formatCompactIDR(grp.cancelReturnLy)}
                          </div>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold">{grp.ordersTy.toLocaleString('id-ID')}</div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {grp.ordersLy.toLocaleString('id-ID')}
                          </div>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold">{grp.visitorsTy.toLocaleString('id-ID')}</div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {grp.visitorsLy.toLocaleString('id-ID')}
                          </div>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold">{grp.conversionTy.toFixed(2)}%</div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {grp.conversionLy.toFixed(2)}%
                          </div>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold">{formatIDR(Math.round(grp.aovTy))}</div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {formatIDR(Math.round(grp.aovLy))}
                          </div>
                        </td>
                        <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <div className="font-semibold">{grp.repeatRateTy.toFixed(1)}%</div>
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                            LY: {grp.repeatRateLy.toFixed(1)}%
                          </div>
                        </td>
                      </tr>

                      {isExpanded &&
                        grp.children.map((r) => {
                          const badge = CHANNEL_BADGE_MAP[r.channel as MarketplaceChannel];
                          return (
                            <tr
                              key={r.key}
                              className="bg-[#FDF9EC]/65 dark:bg-slate-900/70 hover:bg-[#FAF5E4] dark:hover:bg-slate-800/60"
                            >
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 pl-8 pr-3 py-1.5 text-[11px] font-medium text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                                ↳ {r.label}
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 whitespace-nowrap">
                                <span
                                  className={`px-2 py-0.5 rounded-md border text-[11px] font-semibold ${badge.className}`}
                                >
                                  {badge.label}
                                </span>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                {formatIDR(Math.round(r.grossSalesTy))}
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num font-semibold text-[#3B2314] dark:text-slate-200 whitespace-nowrap">
                                {formatIDR(Math.round(r.netSalesTy))}
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                                {formatIDR(Math.round(r.netSalesLy))}
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right whitespace-nowrap">
                                {renderYoYBadge(r.salesYoYPct)}
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold text-amber-700 dark:text-amber-400">
                                  {formatCompactIDR(r.cancelReturnTy)}
                                </div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {formatCompactIDR(r.cancelReturnLy)}
                                </div>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold">{r.ordersTy.toLocaleString('id-ID')}</div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {r.ordersLy.toLocaleString('id-ID')}
                                </div>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold">{r.visitorsTy.toLocaleString('id-ID')}</div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {r.visitorsLy.toLocaleString('id-ID')}
                                </div>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold">{r.conversionTy.toFixed(2)}%</div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {r.conversionLy.toFixed(2)}%
                                </div>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold">{formatIDR(Math.round(r.aovTy))}</div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {formatIDR(Math.round(r.aovLy))}
                                </div>
                              </td>
                              <td className="border-b border-[#EFE9D4] dark:border-slate-800/80 px-3 py-1.5 text-right font-mono-num whitespace-nowrap">
                                <div className="font-semibold">{r.repeatRateTy.toFixed(1)}%</div>
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                                  LY: {r.repeatRateLy.toFixed(1)}%
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                    </React.Fragment>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="bg-[#FAF6EF] dark:bg-slate-800/90 font-bold text-[#3B2314] dark:text-white">
                  <td colSpan={2} className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                    {analytics.salesTotal.label}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(analytics.salesTotal.grossSalesTy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(analytics.salesTotal.netSalesTy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(analytics.salesTotal.netSalesLy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right whitespace-nowrap">
                    {renderYoYBadge(analytics.salesTotal.salesYoYPct)}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(analytics.salesTotal.cancelReturnTy)}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {analytics.salesTotal.ordersTy.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {analytics.salesTotal.visitorsTy.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {analytics.salesTotal.conversionTy.toFixed(2)}%
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(analytics.salesTotal.aovTy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {analytics.salesTotal.repeatRateTy.toFixed(1)}%
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        {/* TAB 2 — Rincian Biaya Marketplace & Net Settlement (Grouped LY vs TY per Metric) */}
        {activeTab === 'costs' && (() => {
          const tyYrLbl = String(analytics.effectiveYear);
          const lyYrLbl =
            calendarMode === 'hijriyah'
              ? `${analytics.effectiveYear - 1} (LY H)`
              : `${analytics.effectiveYear - 1} (LY)`;

          const metricGroups: Array<{
            id: string;
            label: string;
            lyKey: keyof typeof analytics.costTotal;
            tyKey: keyof typeof analytics.costTotal;
            kind: 'idr' | 'pct';
            tyClass?: string;
            totTyClass?: string;
          }> = [
            {
              id: 'netSales',
              label: 'Net Sales',
              lyKey: 'netSalesLy',
              tyKey: 'netSalesTy',
              kind: 'idr',
              tyClass: 'text-[#3B2314] dark:text-white font-semibold',
            },
            {
              id: 'admin',
              label: isEn ? 'Admin / Comm.' : 'Biaya Admin / Komisi',
              lyKey: 'adminFeeLy',
              tyKey: 'adminFee',
              kind: 'idr',
              tyClass: 'text-red-600 dark:text-rose-400',
            },
            {
              id: 'shipping',
              label: isEn ? 'Shipping / Service' : 'Biaya Ongkir / Layanan',
              lyKey: 'shippingServiceFeeLy',
              tyKey: 'shippingServiceFee',
              kind: 'idr',
              tyClass: 'text-amber-700 dark:text-amber-400',
            },
            {
              id: 'promo',
              label: isEn ? 'Promo / Voucher' : 'Biaya Promo / Voucher',
              lyKey: 'promoVoucherFeeLy',
              tyKey: 'promoVoucherFee',
              kind: 'idr',
            },
            {
              id: 'ads',
              label: isEn ? 'Ads Spend' : 'Biaya Iklan (Ads)',
              lyKey: 'adsFeeLy',
              tyKey: 'adsFee',
              kind: 'idr',
            },
            {
              id: 'other',
              label: isEn ? 'Other Fees' : 'Biaya Lainnya',
              lyKey: 'otherFeeLy',
              tyKey: 'otherFee',
              kind: 'idr',
            },
            {
              id: 'totalCost',
              label: isEn ? 'Total Fees' : 'Total Biaya',
              lyKey: 'totalCostLy',
              tyKey: 'totalCostTy',
              kind: 'idr',
              tyClass: 'font-bold text-red-600 dark:text-rose-400',
              totTyClass: 'text-red-600 dark:text-rose-400',
            },
            {
              id: 'costRatio',
              label: isEn ? 'Fee Ratio %' : 'Rasio Biaya %',
              lyKey: 'costRatioLy',
              tyKey: 'costRatioTy',
              kind: 'pct',
              tyClass: 'font-semibold text-[#3B2314] dark:text-slate-100',
            },
            {
              id: 'netSettlement',
              label: 'Net Settlement',
              lyKey: 'netSettlementLy',
              tyKey: 'netSettlementTy',
              kind: 'idr',
              tyClass: 'font-bold text-slate-900 dark:text-emerald-400',
              totTyClass: 'text-slate-900 dark:text-emerald-400',
            },
          ];

          const fmtCellVal = (val: number, kind: 'idr' | 'pct') =>
            kind === 'pct' ? `${val.toFixed(1)}%` : formatIDR(Math.round(val));

          const cs = analytics.costSourceSummary;
          const totalTrackedDays = cs.actualDaysTy + cs.estimatedDaysTy + cs.actualDaysLy + cs.estimatedDaysLy;
          const totalEstimatedDays = cs.estimatedDaysTy + cs.estimatedDaysLy;
          const hasAnyEstimated = totalEstimatedDays > 0;
          const activePreviewChannel: MarketplaceChannel =
            channelFilter === 'all' ? 'shopee' : channelFilter;
          const rateLyPreview = getFeeRateForChannelYear(
            activePreviewChannel,
            analytics.effectiveYear - 1,
            dataset.feeRateConfig
          );
          const rateTyPreview = getFeeRateForChannelYear(
            activePreviewChannel,
            analytics.effectiveYear,
            dataset.feeRateConfig
          );
          const rateLySumPct =
            rateLyPreview.adminPct +
            rateLyPreview.shippingPct +
            rateLyPreview.promoPct +
            rateLyPreview.adsPct +
            rateLyPreview.otherPct;
          const rateTySumPct =
            rateTyPreview.adminPct +
            rateTyPreview.shippingPct +
            rateTyPreview.promoPct +
            rateTyPreview.adsPct +
            rateTyPreview.otherPct;
          const canInlineEditCosts = analytics.detailViewMode === 'monthly';

          return (
            <div className="space-y-3">
              {/* Cost Source Transparency Banner + Rate Policy & Actual Import Controls */}
              <div
                className={`rounded-xl border px-3.5 py-2.5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5 text-xs ${
                  hasAnyEstimated
                    ? 'bg-amber-50/90 dark:bg-amber-950/25 border-amber-200 dark:border-amber-800/60 text-amber-950 dark:text-amber-100'
                    : 'bg-emerald-50/80 dark:bg-emerald-950/25 border-emerald-200 dark:border-emerald-800/60 text-emerald-950 dark:text-emerald-100'
                }`}
              >
                <div className="flex items-start gap-2.5 min-w-0">
                  <Info className="w-4 h-4 shrink-0 mt-0.5 text-amber-600 dark:text-amber-400" />
                  <div className="space-y-0.5">
                    <div className="font-bold">
                      {hasAnyEstimated
                        ? isEn
                          ? `Fee Source: Year-Differentiated Reference Rates (${totalEstimatedDays}/${totalTrackedDays} records estimated — Income Statement not yet imported)`
                          : `Sumber Data Biaya: Tarif Referensi per Tahun (${totalEstimatedDays}/${totalTrackedDays} record estimasi — Laporan Penghasilan belum diimpor)`
                        : isEn
                          ? 'Fee Source: 100% Actual Imported / Verified Marketplace Costs'
                          : 'Sumber Data Biaya: 100% Data Aktual (Laporan Penghasilan / Input Terverifikasi)'}
                    </div>
                    <p className="text-[11px] opacity-85 leading-relaxed">
                      {hasAnyEstimated ? (
                        <>
                          Tarif referensi aktif ({activePreviewChannel.toUpperCase()}):{' '}
                          <strong>
                            {analytics.effectiveYear - 1}: ~{rateLySumPct.toFixed(1)}%
                            {rateLyPreview.orderProcessingFeeRp > 0
                              ? ` + Rp ${rateLyPreview.orderProcessingFeeRp.toLocaleString('id-ID')}/order`
                              : ''}
                          </strong>{' '}
                          →{' '}
                          <strong>
                            {analytics.effectiveYear}: ~{rateTySumPct.toFixed(1)}%
                            {rateTyPreview.orderProcessingFeeRp > 0
                              ? ` + Rp ${rateTyPreview.orderProcessingFeeRp.toLocaleString('id-ID')}/order`
                              : ''}
                          </strong>{' '}
                          (mencerminkan kenaikan biaya platform 2025 → 2026). Untuk angka 100% aktual, upload{' '}
                          <em>Laporan Penghasilan (Income Statement)</em> atau klik ikon{' '}
                          <Pencil className="w-3 h-3 inline -mt-0.5" /> pada baris periode.
                        </>
                      ) : (
                        <>
                          Seluruh biaya admin, layanan/ongkir, promo, iklan, dan net settlement pada periode ini bersumber dari data aktual yang diimpor atau diverifikasi langsung.
                        </>
                      )}
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => handleOpenFeeRateModal(activePreviewChannel)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-amber-300 dark:border-amber-700 bg-white dark:bg-slate-900 text-[#3B2314] dark:text-amber-200 hover:bg-amber-100/60 dark:hover:bg-amber-950/60 font-semibold text-[11px] transition-colors cursor-pointer"
                  >
                    <SlidersHorizontal className="w-3.5 h-3.5" />
                    {isEn ? 'Configure Yearly Fee Rates' : 'Atur Tarif Biaya (2025 vs 2026)'}
                  </button>
                  {canImport && (
                    <button
                      type="button"
                      onClick={() => {
                        setImportChannel(activePreviewChannel);
                        setShowImportModal(true);
                      }}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-[#E09500] text-white font-semibold text-[11px] transition-colors cursor-pointer"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      {isEn ? 'Import Income Statement' : 'Import Laporan Penghasilan'}
                    </button>
                  )}
                </div>
              </div>

              <div className="max-h-[540px] overflow-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-full text-left border-separate border-spacing-0 text-xs">
                <thead>
                  {/* Header Row 1: Period, Channel, Grouped Metric Headers (colSpan=2), Growth YoY, Action */}
                  <tr>
                    <th
                      rowSpan={2}
                      className={`sticky top-0 left-0 z-30 ${calendarMode === 'hijriyah' ? 'min-w-[172px]' : 'min-w-[118px]'} px-3 py-2 font-bold whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 text-left align-middle`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleSort('sortKey')}
                        className="inline-flex items-center gap-1"
                      >
                        <span>{isEn ? 'Period' : 'Periode'}</span>
                        {renderSortIcon('sortKey')}
                      </button>
                    </th>
                    <th
                      rowSpan={2}
                      className={`sticky top-0 ${calendarMode === 'hijriyah' ? 'left-[172px]' : 'left-[118px]'} z-30 min-w-[92px] px-3 py-2 font-bold whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 text-left align-middle shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleSort('channel')}
                        className="inline-flex items-center gap-1"
                      >
                        <span>Channel</span>
                        {renderSortIcon('channel')}
                      </button>
                    </th>
                    {metricGroups.map((grp) => (
                      <th
                        key={grp.id}
                        colSpan={2}
                        className="sticky top-0 z-20 px-3 py-1.5 font-bold whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 text-center"
                      >
                        {grp.label}
                      </th>
                    ))}
                    <th
                      rowSpan={2}
                      className="sticky top-0 z-20 px-3 py-2 font-bold whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 text-right align-middle"
                    >
                      <button
                        type="button"
                        onClick={() => toggleSort('settlementYoYPct')}
                        className="inline-flex items-center gap-1 ml-auto flex-row-reverse"
                      >
                        <span>{isEn ? 'Net Settlement YoY %' : 'Growth Net Cair YoY (%)'}</span>
                        {renderSortIcon('settlementYoYPct')}
                      </button>
                    </th>
                    {canInlineEditCosts && (
                      <th
                        rowSpan={2}
                        className="sticky top-0 z-20 px-2.5 py-2 font-bold whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 border-b border-[#C9BE98] dark:border-slate-700 text-center align-middle"
                      >
                        {isEn ? 'Actual' : 'Edit'}
                      </th>
                    )}
                  </tr>

                  {/* Header Row 2: 2025 (LY) | 2026 under each metric */}
                  <tr>
                    {metricGroups.map((grp) => (
                      <React.Fragment key={`${grp.id}-sub`}>
                        <th className="sticky top-[31px] z-20 px-2.5 py-1.5 text-[11px] font-semibold whitespace-nowrap bg-[#EFE8CE] dark:bg-slate-800/95 text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#DED5B8] dark:border-slate-700/70 text-right">
                          <button
                            type="button"
                            onClick={() => toggleSort(String(grp.lyKey))}
                            className="inline-flex items-center gap-1 ml-auto flex-row-reverse"
                          >
                            <span>{lyYrLbl}</span>
                            {renderSortIcon(String(grp.lyKey))}
                          </button>
                        </th>
                        <th className="sticky top-[31px] z-20 px-2.5 py-1.5 text-[11px] font-bold whitespace-nowrap bg-[#EFE8CE] dark:bg-slate-800/95 text-[#3B2314] dark:text-[#F9A602] border-b border-r border-[#C9BE98] dark:border-slate-700 text-right">
                          <button
                            type="button"
                            onClick={() => toggleSort(String(grp.tyKey))}
                            className="inline-flex items-center gap-1 ml-auto flex-row-reverse"
                          >
                            <span>{tyYrLbl}</span>
                            {renderSortIcon(String(grp.tyKey))}
                          </button>
                        </th>
                      </React.Fragment>
                    ))}
                  </tr>
                </thead>

                <tbody>
                  {pagedCosts.map((r) => {
                    const badge = CHANNEL_BADGE_MAP[r.channel as MarketplaceChannel];
                    const isBothActual =
                      (r.netSalesTy <= 0 || r.hasActualCostsTy) &&
                      (r.netSalesLy <= 0 || r.hasActualCostsLy) &&
                      (r.netSalesTy > 0 || r.netSalesLy > 0);
                    const ratioDiffPp =
                      r.netSalesTy > 0 && r.netSalesLy > 0 ? r.costRatioTy - r.costRatioLy : null;
                    return (
                      <tr
                        key={r.key}
                        className={`group ${
                          r.isActiveMtd
                            ? 'bg-amber-50/70 dark:bg-amber-950/20 hover:bg-amber-100/60 dark:hover:bg-amber-950/35'
                            : 'hover:bg-[#FAF6EF] dark:hover:bg-slate-800/50'
                        }`}
                      >
                        <td
                          className={`sticky left-0 z-10 ${
                            r.isActiveMtd
                              ? 'bg-amber-50 dark:bg-[#1E2226] group-hover:bg-amber-100/90 dark:group-hover:bg-amber-950/50'
                              : 'bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF6EF] dark:group-hover:bg-slate-800/90'
                          } border-b border-r border-[#EFE9D4] dark:border-slate-800 px-3 py-2 font-semibold text-[#3B2314] dark:text-white whitespace-nowrap`}
                        >
                          <div className="flex items-center gap-1.5">
                            <span>{r.label}</span>
                            {r.isActiveMtd && (
                              <span
                                title={`MTD: ${analytics.effectiveStartISO} s/d ${analytics.effectiveEndISO}`}
                                className="px-1.5 py-0.2 rounded text-[9px] font-bold uppercase bg-[#3B2314] text-[#FAF6EF] dark:bg-[#F9A602] dark:text-[#111111]"
                              >
                                MTD
                              </span>
                            )}
                            <span
                              title={
                                isBothActual
                                  ? 'Biaya aktual dari Laporan Penghasilan / Input Manual'
                                  : 'Menggunakan estimasi tarif referensi per tahun (2025 vs 2026)'
                              }
                              className={`px-1.5 py-0.2 rounded text-[9px] font-bold uppercase ${
                                isBothActual
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800'
                                  : 'bg-amber-50 text-amber-700 border border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800/70'
                              }`}
                            >
                              {isBothActual ? 'Aktual' : 'Est.'}
                            </span>
                          </div>
                          {calendarMode === 'hijriyah' && r.lyRangeLabel && (
                            <div className="text-[10px] font-normal font-mono-num text-amber-700 dark:text-amber-400 mt-0.5">
                              LY (H): {r.lyRangeLabel}
                            </div>
                          )}
                        </td>
                        <td
                          className={`sticky ${calendarMode === 'hijriyah' ? 'left-[172px]' : 'left-[118px]'} z-10 ${
                            r.isActiveMtd
                              ? 'bg-amber-50 dark:bg-[#1E2226] group-hover:bg-amber-100/90 dark:group-hover:bg-amber-950/50'
                              : 'bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF6EF] dark:group-hover:bg-slate-800/90'
                          } border-b border-r border-[#E8E2CC] dark:border-slate-700/80 px-3 py-2 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]`}
                        >
                          <span className={`px-2 py-0.5 rounded-md border text-[11px] font-semibold ${badge.className}`}>
                            {badge.label}
                          </span>
                        </td>
                        {metricGroups.map((grp) => {
                          const lyVal = Number(r[grp.lyKey] ?? 0);
                          const tyVal = Number(r[grp.tyKey] ?? 0);
                          return (
                            <React.Fragment key={`${r.key}-${grp.id}`}>
                              <td className="border-b border-r border-[#F3EFE0] dark:border-slate-800/70 px-2.5 py-2 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                                {fmtCellVal(lyVal, grp.kind)}
                              </td>
                              <td
                                className={`border-b border-r border-[#E8E2CC] dark:border-slate-700/80 px-2.5 py-2 text-right font-mono-num whitespace-nowrap ${
                                  grp.tyClass ?? 'text-[#3B2314] dark:text-slate-100'
                                }`}
                              >
                                {fmtCellVal(tyVal, grp.kind)}
                                {grp.id === 'costRatio' && ratioDiffPp !== null && (
                                  <span
                                    className={`ml-1.5 text-[10px] font-bold ${
                                      ratioDiffPp > 0.05
                                        ? 'text-rose-600 dark:text-rose-400'
                                        : ratioDiffPp < -0.05
                                          ? 'text-emerald-600 dark:text-emerald-400'
                                          : 'text-slate-400'
                                    }`}
                                  >
                                    ({ratioDiffPp >= 0 ? '+' : ''}
                                    {ratioDiffPp.toFixed(1)}pp)
                                  </span>
                                )}
                              </td>
                            </React.Fragment>
                          );
                        })}
                        <td className="border-b border-r border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right whitespace-nowrap">
                          {renderYoYBadge(r.settlementYoYPct)}
                        </td>
                        {canInlineEditCosts && (
                          <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-2 py-2 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleOpenEditCostModal(r)}
                              title={
                                isEn
                                  ? 'Input / Edit Actual Fees for this period'
                                  : 'Input / Koreksi Biaya Aktual untuk periode ini'
                              }
                              className="inline-flex items-center justify-center p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 hover:bg-[#F9A602] hover:text-white hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-300 transition-colors cursor-pointer"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>

                <tfoot>
                  <tr className="bg-[#FAF6EF] dark:bg-slate-800/95 font-bold text-[#3B2314] dark:text-white">
                    <td
                      colSpan={2}
                      className="sticky bottom-0 left-0 z-30 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]"
                    >
                      {analytics.costTotal.label}
                    </td>
                    {metricGroups.map((grp) => {
                      const lyTot = Number(analytics.costTotal[grp.lyKey] ?? 0);
                      const tyTot = Number(analytics.costTotal[grp.tyKey] ?? 0);
                      const totRatioDiff =
                        grp.id === 'costRatio' && analytics.costTotal.netSalesTy > 0 && analytics.costTotal.netSalesLy > 0
                          ? tyTot - lyTot
                          : null;
                      return (
                        <React.Fragment key={`tot-${grp.id}`}>
                          <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-r border-[#DED5B8] dark:border-slate-700/70 px-2.5 py-2.5 text-right font-mono-num font-semibold text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                            {fmtCellVal(lyTot, grp.kind)}
                          </td>
                          <td
                            className={`sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap ${
                              grp.totTyClass ?? ''
                            }`}
                          >
                            {fmtCellVal(tyTot, grp.kind)}
                            {totRatioDiff !== null && (
                              <span
                                className={`ml-1.5 text-[10px] font-bold ${
                                  totRatioDiff > 0.05
                                    ? 'text-rose-600 dark:text-rose-400'
                                    : totRatioDiff < -0.05
                                      ? 'text-emerald-600 dark:text-emerald-400'
                                      : 'text-slate-400'
                                }`}
                              >
                                ({totRatioDiff >= 0 ? '+' : ''}
                                {totRatioDiff.toFixed(1)}pp)
                              </span>
                            )}
                          </td>
                        </React.Fragment>
                      );
                    })}
                    <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right whitespace-nowrap">
                      {renderYoYBadge(analytics.costTotal.settlementYoYPct)}
                    </td>
                    {canInlineEditCosts && (
                      <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-2 py-2.5" />
                    )}
                  </tr>
                </tfoot>
              </table>
              </div>
            </div>
          );
        })()}

        {/* TAB 2 — Daily Sales Detail: SPD, TCD, STD, APC (identik Report SPD, STD, APC Toko + TCD) */}
        {activeTab === 'daily' && (
          <div className="p-3 sm:p-4">
            <MarketplaceDailySalesView embedded />
          </div>
        )}

        {/* TAB 3 — Performa Detail per Produk / SKU */}
        {activeTab === 'sku' && (
          <div className="max-h-[520px] overflow-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-left border-separate border-spacing-0 text-xs">
              <thead>
                <tr>
                  {[
                    { key: 'skuCode', label: isEn ? 'Product Code' : 'Kode Produk', align: 'left' },
                    { key: 'productName', label: isEn ? 'Product Name' : 'Nama Produk', align: 'left' },
                    { key: 'channel', label: 'Channel', align: 'left' },
                    { key: 'status', label: 'Status', align: 'left' },
                    { key: 'views', label: 'Views & Klik (CTR%)', align: 'right' },
                    { key: 'qtyTy', label: 'Qty Terjual (TY / LY)', align: 'right' },
                    { key: 'netSalesTy', label: 'Net Sales (TY)', align: 'right' },
                    { key: 'netSalesLy', label: 'Net Sales (LY)', align: 'right' },
                    { key: 'yoyPct', label: 'Growth YoY (%)', align: 'right' },
                    { key: 'convTy', label: 'Konversi % (TY / LY)', align: 'right' },
                    { key: 'sharePct', label: isEn ? 'Share (%)' : 'Kontribusi (%)', align: 'right' },
                  ].map((col) => (
                    <th
                      key={col.key}
                      className={`${TH_STICKY} ${col.align === 'right' ? 'text-right' : 'text-left'}`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleSort(col.key)}
                        className={`inline-flex items-center gap-1 ${col.align === 'right' ? 'ml-auto flex-row-reverse' : ''}`}
                      >
                        <span>{col.label}</span>
                        {renderSortIcon(col.key)}
                      </button>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {pagedSkus.map((r) => {
                  const badge = CHANNEL_BADGE_MAP[r.channel];
                  return (
                    <tr key={r.key} className="hover:bg-[#FAF6EF] dark:hover:bg-slate-800/50">
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 font-mono-num font-semibold text-[#3B2314] dark:text-slate-100 whitespace-nowrap">
                        {r.skuCode}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white max-w-[260px] truncate" title={r.productName}>
                        {r.productName}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 whitespace-nowrap">
                        <span className={`px-2 py-0.5 rounded-md border text-[11px] font-semibold ${badge.className}`}>
                          {badge.label}
                        </span>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 whitespace-nowrap">
                        <span
                          className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                            r.status === 'Normal'
                              ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                              : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
                          }`}
                        >
                          {r.status}
                        </span>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        <div>
                          {r.views.toLocaleString('id-ID')} / {r.clicks.toLocaleString('id-ID')}
                        </div>
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          CTR: {r.ctrPct.toFixed(1)}%
                        </div>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        <div className="font-semibold">{r.qtyTy.toLocaleString('id-ID')}</div>
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          LY: {r.qtyLy.toLocaleString('id-ID')}
                        </div>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                        {formatIDR(Math.round(r.netSalesTy))}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                        {formatIDR(Math.round(r.netSalesLy))}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right whitespace-nowrap">
                        {renderYoYBadge(r.yoyPct)}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        <div className="font-semibold">{r.convTy.toFixed(2)}%</div>
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          LY: {r.convLy.toFixed(2)}%
                        </div>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                        {r.sharePct.toFixed(1)}%
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="bg-[#FAF6EF] dark:bg-slate-800/90 font-bold text-[#3B2314] dark:text-white">
                  <td colSpan={4} className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                    Grand Total ({filteredSkuRows.length} SKU)
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    CTR {skuGrandTotal.ctrPct.toFixed(1)}%
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {skuGrandTotal.qtyTy.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(skuGrandTotal.netTy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(skuGrandTotal.netLy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right whitespace-nowrap">
                    {renderYoYBadge(skuGrandTotal.yoyPct)}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5" />
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num">
                    100.0%
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        {/* TAB 4 — Performa Live Streaming, Short Video & Affiliate */}
        {activeTab === 'content' && (
          <div className="max-h-[520px] overflow-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-left border-separate border-spacing-0 text-xs">
              <thead>
                <tr>
                  {[
                    { key: 'contentType', label: isEn ? 'Content Channel' : 'Kanal Konten', align: 'left' },
                    { key: 'channel', label: 'Marketplace', align: 'left' },
                    { key: 'title', label: isEn ? 'Program / Title' : 'Program / Judul Konten', align: 'left' },
                    { key: 'views', label: 'Views', align: 'right' },
                    { key: 'clicks', label: isEn ? 'Clicks' : 'Klik', align: 'right' },
                    { key: 'addToCart', label: 'Add to Cart', align: 'right' },
                    { key: 'orders', label: 'Orders', align: 'right' },
                    { key: 'revenueTy', label: isEn ? 'Revenue (TY)' : 'Omzet (TY)', align: 'right' },
                    { key: 'revenueLy', label: isEn ? 'Revenue (LY)' : 'Omzet (LY)', align: 'right' },
                    { key: 'yoyPct', label: 'Growth YoY (%)', align: 'right' },
                  ].map((col) => (
                    <th
                      key={col.key}
                      className={`${TH_STICKY} ${col.align === 'right' ? 'text-right' : 'text-left'}`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleSort(col.key)}
                        className={`inline-flex items-center gap-1 ${col.align === 'right' ? 'ml-auto flex-row-reverse' : ''}`}
                      >
                        <span>{col.label}</span>
                        {renderSortIcon(col.key)}
                      </button>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {pagedContent.map((r) => {
                  const badge = CHANNEL_BADGE_MAP[r.channel];
                  const typeBadge =
                    r.contentType === 'live'
                      ? { label: 'Live Streaming', cls: 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800' }
                      : r.contentType === 'video'
                        ? { label: 'Short Video', cls: 'bg-sky-50 text-sky-700 border-sky-200 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800' }
                        : { label: 'Affiliate', cls: 'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800' };
                  return (
                    <tr key={r.key} className="hover:bg-[#FAF6EF] dark:hover:bg-slate-800/50">
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 whitespace-nowrap">
                        <span className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md border text-[11px] font-semibold ${typeBadge.cls}`}>
                          <Radio className="w-3 h-3" />
                          {typeBadge.label}
                        </span>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 whitespace-nowrap">
                        <span className={`px-2 py-0.5 rounded-md border text-[11px] font-semibold ${badge.className}`}>
                          {badge.label}
                        </span>
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                        {r.title}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        {r.views.toLocaleString('id-ID')}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        {r.clicks.toLocaleString('id-ID')}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num whitespace-nowrap">
                        {r.addToCart.toLocaleString('id-ID')}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-semibold whitespace-nowrap">
                        {r.orders.toLocaleString('id-ID')}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                        {formatIDR(Math.round(r.revenueTy))}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                        {formatIDR(Math.round(r.revenueLy))}
                      </td>
                      <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2 text-right whitespace-nowrap">
                        {renderYoYBadge(r.yoyPct)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="bg-[#FAF6EF] dark:bg-slate-800/90 font-bold text-[#3B2314] dark:text-white">
                  <td colSpan={3} className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                    Grand Total
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num">
                    {contentGrandTotal.views.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num">
                    {contentGrandTotal.clicks.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num">
                    {contentGrandTotal.atc.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num">
                    {contentGrandTotal.orders.toLocaleString('id-ID')}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(contentGrandTotal.revTy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(Math.round(contentGrandTotal.revLy))}
                  </td>
                  <td className="sticky bottom-0 z-10 bg-[#FAF6EF] dark:bg-slate-800 border-t-2 border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right whitespace-nowrap">
                    {renderYoYBadge(contentGrandTotal.yoyPct)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        <TablePagination
          currentPage={page}
          totalItems={activeTotalCount}
          pageSize={PAGE_SIZE}
          onPageChange={setPage}
          unitLabel={activeTab === 'sku' ? 'SKU' : isEn ? 'rows' : 'baris'}
        />
      </section>

      {/* MODAL 1: Import Report Marketplace (.xlsx / .csv) */}
      {showImportModal && (
        <div
          className="fixed inset-0 z-[100] bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="w-full max-w-3xl max-h-[90vh] flex flex-col overflow-hidden rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl">
            <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF] dark:bg-slate-900 flex items-center justify-between gap-3">
              <h3 className="font-display text-base font-bold text-[#3B2314] dark:text-white">
                {isEn
                  ? 'Import Native Marketplace Report (.xlsx / .csv)'
                  : 'Import Report Marketplace Asli (.xlsx / .csv)'}
              </h3>
              <button
                type="button"
                onClick={() => setShowImportModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-4">
              {/* Step 1: Select Channel */}
              <div className="space-y-2">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-200">
                  1. {isEn ? 'Select Marketplace Channel' : 'Pilih Channel Marketplace'}
                </div>
                <div className="grid grid-cols-2 gap-2.5">
                  {MARKETPLACE_CHANNELS.map((ch) => (
                    <button
                      key={ch.id}
                      type="button"
                      onClick={() => setImportChannel(ch.id)}
                      className={`flex items-center justify-center gap-2 px-3 py-2.5 rounded-xl border text-xs font-bold transition-all ${
                        importChannel === ch.id
                          ? 'bg-[#3B2314] text-white border-[#3B2314] dark:bg-[#F9A602] dark:border-[#F9A602] shadow-xs'
                          : 'bg-[#FAF6EF] dark:bg-slate-800 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60'
                      }`}
                    >
                      <span
                        className="w-2.5 h-2.5 rounded-full"
                        style={{ backgroundColor: ch.colorHex }}
                      />
                      {ch.label}
                    </button>
                  ))}
                </div>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  {importChannel === 'shopee'
                    ? 'Mendukung multi-sheet *.shopee-shop-stats.*.xlsx (Pesanan Dibuat/Siap Dikirim/Dibayar, Asal Kunjungan, Kontribusi SKU, Livestream/Video/Affiliate) & Laporan Penghasilan Shopee.'
                    : 'Format gabungan Tokped / TikTok: mendukung file Kompas Data / Data Compass, Seller Center Tokopedia & TikTok Shop, serta Settlement/Laporan Keuangan (data Tokopedia & TikTok otomatis digabung).'}
                </p>
              </div>

              {/* Step 2: Upload Dropzone */}
              <div className="rounded-xl border border-dashed border-[#C9BE98] dark:border-indigo-700 bg-[#FAF6EF]/80 dark:bg-indigo-950/20 p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
                <div className="text-xs text-[#5C4E0E] dark:text-slate-200 space-y-1">
                  <div className="font-bold">
                    2. {isEn ? 'Choose One or More Export Files' : 'Pilih Satu atau Beberapa File Export'}
                  </div>
                  <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    {isEn
                      ? 'You can upload both Sales Stats and Income Statement files together.'
                      : 'Anda dapat memilih file Statistik Toko sekaligus file Laporan Penghasilan dalam satu proses.'}
                  </p>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => void downloadMarketplaceTemplateXLSX(importChannel)}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Template
                  </button>
                  <input
                    ref={fileInputRef}
                    type="file"
                    multiple
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={(e) => {
                      void handleSelectFiles(e.target.files);
                      e.target.value = '';
                    }}
                  />
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {isEn ? 'Select Files' : 'Pilih File (.xlsx/.csv)'}
                  </button>
                </div>
              </div>

              {/* Preview List */}
              {importPreviews.length > 0 && (
                <div className="space-y-2.5">
                  <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                    Pratinjau File Siap Diimpor ({importPreviews.length} file)
                  </div>
                  <div className="space-y-2">
                    {importPreviews.map((pv, idx) => (
                      <div
                        key={`${pv.fileName}-${idx}`}
                        className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF]/50 dark:bg-slate-900/60 p-3 flex flex-wrap items-center justify-between gap-2 text-xs"
                      >
                        <div className="space-y-0.5 min-w-0">
                          <div className="flex items-center gap-2">
                            <span className={`px-2 py-0.5 rounded border text-[10px] font-bold ${CHANNEL_BADGE_MAP[pv.channel].className}`}>
                              {CHANNEL_BADGE_MAP[pv.channel].label}
                            </span>
                            <span className="font-bold text-[#3B2314] dark:text-white truncate">
                              {pv.fileName}
                            </span>
                          </div>
                          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                            {pv.dailyRecords.length} hari ({pv.dateMinISO || '-'} s/d {pv.dateMaxISO || '-'}) ·{' '}
                            {pv.skuRecords.length} SKU · {pv.contentRecords.length} konten · Net Sales:{' '}
                            <strong>{formatCompactIDR(pv.totalNetSales)}</strong>
                          </div>
                          {pv.detectedSheets.length > 0 && (
                            <div className="text-[10px] text-emerald-700 dark:text-emerald-400">
                              Sheet terdeteksi: {pv.detectedSheets.join(', ')}
                            </div>
                          )}
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            setImportPreviews((prev) => prev.filter((_, i) => i !== idx))
                          }
                          className="p-1.5 rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF]/50 dark:bg-slate-900 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowImportModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                {isEn ? 'Cancel' : 'Batal'}
              </button>
              <button
                type="button"
                disabled={importPreviews.length === 0 || isApplyingImport}
                onClick={() => void handleApplyImports()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                {isEn ? 'Apply & Save Data' : 'Terapkan & Simpan ke Database'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 2: Delete Data per Period / Channel */}
      {showDeleteModal && (
        <div
          className="fixed inset-0 z-[100] bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="w-full max-w-md rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden">
            <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF] dark:bg-slate-900 flex items-center justify-between">
              <h3 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
                {isEn ? 'Delete Data by Period / Channel' : 'Hapus Data per Periode / Channel'}
              </h3>
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="p-1 rounded text-slate-400 hover:text-slate-600"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-3 text-xs">
              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Channel
                </label>
                <select
                  value={deleteChannel}
                  onChange={(e) => setDeleteChannel(e.target.value as MarketplaceChannelFilter)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 font-semibold"
                >
                  <option value="all">{isEn ? 'All Marketplaces' : 'Semua Marketplace'}</option>
                  {MARKETPLACE_CHANNELS.map((c) => (
                    <option key={c.id} value={c.id}>
                      {c.label}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  {isEn ? 'Date Range to Delete' : 'Periode Tanggal yang Dihapus'}
                </label>
                <SingleCalendarRangePicker
                  startDate={deleteStartISO}
                  endDate={deleteEndISO}
                  onChangeRange={(s, e) => {
                    setDeleteStartISO(s);
                    setDeleteEndISO(e);
                  }}
                  align="left"
                  locale={isEn ? 'en' : 'id'}
                  wrapperClassName="w-full"
                  buttonClassName="w-full inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 font-mono-num transition-colors cursor-pointer"
                />
              </div>

              <div className="pt-2 border-t border-[#EFE9D4] dark:border-slate-800 flex items-center justify-between">
                <button
                  type="button"
                  onClick={() => {
                    setShowDeleteModal(false);
                    void handleRestoreDemoData();
                  }}
                  className="text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-400 hover:underline"
                >
                  {isEn ? 'Restore Sample Data (2025–2026)' : 'Muat Ulang Data Demo (2025–2026)'}
                </button>
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF]/50 dark:bg-slate-900 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowDeleteModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold"
              >
                {isEn ? 'Cancel' : 'Batal'}
              </button>
              <button
                type="button"
                disabled={isDeleting}
                onClick={() => void handleConfirmDelete()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 disabled:opacity-50 text-white text-xs font-semibold"
              >
                <Trash2 className="w-3.5 h-3.5" />
                {isEn ? 'Delete Selected Data' : 'Hapus Data Terpilih'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 3: Konfigurasi Tarif Referensi Biaya per Tahun (2024 / 2025 / 2026) */}
      {showFeeRateModal && (
        <div
          className="fixed inset-0 z-[100] bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="w-full max-w-3xl max-h-[90vh] flex flex-col overflow-hidden rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl">
            <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF] dark:bg-slate-900 flex items-center justify-between gap-3">
              <h3 className="font-display text-base font-bold text-[#3B2314] dark:text-white">
                {isEn
                  ? 'Yearly Marketplace Fee Rate Policy (Estimated Periods)'
                  : 'Pengaturan Tarif Referensi Biaya per Tahun (2024–2026)'}
              </h3>
              <button
                type="button"
                onClick={() => setShowFeeRateModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-4 text-xs">
              {/* Channel selector */}
              <div className="grid grid-cols-2 gap-2">
                {MARKETPLACE_CHANNELS.map((ch) => (
                  <button
                    key={ch.id}
                    type="button"
                    onClick={() => handleSwitchFeeRateChannel(ch.id)}
                    className={`flex items-center justify-center gap-2 px-3 py-2 rounded-xl border font-bold transition-all cursor-pointer ${
                      feeRateChannel === ch.id
                        ? 'bg-[#3B2314] text-white border-[#3B2314] dark:bg-[#F9A602] dark:border-[#F9A602]'
                        : 'bg-[#FAF6EF] dark:bg-slate-800 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200'
                    }`}
                  >
                    <span className="w-2.5 h-2.5 rounded-full" style={{ backgroundColor: ch.colorHex }} />
                    {ch.label}
                  </button>
                ))}
              </div>

              {/* Rate Grid for 2024, 2025, 2026 */}
              <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-700">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#DDD5B8]/70 dark:bg-slate-800 text-[#3B2314] dark:text-slate-100">
                      <th className="px-3 py-2 font-bold">Tahun</th>
                      <th className="px-2.5 py-2 font-bold text-right">Admin / Komisi %</th>
                      <th className="px-2.5 py-2 font-bold text-right">Layanan / Ongkir %</th>
                      <th className="px-2.5 py-2 font-bold text-right">Promo / Voucher %</th>
                      <th className="px-2.5 py-2 font-bold text-right">Iklan (Ads) %</th>
                      <th className="px-2.5 py-2 font-bold text-right">Lainnya %</th>
                      <th className="px-2.5 py-2 font-bold text-right">Biaya/Order (Rp)</th>
                      <th className="px-3 py-2 font-bold text-right">Total Base %</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                    {[2024, 2025, 2026].map((yr) => {
                      const r = feeRateDraft[yr] ?? getFeeRateForChannelYear(feeRateChannel, yr, dataset.feeRateConfig);
                      const sumPct = r.adminPct + r.shippingPct + r.promoPct + r.adsPct + r.otherPct;
                      const updateField = (field: keyof MarketplaceYearFeeRate, val: number) => {
                        setFeeRateDraft((prev) => ({
                          ...prev,
                          [yr]: { ...r, [field]: Number.isFinite(val) ? Math.max(0, val) : 0 },
                        }));
                      };
                      return (
                        <tr key={yr} className={yr === 2026 ? 'bg-amber-50/40 dark:bg-amber-950/15' : ''}>
                          <td className="px-3 py-2 font-bold font-mono-num text-[#3B2314] dark:text-white">
                            {yr}
                          </td>
                          {(['adminPct', 'shippingPct', 'promoPct', 'adsPct', 'otherPct'] as const).map((f) => (
                            <td key={f} className="px-2 py-1.5 text-right">
                              <input
                                type="number"
                                step="0.1"
                                min="0"
                                max="50"
                                value={r[f]}
                                onChange={(e) => updateField(f, Number(e.target.value))}
                                className="w-16 px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num font-semibold"
                              />
                            </td>
                          ))}
                          <td className="px-2 py-1.5 text-right">
                            <input
                              type="number"
                              step="50"
                              min="0"
                              value={r.orderProcessingFeeRp}
                              onChange={(e) => updateField('orderProcessingFeeRp', Number(e.target.value))}
                              className="w-20 px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num font-semibold"
                            />
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num font-bold text-rose-600 dark:text-rose-400">
                            {sumPct.toFixed(1)}%
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF]/50 dark:bg-slate-900 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={handleResetFeeRateDefaults}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300 cursor-pointer"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset Default
              </button>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowFeeRateModal(false)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="button"
                  disabled={isSavingFeeRate}
                  onClick={() => void handleSaveFeeRateConfig()}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold cursor-pointer"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Tarif
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 4: Input / Koreksi Biaya Aktual per Periode & Channel */}
      {editCostTarget && (() => {
        const curForm = editCostForm[editCostYearMode];
        const curNs = editCostYearMode === 'ty' ? editCostTarget.netSalesTy : editCostTarget.netSalesLy;
        const curTotFee =
          curForm.adminFee +
          curForm.shippingServiceFee +
          curForm.promoVoucherFee +
          curForm.adsFee +
          curForm.otherFee;
        const curRatio = curNs > 0 ? (curTotFee / curNs) * 100 : 0;
        const curSettle = Math.max(0, curNs - curTotFee);

        const setField = (k: keyof typeof curForm, val: number) => {
          setEditCostForm((prev) => ({
            ...prev,
            [editCostYearMode]: {
              ...prev[editCostYearMode],
              [k]: Number.isFinite(val) ? Math.max(0, Math.round(val)) : 0,
            },
          }));
        };

        return (
          <div
            className="fixed inset-0 z-[100] bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
            role="dialog"
            aria-modal="true"
          >
            <div className="w-full max-w-lg rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden">
              <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF] dark:bg-slate-900 flex items-center justify-between gap-3">
                <h3 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
                  Input / Edit Biaya Aktual — {editCostTarget.label} ({editCostTarget.channel.toUpperCase()})
                </h3>
                <button
                  type="button"
                  onClick={() => setEditCostTarget(null)}
                  className="p-1 rounded text-slate-400 hover:text-slate-600"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="p-5 space-y-4 text-xs">
                {/* Toggle TY vs LY */}
                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => setEditCostYearMode('ly')}
                    className={`px-3 py-2 rounded-xl border font-bold cursor-pointer ${
                      editCostYearMode === 'ly'
                        ? 'bg-[#3B2314] text-white border-[#3B2314] dark:bg-[#F9A602] dark:border-[#F9A602]'
                        : 'bg-[#FAF6EF] dark:bg-slate-800 border-[#E8E2CC] dark:border-slate-700'
                    }`}
                  >
                    Tahun {editCostTarget.lyYear} (LY) · NS {formatCompactIDR(editCostTarget.netSalesLy)}
                  </button>
                  <button
                    type="button"
                    onClick={() => setEditCostYearMode('ty')}
                    className={`px-3 py-2 rounded-xl border font-bold cursor-pointer ${
                      editCostYearMode === 'ty'
                        ? 'bg-[#3B2314] text-white border-[#3B2314] dark:bg-[#F9A602] dark:border-[#F9A602]'
                        : 'bg-[#FAF6EF] dark:bg-slate-800 border-[#E8E2CC] dark:border-slate-700'
                    }`}
                  >
                    Tahun {editCostTarget.tyYear} (TY) · NS {formatCompactIDR(editCostTarget.netSalesTy)}
                  </button>
                </div>

                {/* 5 Fee Inputs */}
                <div className="space-y-2.5">
                  {(
                    [
                      { key: 'adminFee', label: 'Biaya Admin / Komisi (Rp)' },
                      { key: 'shippingServiceFee', label: 'Biaya Layanan / Gratis Ongkir XTRA (Rp)' },
                      { key: 'promoVoucherFee', label: 'Biaya Promo / Voucher Penjual (Rp)' },
                      { key: 'adsFee', label: 'Biaya Iklan / Ads Spend (Rp)' },
                      { key: 'otherFee', label: 'Biaya Proses Pesanan / Lainnya (Rp)' },
                    ] as const
                  ).map((item) => (
                    <div key={item.key} className="flex items-center justify-between gap-3">
                      <label className="font-semibold text-[#5C4E0E] dark:text-slate-200">
                        {item.label}
                      </label>
                      <input
                        type="number"
                        min="0"
                        value={curForm[item.key]}
                        onChange={(e) => setField(item.key, Number(e.target.value))}
                        className="w-44 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-900 text-right font-mono-num font-bold"
                      />
                    </div>
                  ))}
                </div>

                {/* Live Computed Summary */}
                <div className="rounded-xl bg-[#FAF6EF] dark:bg-slate-800/80 border border-[#E8E2CC] dark:border-slate-700 p-3 space-y-1.5 font-mono-num">
                  <div className="flex justify-between">
                    <span className="text-[#7A6A22] dark:text-slate-400">Total Biaya Aktual:</span>
                    <strong className="text-rose-600 dark:text-rose-400">{formatIDR(curTotFee)}</strong>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-[#7A6A22] dark:text-slate-400">Fee Ratio Aktual:</span>
                    <strong className="text-[#3B2314] dark:text-white">{curRatio.toFixed(2)}%</strong>
                  </div>
                  <div className="flex justify-between">
                    <span className="text-[#7A6A22] dark:text-slate-400">Estimasi Net Settlement:</span>
                    <strong className="text-emerald-700 dark:text-emerald-400">{formatIDR(curSettle)}</strong>
                  </div>
                </div>
              </div>

              <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF6EF]/50 dark:bg-slate-900 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setEditCostTarget(null)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="button"
                  disabled={isSavingManualCost}
                  onClick={() => void handleSaveManualActualCost()}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold cursor-pointer"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Biaya Aktual
                </button>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
};
