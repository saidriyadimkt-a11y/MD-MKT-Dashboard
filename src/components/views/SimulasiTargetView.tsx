import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpDown,
  Calendar,
  CheckCircle2,
  ChevronDown,
  Download,
  Edit3,
  FileSpreadsheet,
  Filter,
  Lock,
  Plus,
  RotateCcw,
  Save,
  Search,
  Send,
  Settings2,
  ShoppingBag,
  Store,
  Tags,
  Trash2,
  Upload,
  X,
  Zap,
} from 'lucide-react';
import type { TargetChannel } from '../../data/erpNavigation';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserEditData, canUserImportData } from '../../utils/permissionUtils';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  ExcelHeaderFilter,
  ExcelSortState,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import {
  MONTHS_ID,
  ManualTargetImportResult,
  PPN_DIVISOR,
  SavedPeriodIndexEntry,
  StockRuleLevel,
  StockStatusLabel,
  TargetAllocationItemRow,
  TargetDimensionKey,
  TargetDimensionSummaryRow,
  TargetPlanningPeriodData,
  TargetAllocationDerived,
  TargetScopeState,
  TargetSourceMode,
  TargetStockRule,
  TargetStoreTab,
  TagTargetAction,
  TargetTagRule,
  buildBaselineHistoryItemsForScopeAsync,
  buildLatestSnapshotIndex,
  combineSameAndNewStoreItems,
  computeAuthoritativeScopeHistoryTotals,
  computeHistoryMonthSpan,
  computeTargetItemDerived,
  downloadManualTargetTemplateXLSX,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
  generateTargetPlanningForScopeAsync,
  generateTargetPlanningViaServer,
  MASTER_TARGET_GM_UPDATED_EVENT,
  MasterTargetGmConfig,
  loadMasterTargetGmConfigAsync,
  getPostedPromoItemsMap,
  listSavedHargaPeriods,
  listSavedTargetPeriods,
  loadHargaPeriodData,
  loadTargetPeriodData,
  parseExcelObjects,
  parseFlexibleNumber,
  parseManualTargetImportRows,
  postTargetSimulationToReports,
  readMasterTargetGmConfig,
  resolveLatestMasterHarga,
  resolveTargetGmForRow,
  resolveTargetUnitPriceIncPpn,
  syncTargetPlanningToSimulasiHarga,
  yieldToMainThread,
} from '../../utils/promoMerchEngine';
import { deduplicateTransactions } from '../../utils/salesDedup';
import { isDbConnected } from '../../lib/apiClient';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from '../../utils/gmMetrics';
import {
  ROLE_CATEGORY_GROUPS,
  TagProductRule,
  buildMasterTagItemIndex,
  normalizeTagCode,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import {
  MASTER_TARGET_UPDATED_EVENT,
  getMasterTargetNsForScope,
  hydrateMasterTargetFromApi,
} from '../../utils/masterTargetStorage';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { formatCompactIDR, formatIDR, formatPercent } from '../../utils/formatters';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import { WholesalePriceSection } from './WholesalePriceSection';
import { MarketplaceSimulasiTargetView } from './MarketplaceSimulasiTargetView';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { globalLoading } from '../../utils/globalLoading';

const SHORT_MONTHS_ID = [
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

function formatShortDateID(iso: string): string {
  if (!iso || iso.length < 10) return '-';
  const [y, m, d] = iso.slice(0, 10).split('-').map(Number);
  if (!y || !m || !d) return iso;
  const mon = SHORT_MONTHS_ID[m - 1] ?? String(m).padStart(2, '0');
  return `${String(d).padStart(2, '0')} ${mon} ${String(y).slice(-2)}`;
}

function formatIntegerWithDots(val: number): string {
  const rounded = Math.max(0, Math.round(Number(val) || 0));
  if (rounded === 0) return '';
  return rounded.toLocaleString('id-ID', { maximumFractionDigits: 0 });
}

function shiftDays(iso: string, delta: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + delta));
  return dt.toISOString().slice(0, 10);
}

type CurrencyDisplayUnit = 'rupiah' | 'jutaan' | 'milyaran';

function formatTargetCurrency(val: number, unit: CurrencyDisplayUnit): string {
  const n = Number(val) || 0;
  if (unit === 'rupiah') {
    return formatIDR(n);
  }
  const sign = n < 0 ? '-' : '';
  const abs = Math.abs(n);
  if (unit === 'jutaan') {
    const jt = abs / 1_000_000;
    return `${sign}Rp ${jt.toLocaleString('id-ID', {
      minimumFractionDigits: abs > 0 && jt < 1000 ? 2 : 1,
      maximumFractionDigits: 2,
    })} Jt`;
  }
  const m = abs / 1_000_000_000;
  return `${sign}Rp ${m.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })} M`;
}

type ItemSortKey =
  | 'itemCode'
  | 'itemName'
  | 'totalStok'
  | 'historyQty'
  | 'targetQty'
  | 'targetDpp'
  | 'actualTargetGmPct';

export interface SimulasiTargetViewProps {
  channel?: TargetChannel;
}

export const SimulasiTargetView: React.FC<SimulasiTargetViewProps> = ({ channel = 'store' }) => {
  if (channel === 'marketplace') {
    return <MarketplaceSimulasiTargetView />;
  }
  return <StoreSimulasiTargetView channel={channel} />;
};

const StoreSimulasiTargetView: React.FC<SimulasiTargetViewProps> = ({ channel = 'store' }) => {
  const isMarketplace = channel === 'marketplace';
  const channelLabel = isMarketplace ? 'Marketplace' : 'Store';
  const {
    products,
    branches,
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    targets,
    importTargets,
    currentUser,
    pushToast,
    dateBounds,
    isTransactionsPartial,
    loadedTxFromDateISO,
    ensureTransactionRangesLoaded,
  } = useRetailStore();
  const canExport = currentUser?.permissions.canExport ?? false;
  const canImport = canUserImportData(currentUser?.permissions);
  const canEdit = canUserEditData(currentUser?.permissions);

  const initialPeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialPeriod.month);
  const [selectedYear, setSelectedYear] = useState<number>(initialPeriod.year);
  const periodKey = formatPeriodKey(selectedYear, selectedMonth);

  const prevGlobalEndRef = useRef<string>(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
    }
  }, [dateBounds.endISO]);

  const [activeStoreTab, setActiveStoreTab] = useState<TargetStoreTab>('same-store');
  const [currencyUnit, setCurrencyUnit] = useState<CurrencyDisplayUnit>('rupiah');
  const [isEditMode, setIsEditMode] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isPosting, setIsPosting] = useState(false);

  // Modal Import Manual Target
  const [showImportModal, setShowImportModal] = useState(false);
  const [importDefaultScope, setImportDefaultScope] = useState<'same-store' | 'new-store'>(
    'same-store'
  );
  const [importApplyMode, setImportApplyMode] = useState<'replace' | 'merge'>('replace');
  const [importFileName, setImportFileName] = useState('');
  const [importPreview, setImportPreview] = useState<ManualTargetImportResult | null>(null);
  const [isParsingImport, setIsParsingImport] = useState(false);

  // Modal Posting Target
  const [showPostModal, setShowPostModal] = useState(false);
  const [postScopeChoice, setPostScopeChoice] = useState<TargetStoreTab>('all-store');
  const [postNsBasis, setPostNsBasis] = useState<'dpp' | 'inc-ppn'>('dpp');

  const [savedTargetPeriods, setSavedTargetPeriods] = useState<SavedPeriodIndexEntry[]>(() =>
    listSavedTargetPeriods(channel)
  );
  const [savedHargaPeriods, setSavedHargaPeriods] = useState<SavedPeriodIndexEntry[]>(() =>
    listSavedHargaPeriods()
  );
  const [postedPromoMap, setPostedPromoMap] = useState<
    Map<
      string,
      {
        qty: number;
        sameStoreQty: number;
        newStoreQty: number;
        fixPrice: number;
        programName: string;
        promoDiscountRp: number;
      }
    >
  >(new Map());

  const defaultStart = shiftDays(REFERENCE_TODAY_ISO, -29);
  const defaultEnd = REFERENCE_TODAY_ISO;

  const createEmptyPeriodShell = useCallback(
    (pk: string): TargetPlanningPeriodData => {
      const [pkYear, pkMonth] = pk.split('-').map(Number);
      const masterSameNs =
        pkYear && pkMonth
          ? getMasterTargetNsForScope(pkYear, pkMonth, 'same-store', branches, undefined, channel)
          : 0;
      const masterNewNs =
        pkYear && pkMonth
          ? getMasterTargetNsForScope(pkYear, pkMonth, 'new-store', branches, undefined, channel)
          : 0;

      return {
        periodKey: pk,
        savedAtISO: new Date().toISOString(),
        stockRules: [],
        tagRules: [
          { tag: 'O', action: 'IN' },
          { tag: 'F', action: 'IN' },
          { tag: 'M', action: 'IN' },
        ],
        sameStore: {
          targetNetSales: masterSameNs > 0 ? masterSameNs : 50_000_000,
          historyStartISO: defaultStart,
          historyEndISO: defaultEnd,
          selectedPricePeriodKey: '',
          items: [],
          redistributionNotice: '',
          generatedAtISO: '',
        },
        newStore: {
          targetNetSales: masterNewNs > 0 ? masterNewNs : 15_000_000,
          historyStartISO: defaultStart,
          historyEndISO: defaultEnd,
          selectedPricePeriodKey: '',
          items: [],
          redistributionNotice: '',
          generatedAtISO: '',
        },
      };
    },
    [defaultStart, defaultEnd, branches]
  );

  // Start with lightweight empty shell so initial paint is instant (no synchronous main-thread freeze)
  const [data, setData] = useState<TargetPlanningPeriodData>(() => createEmptyPeriodShell(periodKey));

  // Track Master Target updates & manual edits in Target NS input
  const [masterTargetVersion, setMasterTargetVersion] = useState(0);
  const manualTargetOverrideRef = useRef<{
    periodKey: string;
    sameStore: boolean;
    newStore: boolean;
  }>({ periodKey: '', sameStore: false, newStore: false });

  useEffect(() => {
    manualTargetOverrideRef.current = { periodKey, sameStore: false, newStore: false };
  }, [periodKey]);

  useEffect(() => {
    const syncMasterTarget = (ev?: Event) => {
      const detailChannel = (ev as CustomEvent<{ channel?: TargetChannel }>)?.detail?.channel;
      if (detailChannel && detailChannel !== channel) return;
      setMasterTargetVersion((v) => v + 1);
    };
    void hydrateMasterTargetFromApi(channel).then(() => setMasterTargetVersion((v) => v + 1));
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, syncMasterTarget);
    window.addEventListener('mdmkt:data-hydrated', syncMasterTarget);
    return () => {
      window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, syncMasterTarget);
      window.removeEventListener('mdmkt:data-hydrated', syncMasterTarget);
    };
  }, [channel]);

  const masterTargetNsByScope = useMemo(() => {
    void masterTargetVersion;
    const same = getMasterTargetNsForScope(
      selectedYear,
      selectedMonth,
      'same-store',
      branches,
      undefined,
      channel
    );
    const nw = getMasterTargetNsForScope(
      selectedYear,
      selectedMonth,
      'new-store',
      branches,
      undefined,
      channel
    );
    const all = getMasterTargetNsForScope(
      selectedYear,
      selectedMonth,
      'all-store',
      branches,
      undefined,
      channel
    );
    return { same, new: nw, all };
  }, [selectedYear, selectedMonth, branches, masterTargetVersion, channel]);

  // Auto-sync Master Target NS into Parameter Generate Target BEFORE Generate Target (unless manually edited)
  useEffect(() => {
    setData((prev) => {
      if (prev.periodKey !== periodKey) return prev;
      let changed = false;
      const next = { ...prev };

      if (
        !prev.sameStore.generatedAtISO &&
        !manualTargetOverrideRef.current.sameStore &&
        masterTargetNsByScope.same > 0 &&
        prev.sameStore.targetNetSales !== masterTargetNsByScope.same
      ) {
        next.sameStore = {
          ...prev.sameStore,
          targetNetSales: masterTargetNsByScope.same,
        };
        changed = true;
      }

      if (
        !prev.newStore.generatedAtISO &&
        !manualTargetOverrideRef.current.newStore &&
        masterTargetNsByScope.new > 0 &&
        prev.newStore.targetNetSales !== masterTargetNsByScope.new
      ) {
        next.newStore = {
          ...prev.newStore,
          targetNetSales: masterTargetNsByScope.new,
        };
        changed = true;
      }

      return changed ? next : prev;
    });
  }, [periodKey, masterTargetNsByScope]);

  // Server-precomputed dimension summaries (used directly when available & unedited)
  const [serverDimSummaries, setServerDimSummaries] = useState<{
    scope: TargetStoreTab;
    summaries: Record<TargetDimensionKey, TargetDimensionSummaryRow[]>;
  } | null>(null);

  const [isPeriodLoading, setIsPeriodLoading] = useState(false);
  const loadSeqRef = useRef(0);

  // Live Master Tag Product database (Master > Tag Product > Master Tag Product)
  const [liveTagRules, setLiveTagRules] = useState<TagProductRule[]>(() => readTagProductRules());
  useEffect(() => {
    const syncTagRules = () => setLiveTagRules(readTagProductRules());
    window.addEventListener('mdmkt:tag-rules-updated', syncTagRules);
    window.addEventListener('mdmkt:data-hydrated', syncTagRules);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', syncTagRules);
      window.removeEventListener('mdmkt:data-hydrated', syncTagRules);
    };
  }, []);

  const masterTagIndex = useMemo(() => buildMasterTagItemIndex(liveTagRules), [liveTagRules]);

  const masterTagRuleByCode = useMemo(() => {
    const map = new Map<string, TagProductRule>();
    liveTagRules.forEach((r) => {
      const code = r.tag.trim().toUpperCase();
      if (code) map.set(code, r);
    });
    return map;
  }, [liveTagRules]);

  const productByCodeMap = useMemo(() => {
    const map = new Map<string, (typeof products)[number]>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const exact = normalizeItemCodeExact(p.itemCode);
      const loose = normalizeItemCodeLoose(p.itemCode);
      if (exact) map.set(exact, p);
      if (loose && !map.has(loose)) map.set(loose, p);
      const skuKey = normalizeItemCodeExact(p.sku);
      if (skuKey && !map.has(skuKey)) map.set(skuKey, p);
    }
    return map;
  }, [products]);

  // Panel 1 Dimension Switcher, Filter & Pagination (max 25–50 rows/page)
  const [dimensionKey, setDimensionKey] = useState<TargetDimensionKey>('subcategory');
  const [selectedDimensionFilter, setSelectedDimensionFilter] = useState<string>('all');
  const [dimPage, setDimPage] = useState(1);
  const [dimPageSize, setDimPageSize] = useState(25);
  const [dimensionColFilters, setDimensionColFilters] = useState<Record<string, string[]>>({});
  const [dimensionSort, setDimensionSort] = useState<ExcelSortState>(null);
  const [targetHierarchyFilters, setTargetHierarchyFilters] = useState<Record<string, string[]>>({});
  const [openTargetHierarchyFilter, setOpenTargetHierarchyFilter] = useState<string | null>(null);

  // Panel 2 Detail Filters, Sorting & Pagination
  const [itemSearch, setItemSearch] = useState('');
  const [tagFilter, setTagFilter] = useState<string[]>([]);
  const [roleFilter, setRoleFilter] = useState<string[]>([]);
  const [deptFilter, setDeptFilter] = useState<string[]>([]);
  const [stockStatusFilter, setStockStatusFilter] = useState<string[]>([]);
  const [sortKey, setSortKey] = useState<ItemSortKey>('targetDpp');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [itemColFilters, setItemColFilters] = useState<Record<string, string[]>>({});
  const [itemExcelSort, setItemExcelSort] = useState<ExcelSortState>({
    col: 'targetDpp',
    dir: 'desc',
  });
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Compact 1-column History Sales Date Range Popover
  const [showHistoryDatePopover, setShowHistoryDatePopover] = useState(false);
  const historyDatePopoverRef = useRef<HTMLDivElement | null>(null);
  const targetNsInputRef = useRef<HTMLInputElement | null>(null);

  // Master Modals
  const [showStockModal, setShowStockModal] = useState(false);
  const [newStockLevel, setNewStockLevel] = useState<StockRuleLevel>('subcategory');
  const [newStockValue, setNewStockValue] = useState('');
  const [newStockCap, setNewStockCap] = useState(true);

  const [showTagModal, setShowTagModal] = useState(false);
  const [newTagInput, setNewTagInput] = useState('');
  const [newTagAction, setNewTagAction] = useState<TagTargetAction>('IN');
  const [showTagDropdown, setShowTagDropdown] = useState(false);
  const tagDropdownRef = useRef<HTMLDivElement | null>(null);

  const [masterGmConfig, setMasterGmConfig] = useState<MasterTargetGmConfig | null>(() =>
    readMasterTargetGmConfig()
  );

  useEffect(() => {
    let active = true;
    const syncMasterGm = () => {
      void loadMasterTargetGmConfigAsync().then((cfg) => {
        if (active && cfg) setMasterGmConfig(cfg);
      });
    };
    syncMasterGm();
    const onGmUpdated = (e: Event) => {
      const detail = (e as CustomEvent<MasterTargetGmConfig>).detail;
      if (detail && Array.isArray(detail.rules)) {
        setMasterGmConfig(detail);
      } else {
        syncMasterGm();
      }
    };
    window.addEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
    window.addEventListener('mdmkt:remote-sync', syncMasterGm);
    window.addEventListener('mdmkt:global-refresh', syncMasterGm);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
      window.removeEventListener('mdmkt:remote-sync', syncMasterGm);
      window.removeEventListener('mdmkt:global-refresh', syncMasterGm);
    };
  }, []);

  // Close popovers on click outside / Escape
  useEffect(() => {
    if (!showHistoryDatePopover && !showTagDropdown) return;
    const onMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        showHistoryDatePopover &&
        historyDatePopoverRef.current &&
        !historyDatePopoverRef.current.contains(target)
      ) {
        setShowHistoryDatePopover(false);
      }
      if (
        showTagDropdown &&
        tagDropdownRef.current &&
        !tagDropdownRef.current.contains(target)
      ) {
        setShowTagDropdown(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setShowHistoryDatePopover(false);
        setShowTagDropdown(false);
      }
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [showHistoryDatePopover, showTagDropdown]);

  const refreshPeriod = useCallback(
    async (pk: string) => {
      const seq = ++loadSeqRef.current;
      setServerDimSummaries(null);
      setIsPeriodLoading(true);
      const taskId = globalLoading.start(`Memuat Simulasi Target...`, 12, { background: true });

      try {
        await yieldToMainThread();
        const [savedTarget, promoMap] = await Promise.all([
          loadTargetPeriodData(pk, channel),
          getPostedPromoItemsMap(pk, products),
        ]);
        if (seq !== loadSeqRef.current) return;

        setPostedPromoMap(promoMap);
        setSavedTargetPeriods(listSavedTargetPeriods(channel));
        setSavedHargaPeriods(listSavedHargaPeriods());

        if (savedTarget) {
          globalLoading.setProgress(taskId, 96);
          const [pkYear, pkMonth] = pk.split('-').map(Number);
          const masterSameNs =
            pkYear && pkMonth
              ? getMasterTargetNsForScope(pkYear, pkMonth, 'same-store', branches, undefined, channel)
              : 0;
          const masterNewNs =
            pkYear && pkMonth
              ? getMasterTargetNsForScope(pkYear, pkMonth, 'new-store', branches, undefined, channel)
              : 0;
          setData({
            ...savedTarget,
            sameStore:
              !savedTarget.sameStore.generatedAtISO && masterSameNs > 0
                ? { ...savedTarget.sameStore, targetNetSales: masterSameNs }
                : savedTarget.sameStore,
            newStore:
              !savedTarget.newStore.generatedAtISO && masterNewNs > 0
                ? { ...savedTarget.newStore, targetNetSales: masterNewNs }
                : savedTarget.newStore,
          });
          setPage(1);
          setDimPage(1);
        } else {
          const dedupedTxs = deduplicateTransactions(transactions);
          const snapIdx = buildLatestSnapshotIndex(dailyStockSnapshots);
          if (seq !== loadSeqRef.current) return;

          const sameItems = await buildBaselineHistoryItemsForScopeAsync({
            scope: 'same-store',
            products,
            branches,
            transactions,
            dailyPerfRecords,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            snapshots: dailyStockSnapshots,
            historyStartISO: defaultStart,
            historyEndISO: defaultEnd,
            priceData: null,
            preIndexedSnapshots: snapIdx,
            dedupedTransactions: dedupedTxs,
            progressBasePct: 15,
            progressSpanPct: 40,
            onProgress: (p) => {
              if (seq !== loadSeqRef.current) return;
              globalLoading.setProgress(taskId, p.percent);
            },
          });
          if (seq !== loadSeqRef.current) return;

          const newItems = await buildBaselineHistoryItemsForScopeAsync({
            scope: 'new-store',
            products,
            branches,
            transactions,
            dailyPerfRecords,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            snapshots: dailyStockSnapshots,
            historyStartISO: defaultStart,
            historyEndISO: defaultEnd,
            priceData: null,
            preIndexedSnapshots: snapIdx,
            dedupedTransactions: dedupedTxs,
            progressBasePct: 55,
            progressSpanPct: 38,
            onProgress: (p) => {
              if (seq !== loadSeqRef.current) return;
              globalLoading.setProgress(taskId, p.percent);
            },
          });
          if (seq !== loadSeqRef.current) return;

          const sameHistDpp = sameItems.reduce(
            (s, i) => s + (i.historyDpp !== undefined ? i.historyDpp : i.historyNs / PPN_DIVISOR),
            0
          );
          const newHistDpp = newItems.reduce(
            (s, i) => s + (i.historyDpp !== undefined ? i.historyDpp : i.historyNs / PPN_DIVISOR),
            0
          );
          const shell = createEmptyPeriodShell(pk);
          const [pkYear, pkMonth] = pk.split('-').map(Number);
          const masterSameNs =
            pkYear && pkMonth
              ? getMasterTargetNsForScope(pkYear, pkMonth, 'same-store', branches, undefined, channel)
              : 0;
          const masterNewNs =
            pkYear && pkMonth
              ? getMasterTargetNsForScope(pkYear, pkMonth, 'new-store', branches, undefined, channel)
              : 0;

          globalLoading.setProgress(taskId, 98);
          setData({
            ...shell,
            sameStore: {
              ...shell.sameStore,
              targetNetSales:
                masterSameNs > 0
                  ? masterSameNs
                  : Math.max(50_000_000, Math.round(sameHistDpp * 1.15)),
              items: sameItems,
            },
            newStore: {
              ...shell.newStore,
              targetNetSales:
                masterNewNs > 0
                  ? masterNewNs
                  : Math.max(15_000_000, Math.round(newHistDpp * 1.2)),
              items: newItems,
            },
          });
          setPage(1);
          setDimPage(1);
        }
      } finally {
        globalLoading.finish(taskId);
        if (seq === loadSeqRef.current) {
          setIsPeriodLoading(false);
        }
      }
    },
    [
      products,
      branches,
      transactions,
      dailyPerfRecords,
      isTransactionsPartial,
      loadedTxFromDateISO,
      dailyStockSnapshots,
      defaultStart,
      defaultEnd,
      createEmptyPeriodShell,
    ]
  );

  useEffect(() => {
    void refreshPeriod(periodKey);
  }, [periodKey, refreshPeriod]);

  // Auto-fetch missing historical transaction ranges from PostgreSQL when partial tx cache is active
  useEffect(() => {
    if (!isTransactionsPartial) return;
    const ranges: Array<{ start: string; end: string }> = [];
    if (data.sameStore.historyStartISO && data.sameStore.historyEndISO) {
      ranges.push({
        start: data.sameStore.historyStartISO,
        end: data.sameStore.historyEndISO,
      });
    }
    if (data.newStore.historyStartISO && data.newStore.historyEndISO) {
      ranges.push({
        start: data.newStore.historyStartISO,
        end: data.newStore.historyEndISO,
      });
    }
    if (ranges.length > 0) {
      void ensureTransactionRangesLoaded(ranges);
    }
  }, [
    isTransactionsPartial,
    data.sameStore.historyStartISO,
    data.sameStore.historyEndISO,
    data.newStore.historyStartISO,
    data.newStore.historyEndISO,
    ensureTransactionRangesLoaded,
  ]);

  useEffect(() => {
    const onSync = () => {
      void getPostedPromoItemsMap(periodKey, products).then(setPostedPromoMap);
      setSavedHargaPeriods(listSavedHargaPeriods());
      setSavedTargetPeriods(listSavedTargetPeriods(channel));
    };
    window.addEventListener('mdmkt:cross-module-sync', onSync);
    return () => window.removeEventListener('mdmkt:cross-module-sync', onSync);
  }, [periodKey, products]);

  // Active Scope State
  const editableScopeKey: 'sameStore' | 'newStore' =
    activeStoreTab === 'new-store' ? 'newStore' : 'sameStore';
  const currentScopeState: TargetScopeState = data[editableScopeKey];
  const activeHistoryMonthSpan = useMemo(
    () => computeHistoryMonthSpan(currentScopeState.historyStartISO, currentScopeState.historyEndISO),
    [currentScopeState.historyStartISO, currentScopeState.historyEndISO]
  );

  // Authoritative History Sales overlay from Master > Sales / daily_perf_records (same ledger as Sales Perform).
  // Shows 1-month total if span === 1, or 1-month average (Total ÷ N bulan) if span > 1.
  const liveHistoryOverlay = useMemo(() => {
    if (dailyPerfRecords.length === 0 && transactions.length === 0) return null;
    const startISO = currentScopeState.historyStartISO;
    const endISO = currentScopeState.historyEndISO;
    if (!startISO || !endISO) return null;

    const scopeBranchIds = new Set<string>();
    if (activeStoreTab === 'all-store') {
      branches.forEach((b) => scopeBranchIds.add(b.id));
    } else if (activeStoreTab === 'new-store') {
      branches.filter((b) => b.storeType === 'New Store').forEach((b) => scopeBranchIds.add(b.id));
    } else {
      const sameIds = branches.filter((b) => b.storeType !== 'New Store').map((b) => b.id);
      if (sameIds.length > 0) sameIds.forEach((id) => scopeBranchIds.add(id));
      else branches.forEach((b) => scopeBranchIds.add(b.id));
    }
    if (scopeBranchIds.size === 0) {
      return {
        byCode: new Map<string, { qty: number; dpp: number; hpp: number }>(),
        authMonthlyDpp: 0,
        authMonthlyGp: null as number | null,
        usedWeightFallback: false,
      };
    }

    const { monthSpan, authMonthlyDpp, authMonthlyGp } = computeAuthoritativeScopeHistoryTotals({
      dailyPerfRecords,
      transactions,
      scopeBranchIds,
      historyStartISO: startISO,
      historyEndISO: endISO,
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });

    const dedupedTxs = deduplicateTransactions(transactions);
    const byCode = new Map<string, { qty: number; dpp: number; hpp: number }>();
    let matchedTxCount = 0;

    for (let i = 0; i < dedupedTxs.length; i++) {
      const tx = dedupedTxs[i];
      if (tx.status === 'Retur') continue;
      if (!scopeBranchIds.has(tx.branchId)) continue;
      if (tx.dateISO < startISO || tx.dateISO > endISO) continue;
      matchedTxCount++;

      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const exact = normalizeItemCodeExact(it.itemCode);
        if (!exact) continue;
        const loose = normalizeItemCodeLoose(it.itemCode);
        const prod = productByCodeMap.get(exact) ?? (loose ? productByCodeMap.get(loose) : undefined);
        const { costPrice: dailyCost, hasDailyCost } = resolveProductDailyCost(prod, tx.dateISO);
        const line = resolveLineNsAndGp(it, dailyCost, hasDailyCost, tx.dateISO);
        const prev = byCode.get(exact) ?? { qty: 0, dpp: 0, hpp: 0 };
        prev.qty += line.qty;
        prev.dpp += line.ns;
        prev.hpp += line.hpp;
        byCode.set(exact, prev);
      }
    }

    // If raw per-item transactions are missing in [startISO..endISO] while authoritative daily_perf_records
    // has sales, use recent transactions strictly as relative item share weights (reconciled to authMonthlyDpp).
    let usedWeightFallback = false;
    if (matchedTxCount === 0 && authMonthlyDpp > 0 && dedupedTxs.length > 0) {
      usedWeightFallback = true;
      let weightTxCount = 0;
      const MAX_WEIGHT_TX = 5000;
      for (let pass = 0; pass < 2 && weightTxCount === 0; pass++) {
        for (let i = dedupedTxs.length - 1; i >= 0 && weightTxCount < MAX_WEIGHT_TX; i--) {
          const tx = dedupedTxs[i];
          if (tx.status === 'Retur') continue;
          if (pass === 0 && !scopeBranchIds.has(tx.branchId)) continue;
          weightTxCount++;
          for (let j = 0; j < tx.items.length; j++) {
            const it = tx.items[j];
            const exact = normalizeItemCodeExact(it.itemCode);
            if (!exact) continue;
            const loose = normalizeItemCodeLoose(it.itemCode);
            const prod =
              productByCodeMap.get(exact) ?? (loose ? productByCodeMap.get(loose) : undefined);
            const { costPrice: dailyCost, hasDailyCost } = resolveProductDailyCost(prod, tx.dateISO);
            const line = resolveLineNsAndGp(it, dailyCost, hasDailyCost, tx.dateISO);
            const prev = byCode.get(exact) ?? { qty: 0, dpp: 0, hpp: 0 };
            prev.qty += line.qty;
            prev.dpp += line.ns;
            prev.hpp += line.hpp;
            byCode.set(exact, prev);
          }
        }
      }
    }

    const divisor = Math.max(1, monthSpan);
    const result = new Map<string, { qty: number; dpp: number; hpp: number }>();
    byCode.forEach((v, k) => {
      const entry = {
        qty: Math.max(0, v.qty) / divisor,
        dpp: v.dpp / divisor,
        hpp: v.hpp / divisor,
      };
      result.set(k, entry);
      const loose = normalizeItemCodeLoose(k);
      if (loose && !result.has(loose)) result.set(loose, entry);
    });
    return {
      byCode: result,
      authMonthlyDpp,
      authMonthlyGp,
      usedWeightFallback,
    };
  }, [
    dailyPerfRecords,
    transactions,
    branches,
    activeStoreTab,
    currentScopeState.historyStartISO,
    currentScopeState.historyEndISO,
    isTransactionsPartial,
    loadedTxFromDateISO,
    productByCodeMap,
  ]);

  // Hydrate Tag, Product Role (from Master Tag Product), and latest updated Harga Jual / Promo / HPP on live items
  const activeItems = useMemo<TargetAllocationItemRow[]>(() => {
    const rawItems =
      activeStoreTab === 'all-store'
        ? combineSameAndNewStoreItems(data.sameStore.items, data.newStore.items)
        : data[editableScopeKey].items;
    const isDefaultPriceMode =
      activeStoreTab === 'all-store'
        ? !data.sameStore.selectedPricePeriodKey && !data.newStore.selectedPricePeriodKey
        : !currentScopeState.selectedPricePeriodKey;

    const mapped = rawItems.map((it) => {
      const prod =
        productByCodeMap.get(normalizeItemCodeExact(it.itemCode)) ??
        productByCodeMap.get(normalizeItemCodeLoose(it.itemCode));
      const masterTagHit = masterTagIndex.lookup(
        prod?.sku || it.itemCode,
        prod?.itemCode || it.itemCode,
        prod?.name || it.itemName
      );
      const resolvedTag = normalizeTagCode(
        masterTagHit?.tag || prod?.tag || it.tag || '',
        liveTagRules
      );
      const finalTag = resolvedTag || '-';
      const finalRole =
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
        masterTagHit?.roleGroup ||
        'LAINNYA';

      const masterHarga = resolveLatestMasterHarga(prod);
      // In default Master Harga mode, always pull latest updated HPP & Harga Jual so GP and Target Qty stay up to date
      const safeHpp =
        isDefaultPriceMode && masterHarga.hpp > 0
          ? masterHarga.hpp
          : it.hpp > 0
            ? it.hpp
            : masterHarga.hpp;

      const exactCode = normalizeItemCodeExact(it.itemCode);
      const looseCode = normalizeItemCodeLoose(it.itemCode);
      const skuCode = prod?.sku ? normalizeItemCodeExact(prod.sku) : '';
      const liveHist = liveHistoryOverlay
        ? (liveHistoryOverlay.byCode.get(exactCode) ??
          (skuCode ? liveHistoryOverlay.byCode.get(skuCode) : undefined) ??
          (looseCode ? liveHistoryOverlay.byCode.get(looseCode) : undefined))
        : undefined;
      const nextHistoryQty = liveHistoryOverlay
        ? Math.round(liveHist?.qty ?? 0)
        : it.historyQty;
      const nextHistoryDpp = liveHistoryOverlay
        ? (liveHist?.dpp ?? 0)
        : it.historyDpp;
      const nextHistoryNs = liveHistoryOverlay
        ? (liveHist?.dpp ?? 0) * PPN_DIVISOR
        : it.historyNs;
      const nextHistoryHpp = liveHistoryOverlay
        ? (liveHist?.hpp ?? 0)
        : it.historyHpp;

      const livePromo =
        postedPromoMap.get(exactCode) ?? postedPromoMap.get(it.itemCode.trim().toLowerCase());
      const safePromoDiscountRp =
        it.isPromoLocked && livePromo
          ? Math.max(0, Number(livePromo.promoDiscountRp) || Number(it.promoDiscountRp) || 0)
          : Math.max(0, Number(it.promoDiscountRp) || 0);

      const nextTargetGmPct = masterGmConfig
        ? resolveTargetGmForRow(
            {
              itemCode: it.itemCode,
              subcategory: it.subcategory,
              category: it.category,
              subdept: it.subdept,
              dept: it.dept,
              productRole: finalRole,
              tagProduct: finalTag,
            },
            masterGmConfig.targetGmTotalPct,
            masterGmConfig.rules,
            periodKey
          ).targetGmPct
        : it.targetGmPct;

      let safeBaseSellPrice =
        isDefaultPriceMode && masterHarga.sellPrice > 0
          ? resolveTargetUnitPriceIncPpn({
              histQty: nextHistoryQty,
              histDpp: nextHistoryDpp ?? (nextHistoryNs > 0 ? nextHistoryNs / PPN_DIVISOR : 0),
              histGross: nextHistoryNs,
              masterSellPrice: masterHarga.sellPrice,
              hasDailySellPrice: masterHarga.hasDailySellPrice,
              hpp: safeHpp,
              targetGmPct: nextTargetGmPct,
            })
          : Math.max(0, Number(it.baseSellPrice) || Number(it.unitPrice) || 0);

      if (safeBaseSellPrice <= 0) {
        safeBaseSellPrice = resolveTargetUnitPriceIncPpn({
          histQty: nextHistoryQty,
          histDpp: nextHistoryDpp ?? (nextHistoryNs > 0 ? nextHistoryNs / PPN_DIVISOR : 0),
          histGross: nextHistoryNs,
          masterSellPrice: masterHarga.sellPrice,
          hasDailySellPrice: masterHarga.hasDailySellPrice,
          hpp: safeHpp,
          targetGmPct: nextTargetGmPct,
        });
      }

      const safeUnitPrice =
        safeBaseSellPrice > safePromoDiscountRp
          ? safeBaseSellPrice - safePromoDiscountRp
          : livePromo && livePromo.fixPrice > 0
            ? livePromo.fixPrice
            : safeBaseSellPrice > 0
              ? safeBaseSellPrice
              : it.unitPrice;

      if (
        finalTag === it.tag &&
        finalRole === it.productRole &&
        safeHpp === it.hpp &&
        nextTargetGmPct === it.targetGmPct &&
        safeBaseSellPrice === (it.baseSellPrice ?? 0) &&
        safePromoDiscountRp === (it.promoDiscountRp ?? 0) &&
        safeUnitPrice === it.unitPrice &&
        nextHistoryQty === it.historyQty &&
        nextHistoryDpp === it.historyDpp &&
        nextHistoryHpp === it.historyHpp
      ) {
        return it;
      }

      return {
        ...it,
        tag: finalTag,
        productRole: finalRole,
        hpp: safeHpp,
        targetGmPct: nextTargetGmPct,
        baseSellPrice: safeBaseSellPrice,
        promoDiscountRp: safePromoDiscountRp,
        unitPrice: safeUnitPrice,
        historyQty: nextHistoryQty,
        historyDpp: nextHistoryDpp,
        historyNs: nextHistoryNs,
        historyHpp: nextHistoryHpp,
      };
    });

    // Reconcile total History NS DPP (and History GP when available) against authoritative daily_perf_records
    if (liveHistoryOverlay && liveHistoryOverlay.authMonthlyDpp > 0 && mapped.length > 0) {
      const { authMonthlyDpp, authMonthlyGp, usedWeightFallback } = liveHistoryOverlay;
      let currentTotalDpp = 0;
      for (let i = 0; i < mapped.length; i++) {
        currentTotalDpp += Math.max(0, mapped[i].historyDpp ?? 0);
      }

      const needsDppReconcile =
        usedWeightFallback ||
        currentTotalDpp <= 0 ||
        Math.abs(authMonthlyDpp - currentTotalDpp) > authMonthlyDpp * 0.005;

      let reconciled = mapped;
      if (needsDppReconcile) {
        if (currentTotalDpp > 0) {
          const dppScale = authMonthlyDpp / currentTotalDpp;
          reconciled = mapped.map((it) => {
            const nextDpp = (it.historyDpp ?? 0) * dppScale;
            const unitDpp = it.unitPrice / PPN_DIVISOR;
            return {
              ...it,
              historyDpp: nextDpp,
              historyNs: nextDpp * PPN_DIVISOR,
              historyQty:
                usedWeightFallback && unitDpp > 0
                  ? Math.max(0, Math.round(nextDpp / unitDpp))
                  : Math.max(0, Math.round(it.historyQty * dppScale)),
              historyHpp: (it.historyHpp ?? 0) * dppScale,
            };
          });
        } else {
          let stockValSum = 0;
          let validCount = 0;
          for (let i = 0; i < mapped.length; i++) {
            if (mapped[i].unitPrice > 0) {
              validCount++;
              stockValSum += Math.max(0, mapped[i].totalStok) * (mapped[i].unitPrice / PPN_DIVISOR);
            }
          }
          reconciled = mapped.map((it) => {
            if (it.unitPrice <= 0) return it;
            const unitDpp = it.unitPrice / PPN_DIVISOR;
            const weight =
              stockValSum > 0
                ? (Math.max(0, it.totalStok) * unitDpp) / stockValSum
                : validCount > 0
                  ? 1 / validCount
                  : 0;
            const nextDpp = authMonthlyDpp * weight;
            const exactQty = unitDpp > 0 ? nextDpp / unitDpp : 0;
            return {
              ...it,
              historyDpp: nextDpp,
              historyNs: nextDpp * PPN_DIVISOR,
              historyQty: Math.max(0, Math.round(exactQty)),
              historyHpp: exactQty * it.hpp,
            };
          });
        }
      }

      if (authMonthlyGp !== null) {
        const desiredTotalHpp = Math.max(0, authMonthlyDpp - authMonthlyGp);
        let currentTotalHpp = 0;
        for (let i = 0; i < reconciled.length; i++) {
          currentTotalHpp += Math.max(0, reconciled[i].historyHpp ?? 0);
        }
        if (currentTotalHpp > 0 && Math.abs(desiredTotalHpp - currentTotalHpp) > 1) {
          const hppScale = desiredTotalHpp / currentTotalHpp;
          reconciled = reconciled.map((it) => ({
            ...it,
            historyHpp: Math.max(0, (it.historyHpp ?? 0) * hppScale),
          }));
        } else if (currentTotalHpp <= 0 && desiredTotalHpp > 0) {
          reconciled = reconciled.map((it) => {
            const share = (it.historyDpp ?? 0) / authMonthlyDpp;
            return {
              ...it,
              historyHpp: desiredTotalHpp * share,
            };
          });
        }
      }

      return reconciled;
    }

    return mapped;
  }, [
    activeStoreTab,
    data,
    editableScopeKey,
    productByCodeMap,
    masterTagIndex,
    liveTagRules,
    postedPromoMap,
    liveHistoryOverlay,
    currentScopeState.selectedPricePeriodKey,
    masterGmConfig,
    periodKey,
  ]);

  const activeItemsDerived = useMemo(
    () => activeItems.map((it) => computeTargetItemDerived(it)),
    [activeItems]
  );

  type TargetHierarchyKey = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';
  const targetHierarchyLabels: Array<{ key: TargetHierarchyKey; label: string; shortLabel: string }> = [
    { key: 'dept', label: 'Department', shortLabel: 'Department' },
    { key: 'subdept', label: 'Subdepartment', shortLabel: 'Subdepartment' },
    { key: 'category', label: 'Category', shortLabel: 'Category' },
    { key: 'subcategory', label: 'Subcategory', shortLabel: 'Subcategory' },
    { key: 'item', label: 'Item', shortLabel: 'Item' },
  ];

  const getTargetHierarchyValue = (row: (typeof activeItemsDerived)[number], key: TargetHierarchyKey) => {
    if (key === 'item') return row.itemName || row.itemCode || '';
    return row[key] || '';
  };

  const targetHierarchyOptions = useMemo<Record<TargetHierarchyKey, ExcelFilterOption[]>>(() => {
    const out = {} as Record<TargetHierarchyKey, ExcelFilterOption[]>;
    targetHierarchyLabels.forEach(({ key }) => {
      const cascadedRows = activeItemsDerived.filter((row) =>
        targetHierarchyLabels.every(({ key: otherKey }) => {
          if (otherKey === key) return true;
          const selected = targetHierarchyFilters[otherKey] ?? [];
          return selected.length === 0 || selected.includes(getTargetHierarchyValue(row, otherKey));
        })
      );
      const values = Array.from(
        new Set(cascadedRows.map((row) => getTargetHierarchyValue(row, key)).filter(Boolean))
      ).sort((a, b) => a.localeCompare(b, 'id', { numeric: true }));
      out[key] = values.map((value) => ({ value, label: value }));
    });
    return out;
  }, [activeItemsDerived, targetHierarchyFilters]);

  const applyTargetHierarchyFilter = (key: TargetHierarchyKey, values: string[], isAll: boolean) => {
    setTargetHierarchyFilters((prev) => {
      const next = { ...prev };
      if (isAll || values.length === 0) delete next[key];
      else next[key] = values;
      return next;
    });
    setDimPage(1);
    setOpenTargetHierarchyFilter(null);
  };

  const wholesaleItems = useMemo(
    () =>
      activeItemsDerived.map((d) => ({
        itemCode: d.itemCode,
        itemName: d.itemName,
        dept: d.dept,
        subdept: d.subdept,
        category: d.category,
        subcategory: d.subcategory,
        hpp: d.hpp,
        sellPrice: d.baseSellPrice && d.baseSellPrice > 0 ? d.baseSellPrice : d.unitPrice,
      })),
    [activeItemsDerived]
  );

  // Status Badges for Parameter Panel
  const totalAvailableStockUnits = useMemo(
    () => activeItems.reduce((s, it) => s + it.totalStok, 0),
    [activeItems]
  );
  const totalHistoryQtyUnits = useMemo(
    () => activeItems.reduce((s, it) => s + it.historyQty, 0),
    [activeItems]
  );

  // Target & History Growth Numbers in Parameter Panel (NS DPP basis vs monthly-average History NS DPP)
  const parameterMetrics = useMemo(() => {
    const targetInputNs =
      activeStoreTab === 'all-store'
        ? data.sameStore.targetNetSales + data.newStore.targetNetSales
        : currentScopeState.targetNetSales;

    let histTotalDpp = 0;
    let histNonPromoDpp = 0;
    let promoTargetDpp = 0;
    activeItemsDerived.forEach((d) => {
      const hDpp = d.historyDpp !== undefined ? d.historyDpp : d.historyNs / PPN_DIVISOR;
      histTotalDpp += hDpp;
      if (d.isPromoLocked) {
        promoTargetDpp += d.targetDpp;
      } else {
        histNonPromoDpp += hDpp;
      }
    });

    const sisaTargetNonPromoDpp = Math.max(0, targetInputNs - promoTargetDpp);
    const targetGrowthTotalPct =
      histTotalDpp > 0 ? ((targetInputNs - histTotalDpp) / histTotalDpp) * 100 : 0;
    const growthNonPromoPct =
      histNonPromoDpp > 0
        ? ((sisaTargetNonPromoDpp - histNonPromoDpp) / histNonPromoDpp) * 100
        : 0;

    return {
      targetInputNs,
      targetGrowthTotalPct,
      growthNonPromoPct,
    };
  }, [activeStoreTab, data.sameStore.targetNetSales, data.newStore.targetNetSales, currentScopeState.targetNetSales, activeItemsDerived]);

  // Execute ⚡ Generate Target (PostgreSQL Server-Side Primary + Async Chunked Non-Blocking Fallback)
  const handleGenerateTarget = async () => {
    if (isGenerating || isPeriodLoading) return;
    setIsGenerating(true);

    const scopeLabel =
      activeStoreTab === 'all-store'
        ? 'All Store (Same + New Store)'
        : activeStoreTab === 'new-store'
          ? 'New Store'
          : 'Same Store';

    const taskId = globalLoading.start('Generate Target...', 10);

    try {
      await yieldToMainThread();
      const promoMap = await getPostedPromoItemsMap(periodKey, products);
      setPostedPromoMap(promoMap);

      // 1. Prefer PostgreSQL backend offloading when DB is connected
      let handledByServer = false;
      if (isDbConnected()) {
        globalLoading.setProgress(taskId, 24);
        const serverRes = await generateTargetPlanningViaServer({
          periodKey,
          scope: activeStoreTab,
          sameStore: {
            targetNetSales: data.sameStore.targetNetSales,
            historyStartISO: data.sameStore.historyStartISO,
            historyEndISO: data.sameStore.historyEndISO,
            selectedPricePeriodKey: data.sameStore.selectedPricePeriodKey || undefined,
          },
          newStore: {
            targetNetSales: data.newStore.targetNetSales,
            historyStartISO: data.newStore.historyStartISO,
            historyEndISO: data.newStore.historyEndISO,
            selectedPricePeriodKey: data.newStore.selectedPricePeriodKey || undefined,
          },
          stockRules: data.stockRules,
          tagRules: data.tagRules,
        });

        const serverHasUsableSales =
          serverRes.available &&
          ((serverRes.stats?.totalTransactionsScanned ?? 0) > 0 || transactions.length === 0);

        if (serverHasUsableSales) {
          globalLoading.setProgress(taskId, 92);
          await yieldToMainThread();

          setData((prev) => ({
            ...prev,
            ...(serverRes.sameStore
              ? {
                  sameStore: {
                    ...prev.sameStore,
                    items: serverRes.sameStore.items,
                    redistributionNotice: serverRes.sameStore.redistributionNotice,
                    generatedAtISO: serverRes.sameStore.generatedAtISO,
                    sourceMode: 'generated',
                    manualImportFileName: undefined,
                    manualImportedAtISO: undefined,
                  },
                }
              : {}),
            ...(serverRes.newStore
              ? {
                  newStore: {
                    ...prev.newStore,
                    items: serverRes.newStore.items,
                    redistributionNotice: serverRes.newStore.redistributionNotice,
                    generatedAtISO: serverRes.newStore.generatedAtISO,
                    sourceMode: 'generated',
                    manualImportFileName: undefined,
                    manualImportedAtISO: undefined,
                  },
                }
              : {}),
          }));

          // Always compute Panel 1 dimension summaries live from activeItemsDerived so totals match KPI Cards & Panel 2 exactly
          setServerDimSummaries(null);

          globalLoading.setProgress(taskId, 98);
          handledByServer = true;
          pushToast(`Target ${scopeLabel} berhasil di-generate.`, 'success');
        }
      }

      // 2. Async Chunked Non-Blocking Fallback (local mode / unsynced dataset)
      if (!handledByServer) {
        setServerDimSummaries(null);
        if (isTransactionsPartial) {
          const neededRanges: Array<{ start: string; end: string }> = [];
          if (activeStoreTab === 'all-store') {
            if (data.sameStore.historyStartISO && data.sameStore.historyEndISO) {
              neededRanges.push({
                start: data.sameStore.historyStartISO,
                end: data.sameStore.historyEndISO,
              });
            }
            if (data.newStore.historyStartISO && data.newStore.historyEndISO) {
              neededRanges.push({
                start: data.newStore.historyStartISO,
                end: data.newStore.historyEndISO,
              });
            }
          } else if (currentScopeState.historyStartISO && currentScopeState.historyEndISO) {
            neededRanges.push({
              start: currentScopeState.historyStartISO,
              end: currentScopeState.historyEndISO,
            });
          }
          if (neededRanges.length > 0) {
            await ensureTransactionRangesLoaded(neededRanges);
          }
        }
        const samePriceData = data.sameStore.selectedPricePeriodKey
          ? ((await loadHargaPeriodData(data.sameStore.selectedPricePeriodKey)) ?? null)
          : null;
        const newPriceData = data.newStore.selectedPricePeriodKey
          ? ((await loadHargaPeriodData(data.newStore.selectedPricePeriodKey)) ?? null)
          : null;
        const priceData =
          activeStoreTab === 'new-store' ? newPriceData : samePriceData;
        const dedupedTxs = deduplicateTransactions(transactions);
        const snapIdx = buildLatestSnapshotIndex(dailyStockSnapshots);

        const pushProgress = (p: { percent: number }) => {
          globalLoading.setProgress(taskId, p.percent);
        };

        if (activeStoreTab === 'all-store') {
          const sameBase = await buildBaselineHistoryItemsForScopeAsync({
            scope: 'same-store',
            products,
            branches,
            transactions,
            dailyPerfRecords,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            snapshots: dailyStockSnapshots,
            historyStartISO: data.sameStore.historyStartISO,
            historyEndISO: data.sameStore.historyEndISO,
            priceData: samePriceData,
            preIndexedSnapshots: snapIdx,
            dedupedTransactions: dedupedTxs,
            progressBasePct: 14,
            progressSpanPct: 28,
            onProgress: pushProgress,
          });
          const newBase = await buildBaselineHistoryItemsForScopeAsync({
            scope: 'new-store',
            products,
            branches,
            transactions,
            dailyPerfRecords,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            snapshots: dailyStockSnapshots,
            historyStartISO: data.newStore.historyStartISO,
            historyEndISO: data.newStore.historyEndISO,
            priceData: newPriceData,
            preIndexedSnapshots: snapIdx,
            dedupedTransactions: dedupedTxs,
            progressBasePct: 42,
            progressSpanPct: 24,
            onProgress: pushProgress,
          });
          const sameRes = await generateTargetPlanningForScopeAsync({
            scope: 'same-store',
            targetNetSales: data.sameStore.targetNetSales,
            baseItems: sameBase,
            postedPromoQtyByCode: promoMap,
            stockRules: data.stockRules,
            tagRules: data.tagRules,
            progressBasePct: 66,
            progressSpanPct: 16,
            onProgress: pushProgress,
          });
          const newRes = await generateTargetPlanningForScopeAsync({
            scope: 'new-store',
            targetNetSales: data.newStore.targetNetSales,
            baseItems: newBase,
            postedPromoQtyByCode: promoMap,
            stockRules: data.stockRules,
            tagRules: data.tagRules,
            progressBasePct: 82,
            progressSpanPct: 15,
            onProgress: pushProgress,
          });

          globalLoading.setProgress(taskId, 98);
          setData((prev) => ({
            ...prev,
            sameStore: {
              ...prev.sameStore,
              items: sameRes.items,
              redistributionNotice: sameRes.redistributionNotice,
              generatedAtISO: new Date().toISOString(),
              sourceMode: 'generated',
              manualImportFileName: undefined,
              manualImportedAtISO: undefined,
            },
            newStore: {
              ...prev.newStore,
              items: newRes.items,
              redistributionNotice: newRes.redistributionNotice,
              generatedAtISO: new Date().toISOString(),
              sourceMode: 'generated',
              manualImportFileName: undefined,
              manualImportedAtISO: undefined,
            },
          }));
          pushToast('Target All Store (Same Store + New Store) berhasil di-generate.', 'success');
        } else {
          const scope = activeStoreTab === 'new-store' ? 'new-store' : 'same-store';
          const base = await buildBaselineHistoryItemsForScopeAsync({
            scope,
            products,
            branches,
            transactions,
            dailyPerfRecords,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            snapshots: dailyStockSnapshots,
            historyStartISO: currentScopeState.historyStartISO,
            historyEndISO: currentScopeState.historyEndISO,
            priceData,
            preIndexedSnapshots: snapIdx,
            dedupedTransactions: dedupedTxs,
            progressBasePct: 14,
            progressSpanPct: 50,
            onProgress: pushProgress,
          });
          const res = await generateTargetPlanningForScopeAsync({
            scope,
            targetNetSales: currentScopeState.targetNetSales,
            baseItems: base,
            postedPromoQtyByCode: promoMap,
            stockRules: data.stockRules,
            tagRules: data.tagRules,
            progressBasePct: 64,
            progressSpanPct: 32,
            onProgress: pushProgress,
          });

          globalLoading.setProgress(taskId, 98);
          setData((prev) => ({
            ...prev,
            [editableScopeKey]: {
              ...prev[editableScopeKey],
              items: res.items,
              redistributionNotice: res.redistributionNotice,
              generatedAtISO: new Date().toISOString(),
              sourceMode: 'generated',
              manualImportFileName: undefined,
              manualImportedAtISO: undefined,
            },
          }));
          pushToast(
            `Target ${activeStoreTab === 'new-store' ? 'New Store' : 'Same Store'} berhasil di-generate.`,
            'success'
          );
        }
      }

      setPage(1);
      setDimPage(1);
    } catch (err) {
      pushToast(
        `Gagal generate target: ${err instanceof Error ? err.message : 'Terjadi kesalahan'}`,
        'warning'
      );
    } finally {
      setIsGenerating(false);
      globalLoading.finish(taskId);
    }
  };

  const handleGenerateTargetFromGmTable = async () => {
    const gmConfig = await loadMasterTargetGmConfigAsync();
    if (!gmConfig) {
      pushToast('Tabel Target GM% belum tersedia. Atur atau simpan Master Target GM% terlebih dahulu.', 'warning');
      return;
    }
    setData((prev) => {
      const applyGm = (items: TargetAllocationItemRow[]) =>
        items.map((item) => {
          const resolved = resolveTargetGmForRow(
            {
              itemCode: item.itemCode,
              subcategory: item.subcategory,
              category: item.category,
              subdept: item.subdept,
              dept: item.dept,
              productRole: item.productRole,
              tagProduct: item.tag,
            },
            gmConfig.targetGmTotalPct,
            gmConfig.rules,
            periodKey
          );
          return { ...item, targetGmPct: resolved.targetGmPct };
        });
      if (activeStoreTab === 'all-store') {
        return {
          ...prev,
          sameStore: { ...prev.sameStore, items: applyGm(prev.sameStore.items) },
          newStore: { ...prev.newStore, items: applyGm(prev.newStore.items) },
        };
      }
      return {
        ...prev,
        [editableScopeKey]: {
          ...prev[editableScopeKey],
          items: applyGm(prev[editableScopeKey].items),
        },
      };
    });
    pushToast('Target GM% diambil dari tabel Target GM%. Menjalankan Generate Target...', 'info');
    await handleGenerateTarget();
  };

  // Save & Integration 3: Target Planning -> Simulasi Harga
  const handleSaveTarget = async () => {
    await globalLoading.track('Menyimpan Target...', async () => {
      const res = await syncTargetPlanningToSimulasiHarga(data, products, transactions, channel);
      setSavedTargetPeriods(listSavedTargetPeriods(channel));
      pushToast(
        `Target ${channelLabel} ${formatPeriodLabel(periodKey)} disimpan & ${res.syncedCount} Target Qty tersinkron ke Simulasi Harga.`,
        'success'
      );
    });
  };

  // KPI Summaries (4 Target + 4 History)
  const kpiCards = useMemo(() => {
    let targetNs = 0;
    let targetDpp = 0;
    let targetGp = 0;
    let histNs = 0;
    let histDpp = 0;
    let histGp = 0;

    activeItemsDerived.forEach((d) => {
      targetNs += d.targetNs;
      targetDpp += d.targetDpp;
      targetGp += d.targetGp;
      histNs += d.historyNs;
      const hDpp = d.historyDpp !== undefined ? d.historyDpp : d.historyNs / PPN_DIVISOR;
      const hHpp = d.historyHpp !== undefined ? d.historyHpp : d.historyQty * d.hpp;
      histDpp += hDpp;
      histGp += hDpp - hHpp;
    });

    return {
      targetNs,
      targetDpp,
      targetGp,
      targetGmPct: computeWeightedGmPct(targetGp, targetDpp),
      histNs,
      histDpp,
      histGp,
      histGmPct: computeWeightedGmPct(histGp, histDpp),
    };
  }, [activeItemsDerived]);

  const activeRedistributionNotice =
    activeStoreTab === 'all-store'
      ? [data.sameStore.redistributionNotice, data.newStore.redistributionNotice]
          .filter(Boolean)
          .join(' ')
      : currentScopeState.redistributionNotice;

  // Panel 1: Detail Target per Dimensi (uses server-precomputed PostgreSQL summary when available & no live GM config override)
  const dimensionSummaryRows = useMemo<TargetDimensionSummaryRow[]>(() => {
    if (
      dimensionKey !== 'item' &&
      !masterGmConfig &&
      serverDimSummaries &&
      serverDimSummaries.scope === activeStoreTab
    ) {
      return serverDimSummaries.summaries[dimensionKey] ?? [];
    }

    const map = new Map<
      string,
      {
        name: string;
        itemCount: number;
        totalStok: number;
        histQty: number;
        targetQty: number;
        histNs: number;
        targetNs: number;
        promoTargetNs: number;
        nonPromoHistNs: number;
        nonPromoTargetNs: number;
        targetDpp: number;
        targetGp: number;
        gmSum: number;
        gmCnt: number;
      }
    >();

    activeItemsDerived.forEach((d) => {
      const key =
        dimensionKey === 'item'
          ? d.itemName || d.itemCode || 'Lainnya'
          : d[dimensionKey] || 'Lainnya';
      const histDpp = d.historyDpp !== undefined ? d.historyDpp : d.historyNs / PPN_DIVISOR;
      const cur = map.get(key) ?? {
        name: key,
        itemCount: 0,
        totalStok: 0,
        histQty: 0,
        targetQty: 0,
        histNs: 0,
        targetNs: 0,
        promoTargetNs: 0,
        nonPromoHistNs: 0,
        nonPromoTargetNs: 0,
        targetDpp: 0,
        targetGp: 0,
        gmSum: 0,
        gmCnt: 0,
      };
      cur.itemCount += 1;
      cur.totalStok += d.totalStok;
      cur.histQty += d.historyQty;
      cur.targetQty += d.targetQty;
      cur.histNs += histDpp;
      cur.targetNs += d.targetNs;
      if (d.isPromoLocked) cur.promoTargetNs += d.targetDpp;
      else {
        cur.nonPromoHistNs += histDpp;
        cur.nonPromoTargetNs += d.targetDpp;
      }
      cur.targetDpp += d.targetDpp;
      cur.targetGp += d.targetGp;
      cur.gmSum += d.actualTargetGmPct;
      cur.gmCnt += 1;
      map.set(key, cur);
    });

    return Array.from(map.values())
      .map(({ gmSum, gmCnt, ...r }) => ({
        ...r,
        growthPct: r.histNs > 0 ? ((r.targetDpp - r.histNs) / r.histNs) * 100 : 0,
        gmPct:
          r.targetDpp > 0
            ? computeWeightedGmPct(r.targetGp, r.targetDpp)
            : gmCnt > 0
              ? gmSum / gmCnt
              : 0,
      }))
      .sort((a, b) => b.targetDpp - a.targetDpp);
  }, [activeItemsDerived, dimensionKey, serverDimSummaries, activeStoreTab, masterGmConfig]);

  const dimensionFilterGetters: Record<string, (row: TargetDimensionSummaryRow) => string | number | null | undefined> = useMemo(
    () => ({
      name: (row) => row.name,
      itemCount: (row) => row.itemCount,
      totalStok: (row) => row.totalStok,
      histQty: (row) => row.histQty,
      targetQty: (row) => row.targetQty,
      histNs: (row) => row.histNs,
      targetDpp: (row) => row.targetDpp,
      growthPct: (row) => row.growthPct,
      targetGp: (row) => row.targetGp,
      gmPct: (row) => row.gmPct,
    }),
    []
  );

  const processedDimensionSummaryRows = useMemo(() => {
    const hierarchyFilteredItems = activeItemsDerived.filter((row) =>
      targetHierarchyLabels.every(({ key }) => {
        const selected = targetHierarchyFilters[key] ?? [];
        return selected.length === 0 || selected.includes(getTargetHierarchyValue(row, key));
      })
    );
    const allowedDimensionNames =
      hierarchyFilteredItems.length > 0
        ? new Set(
            hierarchyFilteredItems.map((row) =>
              dimensionKey === 'item'
                ? row.itemName || row.itemCode || 'Lainnya'
                : row[dimensionKey] || 'Lainnya'
            )
          )
        : new Set<string>();
    const hasHierarchyFilter = Object.values(targetHierarchyFilters).some((values) => values.length > 0);
    const filtered = dimensionSummaryRows.filter((row) =>
      (!hasHierarchyFilter || allowedDimensionNames.has(row.name)) &&
      Object.entries(dimensionColFilters).every(([colKey, allowedValues]) => {
        if (!allowedValues || allowedValues.length === 0) return true;
        const getter = dimensionFilterGetters[colKey];
        return getter ? matchColumnFilterValue(getter(row), allowedValues) : true;
      })
    );
    if (!dimensionSort) return filtered;
    const getter = dimensionFilterGetters[dimensionSort.col];
    if (!getter) return filtered;
    const mult = dimensionSort.dir === 'asc' ? 1 : -1;
    return [...filtered].sort((a, b) => {
      const av = getter(a);
      const bv = getter(b);
      const an = typeof av === 'number' ? av : Number(String(av ?? '').replace(/[^0-9.-]/g, ''));
      const bn = typeof bv === 'number' ? bv : Number(String(bv ?? '').replace(/[^0-9.-]/g, ''));
      if (Number.isFinite(an) && Number.isFinite(bn) && String(av ?? '').trim() !== '' && String(bv ?? '').trim() !== '') {
        return (an - bn) * mult;
      }
      return String(av ?? '').localeCompare(String(bv ?? ''), 'id', { numeric: true }) * mult;
    });
  }, [dimensionSummaryRows, dimensionColFilters, dimensionSort, dimensionFilterGetters, activeItemsDerived, targetHierarchyFilters, dimensionKey]);

  const setDimensionColFilter = (col: string, vals: string[], isAll: boolean) => {
    setDimensionColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
    setDimPage(1);
  };

  const pagedDimensionSummaryRows = useMemo(() => {
    const start = (dimPage - 1) * dimPageSize;
    return processedDimensionSummaryRows.slice(start, start + dimPageSize);
  }, [processedDimensionSummaryRows, dimPage, dimPageSize]);

  // Department Growth % Edit -> Auto-rebalance non-promo target across other departments
  const handleEditDeptGrowthPct = (deptName: string, newGrowthPct: number) => {
    if (activeStoreTab === 'all-store') {
      pushToast('Pilih tab Same Store atau New Store untuk mengedit target departemen.', 'info');
      return;
    }

    setServerDimSummaries(null);
    setData((prev) => {
      const scope = prev[editableScopeKey];
      const items = scope.items.map((x) => ({ ...x }));
      const deptItems = items.filter((i) => i.dept === deptName);
      const otherNonPromo = items.filter((i) => i.dept !== deptName && !i.isPromoLocked);

      const deptHistDpp = deptItems.reduce(
        (s, i) => s + (i.historyDpp !== undefined ? i.historyDpp : i.historyNs / PPN_DIVISOR),
        0
      );
      const deptPromoDpp = deptItems
        .filter((i) => i.isPromoLocked)
        .reduce((s, i) => s + computeTargetItemDerived(i).targetDpp, 0);
      const oldDeptNonPromoDpp = deptItems
        .filter((i) => !i.isPromoLocked)
        .reduce((s, i) => s + computeTargetItemDerived(i).targetDpp, 0);

      const desiredDeptTotalDpp = Math.max(deptPromoDpp, deptHistDpp * (1 + newGrowthPct / 100));
      const desiredDeptNonPromoDpp = Math.max(0, desiredDeptTotalDpp - deptPromoDpp);
      const deltaDpp = desiredDeptNonPromoDpp - oldDeptNonPromoDpp;

      const deptNonPromoItems = deptItems.filter((i) => !i.isPromoLocked);
      if (oldDeptNonPromoDpp > 0) {
        const scale = desiredDeptNonPromoDpp / oldDeptNonPromoDpp;
        deptNonPromoItems.forEach((it) => {
          const curDpp = computeTargetItemDerived(it).targetDpp;
          const nextDpp = Math.max(0, Math.round(curDpp * scale));
          const unitDpp = it.unitPrice / PPN_DIVISOR;
          it.allocatedTargetDpp = nextDpp;
          it.allocatedTargetNs = undefined;
          it.targetQty = unitDpp > 0 ? Math.max(0, Math.round(nextDpp / unitDpp)) : 0;
          it.dasarAlokasi = 'Revisi Manual Department Growth %';
        });
      }

      const otherNonPromoTotalDpp = otherNonPromo.reduce(
        (s, i) => s + computeTargetItemDerived(i).targetDpp,
        0
      );
      if (otherNonPromoTotalDpp > 0 && otherNonPromo.length > 0) {
        const nextOtherTargetDpp = Math.max(0, otherNonPromoTotalDpp - deltaDpp);
        const otherScale = nextOtherTargetDpp / otherNonPromoTotalDpp;
        otherNonPromo.forEach((it) => {
          const curDpp = computeTargetItemDerived(it).targetDpp;
          const nextDpp = Math.max(0, Math.round(curDpp * otherScale));
          const unitDpp = it.unitPrice / PPN_DIVISOR;
          it.allocatedTargetDpp = nextDpp;
          it.allocatedTargetNs = undefined;
          it.targetQty = unitDpp > 0 ? Math.max(0, Math.round(nextDpp / unitDpp)) : 0;
          it.dasarAlokasi = 'Auto-Rebalance antar Department';
        });
      }

      return {
        ...prev,
        [editableScopeKey]: {
          ...scope,
          items,
        },
      };
    });
  };

  // Panel 2 Filter Options:
  // - Tag filter options sourced directly from Master > Tag Product > Master Tag Product > Tag
  // - Role filter options sourced directly from Master > Tag Product > Master Tag Product > Role Group
  const filterOptions = useMemo(() => {
    const tagList: Array<{ code: string; label: string }> = [];
    const seenTags = new Set<string>();
    liveTagRules.forEach((r) => {
      const code = r.tag.trim().toUpperCase();
      if (!code || seenTags.has(code)) return;
      seenTags.add(code);
      tagList.push({
        code,
        label: r.description ? `${code} — ${r.description}` : code,
      });
    });

    const roleSet = new Set<string>(ROLE_CATEGORY_GROUPS);
    liveTagRules.forEach((r) => {
      const rg = resolveRoleCategoryGroup(r.tag, liveTagRules);
      if (rg) roleSet.add(rg);
    });

    const depts = new Set<string>();
    let hasUnmappedTag = false;
    let hasUnmappedRole = false;
    activeItemsDerived.forEach((d) => {
      if (d.dept) depts.add(d.dept);
      if (d.tag === '-') {
        hasUnmappedTag = true;
      } else if (d.tag && !seenTags.has(d.tag)) {
        seenTags.add(d.tag);
        tagList.push({ code: d.tag, label: d.tag });
      }
      if (d.productRole === 'LAINNYA') {
        hasUnmappedRole = true;
      } else if (d.productRole && !roleSet.has(d.productRole)) {
        roleSet.add(d.productRole);
      }
    });

    if (hasUnmappedTag) tagList.push({ code: '-', label: '- (Tanpa Tag)' });
    const roles = Array.from(roleSet);
    if (hasUnmappedRole) roles.push('LAINNYA');

    return {
      tags: tagList,
      roles,
      depts: Array.from(depts).sort(),
    };
  }, [activeItemsDerived, liveTagRules]);

  // Filtered options for Master Tag Product modal dropdown (sourced from Master > Tag Product > Master Tag Product)
  const filteredMasterTagOptions = useMemo(() => {
    const q = newTagInput.trim().toLowerCase();
    return liveTagRules
      .map((r) => ({
        tag: r.tag.trim().toUpperCase(),
        description: r.description,
        roleGroup: resolveRoleCategoryGroup(r.tag, liveTagRules) || '-',
      }))
      .filter((item) => {
        if (!q) return true;
        return (
          item.tag.toLowerCase().includes(q) ||
          item.description.toLowerCase().includes(q) ||
          item.roleGroup.toLowerCase().includes(q)
        );
      });
  }, [liveTagRules, newTagInput]);

  const itemFilterGetters = useMemo<
    Record<string, (row: TargetAllocationDerived) => string | number | null | undefined>
  >(
    () => ({
      itemCode: (r) => r.itemCode,
      itemName: (r) => r.itemName,
      tag: (r) => r.tag,
      productRole: (r) => r.productRole,
      dept: (r) => r.dept,
      subdept: (r) => r.subdept,
      category: (r) => r.category,
      subcategory: (r) => r.subcategory,
      stokDc: (r) => r.stokDc,
      stokToko: (r) => r.stokToko,
      totalStok: (r) => r.totalStok,
      historyQty: (r) => r.historyQty,
      targetQty: (r) => r.targetQty,
      growthQtyPct: (r) => Number(r.growthQtyPct.toFixed(1)),
      historyDpp: (r) =>
        Math.round(r.historyDpp !== undefined ? r.historyDpp : r.historyNs / PPN_DIVISOR),
      targetDpp: (r) => Math.round(r.targetDpp),
      nsGrowthPct: (r) => Number(r.nsGrowthPct.toFixed(1)),
      targetGp: (r) => Math.round(r.targetGp),
      actualTargetGmPct: (r) => Number(r.actualTargetGmPct.toFixed(1)),
      dasarAlokasi: (r) => r.dasarAlokasi,
      statusStok: (r) => r.statusStok,
    }),
    []
  );

  const setItemColFilter = (colKey: string, vals: string[], isAll: boolean) => {
    setItemColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[colKey];
      else next[colKey] = vals;
      return next;
    });
    setPage(1);
  };

  const filteredItems = useMemo(() => {
    const q = itemSearch.trim().toLowerCase();
    const activeColEntries = Object.entries(itemColFilters).filter(([, vals]) => vals.length > 0);
    return activeItemsDerived
      .filter((d) => {
        if (
          selectedDimensionFilter !== 'all' &&
          (d as unknown as Record<string, unknown>)[dimensionKey] !== selectedDimensionFilter
        ) {
          return false;
        }
        if (tagFilter.length > 0 && !tagFilter.includes(d.tag)) return false;
        if (roleFilter.length > 0 && !roleFilter.includes(d.productRole)) return false;
        if (deptFilter.length > 0 && !deptFilter.includes(d.dept)) return false;
        if (stockStatusFilter.length > 0 && !stockStatusFilter.includes(d.statusStok)) return false;
        if (q) {
          const hit =
            d.itemCode.toLowerCase().includes(q) ||
            d.itemName.toLowerCase().includes(q) ||
            d.subcategory.toLowerCase().includes(q);
          if (!hit) return false;
        }
        for (let i = 0; i < activeColEntries.length; i++) {
          const [colKey, allowed] = activeColEntries[i];
          const getter = itemFilterGetters[colKey];
          if (getter && !matchColumnFilterValue(getter(d), allowed)) {
            return false;
          }
        }
        return true;
      })
      .sort((a, b) => {
        if (itemExcelSort) {
          const getter = itemFilterGetters[itemExcelSort.col];
          if (getter) {
            const av = getter(a);
            const bv = getter(b);
            const mult = itemExcelSort.dir === 'asc' ? 1 : -1;
            if (typeof av === 'number' && typeof bv === 'number') {
              return (av - bv) * mult;
            }
            return String(av ?? '').localeCompare(String(bv ?? ''), 'id', { numeric: true }) * mult;
          }
        }
        const av = a[sortKey];
        const bv = b[sortKey];
        if (typeof av === 'number' && typeof bv === 'number') {
          return sortDir === 'asc' ? av - bv : bv - av;
        }
        return sortDir === 'asc'
          ? String(av).localeCompare(String(bv))
          : String(bv).localeCompare(String(av));
      });
  }, [
    activeItemsDerived,
    selectedDimensionFilter,
    dimensionKey,
    tagFilter,
    roleFilter,
    deptFilter,
    stockStatusFilter,
    itemSearch,
    itemColFilters,
    itemFilterGetters,
    itemExcelSort,
    sortKey,
    sortDir,
  ]);

  const pagedItems = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredItems.slice(start, start + pageSize);
  }, [filteredItems, page, pageSize]);

  const toggleSort = (key: ItemSortKey) => {
    if (sortKey === key) setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortKey(key);
      setSortDir('desc');
    }
  };

  const activeSourceMode: TargetSourceMode = useMemo(() => {
    if (activeStoreTab === 'same-store') return data.sameStore.sourceMode ?? 'generated';
    if (activeStoreTab === 'new-store') return data.newStore.sourceMode ?? 'generated';
    if (
      data.sameStore.sourceMode === 'manual-import' ||
      data.newStore.sourceMode === 'manual-import'
    ) {
      return 'manual-import';
    }
    return 'generated';
  }, [activeStoreTab, data.sameStore.sourceMode, data.newStore.sourceMode]);

  const activeManualFileName = useMemo(() => {
    if (activeStoreTab === 'same-store') return data.sameStore.manualImportFileName;
    if (activeStoreTab === 'new-store') return data.newStore.manualImportFileName;
    return data.sameStore.manualImportFileName || data.newStore.manualImportFileName;
  }, [
    activeStoreTab,
    data.sameStore.manualImportFileName,
    data.newStore.manualImportFileName,
  ]);

  const hasAnyTargetItems =
    data.sameStore.items.length > 0 || data.newStore.items.length > 0;

  const postPreviewStats = useMemo(() => {
    const scopeItems =
      postScopeChoice === 'all-store'
        ? combineSameAndNewStoreItems(data.sameStore.items, data.newStore.items)
        : postScopeChoice === 'new-store'
          ? data.newStore.items
          : data.sameStore.items;
    const derived = scopeItems.map(computeTargetItemDerived);
    let activeSkuCount = 0;
    let totalQty = 0;
    let totalNs = 0;
    let totalDpp = 0;
    let totalGp = 0;
    derived.forEach((d) => {
      if (d.targetQty > 0 || d.targetNs > 0 || d.targetGp !== 0) activeSkuCount++;
      totalQty += d.targetQty;
      totalNs += d.targetNs;
      totalDpp += d.targetDpp;
      totalGp += d.targetGp;
    });
    const postedNs = postNsBasis === 'inc-ppn' ? totalNs : totalDpp;
    const gmPct = computeWeightedGmPct(totalGp, totalDpp);
    return {
      totalSku: derived.length,
      activeSkuCount,
      totalQty,
      totalNs,
      totalDpp,
      postedNs,
      totalGp,
      gmPct,
      sameCount: data.sameStore.items.length,
      newCount: data.newStore.items.length,
    };
  }, [data.sameStore.items, data.newStore.items, postScopeChoice, postNsBasis]);

  const openImportModal = () => {
    setImportDefaultScope(activeStoreTab === 'new-store' ? 'new-store' : 'same-store');
    setImportApplyMode('replace');
    setImportFileName('');
    setImportPreview(null);
    setShowImportModal(true);
  };

  const handleSelectManualImportFile = async (file: File) => {
    setIsParsingImport(true);
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel/CSV kosong atau tidak memiliki baris data.', 'warning');
        setImportPreview(null);
        return;
      }
      const priceKey = currentScopeState.selectedPricePeriodKey || periodKey;
      const priceData = (await loadHargaPeriodData(priceKey)) ?? null;
      const parsed = parseManualTargetImportRows(rawRows, {
        defaultScope: importDefaultScope,
        periodKey,
        products,
        branches,
        snapshots: dailyStockSnapshots,
        existingSameItems: data.sameStore.items,
        existingNewItems: data.newStore.items,
        priceData,
      });
      if (parsed.validItemCount === 0) {
        pushToast(
          'Tidak ditemukan baris valid. Pastikan file memiliki kolom SKU dan Target Qty / Target NS / Target DPP / Target GP.',
          'warning'
        );
        setImportPreview(null);
        return;
      }
      setImportFileName(file.name);
      setImportPreview(parsed);
    } catch (err) {
      pushToast(
        `Gagal membaca file import: ${err instanceof Error ? err.message : 'Format file tidak valid'}`,
        'warning'
      );
      setImportPreview(null);
    } finally {
      setIsParsingImport(false);
    }
  };

  const handleApplyManualImport = () => {
    if (!importPreview || importPreview.validItemCount === 0) return;

    const nowISO = new Date().toISOString();
    const mergeItems = (
      existing: TargetAllocationItemRow[],
      incoming: TargetAllocationItemRow[]
    ): TargetAllocationItemRow[] => {
      if (importApplyMode === 'replace') return incoming;
      const byKey = new Map<string, TargetAllocationItemRow>();
      existing.forEach((it) => {
        const k = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
        byKey.set(k, it);
      });
      incoming.forEach((it) => {
        const k = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
        byKey.set(k, it);
      });
      return Array.from(byKey.values());
    };

    const sumNs = (items: TargetAllocationItemRow[]) =>
      Math.round(items.reduce((acc, it) => acc + computeTargetItemDerived(it).targetDpp, 0));

    // Clear server precomputed summaries so Panel 1 (Detail Target per Dimensi) recalculates live from imported items
    setServerDimSummaries(null);

    const hasSameIncoming = importPreview.sameStoreItems.length > 0;
    const hasNewIncoming = importPreview.newStoreItems.length > 0;

    if (hasSameIncoming) manualTargetOverrideRef.current.sameStore = true;
    if (hasNewIncoming) manualTargetOverrideRef.current.newStore = true;

    setData((prev) => {
      const nextSameItems = hasSameIncoming
        ? mergeItems(prev.sameStore.items, importPreview.sameStoreItems)
        : prev.sameStore.items;
      const nextNewItems = hasNewIncoming
        ? mergeItems(prev.newStore.items, importPreview.newStoreItems)
        : prev.newStore.items;

      return {
        ...prev,
        sameStore: hasSameIncoming
          ? {
              ...prev.sameStore,
              items: nextSameItems,
              targetNetSales: sumNs(nextSameItems),
              generatedAtISO: nowISO,
              sourceMode: 'manual-import',
              manualImportFileName: importFileName || 'Import Manual',
              manualImportedAtISO: nowISO,
              redistributionNotice: `Data target dimuat dari Import Manual (${importFileName || 'Excel'}) — ${nextSameItems.length} SKU terhubung ke Detail Target per Dimensi.`,
            }
          : prev.sameStore,
        newStore: hasNewIncoming
          ? {
              ...prev.newStore,
              items: nextNewItems,
              targetNetSales: sumNs(nextNewItems),
              generatedAtISO: nowISO,
              sourceMode: 'manual-import',
              manualImportFileName: importFileName || 'Import Manual',
              manualImportedAtISO: nowISO,
              redistributionNotice: `Data target dimuat dari Import Manual (${importFileName || 'Excel'}) — ${nextNewItems.length} SKU terhubung ke Detail Target per Dimensi.`,
            }
          : prev.newStore,
      };
    });

    // Switch tab automatically so user immediately sees imported items & Detail Target per Dimensi
    if (hasSameIncoming && hasNewIncoming) {
      setActiveStoreTab('all-store');
    } else if (hasNewIncoming && !hasSameIncoming && activeStoreTab === 'same-store') {
      setActiveStoreTab('new-store');
    } else if (hasSameIncoming && !hasNewIncoming && activeStoreTab === 'new-store') {
      setActiveStoreTab('same-store');
    }

    setPage(1);
    setDimPage(1);
    setSelectedDimensionFilter('');
    setShowImportModal(false);
    pushToast(
      `Import Manual berhasil diterapkan (${importPreview.validItemCount} SKU · Target NS ${formatCompactIDR(importPreview.summary.totalTargetNs)}). Detail Target per Dimensi otomatis diperbarui.`,
      'success'
    );
  };

  const openPostModal = () => {
    if (!hasAnyTargetItems) {
      pushToast(
        'Belum ada data target pada periode ini. Jalankan Generate Target atau Import Target Manual terlebih dahulu.',
        'warning'
      );
      return;
    }
    const defaultScope: TargetStoreTab =
      data.sameStore.items.length > 0 && data.newStore.items.length > 0
        ? 'all-store'
        : activeStoreTab === 'new-store' && data.newStore.items.length > 0
          ? 'new-store'
          : data.sameStore.items.length > 0
            ? 'same-store'
            : 'new-store';
    setPostScopeChoice(defaultScope);
    setPostNsBasis('dpp');
    setShowPostModal(true);
  };

  const handleConfirmPostTarget = async () => {
    if (isPosting) return;
    if (postPreviewStats.totalSku === 0) {
      pushToast('Scope yang dipilih belum memiliki item target untuk diposting.', 'warning');
      return;
    }
    setIsPosting(true);
    try {
      await globalLoading.track(`Posting Target ${channelLabel} ${formatPeriodLabel(periodKey)}...`, async () => {
        const res = await postTargetSimulationToReports({
          targetData: data,
          channel,
          scopeToPost: postScopeChoice,
          postedNsBasis: postNsBasis,
          postedBy: currentUser?.fullName || currentUser?.username || 'Admin',
          products,
          branches,
          transactions,
          dailyPerfRecords,
          existingTargets: targets,
        });

        if (channel === 'store') {
          importTargets(res.nextItemTargets, res.nextBranchTargets, 'replace');
        }
        setData(res.updatedTargetData);
        setSavedTargetPeriods(listSavedTargetPeriods(channel));
        setShowPostModal(false);

        pushToast(
          channel === 'store'
            ? `Target Store ${formatPeriodLabel(periodKey)} berhasil diposting (${res.postedSummary.itemCount} SKU · ${res.affectedBranchCount} outlet · NS ${formatCompactIDR(postNsBasis === 'inc-ppn' ? res.postedSummary.targetNs : res.postedSummary.targetDpp)} · GM% ${res.postedSummary.targetGmPct.toFixed(1)}%). Semua Report Sales & Master Target telah diperbarui.`
            : `Target Marketplace ${formatPeriodLabel(periodKey)} berhasil diposting (${res.postedSummary.itemCount} SKU · NS ${formatCompactIDR(postNsBasis === 'inc-ppn' ? res.postedSummary.targetNs : res.postedSummary.targetDpp)} · GM% ${res.postedSummary.targetGmPct.toFixed(1)}%). Master Target Marketplace & Simulasi Harga telah diperbarui.`,
          'success'
        );
      });
    } catch (err) {
      pushToast(
        `Gagal posting target: ${err instanceof Error ? err.message : 'Terjadi kesalahan'}`,
        'warning'
      );
    } finally {
      setIsPosting(false);
    }
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Header & Store Tabs */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                Target Planning (Simulasi Target) — {channelLabel}
              </h1>
              <span
                className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${
                  isMarketplace
                    ? 'bg-violet-50 border-violet-200 text-violet-700 dark:bg-violet-950/60 dark:border-violet-800 dark:text-violet-300'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-700 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-300'
                }`}
              >
                {isMarketplace ? (
                  <ShoppingBag className="w-3 h-3" />
                ) : (
                  <Store className="w-3 h-3" />
                )}
                {channelLabel}
              </span>
              <span
                className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${
                  activeSourceMode === 'manual-import'
                    ? 'bg-violet-50 border-violet-200 text-violet-700 dark:bg-violet-950/60 dark:border-violet-800 dark:text-violet-300'
                    : 'bg-amber-50 border-amber-200 text-amber-800 dark:bg-indigo-950/60 dark:border-indigo-800 dark:text-indigo-300'
                }`}
                title={
                  activeSourceMode === 'manual-import' && activeManualFileName
                    ? `Sumber: ${activeManualFileName}`
                    : 'Sumber: Skema Generate Otomatis'
                }
              >
                {activeSourceMode === 'manual-import' ? (
                  <>
                    <FileSpreadsheet className="w-3 h-3" />
                    Mode: Import Manual
                  </>
                ) : (
                  <>
                    <Zap className="w-3 h-3" />
                    Mode: Generate Otomatis
                  </>
                )}
              </span>
              {data.postedAtISO && (
                <span
                  className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-emerald-50 border border-emerald-200 text-emerald-700 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-300"
                  title={`Diposting ${new Date(data.postedAtISO).toLocaleString('id-ID')}${data.postedBy ? ` oleh ${data.postedBy}` : ''}`}
                >
                  <CheckCircle2 className="w-3 h-3" />
                  POSTED · {formatPeriodLabel(periodKey)}
                </span>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton />
            {(() => {
              const { startDate, endDate } = monthYearToRangeISO(selectedYear, selectedMonth);
              return (
                <SingleCalendarRangePicker
                  startDate={startDate}
                  endDate={endDate}
                  onChangeRange={(_, endISO) => {
                    const { year, month } = extractYearMonthFromISO(endISO);
                    setSelectedYear(year);
                    setSelectedMonth(month);
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}

            {canEdit && (
              <button
                type="button"
                onClick={() => setIsEditMode((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border text-xs font-semibold transition-colors ${
                  isEditMode
                    ? 'bg-amber-100 border-amber-300 text-amber-900 dark:bg-amber-950/60 dark:border-amber-700 dark:text-amber-300'
                    : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200'
                }`}
              >
                <Edit3 className="w-3.5 h-3.5" />
                ✎ Edit / Revisi Target
              </button>
            )}

            <select
              value=""
              onChange={(e) => {
                const pk = e.target.value;
                if (!pk) return;
                const [y, m] = pk.split('-').map(Number);
                setSelectedYear(y);
                setSelectedMonth(m);
                void refreshPeriod(pk);
              }}
              className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#5C4E0E] dark:text-slate-200"
            >
              <option value="">Panggil Target Tersimpan ({savedTargetPeriods.length})</option>
              {savedTargetPeriods.map((sp) => (
                <option key={sp.periodKey} value={sp.periodKey}>
                  {sp.label} ({sp.itemCount} item)
                </option>
              ))}
            </select>

            {canEdit && (
              <>
                <button
                  type="button"
                  onClick={handleSaveTarget}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                >
                  <Save className="w-3.5 h-3.5" />
                  Simpan Target
                </button>

                <button
                  type="button"
                  onClick={openPostModal}
                  disabled={isPosting || !hasAnyTargetItems}
                  title={
                    hasAnyTargetItems
                      ? `Posting data target periode ${formatPeriodLabel(periodKey)} ke seluruh Report Sales & Master Target`
                      : 'Generate atau Import Manual target terlebih dahulu sebelum Posting'
                  }
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs font-semibold shadow-xs transition-colors"
                >
                  <Send className="w-3.5 h-3.5" />
                  {data.postedAtISO ? 'Posting Ulang Target' : 'Posting Target'}
                </button>
              </>
            )}
          </div>
        </div>

        {/* 3 Store Sub-Tabs */}
        <div className="pt-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="inline-flex p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800/80 border border-[#E8E2CC] dark:border-slate-700">
            {(
              [
                { id: 'same-store', label: 'Same Store' },
                { id: 'new-store', label: 'New Store' },
                { id: 'all-store', label: 'All Store (Gabungan)' },
              ] as Array<{ id: TargetStoreTab; label: string }>
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => {
                  setActiveStoreTab(tab.id);
                  setPage(1);
                  setDimPage(1);
                }}
                className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                  activeStoreTab === tab.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setShowStockModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              <Settings2 className="w-3.5 h-3.5" />
              Master Penentuan Target Berdasarkan Stock ({data.stockRules.length})
            </button>
            <button
              type="button"
              onClick={() => setShowTagModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              <Tags className="w-3.5 h-3.5" />
              Master Tag Product ({data.tagRules.length})
            </button>

            <div
              className="inline-flex items-center p-0.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/80"
              role="group"
              aria-label="Satuan Tampilan Nominal"
            >
              {(
                [
                  { id: 'rupiah', label: 'Rupiah' },
                  { id: 'jutaan', label: 'Jutaan' },
                  { id: 'milyaran', label: 'Milyaran' },
                ] as Array<{ id: CurrencyDisplayUnit; label: string }>
              ).map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setCurrencyUnit(opt.id)}
                  className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                    currencyUnit === opt.id
                      ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                      : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          </div>
        </div>
      </div>

      {/* Panel Parameter Generate Target */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
            Parameter Generate Target —{' '}
            {activeStoreTab === 'same-store'
              ? 'Same Store'
              : activeStoreTab === 'new-store'
                ? 'New Store'
                : 'All Store (Otomatis Same + New Store)'}
          </h2>

          {/* Status Badges */}
          <div className="flex flex-wrap items-center gap-2 text-[11px]">
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300 font-semibold">
              <CheckCircle2 className="w-3 h-3" />
              Stock Available ({totalAvailableStockUnits.toLocaleString('id-ID')} unit)
            </span>
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-[#FAF5E4] text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200 font-semibold">
              Sales History ({totalHistoryQtyUnits.toLocaleString('id-ID')} unit)
            </span>
            <span
              className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full font-semibold ${
                postedPromoMap.size > 0
                  ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                  : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
              }`}
            >
              <Lock className="w-3 h-3" />
              Program Promo: {postedPromoMap.size} item POSTED
            </span>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-7 gap-3 items-end text-xs">
          <div>
            <div className="flex items-center justify-between gap-1 mb-1">
              <label className="block font-semibold text-[#7A6A22] dark:text-slate-400">
                Target Net Sales (Rp)
              </label>
              {(() => {
                const linkedMasterNs =
                  activeStoreTab === 'same-store'
                    ? masterTargetNsByScope.same
                    : activeStoreTab === 'new-store'
                      ? masterTargetNsByScope.new
                      : masterTargetNsByScope.all;
                if (linkedMasterNs <= 0) return null;
                const isExactLinked = parameterMetrics.targetInputNs === linkedMasterNs;
                return isExactLinked ? (
                  <span className="text-[10px] font-semibold text-emerald-700 dark:text-emerald-400">
                    Link Master Target
                  </span>
                ) : activeStoreTab !== 'all-store' ? (
                  <button
                    type="button"
                    onClick={() => {
                      manualTargetOverrideRef.current[editableScopeKey] = false;
                      setData((prev) => ({
                        ...prev,
                        [editableScopeKey]: {
                          ...prev[editableScopeKey],
                          targetNetSales: linkedMasterNs,
                        },
                      }));
                    }}
                    className="text-[10px] font-semibold text-amber-700 hover:text-amber-900 dark:text-amber-400 dark:hover:text-amber-300 underline"
                    title={`Kembalikan ke Master Target: Rp ${formatIntegerWithDots(linkedMasterNs)}`}
                  >
                    Ambil Master
                  </button>
                ) : null;
              })()}
            </div>
            <input
              ref={targetNsInputRef}
              type="text"
              inputMode="numeric"
              disabled={activeStoreTab === 'all-store'}
              placeholder="0"
              value={formatIntegerWithDots(parameterMetrics.targetInputNs)}
              onChange={(e) => {
                const rawValue = e.target.value;
                const cursorPos = e.target.selectionStart ?? rawValue.length;
                const digitsBeforeCursor = rawValue.slice(0, cursorPos).replace(/\D/g, '').length;
                const digitsOnly = rawValue.replace(/\D/g, '');
                const val = digitsOnly ? Number.parseInt(digitsOnly, 10) : 0;
                const formatted = formatIntegerWithDots(val);
                manualTargetOverrideRef.current[editableScopeKey] = true;
                setData((prev) => ({
                  ...prev,
                  [editableScopeKey]: { ...prev[editableScopeKey], targetNetSales: val },
                }));
                window.requestAnimationFrame(() => {
                  const el = targetNsInputRef.current;
                  if (!el) return;
                  let seenDigits = 0;
                  let nextPos = formatted.length;
                  for (let i = 0; i < formatted.length; i++) {
                    if (/\d/.test(formatted[i])) {
                      seenDigits++;
                    }
                    if (seenDigits >= digitsBeforeCursor) {
                      nextPos = digitsBeforeCursor === 0 ? 0 : i + 1;
                      break;
                    }
                  }
                  try {
                    el.setSelectionRange(nextPos, nextPos);
                  } catch {}
                });
              }}
              className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 font-mono-num font-bold text-[#5C4E0E] dark:text-white disabled:opacity-70"
            />
          </div>

          <div>
            <label className="block font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
              Target Growth Total (%)
            </label>
            <div className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/50 font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
              {formatPercent(parameterMetrics.targetGrowthTotalPct, true, 1)}
            </div>
          </div>

          <div>
            <label className="block font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
              Growth Non Promo (%)
            </label>
            <div className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/50 font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
              {formatPercent(parameterMetrics.growthNonPromoPct, true, 1)}
            </div>
          </div>

          <div>
            <div className="flex items-center justify-between gap-1 mb-1">
              <label className="block font-semibold text-[#7A6A22] dark:text-slate-400">
                History Sales (Start – End)
              </label>
              <span className="text-[10px] font-semibold text-[#5C4E0E] dark:text-amber-300">
                {activeHistoryMonthSpan <= 1
                  ? 'Total 1 bln'
                  : `Avg/bln (${activeHistoryMonthSpan} bln)`}
              </span>
            </div>
            <SingleCalendarRangePicker
              startDate={currentScopeState.historyStartISO}
              endDate={currentScopeState.historyEndISO}
              align="left"
              wrapperClassName="w-full"
              onChangeRange={(s, e) =>
                setData((prev) =>
                  activeStoreTab === 'all-store'
                    ? {
                        ...prev,
                        sameStore: {
                          ...prev.sameStore,
                          historyStartISO: s,
                          historyEndISO: e,
                        },
                        newStore: {
                          ...prev.newStore,
                          historyStartISO: s,
                          historyEndISO: e,
                        },
                      }
                    : {
                        ...prev,
                        [editableScopeKey]: {
                          ...prev[editableScopeKey],
                          historyStartISO: s,
                          historyEndISO: e,
                        },
                      }
                )
              }
              buttonClassName="w-full inline-flex items-center gap-1.5 px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700/80 hover:border-[#7A6A22] dark:hover:border-[#F9A602] font-mono-num text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors cursor-pointer"
            />
          </div>

          <div>
            <label className="block font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
              Rekomendasi Harga/GM%
            </label>
            <select
              value={currentScopeState.selectedPricePeriodKey}
              onChange={(e) =>
                setData((prev) => ({
                  ...prev,
                  [editableScopeKey]: {
                    ...prev[editableScopeKey],
                    selectedPricePeriodKey: e.target.value,
                  },
                }))
              }
              className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs"
            >
              <option value="">Harga Master Produk (Default)</option>
              {savedHargaPeriods.map((hp) => (
                <option key={hp.periodKey} value={hp.periodKey}>
                  Simulasi Harga {hp.label}
                </option>
              ))}
            </select>
          </div>

          <div className="lg:col-span-2">
            <div className="flex gap-2">
              <button
                type="button"
                disabled={isGenerating || isPeriodLoading}
                onClick={handleGenerateTarget}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-[#5C4E0E] dark:text-white font-bold shadow-xs transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <Zap className="w-4 h-4" />
                Generate Target
              </button>
              <button
                type="button"
                disabled={isGenerating || isPeriodLoading}
                onClick={handleGenerateTargetFromGmTable}
                className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl border border-emerald-500 bg-emerald-50 hover:bg-emerald-100 dark:bg-emerald-950/40 dark:hover:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300 font-bold shadow-xs transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <Zap className="w-4 h-4" />
                Generate Target GM%
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* Redistribution Warning Banner */}
      {activeRedistributionNotice && (
        <div className="bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-800 rounded-xl p-3 flex items-start gap-2.5 text-xs text-amber-900 dark:text-amber-200">
          <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600 dark:text-amber-400" />
          <div>{activeRedistributionNotice}</div>
        </div>
      )}

      {/* KPIs: 3 TARGET (NS DPP, GP, GM%) + 3 HISTORY SALES (Rata-rata/bln NS DPP, GP, GM%) */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          {[
            {
              label: 'Target NS DPP',
              val: formatTargetCurrency(kpiCards.targetDpp, currencyUnit),
              sub: formatIDR(kpiCards.targetDpp),
            },
            {
              label: 'Target GP',
              val: formatTargetCurrency(kpiCards.targetGp, currencyUnit),
              sub: formatIDR(kpiCards.targetGp),
            },
            {
              label: 'Target GM%',
              val: formatPercent(kpiCards.targetGmPct, false, 2),
              sub: 'Target Margin',
            },
          ].map((k) => (
            <div
              key={k.label}
              className="bg-[#FAF5E4]/85 dark:bg-slate-900 rounded-xl border border-[#DDD5B8] dark:border-indigo-900/50 p-3 shadow-2xs"
            >
              <div className="text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300">
                {k.label}
              </div>
              <div className="mt-1 text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white truncate">
                {k.val}
              </div>
              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                {k.sub}
              </div>
            </div>
          ))}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          {(() => {
            const histBasisTag =
              activeHistoryMonthSpan <= 1
                ? 'Total 1 bln'
                : `Avg 1 bln (${activeHistoryMonthSpan} bln)`;
            return [
              {
                label: 'History NS DPP',
                val: formatTargetCurrency(kpiCards.histDpp, currencyUnit),
                sub: `${histBasisTag} · ${formatIDR(kpiCards.histDpp)}`,
              },
              {
                label: 'History GP',
                val: formatTargetCurrency(kpiCards.histGp, currencyUnit),
                sub: `${histBasisTag} · ${formatIDR(kpiCards.histGp)}`,
              },
              {
                label: 'History GM%',
                val: formatPercent(kpiCards.histGmPct, false, 2),
                sub: `${histBasisTag} · History Margin`,
              },
            ];
          })().map((k) => (
            <div
              key={k.label}
              className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-3 shadow-2xs"
            >
              <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                {k.label}
              </div>
              <div className="mt-1 text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white truncate">
                {k.val}
              </div>
              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                {k.sub}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* PANEL 1 — Detail Target per Dimensi */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail Target per Dimensi
            </h2>
            <div className="inline-flex items-center gap-1 text-xs">
              <span className="px-2 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                Tampilkan Baris per:
              </span>
              <div className="flex items-center p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 text-xs">
                {(
                  [
                    { k: 'subcategory', label: 'Subcategory' },
                    { k: 'category', label: 'Category' },
                    { k: 'subdept', label: 'Sub Dept.' },
                    { k: 'dept', label: 'Department' },
                    { k: 'item', label: 'Item' },
                  ] as Array<{ k: TargetDimensionKey; label: string }>
                ).map((opt) => (
                <button
                  key={opt.k}
                  type="button"
                  onClick={() => {
                    setDimensionKey(opt.k);
                    setSelectedDimensionFilter('all');
                    setDimensionColFilters({});
                    setDimensionSort(null);
                    setDimPage(1);
                  }}
                  className={`px-3 py-1.5 rounded-lg font-medium transition-colors whitespace-nowrap ${
                    dimensionKey === opt.k
                      ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-xs'
                      : 'text-[#7A6A22] dark:text-slate-400'
                  }`}
                >
                  {opt.label}
                </button>
                ))}
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {selectedDimensionFilter !== 'all' && (
              <button
                type="button"
                onClick={() => setSelectedDimensionFilter('all')}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#5C4E0E] dark:text-slate-200"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset Filter ({selectedDimensionFilter})
              </button>
            )}
            {canExport && (
              <button
                type="button"
                onClick={() =>
                  void exportWorkbookXLSX(`Target_Planning_${activeStoreTab}_${periodKey}.xlsx`, [
                    {
                      name: 'Target Dimensi',
                      rows: dimensionSummaryRows.map((d) => ({
                        Dimensi: d.name,
                        'Jumlah Item': d.itemCount,
                        'Total Stok': d.totalStok,
                        'History Qty': d.histQty,
                        'Target Qty': d.targetQty,
                        'History NS DPP': Math.round(d.histNs),
                        'Target NS DPP': Math.round(d.targetDpp),
                        'Growth %': Number(d.growthPct.toFixed(2)),
                        'Target GP': Math.round(d.targetGp),
                        'Target GM%': Number(d.gmPct.toFixed(2)),
                      })),
                    },
                    {
                      name: 'Detail Alokasi Item',
                      rows: filteredItems.map((it) => ({
                        SKU: it.itemCode,
                        'Item Name': it.itemName,
                        Tag: it.tag,
                        'Product Role': it.productRole,
                        Dept: it.dept,
                        'Sub Dept': it.subdept,
                        Category: it.category,
                        Subcategory: it.subcategory,
                        'Stok DC': it.stokDc,
                        'Stok Toko': it.stokToko,
                        'Total Stok': it.totalStok,
                        'History Qty': it.historyQty,
                        'Target Qty': it.targetQty,
                        'History NS DPP': Math.round(
                          it.historyDpp !== undefined ? it.historyDpp : it.historyNs / PPN_DIVISOR
                        ),
                        'Target NS DPP': Math.round(it.targetDpp),
                        'Growth %': Number(it.nsGrowthPct.toFixed(2)),
                        'Target GP': Math.round(it.targetGp),
                        'Target GM%': Number(it.actualTargetGmPct.toFixed(2)),
                        'Dasar Alokasi': it.dasarAlokasi,
                        'Status Stok': it.statusStok,
                      })),
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 text-xs font-semibold"
              >
                <Download className="w-3.5 h-3.5" />
                Export Target
              </button>
            )}
          </div>
        </div>

        <div className="px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800 border-y border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-2">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
            <Filter className="w-3 h-3 text-[#F9A602]" />
            <span>Filter:</span>
          </span>
          {targetHierarchyLabels.map(({ key, label, shortLabel }) => {
            const selected = targetHierarchyFilters[key] ?? [];
            const isOpen = openTargetHierarchyFilter === key;
            const displayLabel =
              selected.length === 1
                ? `${shortLabel}: ${selected[0]}`
                : selected.length > 1
                  ? `${shortLabel} (${selected.length})`
                  : `${label}: Semua`;
            return (
              <div key={key} className="relative">
                <button
                  type="button"
                  onClick={() => setOpenTargetHierarchyFilter((current) => (current === key ? null : key))}
                  className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[200px] ${
                    selected.length > 0 || isOpen
                      ? 'border-[#F9A602] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300 font-semibold'
                      : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300'
                  }`}
                >
                  <span className="truncate">{displayLabel}</span>
                  <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
                </button>
                {isOpen && (
                  <ExcelFilterPopover
                    options={targetHierarchyOptions[key]}
                    selectedValues={selected}
                    emptyMeansAll
                    onApply={(vals, isAll) => applyTargetHierarchyFilter(key, vals, isAll)}
                    onCancel={() => setOpenTargetHierarchyFilter(null)}
                    searchPlaceholder={`Cari ${label.toLowerCase()}...`}
                    selectAllLabel="(Pilih Semua)"
                    widthClass="w-[280px]"
                  />
                )}
              </div>
            );
          })}
        </div>

        <div className="overflow-x-auto max-h-[340px] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th className="sticky top-0 left-0 z-30 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left min-w-[180px]">
                  <ExcelHeaderFilter
                    label={dimensionKey.toUpperCase()}
                    colKey="name"
                    getOptions={() => buildColumnFilterOptions(dimensionSummaryRows, (r) => r.name)}
                    selectedValues={dimensionColFilters.name ?? []}
                    onApplyFilter={(vals, isAll) => setDimensionColFilter('name', vals, isAll)}
                    sortState={dimensionSort}
                    onSortChange={setDimensionSort}
                  />
                </th>
                {[
                  { label: 'Item', colKey: 'itemCount', isNumeric: true },
                  { label: 'Total Stok', colKey: 'totalStok', isNumeric: true },
                  { label: 'History Qty', colKey: 'histQty', isNumeric: true },
                  { label: 'Target Qty', colKey: 'targetQty', isNumeric: true },
                  { label: 'History NS DPP', colKey: 'histNs', isNumeric: true },
                  { label: 'Target NS DPP', colKey: 'targetDpp', isNumeric: true },
                  { label: 'Growth %', colKey: 'growthPct', isNumeric: true },
                  { label: 'Target GP', colKey: 'targetGp', isNumeric: true },
                  { label: 'Target GM%', colKey: 'gmPct', isNumeric: true },
                ].map(({ label, colKey, isNumeric }) => (
                  <th
                    key={colKey}
                    className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right whitespace-nowrap"
                  >
                    <ExcelHeaderFilter
                      label={label}
                      colKey={colKey}
                      align="right"
                      isNumeric={isNumeric}
                      getOptions={() =>
                        buildColumnFilterOptions(dimensionSummaryRows, dimensionFilterGetters[colKey])
                      }
                      selectedValues={dimensionColFilters[colKey] ?? []}
                      onApplyFilter={(vals, isAll) => setDimensionColFilter(colKey, vals, isAll)}
                      sortState={dimensionSort}
                      onSortChange={setDimensionSort}
                    />
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {pagedDimensionSummaryRows.map((row) => {
                const isSelected = selectedDimensionFilter === row.name;
                return (
                  <tr
                    key={row.name}
                    onClick={() => {
                      setSelectedDimensionFilter((prev) =>
                        prev === row.name ? 'all' : row.name
                      );
                      setPage(1);
                    }}
                    className={`cursor-pointer transition-colors ${
                      isSelected
                        ? 'bg-[#FAF5E4] dark:bg-indigo-950/40'
                        : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                    }`}
                  >
                    <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white">
                      {row.name}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num">
                      {row.itemCount}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num">
                      {row.totalStok.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num">
                      {row.histQty.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num font-bold">
                      {row.targetQty.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                      {formatTargetCurrency(row.histNs, currencyUnit)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                      {formatTargetCurrency(row.targetDpp, currencyUnit)}
                    </td>
                    <td
                      onClick={(e) => {
                        if (isEditMode && dimensionKey === 'dept') e.stopPropagation();
                      }}
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold"
                    >
                      {isEditMode && dimensionKey === 'dept' && activeStoreTab !== 'all-store' ? (
                        <input
                          type="number"
                          step={0.5}
                          value={Number(row.growthPct.toFixed(1))}
                          onChange={(e) =>
                            handleEditDeptGrowthPct(row.name, Number(e.target.value))
                          }
                          className="w-16 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-amber-400 rounded px-1.5 py-0.5 font-bold"
                        />
                      ) : (
                        <span
                          className={
                            row.growthPct >= 0
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : 'text-rose-600'
                          }
                        >
                          {formatPercent(row.growthPct, true, 1)}
                        </span>
                      )}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                      {formatTargetCurrency(row.targetGp, currencyUnit)}
                    </td>
                    <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num font-bold">
                      {formatPercent(row.gmPct, false, 1)}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <ModuleTablePagination
          currentPage={dimPage}
          totalItems={processedDimensionSummaryRows.length}
          pageSize={dimPageSize}
          pageSizeOptions={[25, 50]}
          onPageChange={setDimPage}
          onPageSizeChange={(sz) => {
            setDimPageSize(sz);
            setDimPage(1);
          }}
          unitLabel="dimensi"
        />
      </div>

      {/* PANEL 2 — Detail Alokasi Item */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail Alokasi Item ({filteredItems.length} SKU)
            </h2>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <TableRefreshButton size="xs" />

            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={itemSearch}
                onChange={(e) => {
                  setItemSearch(e.target.value);
                  setPage(1);
                }}
                placeholder="Cari item / kode..."
                className="pl-8 pr-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs w-44"
              />
            </div>

            <ExcelColumnFilter
              variant="pill"
              label="Tag"
              shortLabel="Tag"
              options={filterOptions.tags.map((t) => ({ value: t.code, label: t.label }))}
              selectedValues={tagFilter}
              onApply={(vals, isAll) => {
                setTagFilter(isAll ? [] : vals);
                setPage(1);
              }}
            />

            <ExcelColumnFilter
              variant="pill"
              label="Role"
              shortLabel="Role"
              options={filterOptions.roles.map((r) => ({ value: r, label: r }))}
              selectedValues={roleFilter}
              onApply={(vals, isAll) => {
                setRoleFilter(isAll ? [] : vals);
                setPage(1);
              }}
            />

            <ExcelColumnFilter
              variant="pill"
              label="Dept"
              shortLabel="Dept"
              options={filterOptions.depts.map((dp) => ({ value: dp, label: dp }))}
              selectedValues={deptFilter}
              onApply={(vals, isAll) => {
                setDeptFilter(isAll ? [] : vals);
                setPage(1);
              }}
            />

            <ExcelColumnFilter
              variant="pill"
              label="Status Stok"
              shortLabel="Status"
              options={['Aman', 'Not OK', 'Kritis', 'OOS'].map((st) => ({ value: st, label: st }))}
              selectedValues={stockStatusFilter}
              onApply={(vals, isAll) => {
                setStockStatusFilter(isAll ? [] : vals);
                setPage(1);
              }}
            />

            {(tagFilter.length > 0 ||
              roleFilter.length > 0 ||
              deptFilter.length > 0 ||
              stockStatusFilter.length > 0 ||
              Object.keys(itemColFilters).length > 0 ||
              itemSearch.trim().length > 0) && (
              <button
                type="button"
                onClick={() => {
                  setTagFilter([]);
                  setRoleFilter([]);
                  setDeptFilter([]);
                  setStockStatusFilter([]);
                  setItemColFilters({});
                  setItemSearch('');
                  setPage(1);
                }}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
              >
                <RotateCcw className="w-3 h-3" />
                Reset Filter
              </button>
            )}

            {canImport && (
              <div className="inline-flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={openImportModal}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-violet-300 dark:border-violet-700 bg-violet-50 hover:bg-violet-100 dark:bg-violet-950/60 dark:hover:bg-violet-900/70 font-semibold text-violet-800 dark:text-violet-200 transition-colors"
                  title="Import target hitungan manual dari Excel/CSV (otomatis terhubung ke Detail Target per Dimensi)"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Import Target Manual
                </button>
                <button
                  type="button"
                  onClick={() =>
                    void downloadManualTargetTemplateXLSX({
                      periodKey,
                      scopeLabel:
                        activeStoreTab === 'all-store'
                          ? 'All_Store'
                          : activeStoreTab === 'new-store'
                            ? 'New_Store'
                            : 'Same_Store',
                      activeStoreTab,
                      existingItems: activeItemsDerived,
                      products,
                    })
                  }
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors"
                  title="Unduh template Excel (.xlsx) untuk pengisian target manual"
                >
                  <Download className="w-3.5 h-3.5" />
                  Template
                </button>
              </div>
            )}
          </div>
        </div>

        <div className="overflow-auto max-h-[60vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th className="sticky top-0 left-0 z-30 w-[112px] min-w-[112px] max-w-[112px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-left">
                  <ExcelHeaderFilter
                    label="SKU"
                    colKey="itemCode"
                    getOptions={() =>
                      buildColumnFilterOptions(activeItemsDerived, itemFilterGetters.itemCode)
                    }
                    selectedValues={itemColFilters.itemCode ?? []}
                    onApplyFilter={(vals, isAll) => setItemColFilter('itemCode', vals, isAll)}
                    sortState={itemExcelSort}
                    onSortChange={(next) => {
                      setItemExcelSort(next);
                      setPage(1);
                    }}
                    searchPlaceholder="Cari SKU..."
                  />
                </th>
                <th className="sticky top-0 left-[112px] z-30 w-[205px] min-w-[205px] max-w-[205px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-left shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]">
                  <ExcelHeaderFilter
                    label="Item Name"
                    colKey="itemName"
                    getOptions={() =>
                      buildColumnFilterOptions(activeItemsDerived, itemFilterGetters.itemName)
                    }
                    selectedValues={itemColFilters.itemName ?? []}
                    onApplyFilter={(vals, isAll) => setItemColFilter('itemName', vals, isAll)}
                    sortState={itemExcelSort}
                    onSortChange={(next) => {
                      setItemExcelSort(next);
                      setPage(1);
                    }}
                    searchPlaceholder="Cari nama item..."
                    widthClass="w-96"
                  />
                </th>
                {[
                  { label: 'Tag', colKey: 'tag' },
                  { label: 'Product Role', colKey: 'productRole' },
                  { label: 'Dept', colKey: 'dept' },
                  { label: 'Sub Dept', colKey: 'subdept' },
                  { label: 'Category', colKey: 'category' },
                  { label: 'Subcategory', colKey: 'subcategory' },
                  { label: 'Stok DC', colKey: 'stokDc', align: 'right' as const, isNumeric: true },
                  { label: 'Stok Toko', colKey: 'stokToko', align: 'right' as const, isNumeric: true },
                  { label: 'Total Stok', colKey: 'totalStok', align: 'right' as const, isNumeric: true },
                  { label: 'History Qty', colKey: 'historyQty', align: 'right' as const, isNumeric: true },
                  { label: 'Target Qty', colKey: 'targetQty', align: 'right' as const, isNumeric: true },
                  { label: 'Growth Qty', colKey: 'growthQtyPct', align: 'right' as const, isNumeric: true },
                  {
                    label: 'History NS DPP',
                    colKey: 'historyDpp',
                    align: 'right' as const,
                    isNumeric: true,
                    isCurrency: true,
                  },
                  {
                    label: 'Target NS DPP',
                    colKey: 'targetDpp',
                    align: 'right' as const,
                    isNumeric: true,
                    isCurrency: true,
                  },
                  { label: 'Growth', colKey: 'nsGrowthPct', align: 'right' as const, isNumeric: true },
                  {
                    label: 'Target GP',
                    colKey: 'targetGp',
                    align: 'right' as const,
                    isNumeric: true,
                    isCurrency: true,
                  },
                  {
                    label: 'Target GM%',
                    colKey: 'actualTargetGmPct',
                    align: 'right' as const,
                    isNumeric: true,
                  },
                  { label: 'Dasar Alokasi', colKey: 'dasarAlokasi' },
                  { label: 'Status Stok', colKey: 'statusStok' },
                ].map((col) => (
                  <th
                    key={col.colKey}
                    className={`sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 whitespace-nowrap ${
                      col.align === 'right' ? 'text-right' : 'text-left'
                    }`}
                  >
                    <ExcelHeaderFilter
                      label={col.label}
                      colKey={col.colKey}
                      align={col.align}
                      isNumeric={col.isNumeric}
                      getOptions={() =>
                        buildColumnFilterOptions(activeItemsDerived, itemFilterGetters[col.colKey], {
                          isNumeric: col.isNumeric,
                          formatLabel: col.isCurrency
                            ? (v) => formatTargetCurrency(Number(v), currencyUnit)
                            : undefined,
                        })
                      }
                      selectedValues={itemColFilters[col.colKey] ?? []}
                      onApplyFilter={(vals, isAll) => setItemColFilter(col.colKey, vals, isAll)}
                      sortState={itemExcelSort}
                      onSortChange={(next) => {
                        setItemExcelSort(next);
                        setPage(1);
                      }}
                    />
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {pagedItems.map((d) => {
                const handleUpdateTargetQty = (qty: number) => {
                  if (!canEdit || d.isPromoLocked) return;
                  setServerDimSummaries(null);

                  const applyItemsQtyUpdate = (
                    items: TargetAllocationItemRow[],
                    newQty: number
                  ): { nextItems: TargetAllocationItemRow[]; totalDpp: number } => {
                    const nextItems = items.map((it) =>
                      it.itemCode === d.itemCode
                        ? {
                            ...it,
                            targetQty: newQty,
                            allocatedTargetDpp: undefined,
                            allocatedTargetNs: undefined,
                            manualTargetNs: undefined,
                            manualTargetDpp: undefined,
                            manualTargetGp: undefined,
                            dasarAlokasi: 'Edit Manual Item',
                          }
                        : it
                    );
                    const totalDpp = Math.round(
                      nextItems.reduce((sum, it) => sum + computeTargetItemDerived(it).targetDpp, 0)
                    );
                    return { nextItems, totalDpp };
                  };

                  setData((prev) => {
                    if (activeStoreTab !== 'all-store') {
                      manualTargetOverrideRef.current[editableScopeKey] = true;
                      const { nextItems, totalDpp } = applyItemsQtyUpdate(
                        prev[editableScopeKey].items,
                        qty
                      );
                      return {
                        ...prev,
                        [editableScopeKey]: {
                          ...prev[editableScopeKey],
                          items: nextItems,
                          targetNetSales: totalDpp,
                        },
                      };
                    }

                    // All Store tab: distribute manual Qty across Same Store & New Store proportionally (or to whichever owns the SKU)
                    const inSame = prev.sameStore.items.find((it) => it.itemCode === d.itemCode);
                    const inNew = prev.newStore.items.find((it) => it.itemCode === d.itemCode);
                    let sameQty = inSame?.targetQty ?? 0;
                    let newQty = inNew?.targetQty ?? 0;
                    if (inSame && inNew) {
                      const prevSum = sameQty + newQty;
                      sameQty = prevSum > 0 ? Math.round((qty * sameQty) / prevSum) : qty;
                      newQty = Math.max(0, qty - sameQty);
                    } else if (inSame) {
                      sameQty = qty;
                    } else if (inNew) {
                      newQty = qty;
                    }

                    const nextSame = inSame
                      ? applyItemsQtyUpdate(prev.sameStore.items, sameQty)
                      : null;
                    const nextNew = inNew ? applyItemsQtyUpdate(prev.newStore.items, newQty) : null;
                    if (nextSame) manualTargetOverrideRef.current.sameStore = true;
                    if (nextNew) manualTargetOverrideRef.current.newStore = true;

                    return {
                      ...prev,
                      sameStore: nextSame
                        ? {
                            ...prev.sameStore,
                            items: nextSame.nextItems,
                            targetNetSales: nextSame.totalDpp,
                          }
                        : prev.sameStore,
                      newStore: nextNew
                        ? {
                            ...prev.newStore,
                            items: nextNew.nextItems,
                            targetNetSales: nextNew.totalDpp,
                          }
                        : prev.newStore,
                    };
                  });
                };
                return (
                  <tr
                    key={d.itemCode}
                    className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60"
                  >
                    <td className="sticky left-0 z-10 w-[112px] min-w-[112px] max-w-[112px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-mono-num">
                      {d.itemCode}
                    </td>
                    <td
                      title={d.itemName}
                      className="sticky left-[112px] z-10 w-[205px] min-w-[205px] max-w-[205px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-medium text-[#5C4E0E] dark:text-white truncate shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
                    >
                      {d.itemName}
                    </td>
                    <td
                      title={masterTagRuleByCode.get(d.tag)?.description || d.tag}
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap"
                    >
                      <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                        {d.tag}
                      </span>
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap font-medium text-[#5C4E0E] dark:text-slate-200">
                      {d.productRole}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {d.dept}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {d.subdept}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {d.category}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {d.subcategory}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                      {d.stokDc.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                      {d.stokToko.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold">
                      {d.totalStok.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                      {d.historyQty.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold">
                      {canEdit && !d.isPromoLocked ? (
                        <input
                          type="text"
                          inputMode="numeric"
                          value={d.targetQty > 0 ? d.targetQty.toLocaleString('id-ID') : '0'}
                          onChange={(e) => {
                            const digits = e.target.value.replace(/\D/g, '');
                            handleUpdateTargetQty(digits ? Number.parseInt(digits, 10) : 0);
                          }}
                          title="Edit manual Target Qty (otomatis menghitung ulang total Target Sales)"
                          className="w-20 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#C9BE98] dark:border-amber-600/70 focus:border-[#7A6A22] dark:focus:border-[#F9A602] rounded px-1.5 py-0.5 text-[#5C4E0E] dark:text-white focus:outline-none"
                        />
                      ) : (
                        <span className="inline-flex items-center gap-1">
                          {d.isPromoLocked && (
                            <Lock className="w-3 h-3 text-amber-600 dark:text-amber-400" />
                          )}
                          {d.targetQty.toLocaleString('id-ID')}
                        </span>
                      )}
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num ${
                        d.growthQtyPct >= 0
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : 'text-rose-600'
                      }`}
                    >
                      {formatPercent(d.growthQtyPct, true, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      {formatTargetCurrency(
                        d.historyDpp !== undefined ? d.historyDpp : d.historyNs / PPN_DIVISOR,
                        currencyUnit
                      )}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                      {formatTargetCurrency(d.targetDpp, currencyUnit)}
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num ${
                        d.nsGrowthPct >= 0
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : 'text-rose-600'
                      }`}
                    >
                      {formatPercent(d.nsGrowthPct, true, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      {formatTargetCurrency(d.targetGp, currencyUnit)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold">
                      {formatPercent(d.actualTargetGmPct, false, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                      {d.dasarAlokasi}
                    </td>
                    <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      <span
                        className={`inline-block px-2 py-0.5 rounded-full text-[10px] font-bold ${
                          d.statusStok === 'Aman'
                            ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                            : d.statusStok === 'Kritis'
                              ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                              : 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                        }`}
                      >
                        {d.statusStok}
                      </span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <ModuleTablePagination
          currentPage={page}
          totalItems={filteredItems.length}
          pageSize={pageSize}
          pageSizeOptions={[25, 50]}
          onPageChange={setPage}
          onPageSizeChange={(sz) => {
            setPageSize(sz);
            setPage(1);
          }}
          unitLabel="item"
        />
      </div>

      {/* PANEL 3 — Harga Grosir (Target > Simulasi Target > Store) */}
      {!isMarketplace && (
        <WholesalePriceSection
          items={wholesaleItems}
          periodKey={periodKey}
          canExport={canExport}
          pushToast={pushToast}
        />
      )}

      {/* Modal 1: Master Penentuan Target Berdasarkan Stock */}
      {showStockModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-xl p-5 space-y-4 shadow-xl">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Master Penentuan Target Berdasarkan Stock
              </h3>
              <button type="button" onClick={() => setShowStockModal(false)}>
                <X className="w-4 h-4 text-[#7A6A22]" />
              </button>
            </div>

            <div className="grid grid-cols-12 gap-2 items-end text-xs">
              <div className="col-span-4">
                <label className="block font-semibold mb-1">Dimensi</label>
                <select
                  value={newStockLevel}
                  onChange={(e) => setNewStockLevel(e.target.value as StockRuleLevel)}
                  className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                >
                  <option value="subcategory">Subcategory</option>
                  <option value="category">Category</option>
                  <option value="subdept">Sub Dept.</option>
                </select>
              </div>
              <div className="col-span-5">
                <label className="block font-semibold mb-1">Nilai Dimensi</label>
                <input
                  type="text"
                  value={newStockValue}
                  onChange={(e) => setNewStockValue(e.target.value)}
                  placeholder="Contoh: KURMA BAM"
                  className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                />
              </div>
              <div className="col-span-2">
                <label className="flex items-center gap-1 text-[11px] font-semibold mb-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={newStockCap}
                    onChange={(e) => setNewStockCap(e.target.checked)}
                  />
                  Cap Stok
                </label>
              </div>
              <div className="col-span-1">
                <button
                  type="button"
                  onClick={() => {
                    if (!newStockValue.trim()) return;
                    const rule: TargetStockRule = {
                      id: `sr-${Date.now()}`,
                      level: newStockLevel,
                      value: newStockValue.trim(),
                      capToStock: newStockCap,
                    };
                    setData((prev) => ({ ...prev, stockRules: [...prev.stockRules, rule] }));
                    setNewStockValue('');
                  }}
                  className="w-full py-1.5 rounded-lg bg-[#DDD5B8] dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white flex items-center justify-center"
                >
                  <Plus className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="overflow-hidden rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-full text-xs">
                <thead className="bg-[#FAF5E4] dark:bg-slate-800">
                  <tr>
                    <th className="px-3 py-2 text-left">Dimensi</th>
                    <th className="px-3 py-2 text-left">Nilai</th>
                    <th className="px-3 py-2 text-center">Batasi Max = Total Stok</th>
                    <th className="px-3 py-2 text-center">Hapus</th>
                  </tr>
                </thead>
                <tbody>
                  {data.stockRules.map((r) => (
                    <tr key={r.id} className="border-t border-[#E8E2CC] dark:border-slate-800">
                      <td className="px-3 py-2 uppercase">{r.level}</td>
                      <td className="px-3 py-2 font-semibold">{r.value}</td>
                      <td className="px-3 py-2 text-center">
                        <input
                          type="checkbox"
                          checked={r.capToStock}
                          onChange={(e) =>
                            setData((prev) => ({
                              ...prev,
                              stockRules: prev.stockRules.map((x) =>
                                x.id === r.id ? { ...x, capToStock: e.target.checked } : x
                              ),
                            }))
                          }
                        />
                      </td>
                      <td className="px-3 py-2 text-center">
                        <button
                          type="button"
                          onClick={() =>
                            setData((prev) => ({
                              ...prev,
                              stockRules: prev.stockRules.filter((x) => x.id !== r.id),
                            }))
                          }
                          className="text-rose-600 p-1"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                  {data.stockRules.length === 0 && (
                    <tr>
                      <td colSpan={4} className="px-3 py-4 text-center text-[#7A6A22]">
                        Belum ada aturan stock cap aktif.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => setShowStockModal(false)}
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] text-white text-xs font-semibold"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal 2: Master Tag Product */}
      {showTagModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-xl p-5 space-y-4 shadow-xl">
            <div className="flex items-center justify-between">
              <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Master Tag Product (Aturan Alokasi Target)
              </h3>
              <button type="button" onClick={() => setShowTagModal(false)}>
                <X className="w-4 h-4 text-[#7A6A22]" />
              </button>
            </div>

            <div className="grid grid-cols-12 gap-2 items-end text-xs">
              <div className="col-span-6 relative" ref={tagDropdownRef}>
                <label className="block font-semibold mb-1">Nama Tag Product</label>
                <div className="relative">
                  <input
                    type="text"
                    value={newTagInput}
                    onFocus={() => setShowTagDropdown(true)}
                    onClick={() => setShowTagDropdown(true)}
                    onChange={(e) => {
                      setNewTagInput(e.target.value);
                      setShowTagDropdown(true);
                    }}
                    placeholder="Klik untuk pilih dari Master Tag Product..."
                    className="w-full pl-2.5 pr-7 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100"
                  />
                  <button
                    type="button"
                    onClick={() => setShowTagDropdown((v) => !v)}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-[#7A6A22] dark:text-slate-400"
                    tabIndex={-1}
                  >
                    <ChevronDown
                      className={`w-3.5 h-3.5 transition-transform ${
                        showTagDropdown ? 'rotate-180' : ''
                      }`}
                    />
                  </button>
                </div>

                {showTagDropdown && (
                  <div className="absolute left-0 right-0 top-full mt-1 z-50 max-h-56 overflow-y-auto rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-1 space-y-0.5">
                    {filteredMasterTagOptions.length === 0 ? (
                      <div className="px-2.5 py-3 text-center text-[11px] text-slate-400">
                        Tag tidak ditemukan di Master Tag Product.
                      </div>
                    ) : (
                      filteredMasterTagOptions.map((opt) => (
                        <button
                          key={opt.tag}
                          type="button"
                          onClick={() => {
                            setNewTagInput(opt.tag);
                            setShowTagDropdown(false);
                          }}
                          className="w-full flex items-center justify-between gap-2 px-2 py-1.5 rounded-lg text-left hover:bg-[#FDF9EC] dark:hover:bg-slate-800 transition-colors"
                        >
                          <div className="flex items-center gap-2 min-w-0">
                            <span className="inline-flex items-center justify-center min-w-[24px] px-1.5 py-0.5 rounded bg-[#DDD5B8]/70 dark:bg-[#F9A602]/25 font-mono-num font-bold text-[11px] text-[#5C4E0E] dark:text-indigo-200 shrink-0">
                              {opt.tag}
                            </span>
                            <span className="truncate text-[11px] font-medium text-[#5C4E0E] dark:text-slate-200">
                              {opt.description}
                            </span>
                          </div>
                          {opt.roleGroup !== '-' && (
                            <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 shrink-0">
                              {opt.roleGroup}
                            </span>
                          )}
                        </button>
                      ))
                    )}
                  </div>
                )}
              </div>
              <div className="col-span-5">
                <label className="block font-semibold mb-1">Aturan Target</label>
                <select
                  value={newTagAction}
                  onChange={(e) => setNewTagAction(e.target.value as TagTargetAction)}
                  className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                >
                  <option value="IN">IN (Masuk Target)</option>
                  <option value="OUT">OUT (Tidak Masuk Target / 0)</option>
                  <option value="FLUSH">FLUSH (Flush Out / Max Stok)</option>
                </select>
              </div>
              <div className="col-span-1">
                <button
                  type="button"
                  onClick={() => {
                    const cleaned = normalizeTagCode(newTagInput, liveTagRules) || newTagInput.trim().toUpperCase();
                    if (!cleaned) return;
                    const rule: TargetTagRule = {
                      tag: cleaned,
                      action: newTagAction,
                    };
                    setData((prev) => ({
                      ...prev,
                      tagRules: [
                        ...prev.tagRules.filter(
                          (x) =>
                            (normalizeTagCode(x.tag, liveTagRules) || x.tag.trim().toUpperCase()) !==
                            cleaned
                        ),
                        rule,
                      ],
                    }));
                    setNewTagInput('');
                    setShowTagDropdown(false);
                  }}
                  className="w-full py-1.5 rounded-lg bg-[#DDD5B8] dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white flex items-center justify-center"
                >
                  <Plus className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="overflow-hidden rounded-xl border border-[#E8E2CC] dark:border-slate-800 max-h-64 overflow-y-auto">
              <table className="w-full text-xs">
                <thead className="bg-[#FAF5E4] dark:bg-slate-800 sticky top-0">
                  <tr>
                    <th className="px-3 py-2 text-left">Tag Product</th>
                    <th className="px-3 py-2 text-left">Role Group</th>
                    <th className="px-3 py-2 text-left">Status Aturan</th>
                    <th className="px-3 py-2 text-center">Hapus</th>
                  </tr>
                </thead>
                <tbody>
                  {data.tagRules.map((tr) => {
                    const normCode = normalizeTagCode(tr.tag, liveTagRules) || tr.tag.trim().toUpperCase();
                    const masterInfo = masterTagRuleByCode.get(normCode);
                    const roleGrp = resolveRoleCategoryGroup(normCode, liveTagRules) || '-';
                    return (
                      <tr key={tr.tag} className="border-t border-[#E8E2CC] dark:border-slate-800">
                        <td className="px-3 py-2">
                          <div className="flex items-center gap-1.5">
                            <span className="inline-flex items-center justify-center min-w-[22px] px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 font-mono-num font-bold text-[11px] text-[#5C4E0E] dark:text-white">
                              {normCode}
                            </span>
                            {masterInfo?.description && (
                              <span className="text-[11px] text-[#7A6A22] dark:text-slate-400 truncate max-w-[160px]">
                                {masterInfo.description}
                              </span>
                            )}
                          </div>
                        </td>
                        <td className="px-3 py-2 text-[11px] font-medium text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                          {roleGrp}
                        </td>
                        <td className="px-3 py-2">
                          <select
                            value={tr.action}
                            onChange={(e) =>
                              setData((prev) => ({
                                ...prev,
                                tagRules: prev.tagRules.map((x) =>
                                  x.tag === tr.tag
                                    ? { ...x, action: e.target.value as TagTargetAction }
                                    : x
                                ),
                              }))
                            }
                            className="px-2 py-1 rounded border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                          >
                            <option value="IN">IN (Masuk Target)</option>
                            <option value="OUT">OUT (Target = 0)</option>
                            <option value="FLUSH">FLUSH (Max Total Stok)</option>
                          </select>
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setData((prev) => ({
                                ...prev,
                                tagRules: prev.tagRules.filter((x) => x.tag !== tr.tag),
                              }))
                            }
                            className="text-rose-600 p-1"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="flex justify-end">
              <button
                type="button"
                onClick={() => setShowTagModal(false)}
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] text-white text-xs font-semibold"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Import Target Manual (Detail Alokasi Item -> Detail Target per Dimensi) */}
      {showImportModal && (
        <div className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-4xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-5 space-y-4">
            <div className="flex items-center justify-between gap-3 border-b border-[#E8E2CC] dark:border-slate-800 pb-3">
              <div className="flex items-center gap-2">
                <FileSpreadsheet className="w-5 h-5 text-violet-600 dark:text-violet-400" />
                <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                  Import Target Manual — {formatPeriodLabel(periodKey)}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setShowImportModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Step 1 & Options */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/40 p-3 space-y-2">
                <div className="font-bold text-[#5C4E0E] dark:text-slate-100">
                  1. Scope Tujuan (Jika file tanpa kolom Scope)
                </div>
                <div className="inline-flex p-1 rounded-lg bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                  {(
                    [
                      { id: 'same-store', label: 'Same Store' },
                      { id: 'new-store', label: 'New Store' },
                    ] as const
                  ).map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => setImportDefaultScope(opt.id)}
                      className={`px-3 py-1 rounded-md text-xs font-semibold transition-colors ${
                        importDefaultScope === opt.id
                          ? 'bg-violet-600 text-white'
                          : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E]'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Jika file Excel memiliki kolom <code>Scope</code> (<code>Same Store</code> /{' '}
                  <code>New Store</code>), kedua scope akan terisi otomatis sekaligus.
                </p>
              </div>

              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/40 p-3 space-y-2">
                <div className="font-bold text-[#5C4E0E] dark:text-slate-100">
                  2. Mode Penerapan Data Import
                </div>
                <div className="space-y-1.5">
                  <label className="flex items-start gap-2 cursor-pointer">
                    <input
                      type="radio"
                      name="importApplyMode"
                      checked={importApplyMode === 'replace'}
                      onChange={() => setImportApplyMode('replace')}
                      className="mt-0.5 accent-violet-600"
                    />
                    <span>
                      <strong className="text-[#5C4E0E] dark:text-white">
                        Ganti Target Scope (Penuh Manual)
                      </strong>
                      <span className="block text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Mengganti daftar item target pada scope tujuan agar 100% sesuai hitungan
                        manual Excel.
                      </span>
                    </span>
                  </label>
                  <label className="flex items-start gap-2 cursor-pointer">
                    <input
                      type="radio"
                      name="importApplyMode"
                      checked={importApplyMode === 'merge'}
                      onChange={() => setImportApplyMode('merge')}
                      className="mt-0.5 accent-violet-600"
                    />
                    <span>
                      <strong className="text-[#5C4E0E] dark:text-white">
                        Gabung / Update SKU Cocok
                      </strong>
                      <span className="block text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Memperbarui SKU yang ada di file &amp; menambahkan SKU baru tanpa menghapus
                        item lain.
                      </span>
                    </span>
                  </label>
                </div>
              </div>
            </div>

            {/* Step 2: Template & Upload */}
            <div className="rounded-xl border border-dashed border-violet-300 dark:border-violet-700 bg-violet-50/40 dark:bg-violet-950/20 p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div className="space-y-1">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  3. Pilih File Target Manual (.xlsx, .xls, .csv)
                </div>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Kolom didukung: <code>SKU</code> (wajib), <code>Target Qty</code>,{' '}
                  <code>Target NS (Rp)</code>, <code>Target DPP (Rp)</code>,{' '}
                  <code>Target GP (Rp)</code>, <code>Target GM%</code>, <code>Harga Jual</code>,{' '}
                  <code>HPP</code>, opsional <code>Scope</code>.
                </p>
                {importFileName && (
                  <div className="text-[11px] font-semibold text-violet-700 dark:text-violet-300">
                    File dipilih: {importFileName}
                  </div>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    void downloadManualTargetTemplateXLSX({
                      periodKey,
                      scopeLabel:
                        importDefaultScope === 'new-store' ? 'New_Store' : 'Same_Store',
                      activeStoreTab: importDefaultScope,
                      existingItems: activeItemsDerived,
                      products,
                    })
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
                >
                  <Download className="w-3.5 h-3.5" />
                  Unduh Template Excel
                </button>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleSelectManualImportFile(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  disabled={isParsingImport}
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-50 text-white text-xs font-semibold"
                >
                  <Upload className="w-3.5 h-3.5" />
                  {isParsingImport ? 'Membaca File...' : 'Pilih File Excel / CSV'}
                </button>
              </div>
            </div>

            {/* Live Preview */}
            {importPreview && (
              <div className="space-y-3">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-xs">
                  <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/50 p-2.5">
                    <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                      SKU Valid Diimpor
                    </div>
                    <div className="font-mono-num text-base font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                      {importPreview.validItemCount.toLocaleString('id-ID')} SKU
                    </div>
                    <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                      Same: {importPreview.summary.sameStoreCount} · New:{' '}
                      {importPreview.summary.newStoreCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/50 p-2.5">
                    <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                      Total Target Qty
                    </div>
                    <div className="font-mono-num text-base font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                      {importPreview.summary.totalTargetQty.toLocaleString('id-ID')}
                    </div>
                    <div className="text-[10px] text-emerald-700 dark:text-emerald-400">
                      {importPreview.matchedMasterCount} cocok Master Product
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/50 p-2.5">
                    <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                      Target NS / DPP
                    </div>
                    <div className="font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                      {formatCompactIDR(importPreview.summary.totalTargetNs)}
                    </div>
                    <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                      DPP: {formatCompactIDR(importPreview.summary.totalTargetDpp)}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/50 p-2.5">
                    <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                      Target GP &amp; GM%
                    </div>
                    <div className="font-mono-num text-sm font-bold text-emerald-700 dark:text-emerald-400 mt-0.5">
                      {formatCompactIDR(importPreview.summary.totalTargetGp)}
                    </div>
                    <div className="text-[10px] font-mono-num font-bold text-[#5C4E0E] dark:text-slate-300">
                      GM%: {formatPercent(importPreview.summary.targetGmPct, false, 1)}
                    </div>
                  </div>
                </div>

                {(importPreview.unmatchedMasterCount > 0 || importPreview.skippedRowCount > 0) && (
                  <div className="rounded-xl bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-800 px-3 py-2 text-[11px] text-amber-800 dark:text-amber-300 flex items-center gap-2">
                    <AlertTriangle className="w-4 h-4 shrink-0" />
                    <span>
                      {importPreview.unmatchedMasterCount > 0 &&
                        `${importPreview.unmatchedMasterCount} SKU belum terdaftar di Master Product (masuk kategori "Lainnya" kecuali kolom Dept/Subcategory diisi di file). `}
                      {importPreview.skippedRowCount > 0 &&
                        `${importPreview.skippedRowCount} baris kosong/tidak valid dilewati.`}
                    </span>
                  </div>
                )}

                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-x-auto max-h-56">
                  <table className="w-full text-[11px]">
                    <thead className="bg-[#FAF5E4] dark:bg-slate-800 sticky top-0 text-[#5C4E0E] dark:text-slate-200">
                      <tr>
                        <th className="px-2.5 py-2 text-left">SKU</th>
                        <th className="px-2.5 py-2 text-left">Item Name</th>
                        <th className="px-2.5 py-2 text-left">Dept / Subcategory</th>
                        <th className="px-2.5 py-2 text-right">Target Qty</th>
                        <th className="px-2.5 py-2 text-right">Target NS</th>
                        <th className="px-2.5 py-2 text-right">Target DPP</th>
                        <th className="px-2.5 py-2 text-right">Target GP</th>
                        <th className="px-2.5 py-2 text-right">GM%</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                      {importPreview.sampleRows.map((r) => (
                        <tr key={r.itemCode}>
                          <td className="px-2.5 py-1.5 font-mono-num">{r.itemCode}</td>
                          <td className="px-2.5 py-1.5 max-w-[180px] truncate">{r.itemName}</td>
                          <td className="px-2.5 py-1.5 max-w-[160px] truncate text-[#7A6A22] dark:text-slate-400">
                            {r.dept} / {r.subcategory}
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num font-semibold">
                            {r.targetQty.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num">
                            {formatIDR(r.targetNs)}
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num">
                            {formatIDR(r.targetDpp)}
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num">
                            {formatIDR(r.targetGp)}
                          </td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num font-bold">
                            {formatPercent(r.actualTargetGmPct, false, 1)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setShowImportModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={!importPreview || importPreview.validItemCount === 0}
                onClick={handleApplyManualImport}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs font-semibold"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                Terapkan ke Simulasi Target
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Posting Target ke Semua Report Sales & Master Target */}
      {showPostModal && (
        <div className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-2xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-5 space-y-4">
            <div className="flex items-center justify-between gap-3 border-b border-[#E8E2CC] dark:border-slate-800 pb-3">
              <div className="flex items-center gap-2">
                <Send className="w-5 h-5 text-emerald-600 dark:text-emerald-400" />
                <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                  Posting Target Periode {formatPeriodLabel(periodKey)}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setShowPostModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Scope & Basis Selectors */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/40 p-3 space-y-2">
                <div className="font-bold text-[#5C4E0E] dark:text-white">
                  Scope Data yang Diposting
                </div>
                <div className="space-y-1.5">
                  {(
                    [
                      {
                        id: 'all-store' as TargetStoreTab,
                        label: `All Store (Same: ${postPreviewStats.sameCount} + New: ${postPreviewStats.newCount} SKU)`,
                      },
                      {
                        id: 'same-store' as TargetStoreTab,
                        label: `Same Store (${postPreviewStats.sameCount} SKU)`,
                      },
                      {
                        id: 'new-store' as TargetStoreTab,
                        label: `New Store (${postPreviewStats.newCount} SKU)`,
                      },
                    ] as const
                  ).map((opt) => (
                    <label key={opt.id} className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="radio"
                        name="postScopeChoice"
                        checked={postScopeChoice === opt.id}
                        onChange={() => setPostScopeChoice(opt.id)}
                        className="accent-emerald-600"
                      />
                      <span className="text-[#5C4E0E] dark:text-slate-200 font-medium">
                        {opt.label}
                      </span>
                    </label>
                  ))}
                </div>
              </div>

              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/40 p-3 space-y-2">
                <div className="font-bold text-[#5C4E0E] dark:text-white">
                  Basis Net Sales Report
                </div>
                <div className="space-y-1.5">
                  <label className="flex items-start gap-2 cursor-pointer">
                    <input
                      type="radio"
                      name="postNsBasis"
                      checked={postNsBasis === 'dpp'}
                      onChange={() => setPostNsBasis('dpp')}
                      className="mt-0.5 accent-emerald-600"
                    />
                    <span>
                      <strong className="text-[#5C4E0E] dark:text-white">
                        Target DPP (Exc-PPN) — Direkomendasikan
                      </strong>
                      <span className="block text-[10px] text-[#7A6A22] dark:text-slate-400">
                        Selaras dengan Actual NS (DPP) &amp; rumus GM% = GP / NS di Report Sales
                        Perform &amp; Master Target.
                      </span>
                    </span>
                  </label>
                  <label className="flex items-start gap-2 cursor-pointer">
                    <input
                      type="radio"
                      name="postNsBasis"
                      checked={postNsBasis === 'inc-ppn'}
                      onChange={() => setPostNsBasis('inc-ppn')}
                      className="mt-0.5 accent-emerald-600"
                    />
                    <span>
                      <strong className="text-[#5C4E0E] dark:text-white">
                        Target NS (Inc-PPN)
                      </strong>
                      <span className="block text-[10px] text-[#7A6A22] dark:text-slate-400">
                        Menggunakan nilai Gross Net Sales (Inc-PPN) sebagai angka Target NS.
                      </span>
                    </span>
                  </label>
                </div>
              </div>
            </div>

            {/* 4 Summary Cards */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-xs">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/60 p-2.5">
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">SKU &amp; Qty</div>
                <div className="font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                  {postPreviewStats.activeSkuCount.toLocaleString('id-ID')} SKU
                </div>
                <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                  Qty: {postPreviewStats.totalQty.toLocaleString('id-ID')}
                </div>
              </div>
              <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-emerald-50/60 dark:bg-emerald-950/30 p-2.5">
                <div className="text-[11px] text-emerald-700 dark:text-emerald-300">
                  Target NS Diposting
                </div>
                <div className="font-mono-num text-sm font-bold text-emerald-800 dark:text-emerald-200 mt-0.5">
                  {formatCompactIDR(postPreviewStats.postedNs)}
                </div>
                <div className="text-[10px] text-emerald-700/80 dark:text-emerald-400">
                  {postNsBasis === 'dpp' ? 'Basis DPP (Exc-PPN)' : 'Basis Inc-PPN'}
                </div>
              </div>
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/60 p-2.5">
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">Target GP</div>
                <div className="font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                  {formatCompactIDR(postPreviewStats.totalGp)}
                </div>
                <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                  Inc-PPN: {formatCompactIDR(postPreviewStats.totalNs)}
                </div>
              </div>
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/50 dark:bg-slate-800/60 p-2.5">
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">Target GM%</div>
                <div className="font-mono-num text-base font-bold text-emerald-700 dark:text-emerald-400 mt-0.5">
                  {formatPercent(postPreviewStats.gmPct, false, 1)}
                </div>
                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                  Mode: {activeSourceMode === 'manual-import' ? 'Import Manual' : 'Generate'}
                </div>
              </div>
            </div>

            {/* Modules Synced List */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-3 space-y-1.5 text-xs">
              <div className="font-bold text-[#5C4E0E] dark:text-white">
                Menu &amp; Data yang Otomatis Diperbarui:
              </div>
              <ul className="space-y-1 text-[11px] text-[#6B5D1E] dark:text-slate-300">
                <li className="flex items-center gap-1.5">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>Report › Sales Perform</strong> — Target MTD/YTD NS, GP, GM% &amp; %ACH
                    periode {formatPeriodLabel(periodKey)}.
                  </span>
                </li>
                <li className="flex items-center gap-1.5">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>Report › Sales Perform › Detail Sales</strong> — Target per Dept, Sub
                    Dept, Category, Subcategory &amp; Item.
                  </span>
                </li>
                <li className="flex items-center gap-1.5">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>Report › Sales › SPD / STD / APC</strong> — Target Daily SPD &amp; STD
                    per Outlet sesuai periode {formatPeriodLabel(periodKey)}.
                  </span>
                </li>
                <li className="flex items-center gap-1.5">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                  <span>
                    <strong>Target › Master Target &amp; Merchandise › Simulasi Harga</strong> —
                    Budget bulanan &amp; Target Qty tersinkron ke database.
                  </span>
                </li>
              </ul>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                disabled={isPosting}
                onClick={() => setShowPostModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={isPosting || postPreviewStats.totalSku === 0}
                onClick={() => void handleConfirmPostTarget()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs font-semibold"
              >
                <Send className="w-3.5 h-3.5" />
                {isPosting ? 'Memposting...' : `Posting Target ${formatPeriodLabel(periodKey)}`}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
