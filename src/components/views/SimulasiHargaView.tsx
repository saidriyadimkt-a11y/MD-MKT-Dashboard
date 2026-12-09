import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  ChevronsDownUp,
  ChevronsUpDown,
  Download,
  Filter,
  Lock,
  Percent,
  Plus,
  RotateCcw,
  Save,
  Search,
  Settings2,
  Trash2,
  Upload,
  X,
  Zap,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import {
  MASTER_TARGET_GM_UPDATED_EVENT,
  MasterTargetGmConfig,
  PPN_DIVISOR,
  SavedPeriodIndexEntry,
  SimulasiHargaPeriodData,
  SimulasiHargaRow,
  SimulasiHargaRowDerived,
  TargetGmRule,
  TargetGmRuleLevel,
  buildDefaultRoleGmRules,
  buildDefaultSimulasiHargaData,
  buildLatestMasterStockMap,
  combineSameAndNewStoreItems,
  computeSimulasiHargaRowDerived,
  computeTargetItemDerived,
  exportWorkbookXLSX,
  extractRuleItemCode,
  formatPeriodKey,
  formatPeriodLabel,
  getPostedPromoItemsMap,
  isActiveMasterProduct,
  listSavedHargaPeriods,
  loadHargaPeriodData,
  loadMasterTargetGmConfigAsync,
  loadTargetPeriodData,
  parseExcelObjects,
  parseFlexibleNumber,
  readMasterTargetGmConfig,
  resolveLatestMasterHarga,
  saveHargaPeriodData,
  writeMasterTargetGmConfig,
} from '../../utils/promoMerchEngine';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  resolveLineNsAndGp,
} from '../../utils/gmMetrics';
import { deduplicateTransactions } from '../../utils/salesDedup';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  getMonthStartEndISO,
  getPreviousYearMonth,
  resolveActiveYearMonth,
} from '../../utils/currentDate';
import {
  ROLE_CATEGORY_GROUPS,
  TagProductRule,
  buildMasterTagItemIndex,
  normalizeTagCode,
  readGroupGmBudgets,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import { formatCompactIDR, formatIDR, formatPercent } from '../../utils/formatters';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import { WholesaleSchemeModal } from '../common/WholesaleSchemeModal';
import {
  MASTER_WHOLESALE_PRICE_UPDATED_EVENT,
  MasterWholesalePriceStore,
  WHOLESALE_CONFIG_UPDATED_EVENT,
  WHOLESALE_RULE_LEVEL_LABELS,
  WHOLESALE_TIERS,
  WholesaleItemInput,
  WholesalePricingConfig,
  WholesaleRowComputed,
  buildMasterWholesalePriceLookup,
  buildWholesaleRuleLookupIndex,
  computeWholesaleRow,
  hydrateMasterWholesalePrices,
  hydrateWholesalePricingConfig,
  lookupMasterWholesalePrice,
  readMasterWholesalePricesSync,
  readWholesalePricingConfigSync,
} from '../../utils/wholesalePricing';

const ALL_ROLE_GROUPS: string[] = [...ROLE_CATEGORY_GROUPS, 'LAINNYA'];

const RULE_LEVEL_OPTIONS: Array<{ value: TargetGmRuleLevel; label: string }> = [
  { value: 'itemCode', label: '1. Item Code / Item Name' },
  { value: 'subcategory', label: '2. Subcategory' },
  { value: 'category', label: '3. Category' },
  { value: 'subdept', label: '4. Sub Dept.' },
  { value: 'dept', label: '5. Department' },
  { value: 'tagProduct', label: '6. Tag Product' },
  { value: 'productRole', label: '7. Product Role' },
];

type DetailColKey =
  | 'itemCode'
  | 'itemName'
  | 'tagProduct'
  | 'productRole'
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'stok'
  | 'hpp'
  | 'actualHargaJual'
  | 'actualGmPct'
  | 'recHargaJual'
  | 'recGmPct'
  | 'recDiskonRp'
  | 'recDiskonPct'
  | 'recFixed'
  | 'actualHGrs'
  | 'tier_t1_5'
  | 'tier_t6_20'
  | 'tier_t21_50'
  | 'tier_t51_99'
  | 'tier_t100_299'
  | 'tier_t300_plus'
  | 'targetQty'
  | 'targetNs'
  | 'targetGpTotal'
  | 'targetGmPct';

const NUMERIC_COLS = new Set<DetailColKey>([
  'stok',
  'hpp',
  'actualHargaJual',
  'actualGmPct',
  'recHargaJual',
  'recGmPct',
  'recDiskonRp',
  'recDiskonPct',
  'recFixed',
  'actualHGrs',
  'tier_t1_5',
  'tier_t6_20',
  'tier_t21_50',
  'tier_t51_99',
  'tier_t100_299',
  'tier_t300_plus',
  'targetQty',
  'targetNs',
  'targetGpTotal',
  'targetGmPct',
]);

const RIGHT_ALIGNED_POPOVER_COLS = new Set<DetailColKey>([
  'tier_t51_99',
  'tier_t100_299',
  'tier_t300_plus',
  'targetQty',
  'targetNs',
  'targetGpTotal',
  'targetGmPct',
]);

interface ComputedHargaEntry {
  row: SimulasiHargaRow;
  derived: SimulasiHargaRowDerived;
  wholesale: WholesaleRowComputed;
}

type DetailBarFilterDim = 'dept' | 'subdept' | 'category' | 'subcategory' | 'tag' | 'role' | 'item';
type DetailTreeLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

interface DetailTreeGroupRow {
  kind: 'group';
  nodeKey: string;
  level: Exclude<DetailTreeLevel, 'item'>;
  depth: 0 | 1 | 2 | 3;
  label: string;
  skuCount: number;
  isExpanded: boolean;
  totalStok: number;
  actGmPct: number;
  recGmPct: number;
  targetQty: number;
  targetDppTotal: number;
  targetGpTotal: number;
  targetGmPct: number;
}

interface DetailTreeItemRow {
  kind: 'item';
  nodeKey: string;
  depth: 4;
  entry: ComputedHargaEntry;
}

type DetailTreeFlatRow = DetailTreeGroupRow | DetailTreeItemRow;

const DETAIL_TREE_BADGES: Record<DetailTreeLevel, { label: string; cls: string }> = {
  dept: {
    label: 'DEPT',
    cls: 'bg-sky-100 text-sky-800 dark:bg-sky-950/60 dark:text-sky-300 border-sky-200 dark:border-sky-800',
  },
  subdept: {
    label: 'SUBDEPT',
    cls: 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800',
  },
  category: {
    label: 'CAT',
    cls: 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 border-amber-200 dark:border-amber-800',
  },
  subcategory: {
    label: 'SUBCAT',
    cls: 'bg-violet-100 text-violet-800 dark:bg-violet-950/60 dark:text-violet-300 border-violet-200 dark:border-violet-800',
  },
  item: {
    label: 'ITEM',
    cls: 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/60 dark:text-indigo-300 border-indigo-200 dark:border-indigo-800',
  },
};

function pickExcelCellFlexible(raw: Record<string, unknown>, candidates: string[]): unknown {
  const keys = Object.keys(raw);
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase() === target) {
        const val = raw[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase().includes(target)) {
        const val = raw[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  return undefined;
}

/**
 * Parse Target GM% cell from Excel:
 * - "32.5%" or "32,5%" -> 32.5
 * - 32.5 -> 32.5
 * - 0.325 (Excel percentage-formatted number strictly between 0 and 1) -> 32.5
 */
function parseTargetGmPctCell(rawVal: unknown): number | null {
  if (rawVal === undefined || rawVal === null) return null;
  const str = String(rawVal).trim();
  if (!str) return null;
  const hasPctSymbol = str.includes('%');
  const parsed = parseFlexibleNumber(str.replace(/%/g, '').trim());
  if (!Number.isFinite(parsed) || parsed <= 0) return null;
  const normalized = !hasPctSymbol && parsed > 0 && parsed < 1 ? parsed * 100 : parsed;
  const clamped = Math.max(1, Math.min(95, Math.round(normalized * 100) / 100));
  return clamped;
}

function formatIntegerDots(val: number): string {
  const rounded = Math.max(0, Math.round(Number(val) || 0));
  return rounded.toLocaleString('id-ID', { maximumFractionDigits: 0 });
}

function getColumnRawValue(entry: ComputedHargaEntry, col: DetailColKey): string | number {
  const { row, derived, wholesale } = entry;
  switch (col) {
    case 'itemCode':
      return row.itemCode;
    case 'itemName':
      return row.itemName;
    case 'tagProduct':
      return row.tagProduct;
    case 'productRole':
      return row.productRole;
    case 'dept':
      return row.dept;
    case 'subdept':
      return row.subdept;
    case 'category':
      return row.category;
    case 'subcategory':
      return row.subcategory;
    case 'stok':
      return Math.round(row.stok ?? 0);
    case 'hpp':
      return Math.round(row.hpp);
    case 'actualHargaJual':
      return Math.round(row.actualHargaJual);
    case 'actualGmPct':
      return Number(derived.actualGmPct.toFixed(1));
    case 'recHargaJual':
      return Math.round(derived.effectiveRecHargaJual);
    case 'recGmPct':
      return Number(derived.recGmPct.toFixed(1));
    case 'recDiskonRp':
      return Math.round(row.recDiskonRp);
    case 'recDiskonPct':
      return Number(derived.recDiskonPct.toFixed(1));
    case 'recFixed':
      return Math.round(derived.recFixed);
    case 'actualHGrs':
      return Math.round(wholesale.masterWholesalePrice);
    case 'tier_t1_5':
      return Math.round(wholesale.tiers.t1_5.price);
    case 'tier_t6_20':
      return Math.round(wholesale.tiers.t6_20.price);
    case 'tier_t21_50':
      return Math.round(wholesale.tiers.t21_50.price);
    case 'tier_t51_99':
      return Math.round(wholesale.tiers.t51_99.price);
    case 'tier_t100_299':
      return Math.round(wholesale.tiers.t100_299.price);
    case 'tier_t300_plus':
      return Math.round(wholesale.tiers.t300_plus.price);
    case 'targetQty':
      return Math.round(derived.recTargetQty);
    case 'targetNs':
      return Math.round(derived.targetDppTotal);
    case 'targetGpTotal':
      return Math.round(derived.targetGpTotal);
    case 'targetGmPct':
      return Number(derived.targetGmPct.toFixed(1));
  }
}

function getColumnFilterLabel(entry: ComputedHargaEntry, col: DetailColKey): string {
  const raw = getColumnRawValue(entry, col);
  if (typeof raw === 'string') return raw || '-';
  switch (col) {
    case 'hpp':
    case 'actualHargaJual':
    case 'recHargaJual':
    case 'recDiskonRp':
    case 'recFixed':
    case 'tier_t1_5':
    case 'tier_t6_20':
    case 'tier_t21_50':
    case 'tier_t51_99':
    case 'tier_t100_299':
    case 'tier_t300_plus':
    case 'targetNs':
    case 'targetGpTotal':
      return formatIDR(raw);
    case 'actualHGrs':
      return raw > 0 ? formatIDR(raw) : '-';
    case 'actualGmPct':
    case 'recGmPct':
    case 'recDiskonPct':
    case 'targetGmPct':
      return formatPercent(raw, false, 1);
    case 'stok':
    case 'targetQty':
      return raw.toLocaleString('id-ID');
    default:
      return String(raw);
  }
}

const LEGACY_NON_MASTER_ROLES = new Set([
  'traffic driver',
  'margin builder',
  'core assortment',
  'seasonal',
]);

function normalizeRulesWithMasterRoles(rules: TargetGmRule[]): TargetGmRule[] {
  const hasCanonicalRoleRule = rules.some(
    (r) =>
      r.level === 'productRole' &&
      ALL_ROLE_GROUPS.includes(r.value.trim().toUpperCase())
  );
  if (hasCanonicalRoleRule) return rules;
  const nonLegacy = rules.filter(
    (r) => !(r.level === 'productRole' && LEGACY_NON_MASTER_ROLES.has(r.value.trim().toLowerCase()))
  );
  return [...buildDefaultRoleGmRules(), ...nonLegacy];
}

interface FormattedPriceInputProps {
  value: number;
  onChangeValue: (val: number) => void;
  isManualOverride?: boolean;
}

const FormattedPriceInput: React.FC<FormattedPriceInputProps> = ({
  value,
  onChangeValue,
  isManualOverride,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const formatted = formatIntegerDots(value);

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const el = e.target;
    const rawStr = el.value;
    const caret = el.selectionStart ?? rawStr.length;
    const digitsBeforeCaret = rawStr.slice(0, caret).replace(/\D+/g, '').length;
    const digitsOnly = rawStr.replace(/\D+/g, '');
    const numericVal = digitsOnly ? Number(digitsOnly) : 0;
    onChangeValue(Number.isFinite(numericVal) ? Math.max(0, Math.round(numericVal)) : 0);

    requestAnimationFrame(() => {
      const node = inputRef.current;
      if (!node) return;
      const nextFormatted = node.value;
      if (digitsBeforeCaret === 0) {
        node.setSelectionRange(0, 0);
        return;
      }
      let seen = 0;
      let nextPos = nextFormatted.length;
      for (let i = 0; i < nextFormatted.length; i++) {
        if (/\d/.test(nextFormatted[i])) {
          seen++;
          if (seen === digitsBeforeCaret) {
            nextPos = i + 1;
            break;
          }
        }
      }
      node.setSelectionRange(nextPos, nextPos);
    });
  };

  return (
    <input
      ref={inputRef}
      type="text"
      inputMode="numeric"
      value={formatted}
      onChange={handleChange}
      title={
        isManualOverride
          ? 'Harga Rekomendasi diedit manual (klik Generate Harga Jual untuk hitung ulang otomatis)'
          : 'Harga Jual Rekomendasi (dapat diedit, format tanpa desimal)'
      }
      className={`w-24 text-right rounded px-2 py-0.5 font-mono-num font-bold transition-colors focus:outline-none focus:ring-1 ${
        isManualOverride
          ? 'bg-amber-50 dark:bg-amber-950/40 border border-amber-400 dark:border-amber-600 text-amber-900 dark:text-amber-200 focus:ring-amber-500'
          : 'bg-[#FAF5E4] dark:bg-slate-800 border border-[#DDD5B8] dark:border-indigo-700 text-[#5C4E0E] dark:text-indigo-300 focus:ring-[#7A6A22] dark:focus:ring-indigo-500'
      }`}
    />
  );
};

export const SimulasiHargaView: React.FC = () => {
  const {
    products,
    branches,
    dailyStockSnapshots,
    transactions,
    currentUser,
    dateBounds,
    isTransactionsPartial,
    ensureTransactionRangesLoaded,
    pushToast,
  } = useRetailStore();
  const canImport = currentUser?.permissions.canImport ?? true;
  const canExport = currentUser?.permissions.canExport ?? true;

  const initialActivePeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialActivePeriod.month);
  const [selectedYear, setSelectedYear] = useState<number>(initialActivePeriod.year);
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

  // Previous month (LM) period key & range for History Sales LM fallback when Target Store is not yet populated
  const lmPeriod = useMemo(
    () => getPreviousYearMonth(selectedYear, selectedMonth),
    [selectedYear, selectedMonth]
  );
  const lmPeriodKey = formatPeriodKey(lmPeriod.year, lmPeriod.month);
  const lmPeriodLabel = formatPeriodLabel(lmPeriodKey);

  useEffect(() => {
    if (!isTransactionsPartial) return;
    const lmRange = getMonthStartEndISO(lmPeriod.year, lmPeriod.month);
    void ensureTransactionRangesLoaded([{ start: lmRange.startISO, end: lmRange.endISO }]);
  }, [isTransactionsPartial, lmPeriod.year, lmPeriod.month, ensureTransactionRangesLoaded]);

  const [savedPeriods, setSavedPeriods] = useState<SavedPeriodIndexEntry[]>(() =>
    listSavedHargaPeriods()
  );
  const [data, setData] = useState<SimulasiHargaPeriodData>(() =>
    buildDefaultSimulasiHargaData(periodKey, products, transactions, branches, dailyStockSnapshots)
  );
  const [isDirty, setIsDirty] = useState(false);

  // Persistent Master Target GM% ref so Refresh NEVER deletes/resets user's Target GM% rules
  const masterGmRef = useRef<{
    targetGmTotalPct: number;
    rules: TargetGmRule[];
    hasPersistedConfig: boolean;
  }>({
    targetGmTotalPct: data.targetGmTotalPct,
    rules: data.rules,
    hasPersistedConfig: Boolean(readMasterTargetGmConfig()),
  });

  // Hydrate persisted Master Target GM% from IndexedDB / PostgreSQL on mount & live sync from Target > Target GM%
  useEffect(() => {
    let active = true;
    const applyGmConfig = (cfg: MasterTargetGmConfig | null | undefined) => {
      if (!active || !cfg || !Array.isArray(cfg.rules) || cfg.rules.length === 0) return;
      const normalized = normalizeRulesWithMasterRoles(cfg.rules);
      masterGmRef.current = {
        targetGmTotalPct: cfg.targetGmTotalPct,
        rules: normalized,
        hasPersistedConfig: true,
      };
      setData((prev) => ({
        ...prev,
        targetGmTotalPct: cfg.targetGmTotalPct,
        rules: normalized,
      }));
    };
    void loadMasterTargetGmConfigAsync().then(applyGmConfig);
    const onTargetGmUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterTargetGmConfig>)?.detail;
      applyGmConfig(detail ?? readMasterTargetGmConfig());
    };
    window.addEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onTargetGmUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onTargetGmUpdated);
    };
  }, []);

  // Live Master Tag Product database (Master > Tag Product > Master Tag Product)
  const [liveTagRules, setLiveTagRules] = useState<TagProductRule[]>(() => readTagProductRules());
  const [masterTagVersion, setMasterTagVersion] = useState(0);
  useEffect(() => {
    const syncTagRules = () => {
      setLiveTagRules(readTagProductRules());
      setMasterTagVersion((v) => v + 1);
    };
    window.addEventListener('mdmkt:tag-rules-updated', syncTagRules);
    window.addEventListener('mdmkt:master-dataset-updated', syncTagRules);
    window.addEventListener('mdmkt:data-hydrated', syncTagRules);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', syncTagRules);
      window.removeEventListener('mdmkt:master-dataset-updated', syncTagRules);
      window.removeEventListener('mdmkt:data-hydrated', syncTagRules);
    };
  }, []);

  const masterTagIndex = useMemo(
    () => buildMasterTagItemIndex(liveTagRules),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [liveTagRules, masterTagVersion]
  );

  // Live Posted Promo (Marketing > Simulasi Promo) & Target > Simulasi Target > Store (All Store gabungan)
  const [postedPromoMap, setPostedPromoMap] = useState<
    Map<string, { qty: number; fixPrice: number; programName: string; promoDiscountRp: number }>
  >(new Map());
  const [storeTargetMap, setStoreTargetMap] = useState<
    Map<string, { targetQty: number; targetNs: number; targetGp: number; targetDpp: number }>
  >(new Map());
  const [hasStoreTargetPeriod, setHasStoreTargetPeriod] = useState(false);

  // Filters, Sorting, Expand/Collapse Tree & Pagination
  const [searchQuery, setSearchQuery] = useState('');
  const [multiFilters, setMultiFilters] = useState<Partial<Record<DetailColKey, Set<string>>>>({});
  const [openFilterCol, setOpenFilterCol] = useState<DetailColKey | null>(null);
  const [filterSearch, setFilterSearch] = useState('');
  const [sortCol, setSortCol] = useState<DetailColKey | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);
  const [expandedTreeNodes, setExpandedTreeNodes] = useState<Set<string>>(() => new Set());
  const [barDepts, setBarDepts] = useState<string[]>([]);
  const [barSubdepts, setBarSubdepts] = useState<string[]>([]);
  const [barCategories, setBarCategories] = useState<string[]>([]);
  const [barSubcategories, setBarSubcategories] = useState<string[]>([]);
  const [barTags, setBarTags] = useState<string[]>([]);
  const [barRoles, setBarRoles] = useState<string[]>([]);
  const [barItems, setBarItems] = useState<string[]>([]);
  const [openBarFilter, setOpenBarFilter] = useState<DetailBarFilterDim | null>(null);
  const barFilterRefs: Record<DetailBarFilterDim, React.RefObject<HTMLButtonElement | null>> = {
    dept: useRef<HTMLButtonElement | null>(null),
    subdept: useRef<HTMLButtonElement | null>(null),
    category: useRef<HTMLButtonElement | null>(null),
    subcategory: useRef<HTMLButtonElement | null>(null),
    tag: useRef<HTMLButtonElement | null>(null),
    role: useRef<HTMLButtonElement | null>(null),
    item: useRef<HTMLButtonElement | null>(null),
  };
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const tableContainerRef = useRef<HTMLDivElement | null>(null);

  // Master Target GM% Modal
  const [showTargetGmModal, setShowTargetGmModal] = useState(false);

  // Master Harga Grosir (Toko Grosir) & Wholesale Pricing Schemes (Shared with Target Simulation & Product View)
  const [wholesaleConfig, setWholesaleConfig] = useState<WholesalePricingConfig>(() =>
    readWholesalePricingConfigSync()
  );
  const [masterWholesaleStore, setMasterWholesaleStore] = useState<MasterWholesalePriceStore>(() =>
    readMasterWholesalePricesSync()
  );
  const [showWholesaleModal, setShowWholesaleModal] = useState(false);

  useEffect(() => {
    let active = true;
    void hydrateWholesalePricingConfig().then((loaded) => {
      if (active) setWholesaleConfig(loaded);
    });
    void hydrateMasterWholesalePrices().then((loaded) => {
      if (active) setMasterWholesaleStore(loaded);
    });
    const onMasterGrsUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterWholesalePriceStore>)?.detail;
      if (detail && Array.isArray(detail.items)) {
        setMasterWholesaleStore(detail);
      } else {
        setMasterWholesaleStore(readMasterWholesalePricesSync());
      }
    };
    const onWholesaleConfigUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<WholesalePricingConfig>)?.detail;
      if (detail && Array.isArray(detail.specialRules)) {
        setWholesaleConfig(detail);
      } else {
        setWholesaleConfig(readWholesalePricingConfigSync());
      }
    };
    window.addEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
    window.addEventListener(WHOLESALE_CONFIG_UPDATED_EVENT, onWholesaleConfigUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
      window.removeEventListener(WHOLESALE_CONFIG_UPDATED_EVENT, onWholesaleConfigUpdated);
    };
  }, []);
  const [draftTargetTotal, setDraftTargetTotal] = useState(30);
  const [draftRoleTargets, setDraftRoleTargets] = useState<Record<string, number>>(() => {
    const b = readGroupGmBudgets();
    return {
      'IMAGE BUILDER': b['IMAGE BUILDER'],
      'CASH PROFIT': b['CASH PROFIT'],
      DESTINATION: b.DESTINATION,
      COMPLEMENTARY: b.COMPLEMENTARY,
      LAINNYA: b.LAINNYA,
    };
  });
  const [draftExtraRules, setDraftExtraRules] = useState<TargetGmRule[]>([]);
  const [newRuleLevel, setNewRuleLevel] = useState<TargetGmRuleLevel>('subcategory');
  const [newRuleValue, setNewRuleValue] = useState('');
  const [newRuleGmPct, setNewRuleGmPct] = useState(34);
  const [itemPickerOpen, setItemPickerOpen] = useState(false);
  const itemPickerRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!itemPickerOpen) return;
    const onDown = (ev: MouseEvent) => {
      if (itemPickerRef.current && !itemPickerRef.current.contains(ev.target as Node)) {
        setItemPickerOpen(false);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [itemPickerOpen]);

  // Close column filter dropdown on outside click or Escape
  useEffect(() => {
    if (!openFilterCol) return;
    const onPointerDown = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target && target.closest('[data-col-filter-popover="true"]')) return;
      setOpenFilterCol(null);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenFilterCol(null);
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [openFilterCol]);

  const reloadPeriod = useCallback(
    async (targetKey: string, options?: { preserveMasterGm?: boolean }) => {
      const [saved, promoMap, targetPeriod, persistedGm] = await Promise.all([
        loadHargaPeriodData(targetKey),
        getPostedPromoItemsMap(targetKey, products),
        loadTargetPeriodData(targetKey, 'store'),
        loadMasterTargetGmConfigAsync(),
      ]);

      setPostedPromoMap(promoMap);

      const nextStoreTargets = new Map<
        string,
        { targetQty: number; targetNs: number; targetGp: number; targetDpp: number }
      >();
      let hasStoreTargets = false;
      if (targetPeriod) {
        const allItems = combineSameAndNewStoreItems(
          targetPeriod.sameStore.items,
          targetPeriod.newStore.items
        );
        if (allItems.length > 0) {
          hasStoreTargets = true;
          allItems.forEach((it) => {
            const derivedT = computeTargetItemDerived(it);
            const entry = {
              targetQty: derivedT.targetQty,
              targetNs: derivedT.targetNs,
              targetGp: derivedT.targetGp,
              targetDpp: derivedT.targetDpp,
            };
            const exact = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
            const loose = normalizeItemCodeLoose(it.itemCode);
            if (exact) nextStoreTargets.set(exact, entry);
            if (loose && !nextStoreTargets.has(loose)) nextStoreTargets.set(loose, entry);
          });
        }
      }
      setStoreTargetMap(nextStoreTargets);
      setHasStoreTargetPeriod(hasStoreTargets);

      // Always preserve Master Target GM% rules (never wipe on refresh or workspace reload)
      const resolvePreservedMasterGm = (
        fallbackTotal: number,
        fallbackRules: TargetGmRule[]
      ): { targetGmTotalPct: number; rules: TargetGmRule[] } => {
        if (options?.preserveMasterGm && masterGmRef.current.rules.length > 0) {
          return {
            targetGmTotalPct: masterGmRef.current.targetGmTotalPct,
            rules: normalizeRulesWithMasterRoles(masterGmRef.current.rules),
          };
        }
        if (masterGmRef.current.hasPersistedConfig && masterGmRef.current.rules.length > 0) {
          return {
            targetGmTotalPct: masterGmRef.current.targetGmTotalPct,
            rules: normalizeRulesWithMasterRoles(masterGmRef.current.rules),
          };
        }
        if (persistedGm && persistedGm.rules.length > 0) {
          const normalized = normalizeRulesWithMasterRoles(persistedGm.rules);
          masterGmRef.current = {
            targetGmTotalPct: persistedGm.targetGmTotalPct,
            rules: normalized,
            hasPersistedConfig: true,
          };
          return {
            targetGmTotalPct: persistedGm.targetGmTotalPct,
            rules: normalized,
          };
        }
        const normalizedFallback = normalizeRulesWithMasterRoles(fallbackRules);
        masterGmRef.current = {
          targetGmTotalPct: fallbackTotal,
          rules: normalizedFallback,
          hasPersistedConfig: false,
        };
        return {
          targetGmTotalPct: fallbackTotal,
          rules: normalizedFallback,
        };
      };

      if (saved) {
        const gmCfg = resolvePreservedMasterGm(saved.targetGmTotalPct, saved.rules);
        setData({
          ...saved,
          targetGmTotalPct: gmCfg.targetGmTotalPct,
          rules: gmCfg.rules,
          promoSyncCount: promoMap.size > 0 ? promoMap.size : saved.promoSyncCount,
          targetPlanningSyncCount:
            nextStoreTargets.size > 0 ? nextStoreTargets.size : saved.targetPlanningSyncCount,
        });
      } else {
        const built = buildDefaultSimulasiHargaData(
          targetKey,
          products,
          transactions,
          branches,
          dailyStockSnapshots
        );
        const gmCfg = resolvePreservedMasterGm(built.targetGmTotalPct, built.rules);
        setData({
          ...built,
          targetGmTotalPct: gmCfg.targetGmTotalPct,
          rules: gmCfg.rules,
          promoSyncCount: promoMap.size,
          targetPlanningSyncCount: nextStoreTargets.size,
        });
      }
      setSavedPeriods(listSavedHargaPeriods());
      if (!options?.preserveMasterGm) {
        setIsDirty(false);
      }
    },
    [products, transactions, branches, dailyStockSnapshots]
  );

  useEffect(() => {
    void reloadPeriod(periodKey);
    setPage(1);
  }, [periodKey, reloadPeriod]);

  useEffect(() => {
    const handler = () => {
      void reloadPeriod(periodKey, { preserveMasterGm: true });
    };
    window.addEventListener('mdmkt:cross-module-sync', handler);
    window.addEventListener('mdmkt:master-target-updated', handler);
    return () => {
      window.removeEventListener('mdmkt:cross-module-sync', handler);
      window.removeEventListener('mdmkt:master-target-updated', handler);
    };
  }, [periodKey, reloadPeriod]);

  const updateData = useCallback(
    (updater: (prev: SimulasiHargaPeriodData) => SimulasiHargaPeriodData) => {
      setData((prev) => {
        const next = updater(prev);
        masterGmRef.current = {
          targetGmTotalPct: next.targetGmTotalPct,
          rules: next.rules,
          hasPersistedConfig: masterGmRef.current.hasPersistedConfig,
        };
        return next;
      });
      setIsDirty(true);
    },
    []
  );

  // Active Master Products & latest Master Stok (latest snapshot date per branch)
  const activeProducts = useMemo(() => products.filter(isActiveMasterProduct), [products]);

  const latestStockInfo = useMemo(
    () => buildLatestMasterStockMap(activeProducts, branches, dailyStockSnapshots),
    [activeProducts, branches, dailyStockSnapshots]
  );

  // Lookup map for all Master Products (to detect Inactive vs Active & resolve names)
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

  // Average per-unit Actual Diskon Rp from Master Sales + History Sales LM (previous period fallback)
  const { salesDiscountByCode, lmSalesByCode } = useMemo(() => {
    const periodAgg = new Map<string, { disc: number; qty: number }>();
    const allAgg = new Map<string, { disc: number; qty: number }>();
    const lmExactAgg = new Map<string, { qty: number; dpp: number; ns: number; gp: number }>();
    const lmLooseAgg = new Map<string, { qty: number; dpp: number; ns: number; gp: number }>();
    const deduped = deduplicateTransactions(transactions);
    for (let i = 0; i < deduped.length; i++) {
      const tx = deduped[i];
      if (tx.status === 'Retur') continue;
      const isPeriod = tx.dateISO.startsWith(periodKey);
      const isLmPeriod = tx.dateISO.startsWith(lmPeriodKey);
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const key = normalizeItemCodeExact(it.itemCode);
        const loose = normalizeItemCodeLoose(it.itemCode);
        const qty = Math.max(0, Number(it.qty) || 0);
        if (!key || qty <= 0) continue;
        const disc = Math.max(0, Number(it.discount) || 0);
        const prevAll = allAgg.get(key) ?? { disc: 0, qty: 0 };
        prevAll.disc += disc;
        prevAll.qty += qty;
        allAgg.set(key, prevAll);
        if (isPeriod) {
          const prevPer = periodAgg.get(key) ?? { disc: 0, qty: 0 };
          prevPer.disc += disc;
          prevPer.qty += qty;
          periodAgg.set(key, prevPer);
        }
        if (isLmPeriod) {
          const prod = productByCodeMap.get(key) ?? (loose ? productByCodeMap.get(loose) : undefined);
          const unitCost = prod ? resolveLatestMasterHarga(prod).hpp || prod.costPrice : 0;
          const line = resolveLineNsAndGp(it, unitCost, false, tx.dateISO);
          const addDpp = Math.max(0, line.ns);
          const addNs = addDpp * PPN_DIVISOR;
          const addGp = line.gp;

          const curEx = lmExactAgg.get(key) ?? { qty: 0, dpp: 0, ns: 0, gp: 0 };
          curEx.qty += qty;
          curEx.dpp += addDpp;
          curEx.ns += addNs;
          curEx.gp += addGp;
          lmExactAgg.set(key, curEx);

          if (loose) {
            const curLs = lmLooseAgg.get(loose) ?? { qty: 0, dpp: 0, ns: 0, gp: 0 };
            curLs.qty += qty;
            curLs.dpp += addDpp;
            curLs.ns += addNs;
            curLs.gp += addGp;
            lmLooseAgg.set(loose, curLs);
          }
        }
      }
    }
    const discountResult = new Map<string, number>();
    allAgg.forEach((stat, key) => {
      const per = periodAgg.get(key);
      const chosen = per && per.qty > 0 ? per : stat;
      if (chosen.qty > 0) {
        discountResult.set(key, Math.round(chosen.disc / chosen.qty));
      }
    });
    const lmMap = new Map<string, { qty: number; dpp: number; ns: number; gp: number }>();
    lmExactAgg.forEach((val, key) => lmMap.set(key, val));
    lmLooseAgg.forEach((val, key) => {
      if (!lmMap.has(key)) lmMap.set(key, val);
    });
    return { salesDiscountByCode: discountResult, lmSalesByCode: lmMap };
  }, [transactions, periodKey, lmPeriodKey, productByCodeMap]);

  // Enrich rows live with:
  // 1) Active Master Products only (auto-includes newly added active items, excludes Inactive items)
  // 2) Tag Product, Product Role, Dept..Subcategory strictly from latest Masters
  // 3) Actual HPP, Actual Harga Jual, Stok strictly from latest date period in Master HPP / Master Harga Jual / Master Stok
  // 4) Rekomendasi Diskon Rp from Posted Marketing > Simulasi Promo
  // 5) Target Qty, Target NS, Target GP from Target > Simulasi Target > Store (All Store gabungan) for selected period
  const liveRows = useMemo<SimulasiHargaRow[]>(() => {
    const savedByCode = new Map<string, SimulasiHargaRow>();
    for (let i = 0; i < data.rows.length; i++) {
      const r = data.rows[i];
      const exact = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
      const loose = normalizeItemCodeLoose(r.itemCode);
      if (exact && !savedByCode.has(exact)) savedByCode.set(exact, r);
      if (loose && !savedByCode.has(loose)) savedByCode.set(loose, r);
    }

    const combinedBaseRows: SimulasiHargaRow[] = [];
    const seenCodes = new Set<string>();

    // First: include ALL active Master Products (ensures newly added active items always appear on generate/live)
    for (let i = 0; i < activeProducts.length; i++) {
      const prod = activeProducts[i];
      const codeKey = normalizeItemCodeExact(prod.itemCode) || prod.itemCode.trim().toLowerCase();
      if (!codeKey || seenCodes.has(codeKey)) continue;
      seenCodes.add(codeKey);
      const looseKey = normalizeItemCodeLoose(prod.itemCode);
      const savedRow =
        savedByCode.get(codeKey) ?? (looseKey ? savedByCode.get(looseKey) : undefined);

      if (savedRow) {
        combinedBaseRows.push(savedRow);
      } else {
        const latestHarga = resolveLatestMasterHarga(prod);
        combinedBaseRows.push({
          itemCode: prod.itemCode,
          itemName: prod.name,
          tagProduct: prod.tag || '-',
          productRole: 'LAINNYA',
          dept: prod.dept,
          subdept: prod.subdept,
          category: prod.category,
          subcategory: prod.subcategory,
          stok: 0,
          hpp: latestHarga.hpp,
          actualHargaJual: latestHarga.sellPrice,
          actualDiskonRp: 0,
          actualPromoRp: 0,
          recHargaJual: latestHarga.sellPrice,
          recDiskonRp: 0,
          recPromoRp: 0,
          recPriceManualOverride: false,
          targetQty: 0,
          targetQtySource: 'baseline',
          isPromoLocked: false,
        });
      }
    }

    // Second: retain any custom uploaded Excel rows that are NOT marked Inactive in Master Product
    for (let i = 0; i < data.rows.length; i++) {
      const r = data.rows[i];
      const codeKey = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
      if (!codeKey || seenCodes.has(codeKey)) continue;
      const looseKey = normalizeItemCodeLoose(r.itemCode);
      const prod =
        productByCodeMap.get(codeKey) ?? (looseKey ? productByCodeMap.get(looseKey) : undefined);
      if (prod && !isActiveMasterProduct(prod)) continue;
      seenCodes.add(codeKey);
      combinedBaseRows.push(r);
    }

    return combinedBaseRows.map((row) => {
      const codeKey = normalizeItemCodeExact(row.itemCode) || row.itemCode.trim().toLowerCase();
      const looseKey = normalizeItemCodeLoose(row.itemCode);
      const prod =
        productByCodeMap.get(codeKey) ?? (looseKey ? productByCodeMap.get(looseKey) : undefined);

      // Latest Tag Product & Product Role from Master Tag Product
      const masterTagHit = masterTagIndex.lookup(
        prod?.sku ?? row.itemCode,
        row.itemCode,
        prod?.name ?? row.itemName
      );
      const resolvedTag = normalizeTagCode(
        masterTagHit?.tag || prod?.tag || row.tagProduct || '',
        liveTagRules
      );
      const tagProduct = resolvedTag || '-';
      const productRole =
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
        masterTagHit?.roleGroup ||
        'LAINNYA';

      // Latest date HPP & Harga Jual from Master HPP / Master Harga Jual
      const masterHarga = resolveLatestMasterHarga(prod);
      const hpp = masterHarga.hpp > 0 ? masterHarga.hpp : row.hpp;
      const actualHargaJual =
        masterHarga.sellPrice > 0 ? masterHarga.sellPrice : row.actualHargaJual;

      // Latest date Stok from Master Stok
      const resolvedStok =
        latestStockInfo.stockByCode.get(codeKey) ??
        (looseKey ? latestStockInfo.stockByCode.get(looseKey) : undefined) ??
        (prod
          ? Object.values(prod.stockByBranch ?? {}).reduce(
              (s, v) => s + Math.max(0, Number(v) || 0),
              0
            )
          : Math.max(0, Number(row.stok) || 0));

      const salesDisc = salesDiscountByCode.get(codeKey);
      const actualDiskonRp =
        salesDisc !== undefined ? salesDisc : Math.max(0, Number(row.actualDiskonRp) || 0);

      const promo =
        postedPromoMap.get(codeKey) ??
        postedPromoMap.get(row.itemCode.trim().toLowerCase());
      const recDiskonRp = promo
        ? Math.max(0, Number(promo.promoDiscountRp) || 0)
        : postedPromoMap.size > 0
          ? 0
          : Math.max(0, Number(row.recDiskonRp) || 0);

      // Target QTY, Target NS DPP, Target GP:
      // 1) Primary: Master Target Simulation > Store (All Store gabungan)
      // 2) Fallback: History Sales LM (periode bulan sebelumnya) bila belum ada di Master Target Store
      const storeTarget =
        storeTargetMap.get(codeKey) ?? (looseKey ? storeTargetMap.get(looseKey) : undefined);
      const hasValidStoreTarget = Boolean(
        hasStoreTargetPeriod &&
          storeTarget &&
          (storeTarget.targetQty > 0 || storeTarget.targetDpp > 0)
      );
      const lmHit =
        lmSalesByCode.get(codeKey) ?? (looseKey ? lmSalesByCode.get(looseKey) : undefined);

      let targetQty: number;
      let storeTargetNs: number | undefined;
      let storeTargetDpp: number | undefined;
      let storeTargetGp: number | undefined;
      let targetQtySource: SimulasiHargaRow['targetQtySource'];

      if (hasValidStoreTarget && storeTarget) {
        targetQty = storeTarget.targetQty;
        storeTargetNs = storeTarget.targetNs;
        storeTargetDpp = storeTarget.targetDpp;
        storeTargetGp = storeTarget.targetGp;
        targetQtySource = 'target-planning';
      } else if (lmHit && (lmHit.qty > 0 || lmHit.dpp > 0)) {
        targetQty = Math.round(lmHit.qty);
        storeTargetNs = Math.round(lmHit.ns);
        storeTargetDpp = Math.round(lmHit.dpp);
        storeTargetGp = Math.round(lmHit.gp);
        targetQtySource = 'baseline';
      } else if (promo) {
        targetQty = promo.qty;
        targetQtySource = 'promo';
      } else {
        targetQty = 0;
        storeTargetNs = 0;
        storeTargetDpp = 0;
        storeTargetGp = 0;
        targetQtySource = 'baseline';
      }

      const isPromoLocked = Boolean(promo);

      return {
        ...row,
        itemName: prod?.name || row.itemName,
        dept: prod?.dept || row.dept,
        subdept: prod?.subdept || row.subdept,
        category: prod?.category || row.category,
        subcategory: prod?.subcategory || row.subcategory,
        tagProduct,
        productRole,
        stok: resolvedStok,
        hpp,
        actualHargaJual,
        actualDiskonRp,
        actualPromoRp: 0,
        recDiskonRp,
        recPromoRp: 0,
        targetQty,
        storeTargetNs,
        storeTargetDpp,
        storeTargetGp,
        targetQtySource,
        isPromoLocked,
      };
    });
  }, [
    data.rows,
    activeProducts,
    productByCodeMap,
    masterTagIndex,
    liveTagRules,
    latestStockInfo,
    salesDiscountByCode,
    lmSalesByCode,
    postedPromoMap,
    storeTargetMap,
    hasStoreTargetPeriod,
  ]);

  const masterWholesaleLookup = useMemo(
    () => buildMasterWholesalePriceLookup(masterWholesaleStore),
    [masterWholesaleStore]
  );

  const wholesaleRuleIndex = useMemo(
    () => buildWholesaleRuleLookupIndex(wholesaleConfig.specialRules),
    [wholesaleConfig.specialRules]
  );

  const wholesaleModalItems = useMemo<WholesaleItemInput[]>(
    () =>
      liveRows.map((r) => ({
        itemCode: r.itemCode,
        itemName: r.itemName,
        dept: r.dept,
        subdept: r.subdept,
        category: r.category,
        subcategory: r.subcategory,
        hpp: r.hpp,
        sellPrice: r.actualHargaJual,
        masterWholesalePrice: lookupMasterWholesalePrice(r.itemCode, masterWholesaleLookup),
      })),
    [liveRows, masterWholesaleLookup]
  );

  // Derived rows across full dataset (including Master H.Jual Grs & 6 Harga per Range from Wholesale Engine)
  const computedRows = useMemo<ComputedHargaEntry[]>(() => {
    return liveRows.map((row) => {
      const derived = computeSimulasiHargaRowDerived(row, data.targetGmTotalPct, data.rules);
      const actualHGrs = lookupMasterWholesalePrice(row.itemCode, masterWholesaleLookup);
      const baseRetailForTiers =
        derived.recFixed > 0 ? derived.recFixed : derived.effectiveRecHargaJual;
      const wholesale = computeWholesaleRow(
        {
          itemCode: row.itemCode,
          itemName: row.itemName,
          dept: row.dept,
          subdept: row.subdept,
          category: row.category,
          subcategory: row.subcategory,
          hpp: row.hpp,
          sellPrice: baseRetailForTiers,
          masterWholesalePrice: actualHGrs,
        },
        wholesaleConfig,
        wholesaleRuleIndex
      );

      return {
        row,
        derived,
        wholesale,
      };
    });
  }, [
    liveRows,
    data.targetGmTotalPct,
    data.rules,
    masterWholesaleLookup,
    wholesaleConfig,
    wholesaleRuleIndex,
  ]);

  // On-demand distinct options for currently opened column filter popover
  const openColDistinctOptions = useMemo(() => {
    if (!openFilterCol) return [] as string[];
    const col = openFilterCol;
    const isNum = NUMERIC_COLS.has(col);
    const labelToSortVal = new Map<string, string | number>();
    for (let i = 0; i < computedRows.length; i++) {
      const entry = computedRows[i];
      const label = getColumnFilterLabel(entry, col);
      if (!labelToSortVal.has(label)) {
        labelToSortVal.set(label, isNum ? Number(getColumnRawValue(entry, col)) : label);
      }
    }
    const entries = Array.from(labelToSortVal.entries());
    if (isNum) {
      entries.sort((a, b) => Number(a[1]) - Number(b[1]));
    } else {
      entries.sort((a, b) => String(a[0]).localeCompare(String(b[0]), 'id-ID'));
    }
    return entries.map(([label]) => label);
  }, [openFilterCol, computedRows]);

  const filteredOpenColOptions = useMemo(() => {
    const q = filterSearch.trim().toLowerCase();
    if (!q) return openColDistinctOptions;
    return openColDistinctOptions.filter((opt) => opt.toLowerCase().includes(q));
  }, [openColDistinctOptions, filterSearch]);

  // Cascading Excel-style Filter Bar options (AGENTS.md mandatory standard)
  const barDeptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    computedRows.forEach(({ row }) => {
      const k = row.dept || 'LAINNYA';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [computedRows]);

  const rowsAfterBarDept = useMemo(() => {
    if (barDepts.length === 0) return computedRows;
    const set = new Set(barDepts);
    return computedRows.filter(({ row }) => set.has(row.dept || 'LAINNYA'));
  }, [computedRows, barDepts]);

  const barSubdeptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterBarDept.forEach(({ row }) => {
      const k = row.subdept || 'LAINNYA';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterBarDept]);

  const rowsAfterBarSubdept = useMemo(() => {
    if (barSubdepts.length === 0) return rowsAfterBarDept;
    const set = new Set(barSubdepts);
    return rowsAfterBarDept.filter(({ row }) => set.has(row.subdept || 'LAINNYA'));
  }, [rowsAfterBarDept, barSubdepts]);

  const barCatOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterBarSubdept.forEach(({ row }) => {
      const k = row.category || 'LAINNYA';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterBarSubdept]);

  const rowsAfterBarCat = useMemo(() => {
    if (barCategories.length === 0) return rowsAfterBarSubdept;
    const set = new Set(barCategories);
    return rowsAfterBarSubdept.filter(({ row }) => set.has(row.category || 'LAINNYA'));
  }, [rowsAfterBarSubdept, barCategories]);

  const barSubcatOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterBarCat.forEach(({ row }) => {
      const k = row.subcategory || 'LAINNYA';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterBarCat]);

  const rowsAfterBarSubcat = useMemo(() => {
    if (barSubcategories.length === 0) return rowsAfterBarCat;
    const set = new Set(barSubcategories);
    return rowsAfterBarCat.filter(({ row }) => set.has(row.subcategory || 'LAINNYA'));
  }, [rowsAfterBarCat, barSubcategories]);

  const barTagOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterBarSubcat.forEach(({ row }) => {
      const k = row.tagProduct || '-';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterBarSubcat]);

  const rowsAfterBarTag = useMemo(() => {
    if (barTags.length === 0) return rowsAfterBarSubcat;
    const set = new Set(barTags);
    return rowsAfterBarSubcat.filter(({ row }) => set.has(row.tagProduct || '-'));
  }, [rowsAfterBarSubcat, barTags]);

  const barRoleOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterBarTag.forEach(({ row }) => {
      const k = row.productRole || 'LAINNYA';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterBarTag]);

  const rowsAfterBarRole = useMemo(() => {
    if (barRoles.length === 0) return rowsAfterBarTag;
    const set = new Set(barRoles);
    return rowsAfterBarTag.filter(({ row }) => set.has(row.productRole || 'LAINNYA'));
  }, [rowsAfterBarTag, barRoles]);

  const barItemOptions = useMemo<ExcelFilterOption[]>(
    () =>
      rowsAfterBarRole.map(({ row }) => ({
        value: row.itemCode,
        label: row.itemCode,
        subLabel: row.itemName,
        searchText: `${row.itemCode} ${row.itemName}`,
      })),
    [rowsAfterBarRole]
  );

  // Apply bar filters + search + all column multi-select filters + column sorting
  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const activeFilterEntries = (
      Object.entries(multiFilters) as Array<[DetailColKey, Set<string> | undefined]>
    ).filter(([, set]) => set && set.size > 0);
    const barItemSet = barItems.length > 0 ? new Set(barItems) : null;

    const list = rowsAfterBarRole.filter((entry) => {
      if (barItemSet && !barItemSet.has(entry.row.itemCode)) return false;
      if (q) {
        const { row } = entry;
        const hit =
          row.itemCode.toLowerCase().includes(q) ||
          row.itemName.toLowerCase().includes(q) ||
          row.tagProduct.toLowerCase().includes(q) ||
          row.productRole.toLowerCase().includes(q) ||
          row.dept.toLowerCase().includes(q) ||
          row.subdept.toLowerCase().includes(q) ||
          row.category.toLowerCase().includes(q) ||
          row.subcategory.toLowerCase().includes(q);
        if (!hit) return false;
      }
      for (let i = 0; i < activeFilterEntries.length; i++) {
        const [col, selectedSet] = activeFilterEntries[i];
        const label = getColumnFilterLabel(entry, col);
        if (!selectedSet!.has(label)) return false;
      }
      return true;
    });

    if (sortCol) {
      const isNum = NUMERIC_COLS.has(sortCol);
      const dirMult = sortDir === 'asc' ? 1 : -1;
      list.sort((a, b) => {
        const va = getColumnRawValue(a, sortCol);
        const vb = getColumnRawValue(b, sortCol);
        if (isNum) {
          return (Number(va) - Number(vb)) * dirMult;
        }
        return String(va).localeCompare(String(vb), 'id-ID') * dirMult;
      });
    }

    return list;
  }, [rowsAfterBarRole, barItems, searchQuery, multiFilters, sortCol, sortDir]);

  // Target source counts for Detail header badge
  const targetSourceSummary = useMemo(() => {
    let fromStore = 0;
    let fromLm = 0;
    for (let i = 0; i < filteredRows.length; i++) {
      const r = filteredRows[i].row;
      if (r.targetQtySource === 'target-planning') fromStore++;
      else if (r.targetQty > 0 || (r.storeTargetDpp ?? 0) > 0) fromLm++;
    }
    return { fromStore, fromLm };
  }, [filteredRows]);

  // Build expandable/collapsible 5-level tree: Dept -> Subdept -> Cat -> Subcat -> Item Code / Name
  const { detailTreeRows, allExpandableTreeKeys } = useMemo(() => {
    interface SubcatBucket {
      name: string;
      entries: ComputedHargaEntry[];
    }
    interface CatBucket {
      name: string;
      subcats: Map<string, SubcatBucket>;
      entries: ComputedHargaEntry[];
    }
    interface SubdeptBucket {
      name: string;
      cats: Map<string, CatBucket>;
      entries: ComputedHargaEntry[];
    }
    interface DeptBucket {
      name: string;
      subdepts: Map<string, SubdeptBucket>;
      entries: ComputedHargaEntry[];
    }

    const deptMap = new Map<string, DeptBucket>();
    for (let i = 0; i < filteredRows.length; i++) {
      const entry = filteredRows[i];
      const dName = entry.row.dept || 'LAINNYA';
      const sdName = entry.row.subdept || 'LAINNYA';
      const cName = entry.row.category || 'LAINNYA';
      const scName = entry.row.subcategory || 'LAINNYA';

      let d = deptMap.get(dName);
      if (!d) {
        d = { name: dName, subdepts: new Map(), entries: [] };
        deptMap.set(dName, d);
      }
      d.entries.push(entry);

      let sd = d.subdepts.get(sdName);
      if (!sd) {
        sd = { name: sdName, cats: new Map(), entries: [] };
        d.subdepts.set(sdName, sd);
      }
      sd.entries.push(entry);

      let c = sd.cats.get(cName);
      if (!c) {
        c = { name: cName, subcats: new Map(), entries: [] };
        sd.cats.set(cName, c);
      }
      c.entries.push(entry);

      let sc = c.subcats.get(scName);
      if (!sc) {
        sc = { name: scName, entries: [] };
        c.subcats.set(scName, sc);
      }
      sc.entries.push(entry);
    }

    const summarizeGroup = (entries: ComputedHargaEntry[]) => {
      let totalStok = 0;
      let actDpp = 0;
      let actGp = 0;
      let recDpp = 0;
      let recGp = 0;
      let targetQty = 0;
      let targetDppTotal = 0;
      let targetGpTotal = 0;
      for (let i = 0; i < entries.length; i++) {
        const { row, derived } = entries[i];
        totalStok += Math.round(row.stok ?? 0);
        actDpp += derived.actualDppTotal;
        actGp += derived.actualGpTotal;
        recDpp += derived.recDppTotal;
        recGp += derived.recGpTotal;
        targetQty += derived.recTargetQty;
        targetDppTotal += derived.targetDppTotal;
        targetGpTotal += derived.targetGpTotal;
      }
      return {
        totalStok,
        actGmPct: computeWeightedGmPct(actGp, actDpp),
        recGmPct: computeWeightedGmPct(recGp, recDpp),
        targetQty,
        targetDppTotal,
        targetGpTotal,
        targetGmPct: computeWeightedGmPct(targetGpTotal, targetDppTotal),
      };
    };

    const forceExpand = searchQuery.trim().length > 0 || barItems.length > 0;
    const flat: DetailTreeFlatRow[] = [];
    const expandable: string[] = [];

    const sortedDepts = Array.from(deptMap.values()).sort((a, b) => a.name.localeCompare(b.name));
    sortedDepts.forEach((d) => {
      const dKey = `d::${d.name}`;
      expandable.push(dKey);
      const dExp = forceExpand || expandedTreeNodes.has(dKey);
      flat.push({
        kind: 'group',
        nodeKey: dKey,
        level: 'dept',
        depth: 0,
        label: d.name,
        skuCount: d.entries.length,
        isExpanded: dExp,
        ...summarizeGroup(d.entries),
      });
      if (!dExp) return;

      const sortedSubdepts = Array.from(d.subdepts.values()).sort((a, b) =>
        a.name.localeCompare(b.name)
      );
      sortedSubdepts.forEach((sd) => {
        const sdKey = `${dKey}||sd::${sd.name}`;
        expandable.push(sdKey);
        const sdExp = forceExpand || expandedTreeNodes.has(sdKey);
        flat.push({
          kind: 'group',
          nodeKey: sdKey,
          level: 'subdept',
          depth: 1,
          label: sd.name,
          skuCount: sd.entries.length,
          isExpanded: sdExp,
          ...summarizeGroup(sd.entries),
        });
        if (!sdExp) return;

        const sortedCats = Array.from(sd.cats.values()).sort((a, b) =>
          a.name.localeCompare(b.name)
        );
        sortedCats.forEach((c) => {
          const cKey = `${sdKey}||c::${c.name}`;
          expandable.push(cKey);
          const cExp = forceExpand || expandedTreeNodes.has(cKey);
          flat.push({
            kind: 'group',
            nodeKey: cKey,
            level: 'category',
            depth: 2,
            label: c.name,
            skuCount: c.entries.length,
            isExpanded: cExp,
            ...summarizeGroup(c.entries),
          });
          if (!cExp) return;

          const sortedSubcats = Array.from(c.subcats.values()).sort((a, b) =>
            a.name.localeCompare(b.name)
          );
          sortedSubcats.forEach((sc) => {
            const scKey = `${cKey}||sc::${sc.name}`;
            expandable.push(scKey);
            const scExp = forceExpand || expandedTreeNodes.has(scKey);
            flat.push({
              kind: 'group',
              nodeKey: scKey,
              level: 'subcategory',
              depth: 3,
              label: sc.name,
              skuCount: sc.entries.length,
              isExpanded: scExp,
              ...summarizeGroup(sc.entries),
            });
            if (!scExp) return;

            sc.entries.forEach((entry) => {
              flat.push({
                kind: 'item',
                nodeKey: `${scKey}||it::${entry.row.itemCode}`,
                depth: 4,
                entry,
              });
            });
          });
        });
      });
    });

    return { detailTreeRows: flat, allExpandableTreeKeys: expandable };
  }, [filteredRows, expandedTreeNodes, searchQuery, barItems]);

  const pagedTreeRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return detailTreeRows.slice(start, start + pageSize);
  }, [detailTreeRows, page, pageSize]);

  // KPI Summaries (reflecting filteredRows dynamically; NS DPP Rekomendasi === NS DPP Actual, Target Qty adjusts)
  const kpiTotals = useMemo(() => {
    let actDpp = 0;
    let actGp = 0;
    let recDpp = 0;
    let recGp = 0;
    let actTotalQty = 0;
    let recTotalQty = 0;

    for (let i = 0; i < filteredRows.length; i++) {
      const { row, derived } = filteredRows[i];
      actDpp += derived.actualDppTotal;
      actGp += derived.actualGpTotal;
      recDpp += derived.recDppTotal;
      recGp += derived.recGpTotal;
      actTotalQty += Math.round(row.targetQty);
      recTotalQty += derived.recTargetQty;
    }

    const actGmPct = computeWeightedGmPct(actGp, actDpp);
    const recGmPct = computeWeightedGmPct(recGp, recDpp);
    return {
      itemCount: filteredRows.length,
      actTotalQty,
      recTotalQty,
      actDpp,
      actGp,
      actGmPct,
      recDpp,
      recGp,
      recGmPct,
      deltaGp: recGp - actGp,
      deltaGmPt: recGmPct - actGmPct,
    };
  }, [filteredRows]);

  // Panel 1: Pencapaian GM% Actual vs Rekomendasi per Product Role (ordered canonically)
  const roleSummaryRows = useMemo(() => {
    const map = new Map<
      string,
      {
        role: string;
        itemCount: number;
        actDpp: number;
        actHbeli: number;
        actGp: number;
        recDpp: number;
        recHbeli: number;
        recGp: number;
      }
    >();

    for (let i = 0; i < filteredRows.length; i++) {
      const { row, derived } = filteredRows[i];
      const role = (row.productRole || 'LAINNYA').trim().toUpperCase();
      const cur = map.get(role) ?? {
        role,
        itemCount: 0,
        actDpp: 0,
        actHbeli: 0,
        actGp: 0,
        recDpp: 0,
        recHbeli: 0,
        recGp: 0,
      };
      cur.itemCount += 1;
      cur.actDpp += derived.actualDppTotal;
      cur.actHbeli += derived.actualHbeliTotal;
      cur.actGp += derived.actualGpTotal;
      cur.recDpp += derived.recDppTotal;
      cur.recHbeli += derived.recHbeliTotal;
      cur.recGp += derived.recGpTotal;
      map.set(role, cur);
    }

    const roleOrder = (role: string) => {
      const idx = ALL_ROLE_GROUPS.indexOf(role);
      return idx >= 0 ? idx : 999;
    };

    return Array.from(map.values())
      .sort((a, b) => {
        const diff = roleOrder(a.role) - roleOrder(b.role);
        return diff !== 0 ? diff : a.role.localeCompare(b.role, 'id-ID');
      })
      .map((r) => {
        const actGmPct = computeWeightedGmPct(r.actGp, r.actDpp);
        const recGmPct = computeWeightedGmPct(r.recGp, r.recDpp);
        const roleRule = data.rules.find(
          (x) =>
            x.level === 'productRole' && x.value.trim().toLowerCase() === r.role.toLowerCase()
        );
        const targetGm = roleRule ? roleRule.targetGmPct : data.targetGmTotalPct;
        const actGap = targetGm > 0 ? actGmPct - targetGm : 0;
        const recGap = targetGm > 0 ? recGmPct - targetGm : 0;
        const actStatus =
          targetGm <= 0 ? 'No Target' : actGmPct >= targetGm - 0.05 ? 'Achieve' : 'Under Target';
        const recStatus =
          targetGm <= 0 ? 'No Target' : recGmPct >= targetGm - 0.05 ? 'Achieve' : 'Under Target';
        return {
          ...r,
          actGmPct,
          recGmPct,
          targetGm,
          actGap,
          recGap,
          actStatus,
          recStatus,
        };
      });
  }, [filteredRows, data.rules, data.targetGmTotalPct]);

  const roleSummaryTotals = useMemo(() => {
    let itemCount = 0;
    let actDpp = 0;
    let actHbeli = 0;
    let actGp = 0;
    let recDpp = 0;
    let recHbeli = 0;
    let recGp = 0;
    roleSummaryRows.forEach((r) => {
      itemCount += r.itemCount;
      actDpp += r.actDpp;
      actHbeli += r.actHbeli;
      actGp += r.actGp;
      recDpp += r.recDpp;
      recHbeli += r.recHbeli;
      recGp += r.recGp;
    });
    const actGmPct = computeWeightedGmPct(actGp, actDpp);
    const recGmPct = computeWeightedGmPct(recGp, recDpp);
    const targetGm = data.targetGmTotalPct;
    const actGap = targetGm > 0 ? actGmPct - targetGm : 0;
    const recGap = targetGm > 0 ? recGmPct - targetGm : 0;
    return {
      itemCount,
      actDpp,
      actHbeli,
      actGp,
      actGmPct,
      recDpp,
      recHbeli,
      recGp,
      recGmPct,
      targetGm,
      actGap,
      recGap,
      actStatus: actGmPct >= targetGm - 0.05 ? 'Achieve' : 'Under Target',
      recStatus: recGmPct >= targetGm - 0.05 ? 'Achieve' : 'Under Target',
    };
  }, [roleSummaryRows, data.targetGmTotalPct]);

  // Item Code -> Item Name lookup for displaying "Item Code — Item Name" in Master Target GM% rules
  const itemNameByCode = useMemo(() => {
    const map = new Map<string, string>();
    for (let i = 0; i < liveRows.length; i++) {
      const r = liveRows[i];
      const exact = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
      const loose = normalizeItemCodeLoose(r.itemCode);
      if (exact && r.itemName) map.set(exact, r.itemName);
      if (loose && r.itemName && !map.has(loose)) map.set(loose, r.itemName);
    }
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const exact = normalizeItemCodeExact(p.itemCode) || p.itemCode.trim().toLowerCase();
      const loose = normalizeItemCodeLoose(p.itemCode);
      if (exact && p.name && !map.has(exact)) map.set(exact, p.name);
      if (loose && p.name && !map.has(loose)) map.set(loose, p.name);
    }
    return map;
  }, [liveRows, products]);

  const resolveRuleDisplayValue = useCallback(
    (rule: TargetGmRule): { primary: string; secondary?: string } => {
      if (rule.level !== 'itemCode') return { primary: rule.value };
      const code = extractRuleItemCode(rule.value);
      const exact = normalizeItemCodeExact(code) || code.trim().toLowerCase();
      const loose = normalizeItemCodeLoose(code);
      const name = itemNameByCode.get(exact) ?? (loose ? itemNameByCode.get(loose) : undefined);
      return name ? { primary: code, secondary: name } : { primary: rule.value };
    },
    [itemNameByCode]
  );

  // Searchable Item Code + Item Name list for Master Target GM% > Aturan Khusus Dimensi Tambahan
  const itemRuleOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: Array<{ itemCode: string; itemName: string; searchText: string }> = [];
    for (let i = 0; i < liveRows.length; i++) {
      const r = liveRows[i];
      const key = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
      if (!key || seen.has(key)) continue;
      seen.add(key);
      list.push({
        itemCode: r.itemCode,
        itemName: r.itemName || r.itemCode,
        searchText: `${r.itemCode} ${r.itemName}`.toLowerCase(),
      });
    }
    list.sort((a, b) => a.itemCode.localeCompare(b.itemCode, 'id-ID'));
    return list;
  }, [liveRows]);

  const filteredItemRuleOptions = useMemo(() => {
    if (newRuleLevel !== 'itemCode') return [];
    const q = newRuleValue.trim().toLowerCase();
    if (!q) return itemRuleOptions.slice(0, 60);
    return itemRuleOptions.filter((opt) => opt.searchText.includes(q)).slice(0, 60);
  }, [newRuleLevel, newRuleValue, itemRuleOptions]);

  // Suggestions for extra dimension rules inside Master Target GM% modal
  const ruleValueSuggestions = useMemo(() => {
    const set = new Set<string>();
    if (newRuleLevel === 'productRole') {
      ALL_ROLE_GROUPS.forEach((r) => set.add(r));
    } else if (newRuleLevel === 'tagProduct') {
      liveTagRules.forEach((r) => {
        if (r.tag.trim()) set.add(r.tag.trim().toUpperCase());
      });
    } else if (newRuleLevel !== 'itemCode') {
      liveRows.forEach((row) => {
        const val = row[newRuleLevel];
        if (val && val !== '-') set.add(val);
      });
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'id-ID'));
  }, [newRuleLevel, liveRows, liveTagRules]);

  // Core Action: Generate Harga Jual based on Target GM% per Role & latest Masters (Active Product, latest HPP/Harga Jual/Stok, All Store Target)
  const runGenerateHargaJual = useCallback(
    (overrideRules?: TargetGmRule[], overrideTotalPct?: number, persistImmediately = false) => {
      const activeRules = overrideRules ?? data.rules;
      const activeTotalPct = overrideTotalPct ?? data.targetGmTotalPct;

      let totalRecDpp = 0;
      let totalRecGp = 0;

      const generatedRows: SimulasiHargaRow[] = liveRows.map((row) => {
        const cleanRow: SimulasiHargaRow = {
          ...row,
          recPriceManualOverride: false,
        };
        const d = computeSimulasiHargaRowDerived(cleanRow, activeTotalPct, activeRules);
        totalRecDpp += d.recDppTotal;
        totalRecGp += d.recGpTotal;
        return {
          ...cleanRow,
          recHargaJual: d.suggestedRecHargaJual,
        };
      });

      const nextPayload: SimulasiHargaPeriodData = {
        ...data,
        targetGmTotalPct: activeTotalPct,
        rules: activeRules,
        rows: generatedRows,
        promoSyncCount: postedPromoMap.size || data.promoSyncCount,
        targetPlanningSyncCount: storeTargetMap.size || data.targetPlanningSyncCount,
      };

      writeMasterTargetGmConfig({ targetGmTotalPct: activeTotalPct, rules: activeRules });
      masterGmRef.current = {
        targetGmTotalPct: activeTotalPct,
        rules: activeRules,
        hasPersistedConfig: true,
      };

      updateData(() => nextPayload);

      if (persistImmediately) {
        void saveHargaPeriodData(nextPayload).then(() => {
          setSavedPeriods(listSavedHargaPeriods());
          setIsDirty(false);
        });
      }

      const overallRecGm = computeWeightedGmPct(totalRecGp, totalRecDpp);
      pushToast(
        `Generate Harga Jual selesai untuk ${generatedRows.length.toLocaleString('id-ID')} item aktif sesuai Master terbaru & Target GM% (GM% Rekomendasi: ${formatPercent(overallRecGm, false, 2)}).`,
        'success'
      );
    },
    [data, liveRows, postedPromoMap.size, storeTargetMap.size, updateData, pushToast]
  );

  const handleSave = async () => {
    const payload: SimulasiHargaPeriodData = {
      ...data,
      rows: liveRows,
    };
    writeMasterTargetGmConfig({
      targetGmTotalPct: payload.targetGmTotalPct,
      rules: payload.rules,
    });
    masterGmRef.current = {
      targetGmTotalPct: payload.targetGmTotalPct,
      rules: payload.rules,
      hasPersistedConfig: true,
    };
    await saveHargaPeriodData(payload);
    setData(payload);
    setSavedPeriods(listSavedHargaPeriods());
    setIsDirty(false);
    pushToast(`Simulasi Harga ${formatPeriodLabel(periodKey)} berhasil disimpan.`, 'success');
  };

  const handleResetRecommendations = () => {
    runGenerateHargaJual();
  };

  const handleResetFilters = () => {
    setSearchQuery('');
    setMultiFilters({});
    setBarDepts([]);
    setBarSubdepts([]);
    setBarCategories([]);
    setBarSubcategories([]);
    setBarTags([]);
    setBarRoles([]);
    setBarItems([]);
    setOpenBarFilter(null);
    setOpenFilterCol(null);
    setFilterSearch('');
    setSortCol(null);
    setPage(1);
  };

  const handleToggleTreeNode = (nodeKey: string) => {
    setExpandedTreeNodes((prev) => {
      const next = new Set(prev);
      if (next.has(nodeKey)) next.delete(nodeKey);
      else next.add(nodeKey);
      return next;
    });
  };

  const handleExpandAllTree = () => {
    setExpandedTreeNodes(new Set(allExpandableTreeKeys));
    setPage(1);
  };

  const handleCollapseAllTree = () => {
    setExpandedTreeNodes(new Set());
    setPage(1);
  };

  const handleDownloadTargetGmTemplate = () => {
    const samples = computedRows.slice(0, 5);
    const templateRows =
      samples.length > 0
        ? samples.map(({ row, derived }) => ({
            'Item Code': row.itemCode,
            'Item Name': row.itemName,
            'Target GM%': Number(derived.targetGmPct.toFixed(1)),
          }))
        : [
            { 'Item Code': '1006178', 'Item Name': 'ZAM-ZAM 5 L', 'Target GM%': 30 },
            { 'Item Code': '2405142', 'Item Name': 'ZAM-ZAM MINI', 'Target GM%': 32.5 },
          ];
    void exportWorkbookXLSX('Template_Upload_Target_GM_Simulasi_Harga.xlsx', [
      {
        name: 'Target GM per Item',
        rows: templateRows,
      },
      {
        name: 'Panduan',
        rows: [
          {
            Kolom: 'Item Code',
            Wajib: 'Ya',
            Keterangan: 'Kode Item / SKU produk aktif.',
          },
          {
            Kolom: 'Item Name',
            Wajib: 'Opsional',
            Keterangan: 'Nama produk (hanya sebagai referensi visual).',
          },
          {
            Kolom: 'Target GM%',
            Wajib: 'Ya',
            Keterangan:
              'Target Gross Margin (%) per item, misal 32.5 atau 32.5% (format % Excel otomatis terbaca). Aplikasi otomatis menghitung Harga Jual Rekomendasi berdasarkan HPP, Diskon Promo, PPN 11%, dan Target GM% yang di-upload.',
          },
        ],
      },
    ]);
  };

  const handleUploadExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const existingMap = new Map<string, SimulasiHargaRow>();
      const looseToExactKey = new Map<string, string>();
      liveRows.forEach((r) => {
        const exact = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
        const loose = normalizeItemCodeLoose(r.itemCode);
        existingMap.set(exact, { ...r });
        if (loose && !looseToExactKey.has(loose)) looseToExactKey.set(loose, exact);
      });

      // Track uploaded per-item Target GM% rules so Rec Harga Jual is auto-calculated
      const uploadedTargetGmByExact = new Map<string, { itemCode: string; targetGmPct: number }>();
      const autoRecKeys = new Set<string>();
      let updatedCount = 0;
      let addedCount = 0;
      let targetGmCount = 0;

      rawRows.forEach((raw) => {
        const itemCode = String(
          pickExcelCellFlexible(raw, ['Item Code', 'SKU', 'Kode Item', 'Kode']) ?? ''
        ).trim();
        if (!itemCode) return;
        const exactKey = normalizeItemCodeExact(itemCode) || itemCode.toLowerCase();
        const looseKey = normalizeItemCodeLoose(itemCode);
        const resolvedKey =
          existingMap.has(exactKey)
            ? exactKey
            : (looseKey && looseToExactKey.get(looseKey)) || exactKey;

        const netSalesVal = parseFlexibleNumber(pickExcelCellFlexible(raw, ['Net Sales', 'NS']));
        const salesQtyVal = parseFlexibleNumber(pickExcelCellFlexible(raw, ['Sales Qty', 'Qty']));
        const salesV2Price =
          netSalesVal > 0 && salesQtyVal > 0 ? Math.round(netSalesVal / salesQtyVal) : 0;

        const actualHarga =
          parseFlexibleNumber(
            pickExcelCellFlexible(raw, ['Actual Harga Jual', 'Harga Jual', 'Price'])
          ) || salesV2Price;
        const hpp = parseFlexibleNumber(pickExcelCellFlexible(raw, ['HPP', 'H. Beli', 'H Beli']));
        const discRp = parseFlexibleNumber(
          pickExcelCellFlexible(raw, ['Actual Diskon Rp', 'Diskon Rp', 'Diskon'])
        );
        const recHarga = parseFlexibleNumber(
          pickExcelCellFlexible(raw, ['Harga Jual Rekomendasi', 'Rec Harga Jual'])
        );
        const targetQty = parseFlexibleNumber(
          pickExcelCellFlexible(raw, ['Target Qty', 'Target QTY'])
        );
        const uploadedTargetGm = parseTargetGmPctCell(
          pickExcelCellFlexible(raw, [
            'Target GM%',
            'Target GM %',
            'Target GM',
            'GM% Target',
            'GM Target',
            'Target Margin %',
            'Target Margin',
            'GM%',
          ])
        );

        const cur = existingMap.get(resolvedKey);
        if (cur) {
          if (hpp > 0) cur.hpp = hpp;
          if (actualHarga > 0) cur.actualHargaJual = actualHarga;
          if (discRp > 0) cur.actualDiskonRp = discRp;
          if (recHarga > 0) {
            cur.recHargaJual = Math.round(recHarga);
            cur.recPriceManualOverride = true;
          }
          if (uploadedTargetGm !== null) {
            uploadedTargetGmByExact.set(resolvedKey, {
              itemCode: cur.itemCode,
              targetGmPct: uploadedTargetGm,
            });
            targetGmCount++;
            if (!(recHarga > 0)) {
              cur.recPriceManualOverride = false;
              autoRecKeys.add(resolvedKey);
            }
          }
          if (targetQty > 0 && !cur.isPromoLocked) cur.targetQty = targetQty;
          updatedCount++;
        } else {
          const itemName = String(
            pickExcelCellFlexible(raw, ['Item Name', 'Product Name', 'Nama Produk']) ?? itemCode
          ).trim();
          const masterTagHit = masterTagIndex.lookup(itemCode, itemCode, itemName);
          const resolvedTag = normalizeTagCode(
            masterTagHit?.tag || String(pickExcelCellFlexible(raw, ['Tag Product']) ?? '').trim(),
            liveTagRules
          );
          const tag = resolvedTag || '-';
          const role =
            resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
            masterTagHit?.roleGroup ||
            'LAINNYA';

          const base: SimulasiHargaRow = {
            itemCode,
            itemName,
            tagProduct: tag,
            productRole: role,
            dept: String(pickExcelCellFlexible(raw, ['Department', 'Dept']) ?? 'FOOD').trim(),
            subdept: String(pickExcelCellFlexible(raw, ['Sub Dept', 'Subdept']) ?? 'GENERAL').trim(),
            category: String(pickExcelCellFlexible(raw, ['Category']) ?? 'GENERAL').trim(),
            subcategory: String(pickExcelCellFlexible(raw, ['Subcategory']) ?? 'GENERAL').trim(),
            hpp: hpp || Math.round((actualHarga || 10000) * 0.68),
            actualHargaJual: actualHarga || 10000,
            actualDiskonRp: discRp,
            actualPromoRp: 0,
            recHargaJual: Math.round(recHarga || actualHarga || 10000),
            recDiskonRp: 0,
            recPromoRp: 0,
            recPriceManualOverride: recHarga > 0,
            targetQty: targetQty || salesQtyVal || 10,
            targetQtySource: 'baseline',
            isPromoLocked: false,
          };
          existingMap.set(resolvedKey, base);
          if (looseKey && !looseToExactKey.has(looseKey)) looseToExactKey.set(looseKey, resolvedKey);
          if (uploadedTargetGm !== null) {
            uploadedTargetGmByExact.set(resolvedKey, {
              itemCode: base.itemCode,
              targetGmPct: uploadedTargetGm,
            });
            targetGmCount++;
            if (!(recHarga > 0)) {
              autoRecKeys.add(resolvedKey);
            }
          }
          addedCount++;
        }
      });

      // Merge uploaded item-level Target GM% rules and auto-calculate Rec Harga Jual from HPP + Target GM%
      let nextRules = data.rules;
      if (uploadedTargetGmByExact.size > 0) {
        const uploadedExactSet = new Set<string>();
        const uploadedLooseSet = new Set<string>();
        const newItemRules: TargetGmRule[] = [];
        let ruleSeq = 0;

        uploadedTargetGmByExact.forEach(({ itemCode: code, targetGmPct }) => {
          const ex = normalizeItemCodeExact(code) || code.trim().toLowerCase();
          const ls = normalizeItemCodeLoose(code);
          if (ex) uploadedExactSet.add(ex);
          if (ls) uploadedLooseSet.add(ls);
          newItemRules.push({
            id: `tgm-imp-${Date.now()}-${ruleSeq++}`,
            level: 'itemCode',
            value: code,
            targetGmPct,
          });
        });

        const keptRules = data.rules.filter((r) => {
          if (r.level !== 'itemCode') return true;
          const rc = extractRuleItemCode(r.value);
          const rex = normalizeItemCodeExact(rc) || rc.trim().toLowerCase();
          const rls = normalizeItemCodeLoose(rc);
          if (rex && uploadedExactSet.has(rex)) return false;
          if (rls && uploadedLooseSet.has(rls)) return false;
          return true;
        });

        nextRules = [...newItemRules, ...keptRules];

        // Auto-compute recommended selling price for all rows whose Target GM% was uploaded
        autoRecKeys.forEach((k) => {
          const row = existingMap.get(k);
          if (!row) return;
          const d = computeSimulasiHargaRowDerived(row, data.targetGmTotalPct, nextRules);
          row.recHargaJual = d.suggestedRecHargaJual;
          row.recPriceManualOverride = false;
        });

        writeMasterTargetGmConfig({
          targetGmTotalPct: data.targetGmTotalPct,
          rules: nextRules,
        });
        masterGmRef.current = {
          targetGmTotalPct: data.targetGmTotalPct,
          rules: nextRules,
          hasPersistedConfig: true,
        };
      }

      const nextRows = Array.from(existingMap.values());
      const nextPayload: SimulasiHargaPeriodData = {
        ...data,
        rules: nextRules,
        rows: nextRows,
      };
      updateData(() => nextPayload);

      if (targetGmCount > 0) {
        void saveHargaPeriodData(nextPayload).then(() => {
          setSavedPeriods(listSavedHargaPeriods());
          setIsDirty(false);
        });
        pushToast(
          `Upload Target GM% selesai: ${targetGmCount} item diproses & Harga Jual Rekomendasi otomatis dihitung ulang berdasarkan Target GM% (${updatedCount} diperbarui, ${addedCount} baru).`,
          'success'
        );
      } else {
        pushToast(
          `Upload selesai: ${updatedCount} item diperbarui, ${addedCount} item baru ditambahkan.`,
          'success'
        );
      }
    } catch (err) {
      pushToast(
        `Gagal membaca Excel: ${err instanceof Error ? err.message : 'Format salah'}`,
        'warning'
      );
    }
  };

  const toggleSort = (col: DetailColKey) => {
    if (sortCol !== col) {
      setSortCol(col);
      setSortDir('asc');
    } else if (sortDir === 'asc') {
      setSortDir('desc');
    } else {
      setSortCol(null);
    }
    setPage(1);
  };

  const toggleMultiFilterValue = (col: DetailColKey, val: string) => {
    setMultiFilters((prev) => {
      const next = { ...prev };
      const curSet = new Set(next[col] ?? []);
      if (curSet.has(val)) curSet.delete(val);
      else curSet.add(val);
      next[col] = curSet;
      return next;
    });
    setPage(1);
  };

  const selectAllMatchingFilterValues = (col: DetailColKey, values: string[]) => {
    setMultiFilters((prev) => {
      const next = { ...prev };
      const curSet = new Set(next[col] ?? []);
      values.forEach((v) => curSet.add(v));
      next[col] = curSet;
      return next;
    });
    setPage(1);
  };

  const renderSortableFilterHeader = (params: {
    col: DetailColKey;
    label: string;
    rowSpan?: number;
    align?: 'left' | 'right';
    frozen?: boolean;
    extraClass?: string;
  }) => {
    const { col, label, rowSpan, align = 'left', frozen = false, extraClass = '' } = params;
    const activeCount = multiFilters[col]?.size ?? 0;
    const isOpen = openFilterCol === col;
    const isSorted = sortCol === col;
    const isRightPopover = RIGHT_ALIGNED_POPOVER_COLS.has(col);
    const stickyTopClass = rowSpan === 2 ? 'top-0' : 'top-[32px]';
    const zIndexClass = isOpen ? 'z-50' : frozen ? 'z-30' : 'z-20';
    const baseBgClass =
      rowSpan === 2
        ? 'bg-[#DDD5B8] dark:bg-slate-800 border-[#C9BE98] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-100 font-bold'
        : 'bg-[#FAF5E4] dark:bg-slate-800 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-semibold';

    return (
      <th
        rowSpan={rowSpan}
        className={`relative sticky ${stickyTopClass} ${zIndexClass} ${baseBgClass} border-b border-r px-2 py-1.5 whitespace-nowrap select-none ${
          align === 'right' ? 'text-right' : 'text-left'
        } ${extraClass}`}
      >
        <div
          className={`flex items-center gap-1 ${
            align === 'right' ? 'justify-end' : 'justify-between'
          }`}
        >
          <span className="truncate">{label}</span>
          <div className="inline-flex items-center gap-0.5 shrink-0">
            <button
              type="button"
              onClick={() => toggleSort(col)}
              className={`p-0.5 rounded transition-colors ${
                isSorted
                  ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                  : 'text-[#7A6A22]/70 hover:bg-[#CFC49E] dark:text-slate-400 dark:hover:bg-slate-700'
              }`}
              title={`Urutkan ${label}`}
            >
              {isSorted ? (
                sortDir === 'asc' ? (
                  <ArrowUp className="w-3 h-3" />
                ) : (
                  <ArrowDown className="w-3 h-3" />
                )
              ) : (
                <ArrowUpDown className="w-3 h-3" />
              )}
            </button>
            <button
              type="button"
              data-col-filter-popover="true"
              onClick={() => {
                if (isOpen) {
                  setOpenFilterCol(null);
                } else {
                  setFilterSearch('');
                  setOpenFilterCol(col);
                }
              }}
              className={`inline-flex items-center gap-0.5 px-1 py-0.5 rounded transition-colors relative ${
                activeCount > 0 || isOpen
                  ? 'bg-[#5E5CE6] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                  : 'text-[#7A6A22]/70 hover:bg-[#CFC49E] dark:text-slate-400 dark:hover:bg-slate-700'
              }`}
              title={`Filter ${label}${activeCount > 0 ? ` (${activeCount} dipilih)` : ''}`}
            >
              <Filter className="w-3 h-3" />
              {activeCount > 0 && (
                <span className="text-[9px] font-mono-num font-bold leading-none">
                  {activeCount}
                </span>
              )}
            </button>
          </div>
        </div>

        {isOpen && (
          <ExcelFilterPopover
            key={col}
            className={`absolute ${isRightPopover ? 'right-0' : 'left-0'} top-full mt-1 z-50`}
            widthClass="w-64"
            options={openColDistinctOptions.map((opt) => ({
              value: opt,
              label: opt,
            }))}
            selectedValues={Array.from(multiFilters[col] ?? [])}
            emptyMeansAll
            onApply={(nextValues, isAll) => {
              setMultiFilters((prev) => ({
                ...prev,
                [col]: isAll || nextValues.length === 0 ? new Set() : new Set(nextValues),
              }));
              setPage(1);
              setOpenFilterCol(null);
            }}
            onCancel={() => setOpenFilterCol(null)}
          />
        )}
      </th>
    );
  };

  const openTargetGmModal = () => {
    setDraftTargetTotal(data.targetGmTotalPct);
    const budgets = readGroupGmBudgets();
    const roleMap: Record<string, number> = {
      'IMAGE BUILDER': budgets['IMAGE BUILDER'],
      'CASH PROFIT': budgets['CASH PROFIT'],
      DESTINATION: budgets.DESTINATION,
      COMPLEMENTARY: budgets.COMPLEMENTARY,
      LAINNYA: budgets.LAINNYA,
    };
    const extra: TargetGmRule[] = [];
    data.rules.forEach((r) => {
      const upperVal = r.value.trim().toUpperCase();
      if (r.level === 'productRole' && ALL_ROLE_GROUPS.includes(upperVal)) {
        roleMap[upperVal] = r.targetGmPct;
      } else {
        extra.push({ ...r });
      }
    });
    setDraftRoleTargets(roleMap);
    setDraftExtraRules(extra);
    setNewRuleValue('');
    setShowTargetGmModal(true);
  };

  const handleSaveTargetGmModal = () => {
    const roleRules: TargetGmRule[] = ALL_ROLE_GROUPS.map((role, idx) => ({
      id: `tgm-role-${idx + 1}`,
      level: 'productRole',
      value: role,
      targetGmPct: Number(draftRoleTargets[role]) || draftTargetTotal,
    }));
    const mergedRules = [...draftExtraRules, ...roleRules];
    setShowTargetGmModal(false);
    runGenerateHargaJual(mergedRules, draftTargetTotal, true);
  };

  const activeFilterCount = useMemo(
    () =>
      Object.values(multiFilters).reduce((sum, s) => sum + (s && s.size > 0 ? 1 : 0), 0) +
      (barDepts.length > 0 ? 1 : 0) +
      (barSubdepts.length > 0 ? 1 : 0) +
      (barCategories.length > 0 ? 1 : 0) +
      (barSubcategories.length > 0 ? 1 : 0) +
      (barTags.length > 0 ? 1 : 0) +
      (barRoles.length > 0 ? 1 : 0) +
      (barItems.length > 0 ? 1 : 0) +
      (searchQuery.trim() ? 1 : 0) +
      (sortCol ? 1 : 0),
    [
      multiFilters,
      barDepts,
      barSubdepts,
      barCategories,
      barSubcategories,
      barTags,
      barRoles,
      barItems,
      searchQuery,
      sortCol,
    ]
  );

  const formatBarPillLabel = (label: string, shortLabel: string, selected: string[]): string => {
    if (selected.length === 0) return `${label}: Semua`;
    if (selected.length === 1) {
      const val = selected[0];
      return `${shortLabel}: ${val.length > 18 ? `${val.slice(0, 18)}…` : val}`;
    }
    return `${shortLabel} (${selected.length})`;
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Header & Period Controls */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div>
            <div className="flex flex-wrap items-center gap-2.5">
              <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                Simulasi Harga &amp; Margin PPN 11%
              </h1>
              <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300">
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
                Sync Target Store (All): {storeTargetMap.size || data.targetPlanningSyncCount} Item ·{' '}
                {postedPromoMap.size || data.promoSyncCount} Promo
              </span>
              {isDirty && (
                <span className="text-[11px] font-medium text-amber-700 dark:text-amber-400">
                  • Belum disimpan
                </span>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton
              onRefresh={() => reloadPeriod(periodKey, { preserveMasterGm: true })}
            />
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

            <select
              value=""
              onChange={(e) => {
                const pk = e.target.value;
                if (!pk) return;
                const [y, m] = pk.split('-').map(Number);
                setSelectedYear(y);
                setSelectedMonth(m);
                void reloadPeriod(pk);
              }}
              className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#5C4E0E] dark:text-slate-200"
            >
              <option value="">Panggil Periode Tersimpan ({savedPeriods.length})</option>
              {savedPeriods.map((sp) => (
                <option key={sp.periodKey} value={sp.periodKey}>
                  {sp.label} ({sp.itemCount} item)
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={handleSave}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
            >
              <Save className="w-3.5 h-3.5" />
              Simpan
            </button>
          </div>
        </div>
      </div>

      {/* 2 KPI Rows (4 cards each — NS DPP only) */}
      <div className="space-y-2.5">
        {/* Row 1: ACTUAL */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          {[
            {
              label: 'NS DPP Actual',
              val: formatCompactIDR(kpiTotals.actDpp),
              sub: formatIDR(kpiTotals.actDpp),
            },
            {
              label: 'GP Actual',
              val: formatCompactIDR(kpiTotals.actGp),
              sub: formatIDR(kpiTotals.actGp),
            },
            {
              label: 'GM% Actual',
              val: formatPercent(kpiTotals.actGmPct, false, 2),
              sub: 'Total GP ÷ Total NS DPP',
            },
            {
              label: 'Jumlah Item & Total Qty',
              val: `${kpiTotals.itemCount.toLocaleString('id-ID')} Item`,
              sub: `${kpiTotals.actTotalQty.toLocaleString('id-ID')} Unit (Target Toko)`,
            },
          ].map((k) => (
            <div
              key={k.label}
              className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 shadow-2xs"
            >
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                {k.label}
              </div>
              <div className="mt-1 text-lg font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                {k.val}
              </div>
              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 mt-0.5 truncate">
                {k.sub}
              </div>
            </div>
          ))}
        </div>

        {/* Row 2: REKOMENDASI */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          {[
            {
              label: 'NS DPP Rekomendasi',
              val: formatCompactIDR(kpiTotals.recDpp),
              delta: formatIDR(kpiTotals.recDpp),
              pos: true,
            },
            {
              label: 'GP Rekomendasi',
              val: formatCompactIDR(kpiTotals.recGp),
              delta: `${kpiTotals.deltaGp >= 0 ? '+' : ''}${formatCompactIDR(kpiTotals.deltaGp)} vs Actual`,
              pos: kpiTotals.deltaGp >= 0,
            },
            {
              label: 'GM% Rekomendasi',
              val: formatPercent(kpiTotals.recGmPct, false, 2),
              delta: `${kpiTotals.deltaGmPt >= 0 ? '+' : ''}${kpiTotals.deltaGmPt.toFixed(2)} pt vs Actual`,
              pos: kpiTotals.deltaGmPt >= 0,
            },
            {
              label: 'Jumlah Item & Total Qty',
              val: `${kpiTotals.itemCount.toLocaleString('id-ID')} Item`,
              delta: `${kpiTotals.recTotalQty.toLocaleString('id-ID')} Unit · Target GM% ${data.targetGmTotalPct}%`,
              pos: true,
            },
          ].map((k) => (
            <div
              key={k.label}
              className="bg-[#FAF5E4]/80 dark:bg-slate-900 rounded-xl border border-[#DDD5B8] dark:border-indigo-900/50 p-3.5 shadow-2xs"
            >
              <div className="text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300">
                {k.label}
              </div>
              <div className="mt-1 text-lg font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                {k.val}
              </div>
              <div
                className={`text-[10px] font-mono-num font-semibold mt-0.5 truncate ${
                  k.pos ? 'text-emerald-700 dark:text-emerald-400' : 'text-rose-600 dark:text-rose-400'
                }`}
              >
                {k.delta}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* PANEL 1 — Pencapaian GM% Actual vs Rekomendasi per Product Role */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Pencapaian GM% Actual vs Rekomendasi per Product Role
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton
              size="xs"
              onRefresh={() => reloadPeriod(periodKey, { preserveMasterGm: true })}
            />
            <button
              type="button"
              onClick={openTargetGmModal}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-slate-800 dark:hover:bg-slate-700 border border-[#C9BE98] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-100 text-xs font-semibold transition-colors"
            >
              <Settings2 className="w-3.5 h-3.5" />
              Master Target GM%
            </button>
            <button
              type="button"
              onClick={() => runGenerateHargaJual()}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold shadow-xs transition-colors"
            >
              <Zap className="w-3.5 h-3.5" />
              Generate Harga Jual
            </button>
          </div>
        </div>

        <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th
                  rowSpan={2}
                  className="sticky top-0 left-0 z-30 w-[160px] min-w-[160px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left"
                >
                  Product Role
                </th>
                <th
                  rowSpan={2}
                  className="sticky top-0 left-[160px] z-30 w-[90px] min-w-[90px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]"
                >
                  Jumlah Item
                </th>
                <th
                  colSpan={7}
                  className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center"
                >
                  ACTUAL
                </th>
                <th
                  colSpan={7}
                  className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center"
                >
                  REKOMENDASI
                </th>
              </tr>
              <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
                {['NS DPP', 'H. Beli', 'GP', 'GM%', 'Target GM%', 'Gap', 'Status'].map((h) => (
                  <th
                    key={`a-${h}`}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                  >
                    {h}
                  </th>
                ))}
                {['NS DPP', 'H. Beli', 'GP', 'GM%', 'Target GM%', 'Gap', 'Status'].map((h) => (
                  <th
                    key={`r-${h}`}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                  >
                    {h}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {roleSummaryRows.map((r) => (
                <tr key={r.role} className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50">
                  <td className="sticky left-0 z-10 w-[160px] min-w-[160px] bg-white dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                    {r.role}
                  </td>
                  <td className="sticky left-[160px] z-10 w-[90px] min-w-[90px] bg-white dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                    {r.itemCount.toLocaleString('id-ID')}
                  </td>
                  {/* ACTUAL */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.actDpp)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.actHbeli)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.actGp)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold">
                    {formatPercent(r.actGmPct, false, 1)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num">
                    {formatPercent(r.targetGm, false, 1)}
                  </td>
                  <td
                    className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-semibold whitespace-nowrap ${
                      r.actGap >= 0
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {r.actGap >= 0 ? '+' : ''}
                    {r.actGap.toFixed(1)} pt
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right whitespace-nowrap">
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                        r.actStatus === 'Achieve'
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                          : r.actStatus === 'Under Target'
                            ? 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                            : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      {r.actStatus}
                    </span>
                  </td>

                  {/* REKOMENDASI */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.recDpp)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.recHbeli)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(r.recGp)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                    {formatPercent(r.recGmPct, false, 1)}
                  </td>
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num">
                    {formatPercent(r.targetGm, false, 1)}
                  </td>
                  <td
                    className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-semibold whitespace-nowrap ${
                      r.recGap >= 0
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {r.recGap >= 0 ? '+' : ''}
                    {r.recGap.toFixed(1)} pt
                  </td>
                  <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right whitespace-nowrap">
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                        r.recStatus === 'Achieve'
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                          : r.recStatus === 'Under Target'
                            ? 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                            : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      {r.recStatus}
                    </span>
                  </td>
                </tr>
              ))}
              {roleSummaryRows.length > 0 && (
                <tr className="bg-[#FAF5E4] dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-white">
                  <td className="sticky left-0 z-10 w-[160px] min-w-[160px] bg-[#FAF5E4] dark:bg-slate-800 border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2">
                    TOTAL
                  </td>
                  <td className="sticky left-[160px] z-10 w-[90px] min-w-[90px] bg-[#FAF5E4] dark:bg-slate-800 border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                    {roleSummaryTotals.itemCount.toLocaleString('id-ID')}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.actDpp)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.actHbeli)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.actGp)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num">
                    {formatPercent(roleSummaryTotals.actGmPct, false, 1)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num">
                    {formatPercent(roleSummaryTotals.targetGm, false, 1)}
                  </td>
                  <td
                    className={`border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap ${
                      roleSummaryTotals.actGap >= 0
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {roleSummaryTotals.actGap >= 0 ? '+' : ''}
                    {roleSummaryTotals.actGap.toFixed(1)} pt
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                        roleSummaryTotals.actStatus === 'Achieve'
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                          : 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                      }`}
                    >
                      {roleSummaryTotals.actStatus}
                    </span>
                  </td>

                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.recDpp)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.recHbeli)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap">
                    {formatCompactIDR(roleSummaryTotals.recGp)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                    {formatPercent(roleSummaryTotals.recGmPct, false, 1)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num">
                    {formatPercent(roleSummaryTotals.targetGm, false, 1)}
                  </td>
                  <td
                    className={`border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num whitespace-nowrap ${
                      roleSummaryTotals.recGap >= 0
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {roleSummaryTotals.recGap >= 0 ? '+' : ''}
                    {roleSummaryTotals.recGap.toFixed(1)} pt
                  </td>
                  <td className="border-t border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                        roleSummaryTotals.recStatus === 'Achieve'
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                          : 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                      }`}
                    >
                      {roleSummaryTotals.recStatus}
                    </span>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* PANEL 2 — Detail (Expandable/Collapsible: Dept -> Subdept -> Cat -> Subcat -> Item Code/Name) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail
            </h2>
            <span className="px-2 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-300">
              {filteredRows.length.toLocaleString('id-ID')} SKU
            </span>
            {targetSourceSummary.fromStore > 0 && (
              <span className="px-2 py-0.5 rounded-full bg-emerald-50 dark:bg-emerald-950/50 border border-emerald-200 dark:border-emerald-800 text-[10px] font-semibold text-emerald-800 dark:text-emerald-300 font-mono-num">
                Target Store: {targetSourceSummary.fromStore.toLocaleString('id-ID')} SKU
              </span>
            )}
            {targetSourceSummary.fromLm > 0 && (
              <span
                title={`Item yang belum ada di Master Target Simulation > Store otomatis memakai History Sales LM (${lmPeriodLabel})`}
                className="px-2 py-0.5 rounded-full bg-amber-50 dark:bg-amber-950/50 border border-amber-200 dark:border-amber-800 text-[10px] font-semibold text-amber-800 dark:text-amber-300 font-mono-num"
              >
                Fallback Sales LM ({lmPeriodLabel}): {targetSourceSummary.fromLm.toLocaleString('id-ID')} SKU
              </span>
            )}
          </div>
          <TableRefreshButton
            size="xs"
            onRefresh={() => reloadPeriod(periodKey, { preserveMasterGm: true })}
          />
        </div>

        {/* Toolbar */}
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            {canImport && (
              <>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleUploadExcel(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  title="Upload Target GM% per item (otomatis hitung HJ.Suggest berdasarkan HPP & Target GM%)"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#5E5CE6] hover:bg-indigo-700 text-white text-xs font-bold shadow-2xs transition-colors"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Upload Target GM%
                </button>
                <button
                  type="button"
                  onClick={handleDownloadTargetGmTemplate}
                  title="Unduh template Excel Upload Target GM% per item"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#7A6A22] dark:text-slate-300"
                >
                  <Download className="w-3.5 h-3.5" />
                  Template GM%
                </button>
              </>
            )}

            <button
              type="button"
              onClick={() => setShowWholesaleModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-[#5C4E0E] dark:text-slate-950 text-xs font-bold transition-colors"
            >
              <Percent className="w-3.5 h-3.5" />
              Atur Potongan Harga Grosir
              {wholesaleConfig.specialRules.length > 0 && (
                <span className="ml-0.5 px-1.5 py-0.2 rounded-full bg-white/80 dark:bg-slate-900/20 text-[10px] font-mono-num">
                  {wholesaleConfig.specialRules.length}
                </span>
              )}
            </button>

            {canExport && (
              <button
                type="button"
                onClick={() =>
                  void exportWorkbookXLSX(`Simulasi_Harga_${periodKey}.xlsx`, [
                    {
                      name: 'Detail',
                      rows: filteredRows.map(({ row, derived, wholesale }) => ({
                        Department: row.dept,
                        'Sub Dept': row.subdept,
                        Category: row.category,
                        Subcategory: row.subcategory,
                        'Item Code': row.itemCode,
                        'Item Name': row.itemName,
                        Tag: row.tagProduct,
                        'Product Role': row.productRole,
                        Stok: Math.round(row.stok ?? 0),
                        HPP: Math.round(row.hpp),
                        'H.Jual Act': Math.round(row.actualHargaJual),
                        'GM%': Number(derived.actualGmPct.toFixed(2)),
                        'HJ.Suggest': Math.round(derived.effectiveRecHargaJual),
                        'GM% Suggest': Number(derived.recGmPct.toFixed(2)),
                        'Diskon Rp': Math.round(row.recDiskonRp),
                        'Diskon %': Number(derived.recDiskonPct.toFixed(2)),
                        'Harga Fix': Math.round(derived.recFixed),
                        'H.Jual Grs':
                          wholesale.masterWholesalePrice > 0
                            ? Math.round(wholesale.masterWholesalePrice)
                            : 0,
                        'Range 1-5': wholesale.tiers.t1_5.price,
                        'Range 6-20': wholesale.tiers.t6_20.price,
                        'Range 21-50': wholesale.tiers.t21_50.price,
                        'Range 51-99': wholesale.tiers.t51_99.price,
                        'Range 100-299': wholesale.tiers.t100_299.price,
                        'Range >300': wholesale.tiers.t300_plus.price,
                        'Target QTY': derived.recTargetQty,
                        'Target NS DPP': Math.round(derived.targetDppTotal),
                        'Target GP': Math.round(derived.targetGpTotal),
                        'Target GM%': derived.targetGmPct,
                        'Sumber Qty/NS':
                          row.targetQtySource === 'target-planning'
                            ? 'Target Simulation > Store'
                            : `History Sales LM (${lmPeriodLabel})`,
                        'Skema Grosir': wholesale.matchedRule
                          ? wholesale.matchedRule.mode === 'markup_from_wholesale'
                            ? `+${wholesale.matchedRule.wholesaleMarkupPct ?? 0}% H.Grs (Min ${wholesale.matchedRule.minQty ?? 1} pcs)`
                            : `Potongan Range (${WHOLESALE_RULE_LEVEL_LABELS[wholesale.matchedRule.level]}: ${wholesale.matchedRule.label})`
                          : 'Tanpa Potongan (0%)',
                      })),
                    },
                  ])
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#7A6A22] dark:text-slate-300"
              >
                <Download className="w-3.5 h-3.5" />
                Export Excel
              </button>
            )}

            <button
              type="button"
              onClick={handleResetRecommendations}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#5C4E0E] dark:text-slate-200"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset Harga Rekomendasi
            </button>

            <button
              type="button"
              onClick={handleSave}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-semibold"
            >
              <Save className="w-3.5 h-3.5" />
              Simpan Periode
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={handleExpandAllTree}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200"
            >
              <ChevronsUpDown className="w-3.5 h-3.5" />
              Expand All
            </button>
            <button
              type="button"
              onClick={handleCollapseAllTree}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200"
            >
              <ChevronsDownUp className="w-3.5 h-3.5" />
              Collapse All
            </button>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setPage(1);
                }}
                placeholder="Cari dept / subcat / item..."
                className="pl-8 pr-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 w-52"
              />
            </div>
          </div>
        </div>

        {/* Standardized Excel-Style Filter Bar (AGENTS.md mandatory standard) */}
        <div className="flex flex-wrap items-center gap-1.5 py-2 px-3 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-800/40 border border-[#E8E2CC] dark:border-slate-800 text-xs">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">
            <Filter className="w-3 h-3 text-[#5E5CE6]" />
            Filter:
          </span>

          {(
            [
              {
                key: 'dept' as DetailBarFilterDim,
                label: 'Dept',
                shortLabel: 'Dept',
                selected: barDepts,
                options: barDeptOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarDepts(isAll ? [] : vals);
                  setBarSubdepts([]);
                  setBarCategories([]);
                  setBarSubcategories([]);
                  setBarItems([]);
                  setPage(1);
                },
              },
              {
                key: 'subdept' as DetailBarFilterDim,
                label: 'Subdept',
                shortLabel: 'Subdept',
                selected: barSubdepts,
                options: barSubdeptOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarSubdepts(isAll ? [] : vals);
                  setBarCategories([]);
                  setBarSubcategories([]);
                  setBarItems([]);
                  setPage(1);
                },
              },
              {
                key: 'category' as DetailBarFilterDim,
                label: 'Category',
                shortLabel: 'Cat',
                selected: barCategories,
                options: barCatOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarCategories(isAll ? [] : vals);
                  setBarSubcategories([]);
                  setBarItems([]);
                  setPage(1);
                },
              },
              {
                key: 'subcategory' as DetailBarFilterDim,
                label: 'Subcategory',
                shortLabel: 'Subcat',
                selected: barSubcategories,
                options: barSubcatOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarSubcategories(isAll ? [] : vals);
                  setBarItems([]);
                  setPage(1);
                },
              },
              {
                key: 'tag' as DetailBarFilterDim,
                label: 'Tag',
                shortLabel: 'Tag',
                selected: barTags,
                options: barTagOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarTags(isAll ? [] : vals);
                  setPage(1);
                },
              },
              {
                key: 'role' as DetailBarFilterDim,
                label: 'Role',
                shortLabel: 'Role',
                selected: barRoles,
                options: barRoleOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarRoles(isAll ? [] : vals);
                  setPage(1);
                },
              },
              {
                key: 'item' as DetailBarFilterDim,
                label: 'Item',
                shortLabel: 'Item',
                selected: barItems,
                options: barItemOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setBarItems(isAll ? [] : vals);
                  setPage(1);
                },
              },
            ] as const
          ).map((f) => {
            const isActive = f.selected.length > 0 || openBarFilter === f.key;
            return (
              <div key={f.key} className="relative">
                <button
                  ref={barFilterRefs[f.key]}
                  type="button"
                  onClick={() => setOpenBarFilter((prev) => (prev === f.key ? null : f.key))}
                  className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap ${
                    isActive
                      ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                      : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                  }`}
                >
                  <span>{formatBarPillLabel(f.label, f.shortLabel, f.selected)}</span>
                  <ChevronDown className="w-3 h-3 opacity-70" />
                </button>

                {openBarFilter === f.key && (
                  <ExcelFilterPopover
                    options={f.options}
                    selectedValues={f.selected}
                    emptyMeansAll
                    onApply={(nextVals, isAll) => {
                      f.onApply(nextVals, isAll);
                      setOpenBarFilter(null);
                    }}
                    onCancel={() => setOpenBarFilter(null)}
                    searchPlaceholder={`Cari ${f.label}...`}
                    ignoreOutsideRef={barFilterRefs[f.key]}
                    widthClass={f.key === 'item' ? 'w-80' : 'w-72'}
                  />
                )}
              </div>
            );
          })}

          {activeFilterCount > 0 && (
            <button
              type="button"
              onClick={handleResetFilters}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
            >
              <RotateCcw className="w-3 h-3" />
              Reset Filter ({activeFilterCount})
            </button>
          )}
        </div>

        {/* Detail Table — Expandable/Collapsible Col 1 (Dept -> Subdept -> Cat -> Subcat -> Item Code/Name) */}
        <div
          ref={tableContainerRef}
          className="overflow-auto min-h-[340px] max-h-[64vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800"
        >
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              {/* Row 1 */}
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th
                  rowSpan={2}
                  className="sticky top-0 left-0 z-30 min-w-[330px] max-w-[380px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.16)]"
                >
                  Dept › Subdept › Cat › Subcat › Item
                </th>
                {renderSortableFilterHeader({
                  col: 'tagProduct',
                  label: 'Tag',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'productRole',
                  label: 'Product Role',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'stok',
                  label: 'Stok',
                  rowSpan: 2,
                  align: 'right',
                })}

                <th
                  colSpan={9}
                  className="sticky top-0 z-20 h-[32px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Harga
                </th>
                <th
                  colSpan={6}
                  className="sticky top-0 z-20 h-[32px] bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Harga per Range
                </th>
                <th
                  colSpan={4}
                  className="sticky top-0 z-20 h-[32px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Target
                </th>
              </tr>

              {/* Row 2: Sub-headers for Harga, Harga per Range, Target */}
              <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
                {/* Harga */}
                {renderSortableFilterHeader({ col: 'hpp', label: 'HPP', align: 'right' })}
                {renderSortableFilterHeader({
                  col: 'actualHargaJual',
                  label: 'H.Jual Act',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualGmPct',
                  label: 'GM%',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recHargaJual',
                  label: 'HJ.Suggest',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recGmPct',
                  label: 'GM% Suggest',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recDiskonRp',
                  label: 'Diskon Rp',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recDiskonPct',
                  label: 'Diskon %',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recFixed',
                  label: 'Harga Fix',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualHGrs',
                  label: 'H.Jual Grs',
                  align: 'right',
                })}

                {/* Harga per Range (6 ranges) */}
                {WHOLESALE_TIERS.map((tier) =>
                  renderSortableFilterHeader({
                    col: `tier_${tier.key}` as DetailColKey,
                    label: tier.label,
                    align: 'right',
                  })
                )}

                {/* Target */}
                {renderSortableFilterHeader({
                  col: 'targetQty',
                  label: 'QTY',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'targetNs',
                  label: 'NS DPP',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'targetGpTotal',
                  label: 'GP',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'targetGmPct',
                  label: 'GM%',
                  align: 'right',
                })}
              </tr>
            </thead>
            <tbody>
              {pagedTreeRows.map((node) => {
                if (node.kind === 'group') {
                  const badge = DETAIL_TREE_BADGES[node.level];
                  const rowBg =
                    node.depth === 0
                      ? 'bg-[#FAF5E4]/85 dark:bg-slate-800/80 font-bold'
                      : node.depth === 1
                        ? 'bg-[#FDF9EC]/85 dark:bg-slate-800/50 font-semibold'
                        : node.depth === 2
                          ? 'bg-white dark:bg-slate-900/95 font-medium'
                          : 'bg-white dark:bg-slate-900';
                  const stickyBg =
                    node.depth === 0
                      ? 'bg-[#FAF5E4] dark:bg-slate-800'
                      : node.depth === 1
                        ? 'bg-[#FDF9EC] dark:bg-slate-800/90'
                        : 'bg-white dark:bg-slate-900';

                  return (
                    <tr
                      key={node.nodeKey}
                      className={`${rowBg} hover:bg-[#FDF9EC] dark:hover:bg-slate-800/70`}
                    >
                      <td
                        className={`sticky left-0 z-10 min-w-[330px] max-w-[380px] ${stickyBg} border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.1)]`}
                      >
                        <div
                          className="flex items-center gap-1.5"
                          style={{ paddingLeft: `${node.depth * 16}px` }}
                        >
                          <button
                            type="button"
                            onClick={() => handleToggleTreeNode(node.nodeKey)}
                            className="p-0.5 rounded hover:bg-[#DDD5B8]/70 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 shrink-0"
                          >
                            {node.isExpanded ? (
                              <ChevronDown className="w-3.5 h-3.5" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5" />
                            )}
                          </button>
                          <span
                            className={`inline-flex items-center px-1.5 py-0 rounded border text-[9px] font-bold shrink-0 ${badge.cls}`}
                          >
                            {badge.label}
                          </span>
                          <button
                            type="button"
                            onClick={() => handleToggleTreeNode(node.nodeKey)}
                            className="text-left text-[#5C4E0E] dark:text-white truncate hover:underline"
                            title={node.label}
                          >
                            {node.label}
                          </button>
                          <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                            ({node.skuCount.toLocaleString('id-ID')} SKU)
                          </span>
                        </div>
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                        {node.totalStok.toLocaleString('id-ID')}
                      </td>

                      {/* Harga summary cells (GM% & GM% Suggest weighted; unit prices '-') */}
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                        {formatPercent(node.actGmPct, false, 1)}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-emerald-700 dark:text-emerald-400">
                        {formatPercent(node.recGmPct, false, 1)}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500">
                        -
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500 bg-[#FAF5E4]/25 dark:bg-slate-800/20">
                        -
                      </td>

                      {/* 6 Range cells '-' on group */}
                      {WHOLESALE_TIERS.map((tierDef) => (
                        <td
                          key={tierDef.key}
                          className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right text-slate-400 dark:text-slate-500"
                        >
                          -
                        </td>
                      ))}

                      {/* Target summary cells */}
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-white">
                        {node.targetQty.toLocaleString('id-ID')}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-white">
                        {formatIDR(node.targetDppTotal)}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-white">
                        {formatIDR(node.targetGpTotal)}
                      </td>
                      <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-amber-300">
                        {formatPercent(node.targetGmPct, false, 1)}
                      </td>
                    </tr>
                  );
                }

                // Leaf ITEM row
                const { row, derived, wholesale } = node.entry;
                const updateRecPrice = (nextVal: number) => {
                  updateData((prev) => ({
                    ...prev,
                    rows: prev.rows.map((r) =>
                      r.itemCode === row.itemCode
                        ? {
                            ...r,
                            recHargaJual: nextVal,
                            recPriceManualOverride: true,
                          }
                        : r
                    ),
                  }));
                };

                const targetSourceTooltip =
                  row.targetQtySource === 'target-planning'
                    ? `Sumber: Master Target Simulation > Store (${formatPeriodLabel(periodKey)})`
                    : `Sumber: History Sales LM (${lmPeriodLabel}) — belum ada di Master Target Store`;

                return (
                  <tr
                    key={node.nodeKey}
                    className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60"
                  >
                    <td className="sticky left-0 z-10 min-w-[330px] max-w-[380px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                      <div
                        className="flex items-center gap-1.5 min-w-0"
                        style={{ paddingLeft: `${node.depth * 16}px` }}
                      >
                        <span
                          className={`inline-flex items-center px-1.5 py-0 rounded border text-[9px] font-bold shrink-0 ${DETAIL_TREE_BADGES.item.cls}`}
                        >
                          ITEM
                        </span>
                        <span className="font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                          {row.itemCode}
                        </span>
                        <span
                          className="font-medium text-[#5C4E0E] dark:text-white truncate"
                          title={`${row.itemCode} — ${row.itemName}`}
                        >
                          {row.itemName}
                        </span>
                      </div>
                    </td>

                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      <span className="inline-block px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-semibold text-[10px]">
                        {row.tagProduct}
                      </span>
                    </td>

                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap font-medium text-[#5C4E0E] dark:text-slate-200">
                      {row.productRole}
                    </td>

                    <td
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200"
                      title={
                        latestStockInfo.latestDateISO
                          ? `Master Stok tgl terakhir: ${latestStockInfo.latestDateISO}`
                          : 'Master Stok'
                      }
                    >
                      {Math.round(row.stok ?? 0).toLocaleString('id-ID')}
                    </td>

                    {/* HARGA */}
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                      {formatIDR(row.hpp)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                      {formatIDR(row.actualHargaJual)}
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                        derived.actualGmPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : derived.actualGmPct >= derived.targetGmPct - 0.05
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : 'text-[#5C4E0E] dark:text-slate-200'
                      }`}
                    >
                      {formatPercent(derived.actualGmPct, false, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1.5 py-1 text-right font-mono-num">
                      <FormattedPriceInput
                        value={derived.effectiveRecHargaJual}
                        onChangeValue={updateRecPrice}
                        isManualOverride={row.recPriceManualOverride}
                      />
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap ${
                        derived.recGmPct < derived.targetGmPct - 0.05
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-700 dark:text-emerald-400'
                      }`}
                    >
                      {formatPercent(derived.recGmPct, false, 1)}
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
                        row.recDiskonRp > 0
                          ? 'font-semibold text-amber-700 dark:text-amber-300'
                          : 'text-[#7A6A22] dark:text-slate-400'
                      }`}
                      title={
                        row.recDiskonRp > 0
                          ? 'Diskon otomatis dari Marketing > Simulasi Promo (Posted)'
                          : 'Belum ada diskon promo diposting'
                      }
                    >
                      {formatIDR(row.recDiskonRp)}
                    </td>
                    <td
                      className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
                        derived.recDiskonPct > 0
                          ? 'font-semibold text-amber-700 dark:text-amber-300'
                          : 'text-[#7A6A22] dark:text-slate-400'
                      }`}
                    >
                      {formatPercent(derived.recDiskonPct, false, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap text-[#5C4E0E] dark:text-white">
                      {formatIDR(derived.recFixed)}
                    </td>
                    <td
                      title={
                        wholesale.masterWholesalePrice > 0
                          ? `Master H.Jual Grosir: ${formatIDR(wholesale.masterWholesalePrice)} · GM% Grs: ${formatPercent(wholesale.masterWholesaleGmPct, false, 1)}`
                          : wholesale.missingMasterWholesaleForRule
                            ? 'Skema Di Atas H.Grs aktif, namun Master H.Jual Grosir belum diisi'
                            : 'Master H.Jual Grosir (Master Data > Pricing)'
                      }
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/35 dark:bg-slate-800/30"
                    >
                      {wholesale.masterWholesalePrice > 0 ? (
                        <div className="flex flex-col items-end">
                          <span className="font-bold text-[#5C4E0E] dark:text-amber-300">
                            {formatIDR(wholesale.masterWholesalePrice)}
                          </span>
                          <span className="text-[9px] leading-tight text-[#7A6A22] dark:text-slate-400">
                            GM {wholesale.masterWholesaleGmPct.toFixed(1)}%
                          </span>
                        </div>
                      ) : wholesale.missingMasterWholesaleForRule ? (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-amber-50 dark:bg-amber-950/60 border border-amber-300 dark:border-amber-700 text-[9px] font-bold text-amber-800 dark:text-amber-300">
                          <AlertTriangle className="w-2.5 h-2.5" />
                          No H.Grs
                        </span>
                      ) : (
                        <span className="text-slate-300 dark:text-slate-600 font-normal">-</span>
                      )}
                    </td>

                    {/* HARGA PER RANGE (6 Tiers — Pembulatan Rp 500 terdekat) */}
                    {WHOLESALE_TIERS.map((tierDef) => {
                      const t = wholesale.tiers[tierDef.key];
                      const isThinMargin = row.hpp > 0 && t.gmPct < 10;
                      const isFromGrs = t.source === 'markup_from_wholesale';
                      return (
                        <td
                          key={tierDef.key}
                          title={
                            isFromGrs
                              ? `Range ${t.label}: H.Jual Grs (${formatIDR(wholesale.masterWholesalePrice)}) + ${t.wholesaleMarkupPct}% = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                              : `Range ${t.label}: Diskon ${t.discountPct}% dari Harga Fix (${formatIDR(wholesale.sellPrice)}) = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                          }
                          className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
                            isFromGrs
                              ? 'bg-emerald-50/45 dark:bg-emerald-950/20'
                              : t.discountPct > 0
                                ? 'bg-indigo-50/30 dark:bg-indigo-950/15'
                                : ''
                          }`}
                        >
                          <div className="font-semibold text-[#5C4E0E] dark:text-slate-100">
                            {formatIDR(t.price)}
                          </div>
                          <div
                            className={`text-[9px] leading-tight ${
                              isThinMargin
                                ? 'text-rose-600 dark:text-rose-400 font-semibold'
                                : isFromGrs
                                  ? 'text-emerald-700 dark:text-emerald-400 font-semibold'
                                  : t.discountPct > 0
                                    ? 'text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                                    : 'text-[#7A6A22]/75 dark:text-slate-400'
                            }`}
                          >
                            {isFromGrs
                              ? `+${t.wholesaleMarkupPct}% Grs · GM ${t.gmPct.toFixed(1)}%`
                              : `-${t.discountPct}% · GM ${t.gmPct.toFixed(1)}%`}
                          </div>
                        </td>
                      );
                    })}

                    {/* TARGET (QTY, NS DPP, GP, GM%) */}
                    <td
                      title={`${targetSourceTooltip} · Qty Awal: ${Math.round(row.targetQty).toLocaleString('id-ID')} → Qty Rekomendasi: ${derived.recTargetQty.toLocaleString('id-ID')} unit`}
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap"
                    >
                      <span className="inline-flex items-center gap-1 font-semibold">
                        {row.isPromoLocked && (
                          <Lock className="w-3 h-3 text-amber-600 dark:text-amber-400" />
                        )}
                        {derived.recTargetQty.toLocaleString('id-ID')}
                      </span>
                    </td>
                    <td
                      title={targetSourceTooltip}
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap"
                    >
                      {formatIDR(derived.targetDppTotal)}
                    </td>
                    <td
                      title={targetSourceTooltip}
                      className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap"
                    >
                      {formatIDR(derived.targetGpTotal)}
                    </td>
                    <td
                      title={`Sumber Target GM%: ${derived.sumberTarget}`}
                      className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap"
                    >
                      {formatPercent(derived.targetGmPct, false, 1)}
                    </td>
                  </tr>
                );
              })}
              {pagedTreeRows.length === 0 && (
                <tr>
                  <td
                    colSpan={23}
                    className="px-4 py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                  >
                    Tidak ada item yang sesuai dengan filter aktif.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>

        <ModuleTablePagination
          currentPage={page}
          totalItems={detailTreeRows.length}
          pageSize={pageSize}
          pageSizeOptions={[50, 100, 250, 500]}
          onPageChange={setPage}
          onPageSizeChange={(sz) => {
            setPageSize(sz);
            setPage(1);
          }}
          unitLabel="baris hierarki"
        />
      </div>

      {/* Modal: Master Target GM% */}
      {showTargetGmModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-2xl p-5 space-y-4 shadow-xl max-h-[88vh] overflow-y-auto">
            <div className="flex items-center justify-between">
              <div>
                <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  Master Target GM% per Product Role &amp; Hierarki
                </h3>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Prioritas: Aturan Khusus Dimensi Tambahan (Item Code / Item Name → Subcategory →
                  Category → Sub Dept. → Department → Tag Product) mengabaikan Target GM% per
                  Product Role.
                </p>
              </div>
              <button type="button" onClick={() => setShowTargetGmModal(false)}>
                <X className="w-4 h-4 text-[#7A6A22] dark:text-slate-400" />
              </button>
            </div>

            {/* Dedicated Target GM% per Product Role section */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 overflow-hidden">
              <div className="px-3.5 py-2 bg-[#DDD5B8] dark:bg-slate-800 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-0.5">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Target GM% per Product Role (Master Tag Product)
                </span>
                <span className="text-[10px] font-medium text-[#7A6A22] dark:text-slate-300">
                  Hanya untuk item yang tidak terdaftar di Aturan Khusus Dimensi Tambahan
                </span>
              </div>
              <div className="p-3 bg-[#FDF9EC]/60 dark:bg-slate-900 grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {ALL_ROLE_GROUPS.map((role) => (
                  <div
                    key={role}
                    className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg bg-white dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700"
                  >
                    <span className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-100">
                      {role}
                    </span>
                    <div className="flex items-center gap-1">
                      <input
                        type="number"
                        step={0.5}
                        min={1}
                        max={90}
                        value={draftRoleTargets[role] ?? draftTargetTotal}
                        onChange={(e) =>
                          setDraftRoleTargets((prev) => ({
                            ...prev,
                            [role]: Number(e.target.value),
                          }))
                        }
                        className="w-16 px-2 py-1 rounded border border-[#E8E2CC] dark:border-slate-600 bg-[#FDF9EC] dark:bg-slate-900 text-right font-mono-num font-bold text-xs text-[#5C4E0E] dark:text-white"
                      />
                      <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-300">
                        %
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* Fallback default */}
            <div className="p-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-between gap-3">
              <div>
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Target GM% Total (Fallback Default)
                </div>
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Digunakan bila produk tidak memiliki aturan dimensi khusus maupun target Product
                  Role.
                </div>
              </div>
              <div className="flex items-center gap-1.5">
                <input
                  type="number"
                  step={0.5}
                  value={draftTargetTotal}
                  onChange={(e) => setDraftTargetTotal(Number(e.target.value))}
                  className="w-20 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-600 bg-white dark:bg-slate-900 text-right font-mono-num font-bold text-xs"
                />
                <span className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">%</span>
              </div>
            </div>

            {/* Optional Custom Hierarchy Override Rules */}
            <div className="space-y-2">
              <div>
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Aturan Khusus Dimensi Tambahan (Prioritas Utama)
                </div>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Item yang terdaftar di tabel ini otomatis mengikuti Target GM% di sini dan
                  mengabaikan Target GM% per Product Role.
                </p>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2 items-end text-xs">
                <div className="sm:col-span-4">
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Level Dimensi
                  </label>
                  <select
                    value={newRuleLevel}
                    onChange={(e) => {
                      setNewRuleLevel(e.target.value as TargetGmRuleLevel);
                      setNewRuleValue('');
                      setItemPickerOpen(false);
                    }}
                    className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                  >
                    {RULE_LEVEL_OPTIONS.filter((o) => o.value !== 'productRole').map((opt) => (
                      <option key={opt.value} value={opt.value}>
                        {opt.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="sm:col-span-5 relative" ref={itemPickerRef}>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    {newRuleLevel === 'itemCode' ? 'Item Code / Item Name' : 'Nilai Dimensi'}
                  </label>
                  {newRuleLevel === 'itemCode' ? (
                    <>
                      <input
                        type="text"
                        value={newRuleValue}
                        onFocus={() => setItemPickerOpen(true)}
                        onChange={(e) => {
                          setNewRuleValue(e.target.value);
                          setItemPickerOpen(true);
                        }}
                        placeholder="Cari Item Code atau Item Name..."
                        className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                      />
                      {itemPickerOpen && (
                        <div className="absolute left-0 right-0 top-full mt-1 z-50 max-h-56 overflow-y-auto rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 shadow-xl divide-y divide-slate-100 dark:divide-slate-800">
                          {filteredItemRuleOptions.length > 0 ? (
                            filteredItemRuleOptions.map((opt) => (
                              <button
                                key={opt.itemCode}
                                type="button"
                                onClick={() => {
                                  setNewRuleValue(`${opt.itemCode} — ${opt.itemName}`);
                                  setItemPickerOpen(false);
                                }}
                                className="w-full px-2.5 py-1.5 text-left hover:bg-[#FAF5E4] dark:hover:bg-slate-800 flex items-center gap-2 transition-colors"
                              >
                                <span className="font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                                  {opt.itemCode}
                                </span>
                                <span className="text-slate-400 shrink-0">—</span>
                                <span className="truncate text-slate-700 dark:text-slate-200">
                                  {opt.itemName}
                                </span>
                              </button>
                            ))
                          ) : (
                            <div className="px-3 py-2 text-[11px] text-slate-400">
                              Item tidak ditemukan
                            </div>
                          )}
                        </div>
                      )}
                    </>
                  ) : (
                    <>
                      <input
                        type="text"
                        list="simulasi-harga-rule-suggestions"
                        value={newRuleValue}
                        onChange={(e) => setNewRuleValue(e.target.value)}
                        placeholder="Pilih / ketik nilai dimensi..."
                        className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                      />
                      <datalist id="simulasi-harga-rule-suggestions">
                        {ruleValueSuggestions.map((s) => (
                          <option key={s} value={s} />
                        ))}
                      </datalist>
                    </>
                  )}
                </div>
                <div className="sm:col-span-2">
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    GM%
                  </label>
                  <input
                    type="number"
                    step={0.5}
                    value={newRuleGmPct}
                    onChange={(e) => setNewRuleGmPct(Number(e.target.value))}
                    className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-right font-mono-num"
                  />
                </div>
                <div className="sm:col-span-1">
                  <button
                    type="button"
                    onClick={() => {
                      const rawTrimmed = newRuleValue.trim();
                      if (!rawTrimmed) return;
                      const canonicalVal =
                        newRuleLevel === 'itemCode'
                          ? extractRuleItemCode(rawTrimmed)
                          : rawTrimmed;
                      if (!canonicalVal) return;
                      const normVal = canonicalVal.replace(/\s+/g, ' ').toLowerCase();
                      setDraftExtraRules((prev) => {
                        const existingIdx = prev.findIndex((r) => {
                          if (r.level !== newRuleLevel) return false;
                          const existingCanon =
                            r.level === 'itemCode' ? extractRuleItemCode(r.value) : r.value;
                          return existingCanon.trim().replace(/\s+/g, ' ').toLowerCase() === normVal;
                        });
                        if (existingIdx >= 0) {
                          return prev.map((r, i) =>
                            i === existingIdx
                              ? { ...r, value: canonicalVal, targetGmPct: newRuleGmPct }
                              : r
                          );
                        }
                        return [
                          ...prev,
                          {
                            id: `tgm-${Date.now()}`,
                            level: newRuleLevel,
                            value: canonicalVal,
                            targetGmPct: newRuleGmPct,
                          },
                        ];
                      });
                      setNewRuleValue('');
                      setItemPickerOpen(false);
                    }}
                    className="w-full py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white font-bold flex items-center justify-center"
                  >
                    <Plus className="w-4 h-4" />
                  </button>
                </div>
              </div>

              <div className="overflow-hidden rounded-xl border border-[#E8E2CC] dark:border-slate-800">
                <table className="w-full text-xs">
                  <thead className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-left">Level Prioritas</th>
                      <th className="px-3 py-2 text-left">Nilai</th>
                      <th className="px-3 py-2 text-right">Target GM%</th>
                      <th className="px-3 py-2 text-center">Hapus</th>
                    </tr>
                  </thead>
                  <tbody>
                    {draftExtraRules.map((rule) => {
                      const disp = resolveRuleDisplayValue(rule);
                      return (
                      <tr
                        key={rule.id}
                        className="border-t border-[#E8E2CC] dark:border-slate-800"
                      >
                        <td className="px-3 py-2 whitespace-nowrap">
                          {RULE_LEVEL_OPTIONS.find((o) => o.value === rule.level)?.label}
                        </td>
                        <td className="px-3 py-2">
                          <span className={rule.level === 'itemCode' ? 'font-mono-num font-bold' : 'font-semibold'}>
                            {disp.primary}
                          </span>
                          {disp.secondary && (
                            <span className="text-[#7A6A22] dark:text-slate-300">
                              {' '}— {disp.secondary}
                            </span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num whitespace-nowrap">
                          <input
                            type="number"
                            step={0.5}
                            value={rule.targetGmPct}
                            onChange={(e) =>
                              setDraftExtraRules((prev) =>
                                prev.map((r) =>
                                  r.id === rule.id
                                    ? { ...r, targetGmPct: Number(e.target.value) }
                                    : r
                                )
                              )
                            }
                            className="w-16 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1.5 py-0.5"
                          />
                          %
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setDraftExtraRules((prev) => prev.filter((r) => r.id !== rule.id))
                            }
                            className="p-1 text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 rounded"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                      );
                    })}
                    {draftExtraRules.length === 0 && (
                      <tr>
                        <td
                          colSpan={4}
                          className="px-3 py-3 text-center text-[#7A6A22] dark:text-slate-400"
                        >
                          Belum ada aturan khusus dimensi tambahan. Semua item mengikuti Target GM%
                          per Product Role di atas.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowTargetGmModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-medium"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleSaveTargetGmModal}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold"
              >
                <Zap className="w-3.5 h-3.5" />
                Simpan &amp; Generate Harga Jual
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal: Pengaturan Potongan Harga Grosir (Shared dengan Target Simulation & Product View) */}
      <WholesaleSchemeModal
        isOpen={showWholesaleModal}
        initialTab="above_wholesale"
        config={wholesaleConfig}
        items={wholesaleModalItems}
        masterWholesaleLookup={masterWholesaleLookup}
        onClose={() => setShowWholesaleModal(false)}
        onSaved={(saved) => setWholesaleConfig(saved)}
        pushToast={pushToast}
      />
    </div>
  );
};
