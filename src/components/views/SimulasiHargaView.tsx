import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  CheckCircle2,
  Download,
  Filter,
  Lock,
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
  MONTHS_ID,
  SavedPeriodIndexEntry,
  SimulasiHargaPeriodData,
  SimulasiHargaRow,
  SimulasiHargaRowDerived,
  TargetGmRule,
  TargetGmRuleLevel,
  buildDefaultRoleGmRules,
  buildDefaultSimulasiHargaData,
  combineSameAndNewStoreItems,
  computeSimulasiHargaRowDerived,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
  getPostedPromoItemsMap,
  listSavedHargaPeriods,
  loadHargaPeriodData,
  loadTargetPeriodData,
  parseExcelObjects,
  parseFlexibleNumber,
  resolveMasterHargaForPeriod,
  saveHargaPeriodData,
} from '../../utils/promoMerchEngine';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
} from '../../utils/gmMetrics';
import { deduplicateTransactions } from '../../utils/salesDedup';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';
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

const ALL_ROLE_GROUPS: string[] = [...ROLE_CATEGORY_GROUPS, 'LAINNYA'];

const RULE_LEVEL_OPTIONS: Array<{ value: TargetGmRuleLevel; label: string }> = [
  { value: 'itemCode', label: '1. Item Code' },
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
  | 'hpp'
  | 'actualHargaJual'
  | 'actualDiskonRp'
  | 'actualDiskonPct'
  | 'actualFixed'
  | 'actualGmPct'
  | 'recHargaJual'
  | 'recDiskonRp'
  | 'recDiskonPct'
  | 'recFixed'
  | 'recDppUnit'
  | 'recGmPct'
  | 'targetGmPct'
  | 'sumberTarget'
  | 'targetQty'
  | 'targetNs'
  | 'targetGpTotal'
  | 'statusAktual';

const NUMERIC_COLS = new Set<DetailColKey>([
  'hpp',
  'actualHargaJual',
  'actualDiskonRp',
  'actualDiskonPct',
  'actualFixed',
  'actualGmPct',
  'recHargaJual',
  'recDiskonRp',
  'recDiskonPct',
  'recFixed',
  'recDppUnit',
  'recGmPct',
  'targetGmPct',
  'targetQty',
  'targetNs',
  'targetGpTotal',
]);

const RIGHT_ALIGNED_POPOVER_COLS = new Set<DetailColKey>([
  'recFixed',
  'recDppUnit',
  'recGmPct',
  'targetGmPct',
  'sumberTarget',
  'targetQty',
  'targetNs',
  'targetGpTotal',
  'statusAktual',
]);

interface ComputedHargaEntry {
  row: SimulasiHargaRow;
  derived: SimulasiHargaRowDerived;
}

function formatIntegerDots(val: number): string {
  const rounded = Math.max(0, Math.round(Number(val) || 0));
  return rounded.toLocaleString('id-ID', { maximumFractionDigits: 0 });
}

function getColumnRawValue(entry: ComputedHargaEntry, col: DetailColKey): string | number {
  const { row, derived } = entry;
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
    case 'hpp':
      return Math.round(row.hpp);
    case 'actualHargaJual':
      return Math.round(row.actualHargaJual);
    case 'actualDiskonRp':
      return Math.round(row.actualDiskonRp);
    case 'actualDiskonPct':
      return Number(derived.actualDiskonPct.toFixed(1));
    case 'actualFixed':
      return Math.round(derived.actualFixed);
    case 'actualGmPct':
      return Number(derived.actualGmPct.toFixed(1));
    case 'recHargaJual':
      return Math.round(derived.effectiveRecHargaJual);
    case 'recDiskonRp':
      return Math.round(row.recDiskonRp);
    case 'recDiskonPct':
      return Number(derived.recDiskonPct.toFixed(1));
    case 'recFixed':
      return Math.round(derived.recFixed);
    case 'recDppUnit':
      return Math.round(derived.recDppUnit);
    case 'recGmPct':
      return Number(derived.recGmPct.toFixed(1));
    case 'targetGmPct':
      return Number(derived.targetGmPct.toFixed(1));
    case 'sumberTarget':
      return derived.sumberTarget;
    case 'targetQty':
      return Math.round(row.targetQty);
    case 'targetNs':
      return Math.round(derived.targetNs);
    case 'targetGpTotal':
      return Math.round(derived.targetGpTotal);
    case 'statusAktual':
      return derived.statusAktual;
  }
}

function getColumnFilterLabel(entry: ComputedHargaEntry, col: DetailColKey): string {
  const raw = getColumnRawValue(entry, col);
  if (typeof raw === 'string') return raw || '-';
  switch (col) {
    case 'hpp':
    case 'actualHargaJual':
    case 'actualDiskonRp':
    case 'actualFixed':
    case 'recHargaJual':
    case 'recDiskonRp':
    case 'recFixed':
    case 'recDppUnit':
    case 'targetNs':
    case 'targetGpTotal':
      return formatIDR(raw);
    case 'actualDiskonPct':
    case 'actualGmPct':
    case 'recDiskonPct':
    case 'recGmPct':
    case 'targetGmPct':
      return formatPercent(raw, false, 1);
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
  const { products, transactions, currentUser, pushToast } = useRetailStore();
  const canImport = currentUser?.permissions.canImport ?? true;
  const canExport = currentUser?.permissions.canExport ?? true;

  const [selectedMonth, setSelectedMonth] = useState<number>(11);
  const [selectedYear, setSelectedYear] = useState<number>(2026);
  const periodKey = formatPeriodKey(selectedYear, selectedMonth);

  const [savedPeriods, setSavedPeriods] = useState<SavedPeriodIndexEntry[]>(() =>
    listSavedHargaPeriods()
  );
  const [data, setData] = useState<SimulasiHargaPeriodData>(() =>
    buildDefaultSimulasiHargaData(periodKey, products, transactions)
  );
  const [isDirty, setIsDirty] = useState(false);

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

  // Live Posted Promo (Marketing > Simulasi Promo) & Target Planning Sync
  const [postedPromoMap, setPostedPromoMap] = useState<
    Map<string, { qty: number; fixPrice: number; programName: string; promoDiscountRp: number }>
  >(new Map());
  const [targetQtyMap, setTargetQtyMap] = useState<Map<string, number>>(new Map());

  // Filters, Sorting & Pagination
  const [searchQuery, setSearchQuery] = useState('');
  const [multiFilters, setMultiFilters] = useState<Partial<Record<DetailColKey, Set<string>>>>({});
  const [openFilterCol, setOpenFilterCol] = useState<DetailColKey | null>(null);
  const [filterSearch, setFilterSearch] = useState('');
  const [sortCol, setSortCol] = useState<DetailColKey | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const tableContainerRef = useRef<HTMLDivElement | null>(null);

  // Master Target GM% Modal
  const [showTargetGmModal, setShowTargetGmModal] = useState(false);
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
    async (targetKey: string) => {
      const [saved, promoMap, targetPeriod] = await Promise.all([
        loadHargaPeriodData(targetKey),
        getPostedPromoItemsMap(targetKey, products),
        loadTargetPeriodData(targetKey),
      ]);

      setPostedPromoMap(promoMap);

      const nextTargetQty = new Map<string, number>();
      if (targetPeriod) {
        const allItems = combineSameAndNewStoreItems(
          targetPeriod.sameStore.items,
          targetPeriod.newStore.items
        );
        allItems.forEach((it) => {
          const k = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
          if (k) nextTargetQty.set(k, it.targetQty);
        });
      }
      setTargetQtyMap(nextTargetQty);

      if (saved) {
        setData({
          ...saved,
          rules: normalizeRulesWithMasterRoles(saved.rules),
          promoSyncCount: promoMap.size > 0 ? promoMap.size : saved.promoSyncCount,
          targetPlanningSyncCount:
            nextTargetQty.size > 0 ? nextTargetQty.size : saved.targetPlanningSyncCount,
        });
      } else {
        const built = buildDefaultSimulasiHargaData(targetKey, products, transactions);
        setData({
          ...built,
          promoSyncCount: promoMap.size,
          targetPlanningSyncCount: nextTargetQty.size,
        });
      }
      setSavedPeriods(listSavedHargaPeriods());
      setIsDirty(false);
    },
    [products, transactions]
  );

  useEffect(() => {
    void reloadPeriod(periodKey);
    setPage(1);
  }, [periodKey, reloadPeriod]);

  useEffect(() => {
    const handler = () => {
      void reloadPeriod(periodKey);
    };
    window.addEventListener('mdmkt:cross-module-sync', handler);
    return () => window.removeEventListener('mdmkt:cross-module-sync', handler);
  }, [periodKey, reloadPeriod]);

  const updateData = useCallback(
    (updater: (prev: SimulasiHargaPeriodData) => SimulasiHargaPeriodData) => {
      setData((prev) => updater(prev));
      setIsDirty(true);
    },
    []
  );

  // Lookup map for Master Products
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

  // Average per-unit Actual Diskon Rp from Master Sales (selected period first, fallback latest sales)
  const salesDiscountByCode = useMemo(() => {
    const periodAgg = new Map<string, { disc: number; qty: number }>();
    const allAgg = new Map<string, { disc: number; qty: number }>();
    const deduped = deduplicateTransactions(transactions);
    for (let i = 0; i < deduped.length; i++) {
      const tx = deduped[i];
      if (tx.status === 'Retur') continue;
      const isPeriod = tx.dateISO.startsWith(periodKey);
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const key = normalizeItemCodeExact(it.itemCode);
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
      }
    }
    const result = new Map<string, number>();
    allAgg.forEach((stat, key) => {
      const per = periodAgg.get(key);
      const chosen = per && per.qty > 0 ? per : stat;
      if (chosen.qty > 0) {
        result.set(key, Math.round(chosen.disc / chosen.qty));
      }
    });
    return result;
  }, [transactions, periodKey]);

  // Enrich rows live with:
  // 1) Tag Product & Product Role strictly from Master > Tag Product > Master Tag Product (identical to Simulasi Target > Detail Alokasi Item)
  // 2) Actual HPP, Actual Harga Jual, Actual Diskon Rp strictly from Master Harga & Master Sales (read-only)
  // 3) Rekomendasi Diskon Rp strictly from Posted Marketing > Simulasi Promo
  // 4) Target Qty synced from Posted Promo / Target Planning
  const liveRows = useMemo<SimulasiHargaRow[]>(() => {
    return data.rows.map((row) => {
      const codeKey = normalizeItemCodeExact(row.itemCode) || row.itemCode.trim().toLowerCase();
      const looseKey = normalizeItemCodeLoose(row.itemCode);
      const prod = productByCodeMap.get(codeKey) ?? (looseKey ? productByCodeMap.get(looseKey) : undefined);

      // Exact same formula as Simulasi Target > Detail Alokasi Item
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

      const masterHarga = resolveMasterHargaForPeriod(prod, periodKey);
      const hpp = masterHarga.hpp > 0 ? masterHarga.hpp : row.hpp;
      const actualHargaJual =
        masterHarga.sellPrice > 0 ? masterHarga.sellPrice : row.actualHargaJual;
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

      const tpQty = targetQtyMap.get(codeKey);
      const targetQty = promo
        ? promo.qty
        : tpQty !== undefined
          ? tpQty
          : row.targetQty;
      const isPromoLocked = Boolean(promo);
      const targetQtySource: SimulasiHargaRow['targetQtySource'] = promo
        ? 'promo'
        : tpQty !== undefined
          ? 'target-planning'
          : row.targetQtySource;

      return {
        ...row,
        itemName: prod?.name || row.itemName,
        dept: prod?.dept || row.dept,
        subdept: prod?.subdept || row.subdept,
        category: prod?.category || row.category,
        subcategory: prod?.subcategory || row.subcategory,
        tagProduct,
        productRole,
        hpp,
        actualHargaJual,
        actualDiskonRp,
        actualPromoRp: 0,
        recDiskonRp,
        recPromoRp: 0,
        targetQty,
        targetQtySource,
        isPromoLocked,
      };
    });
  }, [
    data.rows,
    productByCodeMap,
    masterTagIndex,
    liveTagRules,
    periodKey,
    salesDiscountByCode,
    postedPromoMap,
    targetQtyMap,
  ]);

  // Derived rows across full dataset
  const computedRows = useMemo<ComputedHargaEntry[]>(() => {
    return liveRows.map((row) => ({
      row,
      derived: computeSimulasiHargaRowDerived(row, data.targetGmTotalPct, data.rules),
    }));
  }, [liveRows, data.targetGmTotalPct, data.rules]);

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

  // Apply search + all column multi-select filters + column sorting
  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const activeFilterEntries = (
      Object.entries(multiFilters) as Array<[DetailColKey, Set<string> | undefined]>
    ).filter(([, set]) => set && set.size > 0);

    const list = computedRows.filter((entry) => {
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
  }, [computedRows, searchQuery, multiFilters, sortCol, sortDir]);

  const pagedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, page, pageSize]);

  // KPI Summaries (reflecting filteredRows dynamically)
  const kpiTotals = useMemo(() => {
    let actNs = 0;
    let actDpp = 0;
    let actGp = 0;
    let recNs = 0;
    let recDpp = 0;
    let recGp = 0;
    let totalQty = 0;

    for (let i = 0; i < filteredRows.length; i++) {
      const { row, derived } = filteredRows[i];
      actNs += derived.actualNs;
      actDpp += derived.actualDppTotal;
      actGp += derived.actualGpTotal;
      recNs += derived.targetNs;
      recDpp += derived.targetDppTotal;
      recGp += derived.targetGpTotal;
      totalQty += row.targetQty;
    }

    const actGmPct = computeWeightedGmPct(actGp, actDpp);
    const recGmPct = computeWeightedGmPct(recGp, recDpp);
    return {
      itemCount: filteredRows.length,
      totalQty,
      actNs,
      actDpp,
      actGp,
      actGmPct,
      recNs,
      recDpp,
      recGp,
      recGmPct,
      deltaNs: recNs - actNs,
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
        actNs: number;
        actDpp: number;
        actHbeli: number;
        actGp: number;
        recNs: number;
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
        actNs: 0,
        actDpp: 0,
        actHbeli: 0,
        actGp: 0,
        recNs: 0,
        recDpp: 0,
        recHbeli: 0,
        recGp: 0,
      };
      cur.itemCount += 1;
      cur.actNs += derived.actualNs;
      cur.actDpp += derived.actualDppTotal;
      cur.actHbeli += derived.actualHbeliTotal;
      cur.actGp += derived.actualGpTotal;
      cur.recNs += derived.targetNs;
      cur.recDpp += derived.targetDppTotal;
      cur.recHbeli += derived.actualHbeliTotal;
      cur.recGp += derived.targetGpTotal;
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
    let actNs = 0;
    let actDpp = 0;
    let actHbeli = 0;
    let actGp = 0;
    let recNs = 0;
    let recDpp = 0;
    let recHbeli = 0;
    let recGp = 0;
    roleSummaryRows.forEach((r) => {
      itemCount += r.itemCount;
      actNs += r.actNs;
      actDpp += r.actDpp;
      actHbeli += r.actHbeli;
      actGp += r.actGp;
      recNs += r.recNs;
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
      actNs,
      actDpp,
      actHbeli,
      actGp,
      actGmPct,
      recNs,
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

  // Suggestions for extra dimension rules inside Master Target GM% modal
  const ruleValueSuggestions = useMemo(() => {
    const set = new Set<string>();
    if (newRuleLevel === 'productRole') {
      ALL_ROLE_GROUPS.forEach((r) => set.add(r));
    } else if (newRuleLevel === 'tagProduct') {
      liveTagRules.forEach((r) => {
        if (r.tag.trim()) set.add(r.tag.trim().toUpperCase());
      });
    } else {
      liveRows.forEach((row) => {
        const val = row[newRuleLevel];
        if (val && val !== '-') set.add(val);
      });
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'id-ID'));
  }, [newRuleLevel, liveRows, liveTagRules]);

  // Core Action: Generate Harga Jual based on Target GM% per Role (from Master Target GM%)
  const runGenerateHargaJual = useCallback(
    (overrideRules?: TargetGmRule[], overrideTotalPct?: number) => {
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
        totalRecDpp += d.targetDppTotal;
        totalRecGp += d.targetGpTotal;
        return {
          ...cleanRow,
          recHargaJual: d.suggestedRecHargaJual,
        };
      });

      updateData((prev) => ({
        ...prev,
        targetGmTotalPct: activeTotalPct,
        rules: activeRules,
        rows: generatedRows,
      }));

      const overallRecGm = computeWeightedGmPct(totalRecGp, totalRecDpp);
      pushToast(
        `Generate Harga Jual selesai untuk ${generatedRows.length.toLocaleString('id-ID')} item sesuai Target GM% per Role (GM% Rekomendasi: ${formatPercent(overallRecGm, false, 2)}).`,
        'success'
      );
    },
    [data.rules, data.targetGmTotalPct, liveRows, updateData, pushToast]
  );

  const handleSave = async () => {
    const payload: SimulasiHargaPeriodData = {
      ...data,
      rows: liveRows,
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
    setOpenFilterCol(null);
    setFilterSearch('');
    setSortCol(null);
    setPage(1);
  };

  const handleUploadExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const existingMap = new Map(
        liveRows.map((r) => [normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase(), { ...r }])
      );
      let updatedCount = 0;
      let addedCount = 0;

      rawRows.forEach((raw) => {
        const itemCode = String(
          raw['SKU'] ?? raw['sku'] ?? raw['Item Code'] ?? raw['ITEM CODE'] ?? raw['Kode Item'] ?? ''
        ).trim();
        if (!itemCode) return;
        const key = normalizeItemCodeExact(itemCode) || itemCode.toLowerCase();

        const netSalesVal = parseFlexibleNumber(raw['Net Sales'] ?? raw['NS']);
        const salesQtyVal = parseFlexibleNumber(raw['Sales Qty'] ?? raw['Qty']);
        const salesV2Price =
          netSalesVal > 0 && salesQtyVal > 0 ? Math.round(netSalesVal / salesQtyVal) : 0;

        const actualHarga =
          parseFlexibleNumber(raw['Harga Jual'] ?? raw['Actual Harga Jual'] ?? raw['Price']) ||
          salesV2Price;
        const hpp = parseFlexibleNumber(raw['HPP'] ?? raw['H. Beli']);
        const discRp = parseFlexibleNumber(raw['Diskon Rp'] ?? raw['Diskon']);
        const recHarga = parseFlexibleNumber(raw['Harga Jual Rekomendasi'] ?? raw['Rec Harga Jual']);
        const targetQty = parseFlexibleNumber(raw['Target Qty'] ?? raw['Target QTY']);

        const cur = existingMap.get(key);
        if (cur) {
          if (hpp > 0) cur.hpp = hpp;
          if (actualHarga > 0) cur.actualHargaJual = actualHarga;
          if (discRp > 0) cur.actualDiskonRp = discRp;
          if (recHarga > 0) {
            cur.recHargaJual = Math.round(recHarga);
            cur.recPriceManualOverride = true;
          }
          if (targetQty > 0 && !cur.isPromoLocked) cur.targetQty = targetQty;
          updatedCount++;
        } else {
          const itemName = String(raw['Item Name'] ?? raw['Product Name'] ?? itemCode).trim();
          const masterTagHit = masterTagIndex.lookup(itemCode, itemCode, itemName);
          const resolvedTag = normalizeTagCode(
            masterTagHit?.tag || String(raw['Tag Product'] ?? '').trim(),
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
            dept: String(raw['Department'] ?? raw['Dept'] ?? 'FOOD').trim(),
            subdept: String(raw['Sub Dept'] ?? raw['Subdept'] ?? 'GENERAL').trim(),
            category: String(raw['Category'] ?? 'GENERAL').trim(),
            subcategory: String(raw['Subcategory'] ?? 'GENERAL').trim(),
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
          existingMap.set(key, base);
          addedCount++;
        }
      });

      updateData((prev) => ({
        ...prev,
        rows: Array.from(existingMap.values()),
      }));
      pushToast(
        `Upload selesai: ${updatedCount} item diperbarui, ${addedCount} item baru ditambahkan.`,
        'success'
      );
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
              className={`p-0.5 rounded transition-colors relative ${
                activeCount > 0
                  ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                  : 'text-[#7A6A22]/70 hover:bg-[#CFC49E] dark:text-slate-400 dark:hover:bg-slate-700'
              }`}
              title={`Filter ${label}${activeCount > 0 ? ` (${activeCount} dipilih)` : ''}`}
            >
              <Filter className="w-3 h-3" />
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
    runGenerateHargaJual(mergedRules, draftTargetTotal);
  };

  const activeFilterCount = useMemo(
    () =>
      Object.values(multiFilters).reduce((sum, s) => sum + (s && s.size > 0 ? 1 : 0), 0) +
      (searchQuery.trim() ? 1 : 0) +
      (sortCol ? 1 : 0),
    [multiFilters, searchQuery, sortCol]
  );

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
                Sync Target QTY: {postedPromoMap.size || data.promoSyncCount} Promo ·{' '}
                {targetQtyMap.size || data.targetPlanningSyncCount} Target Planning
              </span>
              {isDirty && (
                <span className="text-[11px] font-medium text-amber-700 dark:text-amber-400">
                  • Belum disimpan
                </span>
              )}
            </div>
            <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400 mt-0.5">
              Merchandise › Simulasi Harga — Penentuan harga jual rekomendasi pembulatan Rp500
              berdasarkan Target GM% per Product Role.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton />
            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(Number(e.target.value))}
              className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              {MONTHS_ID.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
            <select
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
              className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-100"
            >
              {[2025, 2026, 2027].map((y) => (
                <option key={y} value={y}>
                  {y}
                </option>
              ))}
            </select>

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

      {/* 2 KPI Rows (5 cards each) */}
      <div className="space-y-2.5">
        {/* Row 1: ACTUAL */}
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
          {[
            {
              label: 'NS Actual',
              val: formatCompactIDR(kpiTotals.actNs),
              sub: formatIDR(kpiTotals.actNs),
            },
            {
              label: 'DPP Actual',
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
              sub: 'Total GP ÷ Total DPP',
            },
            {
              label: 'Jumlah Item & Total Qty',
              val: `${kpiTotals.itemCount.toLocaleString('id-ID')} Item`,
              sub: `${kpiTotals.totalQty.toLocaleString('id-ID')} Unit`,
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
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
          {[
            {
              label: 'NS Rekomendasi',
              val: formatCompactIDR(kpiTotals.recNs),
              delta: `${kpiTotals.deltaNs >= 0 ? '+' : ''}${formatCompactIDR(kpiTotals.deltaNs)} vs Actual`,
              pos: kpiTotals.deltaNs >= 0,
            },
            {
              label: 'DPP Rekomendasi',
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
              delta: `Target GM% Total: ${data.targetGmTotalPct}%`,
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
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Formula Group: GM% Group = Total GP ÷ Total DPP (PPN 11%) · Product Role dari Master
              Tag Product
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" />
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
                  colSpan={8}
                  className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center"
                >
                  ACTUAL
                </th>
                <th
                  colSpan={8}
                  className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center"
                >
                  REKOMENDASI
                </th>
              </tr>
              <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
                {['NS', 'DPP', 'H. Beli', 'GP', 'GM%', 'Target GM%', 'Gap', 'Status'].map((h) => (
                  <th
                    key={`a-${h}`}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                  >
                    {h}
                  </th>
                ))}
                {['NS', 'DPP', 'H. Beli', 'GP', 'GM%', 'Target GM%', 'Gap', 'Status'].map((h) => (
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
                    {formatCompactIDR(r.actNs)}
                  </td>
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
                    {formatCompactIDR(r.recNs)}
                  </td>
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
                    {formatCompactIDR(roleSummaryTotals.actNs)}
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
                    {formatCompactIDR(roleSummaryTotals.recNs)}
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

      {/* PANEL 2 — Detail Peritem */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail Peritem
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Harga Actual otomatis dari Master Harga &amp; Sales (read-only) · Diskon Rekomendasi
              otomatis dari Simulasi Promo (Posted) · Harga Jual Rekomendasi dapat diedit manual
            </p>
          </div>
          <TableRefreshButton size="xs" />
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
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Upload Excel (Harga / Sales V2)
                </button>
              </>
            )}

            {canExport && (
              <button
                type="button"
                onClick={() =>
                  void exportWorkbookXLSX(`Simulasi_Harga_${periodKey}.xlsx`, [
                    {
                      name: 'Detail Peritem',
                      rows: filteredRows.map(({ row, derived }) => ({
                        'Item Code': row.itemCode,
                        'Item Name': row.itemName,
                        'Tag Product': row.tagProduct,
                        'Product Role': row.productRole,
                        Department: row.dept,
                        'Sub Dept': row.subdept,
                        Category: row.category,
                        Subcategory: row.subcategory,
                        HPP: Math.round(row.hpp),
                        'Actual Harga Jual': Math.round(row.actualHargaJual),
                        'Actual Diskon Rp': Math.round(row.actualDiskonRp),
                        'Actual Diskon %': Number(derived.actualDiskonPct.toFixed(2)),
                        'Actual Harga Fixed': Math.round(derived.actualFixed),
                        'Actual GM%': Number(derived.actualGmPct.toFixed(2)),
                        'Rec Harga Jual': Math.round(derived.effectiveRecHargaJual),
                        'Rec Diskon Rp': Math.round(row.recDiskonRp),
                        'Rec Diskon %': Number(derived.recDiskonPct.toFixed(2)),
                        'Rec Harga Fixed': Math.round(derived.recFixed),
                        'Rec DPP': Math.round(derived.recDppUnit),
                        'Rec GM%': Number(derived.recGmPct.toFixed(2)),
                        'Target GM%': derived.targetGmPct,
                        'Sumber Target': derived.sumberTarget,
                        'Target Qty': row.targetQty,
                        'Target NS': Math.round(derived.targetNs),
                        'Target GP': Math.round(derived.targetGpTotal),
                        'Status Aktual': derived.statusAktual,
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
              onClick={handleResetFilters}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border text-xs font-medium transition-colors ${
                activeFilterCount > 0
                  ? 'border-[#7A6A22] bg-[#FAF5E4] text-[#5C4E0E] dark:border-[#F9A602] dark:bg-indigo-950/40 dark:text-indigo-200'
                  : 'border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300'
              }`}
            >
              Reset Filter{activeFilterCount > 0 ? ` (${activeFilterCount})` : ''}
            </button>

            <button
              type="button"
              onClick={handleSave}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-[#5C4E0E] dark:text-white text-xs font-semibold"
            >
              <Save className="w-3.5 h-3.5" />
              Simpan Periode
            </button>
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => {
                setSearchQuery(e.target.value);
                setPage(1);
              }}
              placeholder="Cari item / kode / role / subcategory..."
              className="pl-8 pr-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 w-60"
            />
          </div>
        </div>

        {/* Detail Peritem Table (No IDENTITAS UTAMA / HIERARKI & ROLE headers; Sort + Multi-Select Search Filter on ALL columns) */}
        <div
          ref={tableContainerRef}
          className="overflow-auto min-h-[340px] max-h-[62vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800"
        >
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              {/* Row 1 */}
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                {renderSortableFilterHeader({
                  col: 'itemCode',
                  label: 'Item Code',
                  rowSpan: 2,
                  frozen: true,
                  extraClass: 'left-0 w-[116px] min-w-[116px] max-w-[116px]',
                })}
                {renderSortableFilterHeader({
                  col: 'itemName',
                  label: 'Item Name',
                  rowSpan: 2,
                  frozen: true,
                  extraClass: 'left-[116px] w-[210px] min-w-[210px] max-w-[210px]',
                })}
                {renderSortableFilterHeader({
                  col: 'tagProduct',
                  label: 'Tag Product',
                  rowSpan: 2,
                  frozen: true,
                  extraClass:
                    'left-[326px] w-[128px] min-w-[128px] max-w-[128px] shadow-[2px_0_5px_-2px_rgba(0,0,0,0.16)]',
                })}
                {renderSortableFilterHeader({
                  col: 'productRole',
                  label: 'Product Role',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'dept',
                  label: 'Department',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'subdept',
                  label: 'Sub Dept',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'category',
                  label: 'Category',
                  rowSpan: 2,
                })}
                {renderSortableFilterHeader({
                  col: 'subcategory',
                  label: 'Subcategory',
                  rowSpan: 2,
                })}

                <th
                  colSpan={6}
                  className="sticky top-0 z-20 h-[32px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Harga Actual
                </th>
                <th
                  colSpan={6}
                  className="sticky top-0 z-20 h-[32px] bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Harga Rekomendasi
                </th>
                <th
                  colSpan={6}
                  className="sticky top-0 z-20 h-[32px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
                >
                  Target &amp; Status
                </th>
              </tr>

              {/* Row 2: Sub-headers for Harga Actual, Harga Rekomendasi, Target & Status */}
              <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
                {/* Harga Actual */}
                {renderSortableFilterHeader({ col: 'hpp', label: 'HPP', align: 'right' })}
                {renderSortableFilterHeader({
                  col: 'actualHargaJual',
                  label: 'Harga Jual',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualDiskonRp',
                  label: 'Diskon Rp',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualDiskonPct',
                  label: 'Diskon %',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualFixed',
                  label: 'Harga Fixed',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'actualGmPct',
                  label: 'GM%',
                  align: 'right',
                })}

                {/* Harga Rekomendasi */}
                {renderSortableFilterHeader({
                  col: 'recHargaJual',
                  label: 'Harga Jual',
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
                  label: 'Harga Fixed',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recDppUnit',
                  label: 'DPP',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'recGmPct',
                  label: 'GM%',
                  align: 'right',
                })}

                {/* Target & Status */}
                {renderSortableFilterHeader({
                  col: 'targetGmPct',
                  label: 'Target GM%',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'sumberTarget',
                  label: 'Sumber Target',
                  align: 'left',
                })}
                {renderSortableFilterHeader({
                  col: 'targetQty',
                  label: 'Target Qty',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'targetNs',
                  label: 'Target NS',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'targetGpTotal',
                  label: 'Target GP',
                  align: 'right',
                })}
                {renderSortableFilterHeader({
                  col: 'statusAktual',
                  label: 'Status Aktual',
                  align: 'left',
                })}
              </tr>
            </thead>
            <tbody>
              {pagedRows.map(({ row, derived }) => {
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

                return (
                  <tr
                    key={row.itemCode}
                    className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60"
                  >
                    <td className="sticky left-0 z-10 w-[116px] min-w-[116px] max-w-[116px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-mono-num truncate">
                      {row.itemCode}
                    </td>
                    <td
                      title={row.itemName}
                      className="sticky left-[116px] z-10 w-[210px] min-w-[210px] max-w-[210px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-medium text-[#5C4E0E] dark:text-white truncate"
                    >
                      {row.itemName}
                    </td>
                    <td className="sticky left-[326px] z-10 w-[128px] min-w-[128px] max-w-[128px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.1)]">
                      <span className="inline-block px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-semibold text-[10px] truncate max-w-full">
                        {row.tagProduct}
                      </span>
                    </td>

                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap font-medium text-[#5C4E0E] dark:text-slate-200">
                      {row.productRole}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {row.dept}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {row.subdept}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {row.category}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      {row.subcategory}
                    </td>

                    {/* HARGA ACTUAL (READ-ONLY from Master) */}
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                      {formatIDR(row.hpp)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                      {formatIDR(row.actualHargaJual)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                      {formatIDR(row.actualDiskonRp)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                      {formatPercent(derived.actualDiskonPct, false, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap">
                      {formatIDR(derived.actualFixed)}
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

                    {/* HARGA REKOMENDASI */}
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1.5 py-1 text-right font-mono-num">
                      <FormattedPriceInput
                        value={derived.effectiveRecHargaJual}
                        onChangeValue={updateRecPrice}
                        isManualOverride={row.recPriceManualOverride}
                      />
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
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                      {formatIDR(derived.recFixed)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      {formatIDR(derived.recDppUnit)}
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

                    {/* TARGET & STATUS */}
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap">
                      {formatPercent(derived.targetGmPct, false, 1)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                      {derived.sumberTarget}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      <span className="inline-flex items-center gap-1 font-semibold">
                        {row.isPromoLocked && (
                          <Lock className="w-3 h-3 text-amber-600 dark:text-amber-400" />
                        )}
                        {row.targetQty.toLocaleString('id-ID')}
                      </span>
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      {formatIDR(derived.targetNs)}
                    </td>
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                      {formatIDR(derived.targetGpTotal)}
                    </td>
                    <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 whitespace-nowrap">
                      <span
                        className={`inline-block px-2 py-0.5 rounded-full text-[10px] font-bold ${
                          derived.statusAktual === 'OK'
                            ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                            : derived.statusAktual === 'Update Harga naik'
                              ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                              : 'bg-sky-100 text-sky-800 dark:bg-sky-950/60 dark:text-sky-300'
                        }`}
                      >
                        {derived.statusAktual}
                      </span>
                    </td>
                  </tr>
                );
              })}
              {pagedRows.length === 0 && (
                <tr>
                  <td
                    colSpan={26}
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
          totalItems={filteredRows.length}
          pageSize={pageSize}
          onPageChange={setPage}
          onPageSizeChange={setPageSize}
          unitLabel="produk"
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
                  Prioritas: Aturan Khusus Dimensi Tambahan (Item Code → Subcategory → Category →
                  Sub Dept. → Department → Tag Product) mengabaikan Target GM% per Product Role.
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
                <div className="sm:col-span-5">
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Nilai Dimensi
                  </label>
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
                      const trimmed = newRuleValue.trim();
                      if (!trimmed) return;
                      const normVal = trimmed.replace(/\s+/g, ' ').toLowerCase();
                      setDraftExtraRules((prev) => {
                        const existingIdx = prev.findIndex(
                          (r) =>
                            r.level === newRuleLevel &&
                            r.value.trim().replace(/\s+/g, ' ').toLowerCase() === normVal
                        );
                        if (existingIdx >= 0) {
                          return prev.map((r, i) =>
                            i === existingIdx ? { ...r, value: trimmed, targetGmPct: newRuleGmPct } : r
                          );
                        }
                        return [
                          ...prev,
                          {
                            id: `tgm-${Date.now()}`,
                            level: newRuleLevel,
                            value: trimmed,
                            targetGmPct: newRuleGmPct,
                          },
                        ];
                      });
                      setNewRuleValue('');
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
                    {draftExtraRules.map((rule) => (
                      <tr
                        key={rule.id}
                        className="border-t border-[#E8E2CC] dark:border-slate-800"
                      >
                        <td className="px-3 py-2">
                          {RULE_LEVEL_OPTIONS.find((o) => o.value === rule.level)?.label}
                        </td>
                        <td className="px-3 py-2 font-semibold">{rule.value}</td>
                        <td className="px-3 py-2 text-right font-mono-num">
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
                    ))}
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
    </div>
  );
};
