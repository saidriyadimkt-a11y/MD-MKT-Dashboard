import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import * as XLSX from 'xlsx';
import {
  BadgeDollarSign,
  Check,
  Download,
  Filter,
  Plus,
  RotateCcw,
  Save,
  Search,
  X,
} from 'lucide-react';
import { ExcelColumnFilter, type ExcelFilterOption } from '../common/ExcelColumnFilter';
import type { Branch, Product } from '../../types/retail';
import { formatIDR } from '../../utils/formatters';
import { getTodayISO } from '../../utils/currentDate';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import {
  PpnStatus,
  ProductViewLiveIndices,
  ProductViewPromoHit,
  ProductViewSpecsMap,
  computeMarginPct,
  resolveProductViewData,
  searchProductsForProductView,
} from '../../utils/productViewEngine';

export interface ProductViewPriceSimEntry {
  id: string;
  itemCode: string;
  itemNameFallback?: string;
  tagFallback?: string;
  hppOverride?: number | null;
  hargaJualExistOverride?: number | null;
  hargaPromoOverride?: number | null;
  hargaJualSuggest: number;
  source?: 'manual' | 'filter';
}

interface SimPriceHierarchyFilters {
  dept: string[];
  subdept: string[];
  category: string[];
  subcategory: string[];
}

const EMPTY_SIM_FILTERS: SimPriceHierarchyFilters = {
  dept: [],
  subdept: [],
  category: [],
  subcategory: [],
};

const STORAGE_KEY = 'mdmkt_product_view_price_sim_v1';

export function readStoredPriceSimEntries(): ProductViewPriceSimEntry[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function writeStoredPriceSimEntries(entries: ProductViewPriceSimEntry[]): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(entries));
  } catch {
    // ignore quota error
  }
}

function fmtPct(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return `${val.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function getMarginColorClass(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return 'text-slate-400 dark:text-slate-500';
  if (val < 15) return 'text-rose-600 dark:text-rose-400';
  if (val < 25) return 'text-amber-600 dark:text-amber-400';
  return 'text-emerald-700 dark:text-emerald-400';
}

interface ProductViewPriceSimPanelProps {
  products: Product[];
  branches: Branch[];
  liveIndices: ProductViewLiveIndices;
  specsMap: ProductViewSpecsMap;
  promoByItem: Map<string, ProductViewPromoHit>;
  currentProduct: Product | null;
  entries: ProductViewPriceSimEntry[];
  onChangeEntries: (next: ProductViewPriceSimEntry[]) => void;
  onSelectProduct?: (product: Product) => void;
  onSaveToMasterPrice: (
    rows: Array<{
      itemCode: string;
      productName: string;
      costPrice: number;
      sellPrice: number;
      dateISO: string;
    }>
  ) => void;
  onNotify: (message: string, type: 'success' | 'warning' | 'info') => void;
  onClose: () => void;
}

interface ResolvedSimRow {
  entry: ProductViewPriceSimEntry;
  product: Product | null;
  itemCode: string;
  itemName: string;
  tag: string;
  ppnStatus: PpnStatus;
  hpp: number;
  hargaJualExist: number;
  hargaPromo: number;
  gmExistPct: number | null;
  gmPromoPct: number | null;
  hargaJualSuggest: number;
  gmSuggestPct: number | null;
  gmDeltaPp: number | null;
}

export const ProductViewPriceSimPanel: React.FC<ProductViewPriceSimPanelProps> = ({
  products,
  branches,
  liveIndices,
  specsMap,
  promoByItem,
  currentProduct,
  entries,
  onChangeEntries,
  onSelectProduct,
  onSaveToMasterPrice,
  onNotify,
  onClose,
}) => {
  const [addPickerOpen, setAddPickerOpen] = useState(false);
  const [addSearch, setAddSearch] = useState('');
  const [simFilters, setSimFilters] = useState<SimPriceHierarchyFilters>(EMPTY_SIM_FILTERS);
  const [dismissedCodes, setDismissedCodes] = useState<Set<string>>(() => new Set());
  const [addPopoverPos, setAddPopoverPos] = useState<{ top: number; left: number; width: number }>({
    top: 0,
    left: 0,
    width: 384,
  });

  const addBtnRef = useRef<HTMLButtonElement | null>(null);
  const addPickerRef = useRef<HTMLDivElement | null>(null);
  const addInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    writeStoredPriceSimEntries(entries);
  }, [entries]);

  const computeAddPopoverPos = () => {
    const rect = addBtnRef.current?.getBoundingClientRect();
    if (!rect || typeof window === 'undefined') return;
    const width = Math.min(384, window.innerWidth - 24);
    const estHeight = 340;
    const spaceBelow = window.innerHeight - rect.bottom - 12;
    const top =
      spaceBelow >= 200 || spaceBelow >= rect.top
        ? rect.bottom + 6
        : Math.max(12, rect.top - estHeight - 6);
    const left = Math.max(12, Math.min(rect.right - width, window.innerWidth - width - 12));
    setAddPopoverPos({ top, left, width });
  };

  useEffect(() => {
    if (!addPickerOpen) return;
    computeAddPopoverPos();
    const t = window.setTimeout(() => addInputRef.current?.focus(), 20);
    const onDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        addPickerRef.current &&
        !addPickerRef.current.contains(target) &&
        addBtnRef.current &&
        !addBtnRef.current.contains(target)
      ) {
        setAddPickerOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setAddPickerOpen(false);
    };
    const onReposition = () => computeAddPopoverPos();
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    window.addEventListener('resize', onReposition);
    window.addEventListener('scroll', onReposition, true);
    return () => {
      window.clearTimeout(t);
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
      window.removeEventListener('resize', onReposition);
      window.removeEventListener('scroll', onReposition, true);
    };
  }, [addPickerOpen]);

  const productByCodeMap = useMemo(() => {
    const exactMap = new Map<string, Product>();
    const looseMap = new Map<string, Product>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const c1 = normalizeItemCodeExact(p.itemCode || p.sku);
      const c2 = normalizeItemCodeExact(p.sku);
      const l1 = normalizeItemCodeLoose(p.itemCode || p.sku);
      if (c1 && !exactMap.has(c1)) exactMap.set(c1, p);
      if (c2 && !exactMap.has(c2)) exactMap.set(c2, p);
      if (l1 && !looseMap.has(l1)) looseMap.set(l1, p);
    }
    return { exactMap, looseMap };
  }, [products]);

  const lookupProduct = (code: string): Product | null => {
    const exact = normalizeItemCodeExact(code);
    if (exact && productByCodeMap.exactMap.has(exact)) {
      return productByCodeMap.exactMap.get(exact) ?? null;
    }
    const loose = normalizeItemCodeLoose(code);
    if (loose && productByCodeMap.looseMap.has(loose)) {
      return productByCodeMap.looseMap.get(loose) ?? null;
    }
    return null;
  };

  const hasActiveSimFilter =
    simFilters.dept.length > 0 ||
    simFilters.subdept.length > 0 ||
    simFilters.category.length > 0 ||
    simFilters.subcategory.length > 0;

  const activeProducts = useMemo(
    () => products.filter((p) => p.status !== 'Inactive'),
    [products]
  );

  const simFilterOptions = useMemo(() => {
    const deptCounts = new Map<string, number>();
    const subdeptCounts = new Map<string, number>();
    const catCounts = new Map<string, number>();
    const subcatCounts = new Map<string, number>();

    const fDept = simFilters.dept.length > 0 ? new Set(simFilters.dept) : null;
    const fSubdept = simFilters.subdept.length > 0 ? new Set(simFilters.subdept) : null;
    const fCat = simFilters.category.length > 0 ? new Set(simFilters.category) : null;

    for (let i = 0; i < activeProducts.length; i++) {
      const p = activeProducts[i];
      const dVal = (p.dept || '').trim() || '(Tanpa Dept)';
      const sdVal = (p.subdept || '').trim() || '(Tanpa Subdept)';
      const cVal = (p.category || '').trim() || '(Tanpa Category)';
      const scVal = (p.subcategory || '').trim() || '(Tanpa Subcategory)';

      deptCounts.set(dVal, (deptCounts.get(dVal) ?? 0) + 1);
      if (!fDept || fDept.has(dVal)) {
        subdeptCounts.set(sdVal, (subdeptCounts.get(sdVal) ?? 0) + 1);
        if (!fSubdept || fSubdept.has(sdVal)) {
          catCounts.set(cVal, (catCounts.get(cVal) ?? 0) + 1);
          if (!fCat || fCat.has(cVal)) {
            subcatCounts.set(scVal, (subcatCounts.get(scVal) ?? 0) + 1);
          }
        }
      }
    }

    const toOpts = (m: Map<string, number>): ExcelFilterOption[] =>
      Array.from(m.entries())
        .sort(([a], [b]) => a.localeCompare(b, 'id'))
        .map(([val, cnt]) => ({
          value: val,
          label: val,
          rightText: cnt.toLocaleString('id-ID'),
        }));

    return {
      dept: toOpts(deptCounts),
      subdept: toOpts(subdeptCounts),
      category: toOpts(catCounts),
      subcategory: toOpts(subcatCounts),
    };
  }, [activeProducts, simFilters.dept, simFilters.subdept, simFilters.category]);

  const applySimFilter = (
    key: keyof SimPriceHierarchyFilters,
    nextValues: string[],
    isAllSelected: boolean
  ) => {
    const resolved = isAllSelected || nextValues.length === 0 ? [] : nextValues;
    setDismissedCodes(new Set());
    setSimFilters((prev) => {
      const next: SimPriceHierarchyFilters = { ...prev, [key]: resolved };
      if (key === 'dept') {
        next.subdept = [];
        next.category = [];
        next.subcategory = [];
      } else if (key === 'subdept') {
        next.category = [];
        next.subcategory = [];
      } else if (key === 'category') {
        next.subcategory = [];
      }
      return next;
    });
  };

  const entryByCodeMap = useMemo(() => {
    const map = new Map<string, ProductViewPriceSimEntry>();
    entries.forEach((e) => {
      const k = normalizeItemCodeLoose(e.itemCode) || e.itemCode.trim().toLowerCase();
      if (k) map.set(k, e);
    });
    return map;
  }, [entries]);

  const resolveProductMeta = (p: Product) =>
    resolveProductViewData({
      product: p,
      branches,
      selectedBranchId: 'all',
      indices: liveIndices,
      specsMap,
      promoByItem,
    });

  const visibleEntries = useMemo(() => {
    if (!hasActiveSimFilter) {
      return entries.filter((e) => e.source === 'manual');
    }
    const fDept = simFilters.dept.length > 0 ? new Set(simFilters.dept) : null;
    const fSubdept = simFilters.subdept.length > 0 ? new Set(simFilters.subdept) : null;
    const fCat = simFilters.category.length > 0 ? new Set(simFilters.category) : null;
    const fSubcat = simFilters.subcategory.length > 0 ? new Set(simFilters.subcategory) : null;

    const result: ProductViewPriceSimEntry[] = [];
    const seenKeys = new Set<string>();

    for (let i = 0; i < activeProducts.length; i++) {
      const p = activeProducts[i];
      const dVal = (p.dept || '').trim() || '(Tanpa Dept)';
      const sdVal = (p.subdept || '').trim() || '(Tanpa Subdept)';
      const cVal = (p.category || '').trim() || '(Tanpa Category)';
      const scVal = (p.subcategory || '').trim() || '(Tanpa Subcategory)';
      if (fDept && !fDept.has(dVal)) continue;
      if (fSubdept && !fSubdept.has(sdVal)) continue;
      if (fCat && !fCat.has(cVal)) continue;
      if (fSubcat && !fSubcat.has(scVal)) continue;

      const code = (p.itemCode || p.sku || '').trim();
      if (!code) continue;
      const key = normalizeItemCodeLoose(code) || code.toLowerCase();
      if (seenKeys.has(key) || dismissedCodes.has(key)) continue;
      seenKeys.add(key);

      const existing = entryByCodeMap.get(key);
      if (existing) {
        result.push(existing);
      } else {
        const res = resolveProductMeta(p);
        result.push({
          id: `pvsim::${key}`,
          itemCode: code,
          itemNameFallback: res.itemName,
          tagFallback: res.tag,
          hargaJualSuggest: Math.round(res.hargaJual || 0),
          source: 'filter',
        });
      }
    }
    return result;
  }, [hasActiveSimFilter, entries, activeProducts, simFilters, dismissedCodes, entryByCodeMap]);

  const existingCodeKeys = useMemo(() => {
    const s = new Set<string>();
    visibleEntries.forEach((e) => {
      const k = normalizeItemCodeLoose(e.itemCode) || e.itemCode.trim().toLowerCase();
      if (k) s.add(k);
    });
    return s;
  }, [visibleEntries]);

  const addSearchResults = useMemo(
    () => searchProductsForProductView(products, specsMap, addSearch, 50),
    [products, specsMap, addSearch]
  );

  const handleAddProduct = (p: Product) => {
    const code = (p.itemCode || p.sku || '').trim();
    if (!code) return;
    const key = normalizeItemCodeLoose(code) || code.toLowerCase();
    if (existingCodeKeys.has(key)) {
      onNotify(`Item ${code} sudah ada di tabel Simulasi Harga.`, 'info');
      return;
    }
    setDismissedCodes((prev) => {
      if (!prev.has(key)) return prev;
      const next = new Set(prev);
      next.delete(key);
      return next;
    });
    const resolved = resolveProductMeta(p);
    const defaultSuggest = Math.round(resolved.hargaJual || 0);
    const existing = entryByCodeMap.get(key);
    if (existing) {
      onChangeEntries(
        entries.map((e) => (e.id === existing.id ? { ...e, source: 'manual' } : e))
      );
      return;
    }
    const nextEntry: ProductViewPriceSimEntry = {
      id: `pvsim::${key}::${Date.now()}`,
      itemCode: code,
      itemNameFallback: resolved.itemName,
      tagFallback: resolved.tag,
      hargaJualSuggest: defaultSuggest,
      source: 'manual',
    };
    onChangeEntries([...entries, nextEntry]);
  };

  const handleRemoveEntry = (row: ResolvedSimRow) => {
    const key = normalizeItemCodeLoose(row.itemCode) || row.itemCode.trim().toLowerCase();
    if (hasActiveSimFilter && key) {
      setDismissedCodes((prev) => {
        const next = new Set(prev);
        next.add(key);
        return next;
      });
    }
    onChangeEntries(entries.filter((e) => e.id !== row.entry.id));
  };

  const formatIntInput = (val: number): string => {
    const rounded = Math.round(val);
    return rounded > 0 ? rounded.toLocaleString('id-ID') : '';
  };

  const upsertEntryPatch = (
    baseEntry: ProductViewPriceSimEntry,
    patch: Partial<ProductViewPriceSimEntry>
  ) => {
    const exists = entries.some((e) => e.id === baseEntry.id);
    if (exists) {
      onChangeEntries(entries.map((e) => (e.id === baseEntry.id ? { ...e, ...patch } : e)));
    } else {
      onChangeEntries([...entries, { ...baseEntry, ...patch }]);
    }
  };

  const handleUpdateHpp = (entry: ProductViewPriceSimEntry, rawStr: string) => {
    const digits = rawStr.replace(/[^\d]/g, '');
    const num = digits === '' ? null : Math.max(0, Number(digits) || 0);
    upsertEntryPatch(entry, { hppOverride: num });
  };

  const handleUpdateSuggest = (entry: ProductViewPriceSimEntry, rawStr: string) => {
    const digits = rawStr.replace(/[^\d]/g, '');
    const num = digits === '' ? 0 : Math.max(0, Number(digits) || 0);
    upsertEntryPatch(entry, { hargaJualSuggest: num });
  };

  const handleUpdatePromo = (entry: ProductViewPriceSimEntry, rawStr: string) => {
    const digits = rawStr.replace(/[^\d]/g, '');
    const num = digits === '' ? null : Math.max(0, Number(digits) || 0);
    upsertEntryPatch(entry, { hargaPromoOverride: num });
  };

  // Resolve all rows with live HPP, H.Jual Exist, Harga Promo, PPN Status, GM%, GM% Promo, GM% Suggest
  const resolvedRows: ResolvedSimRow[] = useMemo(() => {
    return visibleEntries.map((entry) => {
      const prod = lookupProduct(entry.itemCode);
      if (prod) {
        const res = resolveProductMeta(prod);
        const hpp =
          entry.hppOverride !== undefined && entry.hppOverride !== null && entry.hppOverride > 0
            ? entry.hppOverride
            : res.hargaBeli;
        const hargaJualExist =
          entry.hargaJualExistOverride !== undefined &&
          entry.hargaJualExistOverride !== null &&
          entry.hargaJualExistOverride > 0
            ? entry.hargaJualExistOverride
            : res.hargaJual;
        const hargaPromo =
          entry.hargaPromoOverride !== undefined && entry.hargaPromoOverride !== null
            ? entry.hargaPromoOverride
            : res.hargaPromo;
        const gmExistPct = computeMarginPct(hpp, hargaJualExist, res.ppnStatus);
        const gmPromoPct =
          hargaPromo > 0 ? computeMarginPct(hpp, hargaPromo, res.ppnStatus) : null;
        const suggest = Math.max(0, Number(entry.hargaJualSuggest) || 0);
        const gmSuggestPct =
          suggest > 0 ? computeMarginPct(hpp, suggest, res.ppnStatus) : null;
        const gmDeltaPp =
          gmSuggestPct !== null && gmExistPct !== null ? gmSuggestPct - gmExistPct : null;

        return {
          entry,
          product: prod,
          itemCode: res.itemCode,
          itemName: res.itemName,
          tag: res.tag || '-',
          ppnStatus: res.ppnStatus,
          hpp,
          hargaJualExist,
          hargaPromo,
          gmExistPct,
          gmPromoPct,
          hargaJualSuggest: suggest,
          gmSuggestPct,
          gmDeltaPp,
        };
      }

      const hpp = Math.max(0, Number(entry.hppOverride) || 0);
      const hargaJualExist = Math.max(0, Number(entry.hargaJualExistOverride) || 0);
      const hargaPromo = Math.max(0, Number(entry.hargaPromoOverride) || 0);
      const ppnStatus: PpnStatus = 'PKP';
      const gmExistPct = computeMarginPct(hpp, hargaJualExist, ppnStatus);
      const gmPromoPct = hargaPromo > 0 ? computeMarginPct(hpp, hargaPromo, ppnStatus) : null;
      const suggest = Math.max(0, Number(entry.hargaJualSuggest) || 0);
      const gmSuggestPct = suggest > 0 ? computeMarginPct(hpp, suggest, ppnStatus) : null;
      const gmDeltaPp =
        gmSuggestPct !== null && gmExistPct !== null ? gmSuggestPct - gmExistPct : null;

      return {
        entry,
        product: null,
        itemCode: entry.itemCode,
        itemName: entry.itemNameFallback || entry.itemCode,
        tag: entry.tagFallback || '-',
        ppnStatus,
        hpp,
        hargaJualExist,
        hargaPromo,
        gmExistPct,
        gmPromoPct,
        hargaJualSuggest: suggest,
        gmSuggestPct,
        gmDeltaPp,
      };
    });
  }, [visibleEntries, productByCodeMap, branches, liveIndices, specsMap, promoByItem]);

  const summaryAvg = useMemo(() => {
    let gmExistSum = 0;
    let gmExistCnt = 0;
    let gmPromoSum = 0;
    let gmPromoCnt = 0;
    let gmSugSum = 0;
    let gmSugCnt = 0;
    for (const r of resolvedRows) {
      if (r.gmExistPct !== null) {
        gmExistSum += r.gmExistPct;
        gmExistCnt++;
      }
      if (r.gmPromoPct !== null) {
        gmPromoSum += r.gmPromoPct;
        gmPromoCnt++;
      }
      if (r.gmSuggestPct !== null) {
        gmSugSum += r.gmSuggestPct;
        gmSugCnt++;
      }
    }
    return {
      gmExist: gmExistCnt > 0 ? gmExistSum / gmExistCnt : null,
      gmPromo: gmPromoCnt > 0 ? gmPromoSum / gmPromoCnt : null,
      gmSuggest: gmSugCnt > 0 ? gmSugSum / gmSugCnt : null,
    };
  }, [resolvedRows]);

  const handleExportExcel = () => {
    if (resolvedRows.length === 0) {
      onNotify('Belum ada data pada tabel Simulasi Harga untuk diekspor.', 'warning');
      return;
    }
    const exportRows = resolvedRows.map((r) => ({
      'Item Code': r.itemCode,
      'Item Name': r.itemName,
      Tag: r.tag,
      HPP: Math.round(r.hpp),
      'H.Jual Exist': Math.round(r.hargaJualExist),
      'H.Jual Suggest': Math.round(r.hargaJualSuggest),
      'H.Promo': r.hargaPromo > 0 ? Math.round(r.hargaPromo) : 0,
      'GM% Exist': r.gmExistPct !== null ? Number(r.gmExistPct.toFixed(2)) : '',
      'GM% Suggest': r.gmSuggestPct !== null ? Number(r.gmSuggestPct.toFixed(2)) : '',
      'GM% Promo': r.gmPromoPct !== null ? Number(r.gmPromoPct.toFixed(2)) : '',
    }));
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Simulasi_Harga');
    XLSX.writeFile(wb, `Simulasi_Harga_Product_View_${getTodayISO()}.xlsx`);
  };

  const handleCommitAllToMasterPrice = () => {
    const valid = resolvedRows.filter((r) => r.hargaJualSuggest > 0 || r.hpp > 0);
    if (valid.length === 0) {
      onNotify('Belum ada item dengan nilai H.Jual Suggest yang valid untuk disimpan.', 'warning');
      return;
    }
    const todayISO = getTodayISO();
    onSaveToMasterPrice(
      valid.map((r) => ({
        itemCode: r.itemCode,
        productName: r.itemName,
        costPrice: Math.round(r.hpp),
        sellPrice: Math.round(r.hargaJualSuggest > 0 ? r.hargaJualSuggest : r.hargaJualExist),
        dateISO: todayISO,
      }))
    );
    onChangeEntries([]);
  };

  const currentCodeKey = currentProduct
    ? normalizeItemCodeLoose(currentProduct.itemCode || currentProduct.sku)
    : '';

  return (
    <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-sm overflow-hidden">
      {/* Clean Minimalist Header: Icon + Title + Badge + Actions */}
      <div className="px-4 py-3 bg-[#FAF6EF] dark:bg-slate-900/90 border-b border-[#E6DCC6] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-[#5E5CE6]/10 dark:bg-[#F9A602]/20 text-[#5E5CE6] dark:text-[#F9A602] flex items-center justify-center shrink-0">
            <BadgeDollarSign className="w-4 h-4" />
          </div>
          <h2 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
            Tabel Simulasi Harga
          </h2>
          <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold bg-indigo-100/80 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300">
            {resolvedRows.length} Item
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          {/* Standardized Excel-Style Hierarchy Filter Bar (Sebelah kiri + Item) */}
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
            <Filter className="w-3 h-3 text-[#5E5CE6]" />
            <span>Filter:</span>
          </span>
          <ExcelColumnFilter
            variant="pill"
            label="Dept"
            shortLabel="Dept"
            options={simFilterOptions.dept}
            selectedValues={simFilters.dept}
            emptyMeansAll
            onApply={(vals, isAll) => applySimFilter('dept', vals, isAll)}
          />
          <ExcelColumnFilter
            variant="pill"
            label="Subdept"
            shortLabel="Subdept"
            options={simFilterOptions.subdept}
            selectedValues={simFilters.subdept}
            emptyMeansAll
            onApply={(vals, isAll) => applySimFilter('subdept', vals, isAll)}
          />
          <ExcelColumnFilter
            variant="pill"
            label="Category"
            shortLabel="Category"
            options={simFilterOptions.category}
            selectedValues={simFilters.category}
            emptyMeansAll
            onApply={(vals, isAll) => applySimFilter('category', vals, isAll)}
          />
          <ExcelColumnFilter
            variant="pill"
            label="Subcategory"
            shortLabel="Subcategory"
            options={simFilterOptions.subcategory}
            selectedValues={simFilters.subcategory}
            emptyMeansAll
            onApply={(vals, isAll) => applySimFilter('subcategory', vals, isAll)}
          />
          {hasActiveSimFilter && (
            <button
              type="button"
              onClick={() => {
                setSimFilters(EMPTY_SIM_FILTERS);
                setDismissedCodes(new Set());
              }}
              className="inline-flex items-center gap-1 px-2 py-1 text-xs font-semibold text-[#5E5CE6] dark:text-indigo-300 hover:underline whitespace-nowrap cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Reset Filter</span>
            </button>
          )}

          {/* + Item Pembanding Button (Popover rendered via Portal z-[9999] on top of all tables) */}
          <button
            ref={addBtnRef}
            type="button"
            onClick={() => {
              if (!addPickerOpen) computeAddPopoverPos();
              setAddPickerOpen((v) => !v);
            }}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm transition-colors cursor-pointer"
            title="Tambah item pembanding (mis. per gramasi)"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>Item</span>
          </button>

          {addPickerOpen &&
            typeof document !== 'undefined' &&
            createPortal(
              <div
                ref={addPickerRef}
                style={{
                  position: 'fixed',
                  top: addPopoverPos.top,
                  left: addPopoverPos.left,
                  width: addPopoverPos.width,
                  zIndex: 9999,
                }}
                className="rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden"
              >
                <div className="p-2.5 border-b border-slate-100 dark:border-slate-800">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      ref={addInputRef}
                      type="text"
                      value={addSearch}
                      onChange={(e) => setAddSearch(e.target.value)}
                      placeholder="Cari Item Code / Nama / Gramasi..."
                      className="w-full pl-8 pr-7 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-slate-900 dark:text-slate-100 outline-none focus:border-[#5E5CE6]"
                    />
                    {addSearch && (
                      <button
                        type="button"
                        onClick={() => setAddSearch('')}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>

                <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
                  {addSearchResults.length === 0 ? (
                    <div className="py-5 text-center text-xs text-slate-400">
                      Item tidak ditemukan.
                    </div>
                  ) : (
                    addSearchResults.map((p) => {
                      const code = p.itemCode || p.sku;
                      const key = normalizeItemCodeLoose(code) || code.toLowerCase();
                      const already = existingCodeKeys.has(key);
                      return (
                        <button
                          key={p.id}
                          type="button"
                          onClick={() => handleAddProduct(p)}
                          className={`w-full px-3 py-2 flex items-center justify-between gap-2 text-left text-xs transition-colors ${
                            already
                              ? 'bg-emerald-50/50 dark:bg-emerald-950/20 text-slate-500'
                              : 'hover:bg-slate-50 dark:hover:bg-slate-800/70 text-slate-800 dark:text-slate-100'
                          }`}
                        >
                          <div className="min-w-0">
                            <div className="font-semibold truncate">
                              <span className="font-mono-num text-[#5E5CE6] dark:text-[#F9A602] mr-1.5">
                                {code}
                              </span>
                              {p.name}
                            </div>
                            <div className="text-[10px] text-slate-400 truncate">
                              Tag: {p.tag || '-'} · H.Jual: {p.sellPrice > 0 ? formatIDR(p.sellPrice) : '-'}
                            </div>
                          </div>
                          {already ? (
                            <span className="inline-flex items-center gap-0.5 text-[10px] font-bold text-emerald-600 dark:text-emerald-400 shrink-0">
                              <Check className="w-3 h-3" /> Ada
                            </span>
                          ) : (
                            <Plus className="w-3.5 h-3.5 text-[#5E5CE6] shrink-0" />
                          )}
                        </button>
                      );
                    })
                  )}
                </div>
              </div>,
              document.body
            )}

          {resolvedRows.length > 0 && (
            <>
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-[#FAF6EF] dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
              >
                <Download className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
                <span>Export</span>
              </button>

              <button
                type="button"
                onClick={handleCommitAllToMasterPrice}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold shadow-sm transition-colors cursor-pointer"
                title="Simpan semua H.Jual Suggest ke Master Price"
              >
                <Save className="w-3.5 h-3.5" />
                <span>Simpan</span>
              </button>
            </>
          )}

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-xl text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
            aria-label="Tutup Simulasi Harga"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Table */}
      <div className="overflow-x-auto max-h-[50vh]">
        <table className="w-full border-collapse text-xs">
          <thead className="sticky top-0 z-10">
            <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#3B2314] dark:text-slate-100 font-bold border-b border-[#C9BE98] dark:border-slate-700">
              <th className="px-3 py-2.5 text-left whitespace-nowrap">Item Code</th>
              <th className="px-3 py-2.5 text-left whitespace-nowrap min-w-[220px]">Item Name</th>
              <th className="px-2.5 py-2.5 text-center whitespace-nowrap">Tag</th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap">HPP</th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap">H.Jual Exist</th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap bg-indigo-100/70 dark:bg-indigo-950/50 text-indigo-900 dark:text-indigo-200">
                H.Jual Suggest
              </th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap">H.Promo</th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap">GM% Exist</th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap bg-indigo-100/70 dark:bg-indigo-950/50 text-indigo-900 dark:text-indigo-200">
                GM% Suggest
              </th>
              <th className="px-3 py-2.5 text-right whitespace-nowrap">GM% Promo</th>
              <th className="px-2 py-2.5 text-center w-9"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-[#EFE8D5] dark:divide-slate-800">
            {resolvedRows.length === 0 ? (
              <tr>
                <td colSpan={11} className="py-10 px-4 text-center text-xs text-slate-500 dark:text-slate-400">
                  Pilih filter <strong>Dept / Subdept / Category / Subcategory</strong> di atas untuk menampilkan item aktif, atau klik <strong>+ Item</strong>.
                </td>
              </tr>
            ) : (
              resolvedRows.map((r) => {
                const isActiveViewed =
                  Boolean(currentCodeKey) &&
                  normalizeItemCodeLoose(r.itemCode) === currentCodeKey;
                return (
                  <tr
                    key={r.entry.id}
                    className={`transition-colors ${
                      isActiveViewed
                        ? 'bg-amber-50/45 dark:bg-amber-950/15 hover:bg-amber-50/70 dark:hover:bg-amber-950/25'
                        : 'hover:bg-[#FDF9EE] dark:hover:bg-slate-800/50'
                    }`}
                  >
                    <td className="px-3 py-2 font-mono-num font-bold whitespace-nowrap">
                      {r.product && onSelectProduct ? (
                        <button
                          type="button"
                          onClick={() => onSelectProduct(r.product!)}
                          className="text-[#5E5CE6] dark:text-[#F9A602] hover:underline cursor-pointer"
                          title="Lihat detail produk ini di bawah"
                        >
                          {r.itemCode}
                        </button>
                      ) : (
                        <span className="text-[#5C4E0E] dark:text-amber-300">{r.itemCode}</span>
                      )}
                    </td>

                    <td
                      className="px-3 py-2 font-medium text-[#3B2314] dark:text-slate-100 max-w-[260px] truncate"
                      title={r.itemName}
                    >
                      {r.itemName}
                    </td>

                    <td className="px-2.5 py-2 text-center whitespace-nowrap">
                      <span className="inline-flex items-center justify-center min-w-[24px] px-1.5 py-0.5 rounded-md bg-[#FAF5E4] dark:bg-slate-800 border border-[#E6DCC6] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-200">
                        {r.tag}
                      </span>
                    </td>

                    <td className="px-2 py-1.5 text-right whitespace-nowrap">
                      <input
                        type="text"
                        inputMode="numeric"
                        value={formatIntInput(r.hpp)}
                        placeholder="-"
                        onChange={(e) => handleUpdateHpp(r.entry, e.target.value)}
                        className="w-28 px-2 py-1 rounded-lg text-right font-mono-num text-xs bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 focus:border-[#5E5CE6] text-[#3B2314] dark:text-slate-100 outline-none"
                      />
                    </td>

                    <td className="px-3 py-2 text-right font-mono-num whitespace-nowrap text-[#3B2314] dark:text-slate-200">
                      {r.hargaJualExist > 0 ? formatIDR(r.hargaJualExist) : '-'}
                    </td>

                    <td className="px-2 py-1.5 text-right whitespace-nowrap bg-indigo-50/35 dark:bg-indigo-950/20">
                      <input
                        type="text"
                        inputMode="numeric"
                        value={formatIntInput(r.hargaJualSuggest)}
                        placeholder="0"
                        onChange={(e) => handleUpdateSuggest(r.entry, e.target.value)}
                        className="w-28 px-2 py-1 rounded-lg text-right font-mono-num text-xs font-bold bg-white dark:bg-slate-900 border border-indigo-300 dark:border-indigo-700 focus:border-[#5E5CE6] dark:focus:border-[#F9A602] text-[#3B2314] dark:text-white outline-none"
                      />
                    </td>

                    <td className="px-2 py-1.5 text-right whitespace-nowrap">
                      <input
                        type="text"
                        inputMode="numeric"
                        value={formatIntInput(r.hargaPromo)}
                        placeholder="-"
                        onChange={(e) => handleUpdatePromo(r.entry, e.target.value)}
                        className="w-24 px-2 py-1 rounded-lg text-right font-mono-num text-xs bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 focus:border-[#5E5CE6] text-slate-800 dark:text-slate-100 outline-none"
                      />
                    </td>

                    <td
                      className={`px-3 py-2 text-right font-mono-num font-bold whitespace-nowrap ${getMarginColorClass(
                        r.gmExistPct
                      )}`}
                      title={`Basis pajak: ${r.ppnStatus}`}
                    >
                      {fmtPct(r.gmExistPct)}
                    </td>

                    <td className="px-3 py-2 text-right font-mono-num whitespace-nowrap bg-indigo-50/35 dark:bg-indigo-950/20">
                      <div className={`font-bold ${getMarginColorClass(r.gmSuggestPct)}`}>
                        {fmtPct(r.gmSuggestPct)}
                      </div>
                      {r.gmDeltaPp !== null && Math.abs(r.gmDeltaPp) >= 0.01 && (
                        <div
                          className={`text-[10px] font-semibold ${
                            r.gmDeltaPp >= 0
                              ? 'text-emerald-600 dark:text-emerald-400'
                              : 'text-rose-600 dark:text-rose-400'
                          }`}
                        >
                          {r.gmDeltaPp >= 0 ? '+' : ''}
                          {r.gmDeltaPp.toFixed(2)} pp
                        </div>
                      )}
                    </td>

                    <td
                      className={`px-3 py-2 text-right font-mono-num font-bold whitespace-nowrap ${getMarginColorClass(
                        r.gmPromoPct
                      )}`}
                    >
                      {fmtPct(r.gmPromoPct)}
                    </td>

                    <td className="px-2 py-2 text-center">
                      <button
                        type="button"
                        onClick={() => handleRemoveEntry(r)}
                        className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 cursor-pointer"
                        title="Hapus baris"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
          {resolvedRows.length > 0 && (
            <tfoot>
              <tr className="bg-[#FAF6EF] dark:bg-slate-900 border-t-2 border-[#E6DCC6] dark:border-slate-700 font-bold text-[#3B2314] dark:text-white">
                <td colSpan={7} className="px-3 py-2 text-xs">
                  Rata-rata ({resolvedRows.length} SKU)
                </td>
                <td className={`px-3 py-2 text-right font-mono-num ${getMarginColorClass(summaryAvg.gmExist)}`}>
                  {fmtPct(summaryAvg.gmExist)}
                </td>
                <td
                  className={`px-3 py-2 text-right font-mono-num bg-indigo-50/35 dark:bg-indigo-950/20 ${getMarginColorClass(
                    summaryAvg.gmSuggest
                  )}`}
                >
                  {fmtPct(summaryAvg.gmSuggest)}
                </td>
                <td className={`px-3 py-2 text-right font-mono-num ${getMarginColorClass(summaryAvg.gmPromo)}`}>
                  {fmtPct(summaryAvg.gmPromo)}
                </td>
                <td />
              </tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
};
