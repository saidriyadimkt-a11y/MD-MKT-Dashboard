import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Calculator,
  ChevronDown,
  Filter,
  Package,
  RotateCcw,
  Search,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import type { Product } from '../../types/retail';
import { formatIDR } from '../../utils/formatters';
import {
  JwpScheduleRow,
  PurchaseOrderLine,
  ReceiveOrderLine,
  loadPurchaseOrderStore,
} from '../../utils/purchaseOrderEngine';
import {
  BranchStockStatus,
  ProductBranchStockItem,
  ProductViewPromoHit,
  ProductViewSpecsMap,
  buildProductViewLiveIndices,
  computeMarginPct,
  loadLatestPromoIndex,
  loadProductViewSpecs,
  resolveProductViewData,
  searchProductsForProductView,
} from '../../utils/productViewEngine';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  MASTER_WHOLESALE_PRICE_UPDATED_EVENT,
  MasterWholesalePriceStore,
  WHOLESALE_CONFIG_UPDATED_EVENT,
  WHOLESALE_RULE_LEVEL_LABELS,
  WHOLESALE_TIERS,
  WholesalePricingConfig,
  buildMasterWholesalePriceLookup,
  buildWholesaleRuleLookupIndex,
  computeWholesaleRow,
  hydrateMasterWholesalePrices,
  hydrateWholesalePricingConfig,
  lookupMasterWholesalePrice,
  readMasterWholesalePricesSync,
  readWholesalePricingConfigSync,
} from '../../utils/wholesalePricing';

type StoreTableColKey =
  | 'branchCode'
  | 'branchName'
  | 'minor'
  | 'pkm'
  | 'qty'
  | 'selisih'
  | 'statusStok';

type SortDirection = 'asc' | 'desc' | null;

type StoreColumnFilters = Record<StoreTableColKey, string[]>;

const EMPTY_STORE_FILTERS: StoreColumnFilters = {
  branchCode: [],
  branchName: [],
  minor: [],
  pkm: [],
  qty: [],
  selisih: [],
  statusStok: [],
};

const STORE_TABLE_COLS: ReadonlyArray<{
  key: StoreTableColKey;
  label: string;
  shortLabel: string;
  align: 'left' | 'right' | 'center';
  isNumeric?: boolean;
  stickyLeftClass?: string;
  minWidthClass: string;
}> = [
  {
    key: 'branchCode',
    label: 'Kode Toko',
    shortLabel: 'Kode',
    align: 'left',
    stickyLeftClass: 'sticky left-0',
    minWidthClass: 'w-[120px] min-w-[120px]',
  },
  {
    key: 'branchName',
    label: 'Nama Toko / Cabang',
    shortLabel: 'Cabang',
    align: 'left',
    stickyLeftClass: 'sticky left-[120px]',
    minWidthClass: 'w-[220px] min-w-[200px]',
  },
  {
    key: 'minor',
    label: 'MINOR',
    shortLabel: 'MINOR',
    align: 'right',
    isNumeric: true,
    minWidthClass: 'min-w-[110px]',
  },
  {
    key: 'pkm',
    label: 'PKM',
    shortLabel: 'PKM',
    align: 'right',
    isNumeric: true,
    minWidthClass: 'min-w-[110px]',
  },
  {
    key: 'qty',
    label: 'STOK',
    shortLabel: 'STOK',
    align: 'right',
    isNumeric: true,
    minWidthClass: 'min-w-[115px]',
  },
  {
    key: 'selisih',
    label: 'Selisih (Stok vs PKM)',
    shortLabel: 'Selisih',
    align: 'right',
    isNumeric: true,
    minWidthClass: 'min-w-[165px]',
  },
  {
    key: 'statusStok',
    label: 'Status Stok',
    shortLabel: 'Status',
    align: 'center',
    minWidthClass: 'min-w-[145px]',
  },
];

function fmtQty(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  const hasDec = Math.abs(val - Math.round(val)) > 0.005;
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: hasDec ? 2 : 0,
    maximumFractionDigits: hasDec ? 2 : 0,
  });
}

function fmtSignedQty(val: number): string {
  if (!Number.isFinite(val)) return '-';
  const prefix = val > 0 ? '+' : '';
  return `${prefix}${fmtQty(val)}`;
}

function fmtPct(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return `${val.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function getRowColFilterValue(row: ProductBranchStockItem, col: StoreTableColKey): string {
  switch (col) {
    case 'branchCode':
      return (row.branchCode || '-').trim();
    case 'branchName':
      return (row.branchName || '-').trim();
    case 'minor':
      return fmtQty(row.minor);
    case 'pkm':
      return fmtQty(row.pkm);
    case 'qty':
      return fmtQty(row.qty);
    case 'selisih':
      return fmtSignedQty(row.selisih);
    case 'statusStok':
      return row.statusStok;
  }
}

function getStatusBadgeClass(status: BranchStockStatus): string {
  if (status === 'Perlu Order') {
    return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800';
  }
  if (status === 'Overstock') {
    return 'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800';
  }
  return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800';
}

function getMarginColorClass(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return 'text-slate-400 dark:text-slate-500';
  if (val < 15) return 'text-rose-600 dark:text-rose-400';
  if (val < 25) return 'text-amber-600 dark:text-amber-400';
  return 'text-emerald-700 dark:text-emerald-400';
}

export const ProductView: React.FC = () => {
  const {
    products,
    accessibleBranches: branches,
    dailyStockSnapshots,
    transactions,
    ensureFullProductDailyPrices,
  } = useRetailStore();

  // Header Product Picker Dropdown State
  const [selectedProductId, setSelectedProductId] = useState<string>('');
  const [pickerOpen, setPickerOpen] = useState<boolean>(false);
  const [pickerSearch, setPickerSearch] = useState<string>('');
  const [pickerHighlightIdx, setPickerHighlightIdx] = useState<number>(0);

  // Interactive Margin Simulation State
  const [simOpen, setSimOpen] = useState<boolean>(false);
  const [simHargaBeli, setSimHargaBeli] = useState<string>('');
  const [simHargaJual, setSimHargaJual] = useState<string>('');
  const [simHargaPromo, setSimHargaPromo] = useState<string>('');

  // Store Detail Table Search, Sort & Excel-Style Column Filters
  const [branchSearch, setBranchSearch] = useState<string>('');
  const [sortCol, setSortCol] = useState<StoreTableColKey | null>(null);
  const [sortDir, setSortDir] = useState<SortDirection>(null);
  const [colFilters, setColFilters] = useState<StoreColumnFilters>(EMPTY_STORE_FILTERS);
  const [openFilterPopover, setOpenFilterPopover] = useState<{
    col: StoreTableColKey;
    top: number;
    left: number;
  } | null>(null);

  // Live Cross-Module Stores
  const [poLines, setPoLines] = useState<PurchaseOrderLine[]>([]);
  const [roLines, setRoLines] = useState<ReceiveOrderLine[]>([]);
  const [jwpRows, setJwpRows] = useState<JwpScheduleRow[]>([]);
  const [specsMap, setSpecsMap] = useState<ProductViewSpecsMap>({});
  const [promoByItem, setPromoByItem] = useState<Map<string, ProductViewPromoHit>>(() => new Map());
  const [wholesaleConfig, setWholesaleConfig] = useState<WholesalePricingConfig>(() =>
    readWholesalePricingConfigSync()
  );
  const [masterWholesaleStore, setMasterWholesaleStore] = useState<MasterWholesalePriceStore>(() =>
    readMasterWholesalePricesSync()
  );

  const pickerRef = useRef<HTMLDivElement | null>(null);
  const pickerInputRef = useRef<HTMLInputElement | null>(null);
  const filterTriggerRefs = useRef<Partial<Record<StoreTableColKey, HTMLButtonElement | null>>>({});

  // Hydrate latest live sources once on mount
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      const [, poStore, specs, promoIdx, loadedWConfig, loadedMasterGrs] = await Promise.all([
        ensureFullProductDailyPrices().catch(() => {}),
        loadPurchaseOrderStore().catch(() => ({ jwp: [], po: [], ro: [], kendala: {} })),
        loadProductViewSpecs().catch(() => ({})),
        loadLatestPromoIndex().catch(() => ({ byItemCode: new Map(), scannedPeriods: [] })),
        hydrateWholesalePricingConfig().catch(() => readWholesalePricingConfigSync()),
        hydrateMasterWholesalePrices().catch(() => readMasterWholesalePricesSync()),
      ]);
      if (cancelled) return;
      setPoLines(poStore.po);
      setRoLines(poStore.ro);
      setJwpRows(poStore.jwp);
      setSpecsMap(specs);
      setPromoByItem(promoIdx.byItemCode);
      setWholesaleConfig(loadedWConfig);
      setMasterWholesaleStore(loadedMasterGrs);
    })();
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
      cancelled = true;
      window.removeEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
      window.removeEventListener(WHOLESALE_CONFIG_UPDATED_EVENT, onWholesaleConfigUpdated);
    };
  }, [ensureFullProductDailyPrices]);

  // Default to first available product so the detail sheet & table render immediately
  useEffect(() => {
    if (!selectedProductId && products.length > 0) {
      setSelectedProductId(products[0].id);
    }
  }, [products, selectedProductId]);

  // Close product picker on outside click / Escape
  useEffect(() => {
    if (!pickerOpen) return;
    const raf = window.setTimeout(() => pickerInputRef.current?.focus(), 20);
    const onDown = (e: MouseEvent) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target as Node)) {
        setPickerOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setPickerOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      window.clearTimeout(raf);
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [pickerOpen]);

  const liveIndices = useMemo(
    () =>
      buildProductViewLiveIndices({
        dailyStockSnapshots,
        transactions,
        poLines,
        roLines,
        jwpRows,
      }),
    [dailyStockSnapshots, transactions, poLines, roLines, jwpRows]
  );

  const pickerResults = useMemo(
    () => searchProductsForProductView(products, specsMap, pickerSearch, 60),
    [products, specsMap, pickerSearch]
  );

  const selectedProduct = useMemo(() => {
    if (!selectedProductId) return products[0] ?? null;
    return products.find((p) => p.id === selectedProductId) ?? products[0] ?? null;
  }, [products, selectedProductId]);

  const resolved = useMemo(() => {
    if (!selectedProduct) return null;
    return resolveProductViewData({
      product: selectedProduct,
      branches,
      selectedBranchId: 'all',
      indices: liveIndices,
      specsMap,
      promoByItem,
    });
  }, [selectedProduct, branches, liveIndices, specsMap, promoByItem]);

  // Sync simulation inputs whenever selected product changes
  useEffect(() => {
    if (!resolved) return;
    setSimHargaBeli(resolved.hargaBeli > 0 ? String(Math.round(resolved.hargaBeli)) : '0');
    setSimHargaJual(resolved.hargaJual > 0 ? String(Math.round(resolved.hargaJual)) : '0');
    const defaultPromoPrice =
      resolved.hargaPromo > 0
        ? Math.round(resolved.hargaPromo)
        : resolved.hargaJual > 0
          ? Math.round(resolved.hargaJual * 0.9)
          : 0;
    setSimHargaPromo(defaultPromoPrice > 0 ? String(defaultPromoPrice) : '');
  }, [resolved?.product.id, resolved?.hargaBeli, resolved?.hargaJual, resolved?.hargaPromo]);

  const handleSelectProduct = useCallback((p: Product) => {
    setSelectedProductId(p.id);
    setPickerOpen(false);
    setPickerSearch('');
    setPickerHighlightIdx(0);
    setColFilters(EMPTY_STORE_FILTERS);
    setBranchSearch('');
    setOpenFilterPopover(null);
  }, []);

  const handlePickerKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setPickerHighlightIdx((prev) => Math.min(pickerResults.length - 1, prev + 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setPickerHighlightIdx((prev) => Math.max(0, prev - 1));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      const target = pickerResults[Math.min(pickerHighlightIdx, pickerResults.length - 1)];
      if (target) handleSelectProduct(target);
    }
  };

  // Real-time Simulation Values (falls back to actual when simulation panel is closed)
  const parseInputNum = (raw: string): number => {
    const clean = raw.replace(/[^\d.]/g, '');
    const n = Number(clean);
    return Number.isFinite(n) && n >= 0 ? n : 0;
  };

  const effectivePrices = useMemo(() => {
    if (!resolved) {
      return {
        hargaBeli: 0,
        hargaJual: 0,
        hargaPromo: 0,
        gmPct: null as number | null,
        gmPromoPct: null as number | null,
        isSimulated: false,
        gmDeltaPp: null as number | null,
        gmPromoDeltaPp: null as number | null,
      };
    }

    if (!simOpen) {
      return {
        hargaBeli: resolved.hargaBeli,
        hargaJual: resolved.hargaJual,
        hargaPromo: resolved.hargaPromo,
        gmPct: resolved.gmPct,
        gmPromoPct: resolved.gmPromoPct,
        isSimulated: false,
        gmDeltaPp: null as number | null,
        gmPromoDeltaPp: null as number | null,
      };
    }

    const sBeli = parseInputNum(simHargaBeli);
    const sJual = parseInputNum(simHargaJual);
    const sPromo = simHargaPromo.trim() !== '' ? parseInputNum(simHargaPromo) : 0;
    const sGm = computeMarginPct(sBeli, sJual, resolved.ppnStatus);
    const sGmPromo = sPromo > 0 ? computeMarginPct(sBeli, sPromo, resolved.ppnStatus) : null;
    const gmDeltaPp =
      sGm !== null && resolved.gmPct !== null ? sGm - resolved.gmPct : null;
    const gmPromoDeltaPp =
      sGmPromo !== null && resolved.gmPromoPct !== null
        ? sGmPromo - resolved.gmPromoPct
        : null;

    return {
      hargaBeli: sBeli,
      hargaJual: sJual,
      hargaPromo: sPromo,
      gmPct: sGm,
      gmPromoPct: sGmPromo,
      isSimulated: true,
      gmDeltaPp,
      gmPromoDeltaPp,
    };
  }, [resolved, simOpen, simHargaBeli, simHargaJual, simHargaPromo]);

  const handleResetSimulation = () => {
    if (!resolved) return;
    setSimHargaBeli(resolved.hargaBeli > 0 ? String(Math.round(resolved.hargaBeli)) : '0');
    setSimHargaJual(resolved.hargaJual > 0 ? String(Math.round(resolved.hargaJual)) : '0');
    setSimHargaPromo(
      resolved.hargaPromo > 0
        ? String(Math.round(resolved.hargaPromo))
        : resolved.hargaJual > 0
          ? String(Math.round(resolved.hargaJual * 0.9))
          : ''
    );
  };

  // ==================== STORE STOCK TABLE: CASCADING FILTER, SEARCH & SORT ====================

  const baseStoreRows = resolved?.stokByBranch ?? [];

  const matchesColFilters = useCallback(
    (row: ProductBranchStockItem, ignoreCol?: StoreTableColKey): boolean => {
      for (const colMeta of STORE_TABLE_COLS) {
        const key = colMeta.key;
        if (key === ignoreCol) continue;
        const selected = colFilters[key];
        if (selected.length === 0) continue;
        const val = getRowColFilterValue(row, key);
        if (!selected.includes(val)) return false;
      }
      return true;
    },
    [colFilters]
  );

  // Branch search + cascading filter options per column
  const searchFilteredRows = useMemo(() => {
    const q = branchSearch.trim().toLowerCase();
    if (!q) return baseStoreRows;
    return baseStoreRows.filter(
      (r) =>
        r.branchCode.toLowerCase().includes(q) ||
        r.branchName.toLowerCase().includes(q) ||
        r.statusStok.toLowerCase().includes(q)
    );
  }, [baseStoreRows, branchSearch]);

  const filterOptionsByCol = useMemo(() => {
    const out = {} as Record<StoreTableColKey, ExcelFilterOption[]>;
    for (const colMeta of STORE_TABLE_COLS) {
      const key = colMeta.key;
      const counts = new Map<string, number>();
      for (const row of searchFilteredRows) {
        if (!matchesColFilters(row, key)) continue;
        const val = getRowColFilterValue(row, key);
        counts.set(val, (counts.get(val) || 0) + 1);
      }
      const entries = Array.from(counts.entries());
      if (colMeta.isNumeric) {
        entries.sort((a, b) => {
          const na = Number(a[0].replace(/\./g, '').replace(',', '.').replace('+', ''));
          const nb = Number(b[0].replace(/\./g, '').replace(',', '.').replace('+', ''));
          if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
          return a[0].localeCompare(b[0], 'id-ID');
        });
      } else if (key === 'statusStok') {
        const rank: Record<string, number> = { 'Perlu Order': 0, 'Stok Aman': 1, Overstock: 2 };
        entries.sort((a, b) => (rank[a[0]] ?? 9) - (rank[b[0]] ?? 9));
      } else {
        entries.sort((a, b) => a[0].localeCompare(b[0], 'id-ID'));
      }
      out[key] = entries.map(([val, count]) => ({
        value: val,
        label: val,
        rightText: count,
      }));
    }
    return out;
  }, [searchFilteredRows, matchesColFilters]);

  const displayedStoreRows = useMemo(() => {
    const filtered = searchFilteredRows.filter((row) => matchesColFilters(row));
    if (!sortCol || !sortDir) return filtered;
    const mul = sortDir === 'asc' ? 1 : -1;
    return filtered.slice().sort((a, b) => {
      switch (sortCol) {
        case 'branchCode':
          return a.branchCode.localeCompare(b.branchCode, 'id-ID') * mul;
        case 'branchName':
          return a.branchName.localeCompare(b.branchName, 'id-ID') * mul;
        case 'minor':
          return (a.minor - b.minor) * mul;
        case 'pkm':
          return (a.pkm - b.pkm) * mul;
        case 'qty':
          return (a.qty - b.qty) * mul;
        case 'selisih':
          return (a.selisih - b.selisih) * mul;
        case 'statusStok': {
          const rank: Record<BranchStockStatus, number> = {
            'Perlu Order': 0,
            'Stok Aman': 1,
            Overstock: 2,
          };
          return (rank[a.statusStok] - rank[b.statusStok]) * mul;
        }
      }
    });
  }, [searchFilteredRows, matchesColFilters, sortCol, sortDir]);

  const storeTotals = useMemo(() => {
    let minor = 0;
    let pkm = 0;
    let qty = 0;
    let selisih = 0;
    let perluOrder = 0;
    let aman = 0;
    let overstock = 0;
    for (const r of displayedStoreRows) {
      minor += r.minor;
      pkm += r.pkm;
      qty += r.qty;
      selisih += r.selisih;
      if (r.statusStok === 'Perlu Order') perluOrder += 1;
      else if (r.statusStok === 'Overstock') overstock += 1;
      else aman += 1;
    }
    return { minor, pkm, qty, selisih, perluOrder, aman, overstock };
  }, [displayedStoreRows]);

  const activeFilterCount = useMemo(
    () => STORE_TABLE_COLS.reduce((sum, c) => sum + (colFilters[c.key].length > 0 ? 1 : 0), 0),
    [colFilters]
  );
  const hasAnyTableFilterOrSort =
    activeFilterCount > 0 || branchSearch.trim().length > 0 || sortCol !== null;

  const handleToggleSort = (col: StoreTableColKey) => {
    if (sortCol !== col) {
      setSortCol(col);
      setSortDir('asc');
    } else if (sortDir === 'asc') {
      setSortDir('desc');
    } else {
      setSortCol(null);
      setSortDir(null);
    }
  };

  const handleOpenColFilter = (col: StoreTableColKey, triggerEl: HTMLButtonElement | null) => {
    if (openFilterPopover?.col === col) {
      setOpenFilterPopover(null);
      return;
    }
    const rect = triggerEl?.getBoundingClientRect();
    setOpenFilterPopover({
      col,
      top: rect ? rect.bottom + 6 : 200,
      left: rect ? rect.left : 200,
    });
  };

  const handleResetAllTableFilters = () => {
    setColFilters(EMPTY_STORE_FILTERS);
    setBranchSearch('');
    setSortCol(null);
    setSortDir(null);
    setOpenFilterPopover(null);
  };

  const getPillLabel = (col: (typeof STORE_TABLE_COLS)[number]): string => {
    const sel = colFilters[col.key];
    if (sel.length === 0) return `${col.shortLabel}: Semua`;
    if (sel.length === 1) return `${col.shortLabel}: ${sel[0]}`;
    return `${col.shortLabel} (${sel.length})`;
  };

  // ==================== WHOLESALE PRICING (MASTER H.GRS + 6 RANGE BELANJA) ====================

  const masterWholesaleLookup = useMemo(
    () => buildMasterWholesalePriceLookup(masterWholesaleStore),
    [masterWholesaleStore]
  );

  const wholesaleRuleIndex = useMemo(
    () => buildWholesaleRuleLookupIndex(wholesaleConfig.specialRules),
    [wholesaleConfig.specialRules]
  );

  const wholesaleComputed = useMemo(() => {
    if (!resolved || !selectedProduct) return null;
    const masterGrs =
      lookupMasterWholesalePrice(resolved.itemCode, masterWholesaleLookup) ||
      lookupMasterWholesalePrice(selectedProduct.sku, masterWholesaleLookup);
    const computed = computeWholesaleRow(
      {
        itemCode: resolved.itemCode,
        itemName: resolved.itemName,
        dept: selectedProduct.dept || '',
        subdept: selectedProduct.subdept || '',
        category: selectedProduct.category || '',
        subcategory: selectedProduct.subcategory || '',
        hpp: effectivePrices.hargaBeli,
        sellPrice: effectivePrices.hargaJual,
        masterWholesalePrice: masterGrs,
      },
      wholesaleConfig,
      wholesaleRuleIndex
    );
    const gmGrosirPct =
      masterGrs > 0
        ? computeMarginPct(effectivePrices.hargaBeli, masterGrs, resolved.ppnStatus)
        : null;
    return {
      ...computed,
      gmGrosirPct,
    };
  }, [
    resolved,
    selectedProduct,
    effectivePrices.hargaBeli,
    effectivePrices.hargaJual,
    masterWholesaleLookup,
    wholesaleConfig,
    wholesaleRuleIndex,
  ]);

  // ==================== 2-COLUMN SYMMETRIC MASTER DATA ROWS (10 ROWS × 2 COLS) ====================

  const masterRows = useMemo(() => {
    if (!resolved) return [];
    const promoBaseText = effectivePrices.isSimulated
      ? effectivePrices.hargaPromo > 0
        ? `Simulasi Harga Promo · ${formatIDR(effectivePrices.hargaPromo)}`
        : 'Tidak Ada Promo'
      : resolved.promoActive
        ? resolved.hargaPromo > 0
          ? `${resolved.promoLabel} (${formatIDR(resolved.hargaPromo)})`
          : resolved.promoLabel
        : '-';

    const promoPeriodeNote =
      resolved.promoActive && resolved.promoPeriode && resolved.promoPeriode !== '-'
        ? `Periode: ${resolved.promoPeriode}`
        : '';

    const masterGrsPrice = wholesaleComputed?.masterWholesalePrice ?? 0;
    const gmGrosirPct = wholesaleComputed?.gmGrosirPct ?? null;
    const skemaGrosirLabel = wholesaleComputed?.matchedRule
      ? wholesaleComputed.matchedRule.mode === 'markup_from_wholesale'
        ? `Di Atas H.Grs (+${wholesaleComputed.matchedRule.wholesaleMarkupPct ?? 0}% · Min ≥${wholesaleComputed.matchedRule.minQty ?? 1} pcs)`
        : `Potongan Range (${WHOLESALE_RULE_LEVEL_LABELS[wholesaleComputed.matchedRule.level]}: ${wholesaleComputed.matchedRule.label})`
      : 'Tanpa Potongan (0%)';

    return [
      {
        leftLabel: 'ITEM CODE',
        leftValue: resolved.itemCode,
        leftMono: true,
        rightLabel: 'BARCODE',
        rightValue: resolved.barcode,
        rightMono: true,
      },
      {
        leftLabel: 'ITEM NAME',
        leftValue: resolved.itemName,
        rightLabel: 'DIVISI',
        rightValue: resolved.divisi,
      },
      {
        leftLabel: 'TAG',
        leftValue: resolved.roleGroup ? `${resolved.tag} (${resolved.roleGroup})` : resolved.tag,
        rightLabel: 'DEPARTMENT',
        rightValue: resolved.department,
      },
      {
        leftLabel: 'MPKM',
        leftValue: fmtQty(resolved.mpkm),
        leftMono: true,
        rightLabel: 'CATEGORY',
        rightValue: resolved.category,
      },
      {
        leftLabel: 'PPN',
        leftValue: resolved.ppnStatus,
        leftBadge: true,
        rightLabel: 'SUB CATEGORY',
        rightValue: resolved.subCategory,
      },
      {
        leftLabel: 'H. BELI',
        leftValue: effectivePrices.hargaBeli > 0 ? formatIDR(effectivePrices.hargaBeli) : '-',
        leftMono: true,
        leftHighlightSim: effectivePrices.isSimulated,
        rightLabel: 'SUPPLIER',
        rightValue: resolved.supplier,
      },
      {
        leftLabel: 'H. JUAL',
        leftValue: effectivePrices.hargaJual > 0 ? formatIDR(effectivePrices.hargaJual) : '-',
        leftMono: true,
        leftHighlightSim: effectivePrices.isSimulated,
        rightLabel: 'TOTAL STOK',
        rightValue: `${fmtQty(resolved.stokTotal)} ${resolved.baseUom}`,
        rightMono: true,
      },
      {
        leftLabel: 'GM%',
        leftValue: fmtPct(effectivePrices.gmPct),
        leftMono: true,
        leftColorClass: getMarginColorClass(effectivePrices.gmPct),
        leftDeltaPp: effectivePrices.gmDeltaPp,
        rightLabel: 'HARGA GROSIR',
        rightValue: masterGrsPrice > 0 ? formatIDR(masterGrsPrice) : '-',
        rightMono: true,
      },
      {
        leftLabel: 'PROMO',
        leftValue: promoBaseText,
        leftSubNote: promoPeriodeNote,
        leftHighlightSim: effectivePrices.isSimulated && effectivePrices.hargaPromo > 0,
        isPromoLeft: true,
        rightLabel: 'GM% GROSIR',
        rightValue: fmtPct(gmGrosirPct),
        rightMono: true,
        rightColorClass: getMarginColorClass(gmGrosirPct),
      },
      {
        leftLabel: 'GM% PROMO',
        leftValue: fmtPct(effectivePrices.gmPromoPct),
        leftMono: true,
        leftColorClass: getMarginColorClass(effectivePrices.gmPromoPct),
        leftDeltaPp: effectivePrices.gmPromoDeltaPp,
        rightLabel: 'SKEMA GROSIR',
        rightValue: skemaGrosirLabel,
      },
    ];
  }, [resolved, effectivePrices, wholesaleComputed]);

  return (
    <div className="space-y-4">
      {/* 1. CLEAN PAGE HEADER: Title Only + Right Product Picker Dropdown & Simulasi Margin */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <h1 className="font-display text-xl sm:text-2xl font-bold text-[#3B2314] dark:text-white tracking-tight flex items-center gap-2.5">
          <span className="w-8 h-8 rounded-xl bg-[#F9A602]/10 dark:bg-[#F9A602]/20 text-[#F9A602] dark:text-indigo-300 inline-flex items-center justify-center shrink-0">
            <Package className="w-4 h-4" />
          </span>
          <span>View Product Detail</span>
        </h1>

        <div className="flex flex-wrap items-center gap-2.5">
          <TableRefreshButton size="sm" />
          {/* Searchable Product Selector Dropdown */}
          <div ref={pickerRef} className="relative w-full sm:w-[320px] md:w-[360px]">
            <button
              type="button"
              onClick={() => {
                setPickerOpen((prev) => !prev);
                setPickerHighlightIdx(0);
              }}
              className={`w-full flex items-center justify-between gap-2 px-3.5 py-2 rounded-xl border text-left transition-colors cursor-pointer ${
                pickerOpen
                  ? 'border-[#F9A602] bg-indigo-50/60 dark:bg-indigo-950/40 ring-2 ring-[#F9A602]/20'
                  : 'border-[#E6DCC6] dark:border-slate-700 bg-white dark:bg-slate-900 hover:border-[#F9A602]/60'
              }`}
            >
              <div className="flex items-center gap-2 min-w-0">
                <Search className="w-3.5 h-3.5 text-[#F9A602] shrink-0" />
                {selectedProduct ? (
                  <span className="text-xs font-semibold text-slate-800 dark:text-slate-100 truncate">
                    <span className="font-mono-num text-[#F9A602] dark:text-indigo-300 mr-1.5">
                      {selectedProduct.itemCode || selectedProduct.sku}
                    </span>
                    {selectedProduct.name}
                  </span>
                ) : (
                  <span className="text-xs text-slate-400 truncate">Pilih SKU / Produk...</span>
                )}
              </div>
              <ChevronDown
                className={`w-4 h-4 text-slate-400 shrink-0 transition-transform ${
                  pickerOpen ? 'rotate-180 text-[#F9A602]' : ''
                }`}
              />
            </button>

            {pickerOpen && (
              <div className="absolute right-0 left-0 top-full mt-1.5 z-50 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl overflow-hidden">
                <div className="p-2 border-b border-slate-100 dark:border-slate-800">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      ref={pickerInputRef}
                      type="text"
                      value={pickerSearch}
                      onChange={(e) => {
                        setPickerSearch(e.target.value);
                        setPickerHighlightIdx(0);
                      }}
                      onKeyDown={handlePickerKeyDown}
                      placeholder="Cari Item Code, Item Name, atau Barcode..."
                      className="w-full pl-8 pr-7 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-slate-900 dark:text-slate-100 focus:outline-none focus:border-[#F9A602]"
                    />
                    {pickerSearch && (
                      <button
                        type="button"
                        onClick={() => {
                          setPickerSearch('');
                          setPickerHighlightIdx(0);
                        }}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 cursor-pointer"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>

                <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
                  {pickerResults.length === 0 ? (
                    <div className="px-4 py-5 text-center text-xs text-slate-400">
                      SKU tidak ditemukan.
                    </div>
                  ) : (
                    pickerResults.map((p, idx) => {
                      const code = p.itemCode || p.sku;
                      const isCurrent = selectedProduct?.id === p.id;
                      const isHighlighted = idx === pickerHighlightIdx;
                      return (
                        <button
                          key={p.id}
                          type="button"
                          onMouseEnter={() => setPickerHighlightIdx(idx)}
                          onClick={() => handleSelectProduct(p)}
                          className={`w-full px-3 py-2 flex items-center justify-between gap-2 text-left transition-colors cursor-pointer ${
                            isHighlighted
                              ? 'bg-indigo-50/90 dark:bg-indigo-950/60'
                              : isCurrent
                                ? 'bg-slate-50 dark:bg-slate-800/70'
                                : 'hover:bg-slate-50 dark:hover:bg-slate-800/50'
                          }`}
                        >
                          <div className="min-w-0 flex-1">
                            <div className="flex items-center gap-1.5">
                              <span className="font-mono-num text-[11px] font-bold text-[#F9A602] dark:text-indigo-300 shrink-0">
                                {code}
                              </span>
                              <span className="text-xs font-medium text-slate-800 dark:text-slate-100 truncate">
                                {p.name}
                              </span>
                            </div>
                            <div className="text-[10px] text-slate-400 truncate mt-0.5">
                              {p.subdept} · {p.category}
                            </div>
                          </div>
                          <span className="text-[11px] font-mono-num font-semibold text-slate-600 dark:text-slate-300 shrink-0">
                            {p.sellPrice > 0 ? formatIDR(p.sellPrice) : '-'}
                          </span>
                        </button>
                      );
                    })
                  )}
                </div>
              </div>
            )}
          </div>

          {/* Interactive Simulasi Margin Toggle Button */}
          <button
            type="button"
            disabled={!resolved}
            onClick={() => setSimOpen((prev) => !prev)}
            className={`inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-semibold border transition-all cursor-pointer disabled:opacity-50 ${
              simOpen
                ? 'bg-[#F9A602] border-[#F9A602] text-white shadow-sm'
                : 'bg-white dark:bg-slate-900 border-[#F9A602] text-[#F9A602] dark:text-indigo-300 hover:bg-indigo-50/80 dark:hover:bg-indigo-950/50'
            }`}
          >
            <Calculator className="w-3.5 h-3.5" />
            <span>Simulasi Margin</span>
          </button>
        </div>
      </div>

      {/* INTERACTIVE MARGIN SIMULATION BAR (real-time H. Beli, H. Jual, Harga Promo -> GM% & GM% Promo) */}
      {simOpen && resolved && (
        <div className="rounded-2xl bg-indigo-50/70 dark:bg-indigo-950/35 border border-[#F9A602]/40 p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Calculator className="w-4 h-4 text-[#F9A602] dark:text-indigo-300" />
              <span className="text-xs font-bold text-[#3B2314] dark:text-white">
                Mode Simulasi Margin Real-Time
              </span>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-white dark:bg-slate-900 border border-indigo-200 dark:border-indigo-800 text-[#F9A602] dark:text-indigo-300">
                Basis Pajak: {resolved.ppnStatus}
                {resolved.ppnStatus === 'PKP' ? ' (DPP = Harga ÷ 1,11)' : ' (DPP = Harga)'}
              </span>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleResetSimulation}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold text-[#F9A602] dark:text-indigo-300 hover:bg-white/80 dark:hover:bg-slate-900/70 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset Aktual</span>
              </button>
              <button
                type="button"
                onClick={() => setSimOpen(false)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 cursor-pointer"
                aria-label="Tutup simulasi margin"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
            <div>
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                H. Beli Simulasi (Rp)
              </label>
              <input
                type="number"
                min={0}
                step={100}
                value={simHargaBeli}
                onChange={(e) => setSimHargaBeli(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-indigo-200 dark:border-indigo-800 bg-white dark:bg-slate-900 font-mono-num text-xs font-semibold text-slate-900 dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 focus:border-[#F9A602]"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                H. Jual Simulasi (Rp)
              </label>
              <input
                type="number"
                min={0}
                step={500}
                value={simHargaJual}
                onChange={(e) => setSimHargaJual(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-indigo-200 dark:border-indigo-800 bg-white dark:bg-slate-900 font-mono-num text-xs font-semibold text-slate-900 dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 focus:border-[#F9A602]"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                Harga Promo Simulasi (Rp)
              </label>
              <input
                type="number"
                min={0}
                step={500}
                value={simHargaPromo}
                onChange={(e) => setSimHargaPromo(e.target.value)}
                placeholder="Masukkan harga promo"
                className="w-full px-3 py-2 rounded-xl border border-indigo-200 dark:border-indigo-800 bg-white dark:bg-slate-900 font-mono-num text-xs font-semibold text-slate-900 dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 focus:border-[#F9A602]"
              />
            </div>

            <div className="rounded-xl bg-white dark:bg-slate-900 border border-indigo-200/80 dark:border-slate-700 px-3 py-2 flex flex-col justify-center">
              <span className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Hasil GM%
              </span>
              <div className="flex items-baseline gap-1.5 mt-0.5">
                <span
                  className={`text-sm font-mono-num font-bold ${getMarginColorClass(
                    effectivePrices.gmPct
                  )}`}
                >
                  {fmtPct(effectivePrices.gmPct)}
                </span>
                {effectivePrices.gmDeltaPp !== null &&
                  Math.abs(effectivePrices.gmDeltaPp) >= 0.01 && (
                    <span
                      className={`text-[10px] font-mono-num font-semibold ${
                        effectivePrices.gmDeltaPp >= 0
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-rose-600 dark:text-rose-400'
                      }`}
                    >
                      ({effectivePrices.gmDeltaPp >= 0 ? '+' : ''}
                      {effectivePrices.gmDeltaPp.toFixed(2)} pp)
                    </span>
                  )}
              </div>
            </div>

            <div className="rounded-xl bg-white dark:bg-slate-900 border border-indigo-200/80 dark:border-slate-700 px-3 py-2 flex flex-col justify-center">
              <span className="text-[10px] font-semibold uppercase tracking-wide text-slate-400">
                Hasil GM% Promo
              </span>
              <div className="flex items-baseline gap-1.5 mt-0.5">
                <span
                  className={`text-sm font-mono-num font-bold ${getMarginColorClass(
                    effectivePrices.gmPromoPct
                  )}`}
                >
                  {fmtPct(effectivePrices.gmPromoPct)}
                </span>
                {effectivePrices.gmPromoDeltaPp !== null &&
                  Math.abs(effectivePrices.gmPromoDeltaPp) >= 0.01 && (
                    <span
                      className={`text-[10px] font-mono-num font-semibold ${
                        effectivePrices.gmPromoDeltaPp >= 0
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-rose-600 dark:text-rose-400'
                      }`}
                    >
                      ({effectivePrices.gmPromoDeltaPp >= 0 ? '+' : ''}
                      {effectivePrices.gmPromoDeltaPp.toFixed(2)} pp)
                    </span>
                  )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 2. KARTU MASTER DATA PRODUK (2 KOLOM SIMETRIS — PROPORSIONAL & FONT SERAGAM) */}
      <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-800 overflow-hidden shadow-xs">
        <div className="px-4 py-2.5 bg-[#FAF6EF] dark:bg-slate-800/70 border-b border-[#E6DCC6] dark:border-slate-800 flex items-center justify-between gap-2">
          <span className="text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
            Master Data Produk
          </span>
          {effectivePrices.isSimulated && (
            <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-[#F9A602]/15 text-[#F9A602] dark:text-indigo-300">
              Menampilkan Nilai Simulasi Margin
            </span>
          )}
        </div>

        {!resolved ? (
          <div className="p-8 text-center text-xs text-slate-400">
            Belum ada data produk di Master Product.
          </div>
        ) : (
          <div className="divide-y divide-slate-200/80 dark:divide-slate-800">
            {masterRows.map((row) => {
              const isPromoLeft = Boolean('isPromoLeft' in row && row.isPromoLeft);
              return (
                <div
                  key={row.leftLabel}
                  className="grid grid-cols-1 md:grid-cols-2 bg-white dark:bg-[#151C2C]"
                >
                  {/* LEFT COLUMN CELL */}
                  <div
                    className={`flex items-baseline gap-3 px-4 py-2.5 md:border-r border-slate-200/90 dark:border-slate-800 ${
                      isPromoLeft ? 'bg-[#EFECE6]/90 dark:bg-slate-800/80' : ''
                    }`}
                  >
                    <div className="w-[128px] shrink-0 flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                      <span>{row.leftLabel}</span>
                      <span>:</span>
                    </div>
                    <div className="min-w-0 flex-1 flex flex-wrap items-baseline gap-2">
                      {'leftBadge' in row && row.leftBadge ? (
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-md text-xs font-bold border ${
                            row.leftValue === 'PKP'
                              ? 'bg-indigo-50 text-[#F9A602] border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800'
                              : 'bg-slate-100 text-slate-700 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700'
                          }`}
                        >
                          {row.leftValue}
                        </span>
                      ) : (
                        <span
                          className={`text-[13px] font-semibold leading-snug break-words ${
                            row.leftColorClass
                              ? row.leftColorClass
                              : row.leftHighlightSim
                                ? 'text-[#F9A602] dark:text-indigo-300'
                                : 'text-slate-900 dark:text-slate-100'
                          } ${row.leftMono ? 'font-mono-num' : ''}`}
                        >
                          {row.leftValue}
                        </span>
                      )}
                      {'leftSubNote' in row && row.leftSubNote && (
                        <span className="inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-medium bg-white/85 dark:bg-slate-900/70 border border-[#E6DCC6] dark:border-slate-700 text-[#5C4E0E] dark:text-amber-300">
                          {row.leftSubNote}
                        </span>
                      )}
                      {typeof row.leftDeltaPp === 'number' &&
                        Math.abs(row.leftDeltaPp) >= 0.01 && (
                          <span
                            className={`text-[11px] font-mono-num font-semibold ${
                              row.leftDeltaPp >= 0
                                ? 'text-emerald-600 dark:text-emerald-400'
                                : 'text-rose-600 dark:text-rose-400'
                            }`}
                          >
                            ({row.leftDeltaPp >= 0 ? '+' : ''}
                            {row.leftDeltaPp.toFixed(2)} pp)
                          </span>
                        )}
                    </div>
                  </div>

                  {/* RIGHT COLUMN CELL */}
                  <div className="flex items-baseline gap-3 px-4 py-2.5 border-t md:border-t-0 border-slate-100 dark:border-slate-800/70">
                    <div className="w-[128px] shrink-0 flex items-center justify-between text-xs font-semibold text-slate-500 dark:text-slate-400">
                      <span>{row.rightLabel}</span>
                      <span>:</span>
                    </div>
                    <div className="min-w-0 flex-1">
                      <span
                        className={`text-[13px] font-semibold leading-snug break-words ${
                          'rightColorClass' in row && row.rightColorClass
                            ? row.rightColorClass
                            : 'text-slate-900 dark:text-slate-100'
                        } ${row.rightMono ? 'font-mono-num' : ''}`}
                      >
                        {row.rightValue}
                      </span>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {/* 3. TABEL DETAIL STOK & PARAMETER PER TOKO (FREEZE PANES + SORT & EXCEL FILTER PER KOLOM) */}
      {resolved && (
        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-800 overflow-hidden shadow-xs">
          {/* Integrated Table Header Bar with Branch Search Input */}
          <div className="px-4 py-3 bg-[#FAF6EF] dark:bg-slate-800/70 border-b border-[#E6DCC6] dark:border-slate-800 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
            <div className="flex items-center gap-2">
              <span className="text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
                Detail Stok &amp; Parameter per Toko
              </span>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold bg-white dark:bg-slate-900 border border-[#E6DCC6] dark:border-slate-700 text-slate-600 dark:text-slate-300">
                {displayedStoreRows.length} / {baseStoreRows.length} Cabang
              </span>
            </div>

            {/* Integrated Branch Search Input inside Table Header */}
            <div className="relative w-full sm:w-72">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={branchSearch}
                onChange={(e) => setBranchSearch(e.target.value)}
                placeholder="Cari kode atau nama cabang..."
                className="w-full pl-8 pr-8 py-1.5 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-[#F9A602]"
              />
              {branchSearch && (
                <button
                  type="button"
                  onClick={() => setBranchSearch('')}
                  aria-label="Hapus pencarian cabang"
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          </div>

          {/* Standardized Excel-Style Filter Bar Strip above Table Header (AGENTS.md) */}
          <div className="px-4 py-2 bg-white dark:bg-[#151C2C] border-b border-slate-200/80 dark:border-slate-800 flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">
              <Filter className="w-3 h-3 text-[#F9A602]" />
              <span>Filter:</span>
            </span>

            {STORE_TABLE_COLS.map((col) => {
              const isActive =
                colFilters[col.key].length > 0 || openFilterPopover?.col === col.key;
              return (
                <button
                  key={col.key}
                  type="button"
                  onClick={(e) => handleOpenColFilter(col.key, e.currentTarget)}
                  className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl text-[11px] border transition-colors cursor-pointer ${
                    isActive
                      ? 'border-[#F9A602] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300 font-semibold'
                      : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-[#F9A602]/50'
                  }`}
                >
                  <span>{getPillLabel(col)}</span>
                  <ChevronDown className="w-3 h-3 opacity-70" />
                </button>
              );
            })}

            {hasAnyTableFilterOrSort && (
              <button
                type="button"
                onClick={handleResetAllTableFilters}
                className="ml-1 inline-flex items-center gap-1 px-2 py-1 rounded-lg text-[11px] font-semibold text-[#F9A602] dark:text-indigo-300 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 transition-colors cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset Filter</span>
              </button>
            )}
            <div className="ml-auto">
              <TableRefreshButton size="xs" />
            </div>
          </div>

          {/* Freeze Panes Scroll Container (Sticky Top Header, Sticky Left 2 Cols, Sticky Bottom Total Footer) */}
          <div className="relative max-h-[420px] overflow-auto">
            <table className="w-full border-separate border-spacing-0 text-xs">
              <thead>
                <tr>
                  {STORE_TABLE_COLS.map((col, idx) => {
                    const isSorted = sortCol === col.key && sortDir !== null;
                    const isFiltered = colFilters[col.key].length > 0;
                    const isStickyLeft = Boolean(col.stickyLeftClass);
                    const isLastStickyLeft = idx === 1;
                    const justifyClass =
                      col.align === 'right'
                        ? 'justify-end'
                        : col.align === 'center'
                          ? 'justify-center'
                          : 'justify-start';

                    return (
                      <th
                        key={col.key}
                        rowSpan={2}
                        className={`sticky top-0 ${
                          isStickyLeft ? `${col.stickyLeftClass} z-30` : 'z-20'
                        } ${col.minWidthClass} bg-[#F5F1E6] dark:bg-slate-800 border-b border-slate-300 dark:border-slate-700 px-3 py-2.5 whitespace-nowrap select-none ${
                          isLastStickyLeft
                            ? 'border-r border-slate-300 dark:border-slate-700 shadow-[3px_0_6px_-3px_rgba(0,0,0,0.14)]'
                            : ''
                        }`}
                      >
                        <div className={`flex items-center gap-1 ${justifyClass}`}>
                          {/* Direct Click Sort Trigger */}
                          <button
                            type="button"
                            onClick={() => handleToggleSort(col.key)}
                            title={`Urutkan berdasarkan ${col.label}`}
                            className={`inline-flex items-center gap-1 px-1 py-0.5 rounded-md font-bold transition-colors cursor-pointer ${
                              isSorted
                                ? 'text-[#F9A602] dark:text-indigo-300 bg-indigo-50/80 dark:bg-indigo-950/60'
                                : 'text-[#5C4E0E] dark:text-slate-200 hover:bg-black/5 dark:hover:bg-white/5'
                            }`}
                          >
                            <span>{col.label}</span>
                            {sortCol === col.key && sortDir === 'asc' ? (
                              <ArrowUp className="w-3.5 h-3.5 text-[#F9A602] dark:text-indigo-300 shrink-0" />
                            ) : sortCol === col.key && sortDir === 'desc' ? (
                              <ArrowDown className="w-3.5 h-3.5 text-[#F9A602] dark:text-indigo-300 shrink-0" />
                            ) : (
                              <ArrowUpDown className="w-3 h-3 opacity-45 shrink-0" />
                            )}
                          </button>

                          {/* Column Header Excel-Style Filter Trigger */}
                          <button
                            ref={(el) => {
                              filterTriggerRefs.current[col.key] = el;
                            }}
                            type="button"
                            onClick={(e) => handleOpenColFilter(col.key, e.currentTarget)}
                            title={`Filter ${col.label}`}
                            aria-label={`Filter ${col.label}`}
                            className={`inline-flex items-center gap-0.5 p-1 rounded-md transition-colors cursor-pointer ${
                              isFiltered || openFilterPopover?.col === col.key
                                ? 'text-[#F9A602] dark:text-indigo-300 bg-indigo-100/80 dark:bg-indigo-950/70'
                                : 'text-slate-400 hover:text-[#F9A602] hover:bg-black/5 dark:hover:bg-white/5'
                            }`}
                          >
                            <Filter
                              className={`w-3 h-3 ${isFiltered ? 'fill-current' : ''}`}
                            />
                            {isFiltered && (
                              <span className="text-[10px] font-mono-num font-bold">
                                {colFilters[col.key].length}
                              </span>
                            )}
                          </button>
                        </div>
                      </th>
                    );
                  })}

                  {/* Harga Jual Grosir (Master H.Grs) */}
                  <th
                    rowSpan={2}
                    title="Harga Jual Toko Grosir dari Master > Harga"
                    className="sticky top-0 z-20 min-w-[130px] bg-[#EFE9D8] dark:bg-slate-800/95 border-b border-l border-r border-slate-300 dark:border-slate-700 px-3 py-2 text-right font-bold text-[#5C4E0E] dark:text-amber-300 whitespace-nowrap select-none"
                  >
                    Harga Jual Grosir
                  </th>

                  {/* Harga Jual per Range Belanja (6 ranges) */}
                  <th
                    colSpan={WHOLESALE_TIERS.length}
                    className="sticky top-0 z-20 h-[28px] bg-[#F5F1E6] dark:bg-slate-800 border-b border-slate-300 dark:border-slate-700 px-3 py-1 text-center font-bold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap select-none"
                  >
                    Harga Jual per Range Belanja
                  </th>
                </tr>

                <tr>
                  {WHOLESALE_TIERS.map((tier) => {
                    const tierInfo = wholesaleComputed?.tiers[tier.key];
                    const subLabel =
                      tierInfo?.source === 'markup_from_wholesale'
                        ? `+${tierInfo.wholesaleMarkupPct ?? 0}% Grs`
                        : `-${tierInfo?.discountPct ?? wholesaleConfig.standardDiscounts[tier.key]}%`;
                    return (
                      <th
                        key={tier.key}
                        className="sticky top-[28px] z-20 min-w-[105px] bg-[#FAF6EC] dark:bg-slate-800/90 border-b border-r border-slate-300 dark:border-slate-700 px-2.5 py-1.5 text-right whitespace-nowrap select-none"
                      >
                        <div className="flex flex-col items-end leading-tight">
                          <span className="font-bold text-[#5C4E0E] dark:text-slate-200">
                            {tier.label}
                          </span>
                          <span
                            className={`text-[9px] font-mono-num ${
                              tierInfo?.source === 'markup_from_wholesale'
                                ? 'text-emerald-700 dark:text-emerald-400 font-semibold'
                                : 'text-[#7A6A22] dark:text-slate-400'
                            }`}
                          >
                            {subLabel}
                          </span>
                        </div>
                      </th>
                    );
                  })}
                </tr>
              </thead>

              <tbody>
                {displayedStoreRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={STORE_TABLE_COLS.length + 1 + WHOLESALE_TIERS.length}
                      className="px-4 py-8 text-center text-xs text-slate-400 bg-white dark:bg-[#151C2C]"
                    >
                      Tidak ada toko/cabang yang sesuai dengan pencarian atau filter.
                    </td>
                  </tr>
                ) : (
                  displayedStoreRows.map((row, idx) => {
                    const zebraBg =
                      idx % 2 === 1
                        ? 'bg-slate-50 dark:bg-slate-900/70'
                        : 'bg-white dark:bg-[#151C2C]';
                    const masterGrsPrice = wholesaleComputed?.masterWholesalePrice ?? 0;
                    return (
                      <tr
                        key={row.branchId}
                        className="group hover:bg-indigo-50/40 dark:hover:bg-indigo-950/25 transition-colors"
                      >
                        {/* Sticky Left Col 1: Kode Toko */}
                        <td
                          className={`sticky left-0 z-10 w-[120px] min-w-[120px] px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 font-mono-num font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap ${zebraBg} group-hover:bg-indigo-50/70 dark:group-hover:bg-slate-800`}
                        >
                          {row.branchCode}
                        </td>

                        {/* Sticky Left Col 2: Nama Toko / Cabang */}
                        <td
                          className={`sticky left-[120px] z-10 w-[220px] min-w-[200px] px-3 py-2.5 border-b border-r border-slate-200 dark:border-slate-700/80 font-semibold text-slate-900 dark:text-white whitespace-nowrap shadow-[3px_0_6px_-3px_rgba(0,0,0,0.12)] ${zebraBg} group-hover:bg-indigo-50/70 dark:group-hover:bg-slate-800`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="truncate">{row.branchName}</span>
                            {row.category === 'Warehouse' && (
                              <span className="px-1.5 py-0.5 rounded text-[9px] font-bold uppercase bg-slate-200/80 dark:bg-slate-700 text-slate-600 dark:text-slate-300 shrink-0">
                                DC
                              </span>
                            )}
                          </div>
                        </td>

                        {/* MINOR */}
                        <td
                          className={`px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap ${zebraBg}`}
                        >
                          {fmtQty(row.minor)}
                        </td>

                        {/* PKM */}
                        <td
                          className={`px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap ${zebraBg}`}
                        >
                          {fmtQty(row.pkm)}
                        </td>

                        {/* STOK */}
                        <td
                          className={`px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap ${zebraBg}`}
                        >
                          {fmtQty(row.qty)}
                        </td>

                        {/* Selisih (Stok vs PKM) */}
                        <td
                          className={`px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 text-right font-mono-num font-bold whitespace-nowrap ${zebraBg} ${
                            row.selisih < 0
                              ? 'text-rose-600 dark:text-rose-400'
                              : row.selisih > 0
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : 'text-slate-600 dark:text-slate-300'
                          }`}
                        >
                          {fmtSignedQty(row.selisih)}
                        </td>

                        {/* Status Stok */}
                        <td
                          className={`px-3 py-2.5 border-b border-slate-100 dark:border-slate-800/80 text-center whitespace-nowrap ${zebraBg}`}
                        >
                          <span
                            className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold border ${getStatusBadgeClass(
                              row.statusStok
                            )}`}
                          >
                            {row.statusStok}
                          </span>
                        </td>

                        {/* Harga Jual Grosir */}
                        <td
                          className={`px-3 py-2.5 border-b border-l border-r border-slate-200/70 dark:border-slate-800 text-right font-mono-num font-bold whitespace-nowrap ${zebraBg}`}
                        >
                          {masterGrsPrice > 0 ? (
                            <span className="text-[#5C4E0E] dark:text-amber-300">
                              {formatIDR(masterGrsPrice)}
                            </span>
                          ) : (
                            <span className="text-slate-400 font-normal">-</span>
                          )}
                        </td>

                        {/* Harga Jual per Range Belanja (1-5 .. >300) */}
                        {WHOLESALE_TIERS.map((tier) => {
                          const t = wholesaleComputed?.tiers[tier.key];
                          const isFromGrs = t?.source === 'markup_from_wholesale';
                          return (
                            <td
                              key={tier.key}
                              title={
                                t
                                  ? isFromGrs
                                    ? `Range ${tier.label}: H.Grs + ${t.wholesaleMarkupPct ?? 0}% = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                                    : `Range ${tier.label}: Diskon ${t.discountPct}% = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                                  : undefined
                              }
                              className={`px-2.5 py-2.5 border-b border-r border-slate-100 dark:border-slate-800/80 text-right font-mono-num font-semibold whitespace-nowrap ${
                                isFromGrs
                                  ? 'bg-emerald-50/45 dark:bg-emerald-950/20 text-emerald-800 dark:text-emerald-300'
                                  : `${zebraBg} text-slate-800 dark:text-slate-100`
                              }`}
                            >
                              {t && t.price > 0 ? formatIDR(t.price) : '-'}
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })
                )}
              </tbody>

              {/* Sticky Bottom Footer: Total Keseluruhan */}
              <tfoot>
                <tr>
                  <td className="sticky bottom-0 left-0 z-30 w-[120px] min-w-[120px] px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                    TOTAL
                  </td>
                  <td className="sticky bottom-0 left-[120px] z-30 w-[220px] min-w-[200px] px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 font-bold text-[#3B2314] dark:text-white whitespace-nowrap shadow-[3px_0_6px_-3px_rgba(0,0,0,0.14)]">
                    Total Keseluruhan ({displayedStoreRows.length} Cabang)
                  </td>
                  <td className="sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                    {fmtQty(storeTotals.minor)}
                  </td>
                  <td className="sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                    {fmtQty(storeTotals.pkm)}
                  </td>
                  <td className="sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                    {fmtQty(storeTotals.qty)}
                  </td>
                  <td
                    className={`sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold whitespace-nowrap ${
                      storeTotals.selisih < 0
                        ? 'text-rose-600 dark:text-rose-400'
                        : 'text-emerald-700 dark:text-emerald-400'
                    }`}
                  >
                    {fmtSignedQty(storeTotals.selisih)}
                  </td>
                  <td className="sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 text-center whitespace-nowrap">
                    <div className="inline-flex items-center gap-1.5 text-[10px] font-bold">
                      {storeTotals.perluOrder > 0 && (
                        <span className="px-1.5 py-0.5 rounded bg-rose-100 text-rose-700 dark:bg-rose-950/70 dark:text-rose-300">
                          {storeTotals.perluOrder} Order
                        </span>
                      )}
                      {storeTotals.aman > 0 && (
                        <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-700 dark:bg-emerald-950/70 dark:text-emerald-300">
                          {storeTotals.aman} Aman
                        </span>
                      )}
                      {storeTotals.overstock > 0 && (
                        <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 dark:bg-amber-950/70 dark:text-amber-300">
                          {storeTotals.overstock} Over
                        </span>
                      )}
                    </div>
                  </td>
                  <td className="sticky bottom-0 z-20 px-3 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-l border-r border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 whitespace-nowrap">
                    {wholesaleComputed && wholesaleComputed.masterWholesalePrice > 0
                      ? formatIDR(wholesaleComputed.masterWholesalePrice)
                      : '-'}
                  </td>
                  {WHOLESALE_TIERS.map((tier) => {
                    const t = wholesaleComputed?.tiers[tier.key];
                    return (
                      <td
                        key={tier.key}
                        className="sticky bottom-0 z-20 px-2.5 py-2.5 bg-[#FAF5E4] dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 text-right font-mono-num font-bold text-[#3B2314] dark:text-white whitespace-nowrap"
                      >
                        {t && t.price > 0 ? formatIDR(t.price) : '-'}
                      </td>
                    );
                  })}
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

      {/* Standardized Portal ExcelFilterPopover for Active Column Filter */}
      {openFilterPopover && (
        <ExcelFilterPopover
          key={openFilterPopover.col}
          options={filterOptionsByCol[openFilterPopover.col]}
          selectedValues={colFilters[openFilterPopover.col]}
          emptyMeansAll
          searchPlaceholder={`Cari ${
            STORE_TABLE_COLS.find((c) => c.key === openFilterPopover.col)?.label ?? ''
          }...`}
          onApply={(nextValues, isAllSelected) => {
            setColFilters((prev) => ({
              ...prev,
              [openFilterPopover.col]: isAllSelected ? [] : nextValues,
            }));
            setOpenFilterPopover(null);
          }}
          onCancel={() => setOpenFilterPopover(null)}
          className="fixed z-[9999]"
          style={{
            top: openFilterPopover.top,
            left: openFilterPopover.left,
          }}
        />
      )}
    </div>
  );
};
