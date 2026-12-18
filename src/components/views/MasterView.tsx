import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Plus,
  Pencil,
  Trash2,
  Package,
  Store,
  Target,
  X,
  Save,
  UploadCloud,
  FileSpreadsheet,
  CheckCircle2,
  AlertTriangle,
  Download,
  BookmarkCheck,
  Loader2,
  Warehouse,
  Search,
  RotateCcw,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { getFirstSelectedBranchId } from '../../utils/branchFilter';
import {
  MasterProductCachedPayload,
  MasterSalesCachedPayload,
  MasterStokCachedPayload,
  MasterSubmenuCacheKey,
  useMasterCache,
  useMasterSubmenuCache,
} from '../../context/MasterCacheContext';
import {
  Branch,
  BranchCategory,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  ImportKind,
  ItemTarget,
  Product,
  SalesTarget,
  StoreType,
  Transaction,
} from '../../types/retail';
import { formatIDR } from '../../utils/formatters';
import {
  downloadTemplateXLSX,
  exportBranchesTemplateXLSX,
} from '../../utils/excelImport';
import { parseSpreadsheetFileOffThread } from '../../utils/excelImportWorkerClient';
import { TablePagination } from '../common/TablePagination';
import { MasterSkeletonLoader } from '../common/MasterSkeletonLoader';
import { MasterRefreshButton } from '../common/MasterRefreshButton';
import {
  readTagProductRules,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import {
  ExcelHeaderFilter,
  ExcelSortState,
  FREEZE_TD_LEFT,
  FREEZE_TD_LEFT_EDGE,
  FREEZE_TD_RIGHT,
  FREEZE_TH_BASE,
  FREEZE_TH_CORNER_LEFT,
  FREEZE_TH_CORNER_RIGHT,
  FreezeTableContainer,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';
import { ExcelFilterOption } from '../common/ExcelFilterPopover';

type MasterTab = 'produk' | 'cabang' | 'target' | 'import';

type ProductColumnKey =
  | 'sku'
  | 'name'
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'costPrice'
  | 'tag'
  | 'status';

const PRODUCT_COLUMN_LABELS: Record<ProductColumnKey, string> = {
  sku: 'SKU',
  name: 'Product Name',
  dept: 'Dept',
  subdept: 'Subdept',
  category: 'Category',
  subcategory: 'Subcategory',
  costPrice: 'HPP',
  tag: 'Tag',
  status: 'Status',
};

const PRODUCT_COLUMN_KEYS: ProductColumnKey[] = [
  'sku',
  'name',
  'dept',
  'subdept',
  'category',
  'subcategory',
  'costPrice',
  'tag',
  'status',
];

function getProductColumnValue(p: Product, col: ProductColumnKey): string {
  switch (col) {
    case 'sku':
      return (p.sku || p.itemCode || '-').trim();
    case 'name':
      return (p.name || '-').trim();
    case 'dept':
      return (p.dept || '-').trim();
    case 'subdept':
      return (p.subdept || '-').trim();
    case 'category':
      return (p.category || '-').trim();
    case 'subcategory':
      return (p.subcategory || '-').trim();
    case 'costPrice':
      return String(Math.round(p.costPrice || 0));
    case 'tag':
      return (p.tag || '-').trim();
    case 'status':
      return p.status === 'Inactive' ? 'Inactive' : 'Active';
  }
}

interface ImportFileBreakdownItem {
  fileName: string;
  rowCount: number;
  coveredDates: string[];
  branchLabels: string[];
  summaryText: string;
}

interface ImportPreviewState {
  kind: ImportKind;
  fileName: string;
  fileBreakdown?: ImportFileBreakdownItem[];
  summaryText: string;
  coveredDateInfo?: string;
  unmappedCodes: string[];
  productsToImport?: Product[];
  autoCreatedProductsToImport?: Product[];
  txToImport?: Transaction[];
  itemTargetsToImport?: ItemTarget[];
  branchTargetsToImport?: SalesTarget[];
  stockToImport?: DailyStockSnapshot[];
  perfRecordsToImport?: DailySalesPerfRecord[];
  discoveredBranchesToImport?: Branch[];
  previewRows: Array<Array<string | number>>;
  previewHeaders: string[];
}

export const MasterView: React.FC = () => {
  const {
    products,
    accessibleBranches: branches,
    branches: allBranches,
    currentUser,
    targets,
    itemTargets,
    transactions,
    dailyStockSnapshots,
    dailyPerfRecords,
    histBaselines,
    filters,
    productByItemCode,
    addProduct,
    updateProduct,
    deleteProduct,
    addBranch,
    updateBranch,
    deleteBranch,
    upsertTarget,
    upsertItemTarget,
    importMasterProducts,
    importTransactions,
    importTargets,
    importDailyStock,
    importDailySalesPerformance,
    recordUploadLog,
    masterShortcut,
    activeNavId,
    setActiveMenu,
    defaultSnapshotMeta,
    defaultBranchesSavedAtISO,
    saveBranchesAsDefaultTemplate,
    saveCurrentDataAsDefault,
    pushToast,
  } = useRetailStore();

  const canEditMaster = currentUser?.permissions.canEditMaster ?? false;
  const canImport = currentUser?.permissions.canImport ?? false;

  const activeScope = useMemo(() => {
    if (masterShortcut?.scope) return masterShortcut.scope;
    if (activeNavId === 'mst-sales') return 'sales';
    if (activeNavId === 'mst-stok') return 'stok';
    if (activeNavId === 'mst-product') return 'product';
    return 'all';
  }, [masterShortcut?.scope, activeNavId]);

  const activeCacheKey: MasterSubmenuCacheKey =
    activeScope === 'sales'
      ? 'mst-sales'
      : activeScope === 'stok'
        ? 'mst-stok'
        : 'mst-product';

  const { invalidateSubmenu } = useMasterCache();
  const {
    data: cachedPayload,
    isInitialLoading,
    isRefreshing,
    lastFetchedAtISO,
    refresh,
  } = useMasterSubmenuCache<
    MasterSalesCachedPayload | MasterStokCachedPayload | MasterProductCachedPayload
  >(activeCacheKey);

  const [tab, setTab] = useState<MasterTab>(() => {
    if (activeScope === 'sales' || activeScope === 'stok') {
      return canImport ? 'import' : activeScope === 'sales' ? 'cabang' : 'produk';
    }
    return 'produk';
  });
  const activeTab: MasterTab = tab === 'import' && !canImport ? 'produk' : tab;
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');

  // Product Modal State
  const [productModalOpen, setProductModalOpen] = useState(false);
  const [editingProduct, setEditingProduct] = useState<Product | null>(null);
  const [prodForm, setProdForm] = useState({
    itemCode: '',
    sku: '',
    name: '',
    dept: 'FOOD',
    subdept: 'PHARMACEUTICAL & HONEY',
    category: 'TRADITIONAL MEDICINE',
    subcategory: 'OLIVE OIL',
    baseUom: 'PC',
    costPrice: 15000,
    sellPrice: 22000,
    minStock: 15,
    tag: 'B',
    status: 'Active' as 'Active' | 'Inactive',
    initialStock: 30,
  });

  const [tagRules, setTagRules] = useState(() => readTagProductRules());

  useEffect(() => {
    const sync = () => setTagRules(readTagProductRules());
    window.addEventListener('mdmkt:tag-rules-updated', sync);
    window.addEventListener('mdmkt:data-hydrated', sync);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', sync);
      window.removeEventListener('mdmkt:data-hydrated', sync);
    };
  }, []);

  // Branch Modal & Filter State
  const [branchCategoryFilter, setBranchCategoryFilter] = useState<'ALL' | BranchCategory>('ALL');
  const [branchModalOpen, setBranchModalOpen] = useState(false);
  const [editingBranch, setEditingBranch] = useState<Branch | null>(null);
  const [branchForm, setBranchForm] = useState({
    code: '',
    name: '',
    city: '',
    manager: '',
    category: 'Toko' as BranchCategory,
    storeType: 'Same Store' as StoreType,
    status: 'aktif' as 'aktif' | 'nonaktif',
  });
  const [isSavingDefault, setIsSavingDefault] = useState(false);
  const [isSavingBranchTemplate, setIsSavingBranchTemplate] = useState(false);
  const [isCommittingImport, setIsCommittingImport] = useState(false);

  // Target inline drafts
  const [targetDrafts, setTargetDrafts] = useState<Record<string, SalesTarget>>({});
  const [monthlyTargetYear, setMonthlyTargetYear] = useState<string>('2026');
  const [itemTargetDrafts, setItemTargetDrafts] = useState<Record<string, ItemTarget>>({});

  // Import Wizard State
  const [importKind, setImportKind] = useState<ImportKind>(() => {
    if (activeScope === 'stok') return 'daily-stock';
    if (activeScope === 'product') return 'master-product';
    return 'customer-invoices';
  });
  const [defaultImportBranchId, setDefaultImportBranchId] = useState<string>(() =>
    getFirstSelectedBranchId(filters.selectedBranchId, allBranches)
  );
  const [importPreview, setImportPreview] = useState<ImportPreviewState | null>(null);
  const [isParsing, setIsParsing] = useState(false);
  const [parseStage, setParseStage] = useState<string>('');
  const [isDraggingFiles, setIsDraggingFiles] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const branchCategoryCounts = useMemo(() => {
    let toko = 0;
    let warehouse = 0;
    branches.forEach((b) => {
      if (b.category === 'Warehouse') warehouse += 1;
      else toko += 1;
    });
    return { all: branches.length, toko, warehouse };
  }, [branches]);

  const [branchColFilters, setBranchColFilters] = useState<Record<string, string[]>>({});
  const [branchSort, setBranchSort] = useState<ExcelSortState>(null);

  const baseBranchesByCat = useMemo(() => {
    if (branchCategoryFilter === 'ALL') return branches;
    return branches.filter((b) => (b.category ?? 'Toko') === branchCategoryFilter);
  }, [branches, branchCategoryFilter]);

  const filteredBranches = useMemo(() => {
    const getBranchCat = (b: Branch) => (b.category === 'Warehouse' ? 'Warehouse' : 'Toko');
    const getBranchKlas = (b: Branch) =>
      getBranchCat(b) === 'Warehouse' ? 'DC / Gudang' : b.storeType;
    const getBranchStatus = (b: Branch) => (b.status === 'aktif' ? 'Aktif' : 'Nonaktif');

    const rows = baseBranchesByCat.filter((b) => {
      if (!matchColumnFilterValue(b.code, branchColFilters.code)) return false;
      if (!matchColumnFilterValue(b.name, branchColFilters.name)) return false;
      if (!matchColumnFilterValue(getBranchCat(b), branchColFilters.category)) return false;
      if (!matchColumnFilterValue(b.city, branchColFilters.city)) return false;
      if (!matchColumnFilterValue(getBranchKlas(b), branchColFilters.storeType)) return false;
      if (!matchColumnFilterValue(b.manager, branchColFilters.manager)) return false;
      if (!matchColumnFilterValue(getBranchStatus(b), branchColFilters.status)) return false;
      return true;
    });

    if (!branchSort) return rows;
    const mult = branchSort.dir === 'asc' ? 1 : -1;
    return [...rows].sort((a, b) => {
      const getVal = (x: Branch) => {
        if (branchSort.col === 'code') return x.code || '';
        if (branchSort.col === 'name') return x.name || '';
        if (branchSort.col === 'category') return getBranchCat(x);
        if (branchSort.col === 'city') return x.city || '';
        if (branchSort.col === 'storeType') return getBranchKlas(x);
        if (branchSort.col === 'manager') return x.manager || '';
        if (branchSort.col === 'status') return getBranchStatus(x);
        return '';
      };
      return getVal(a).localeCompare(getVal(b), 'id', { numeric: true }) * mult;
    });
  }, [baseBranchesByCat, branchColFilters, branchSort]);

  const hasActiveBranchFilters = useMemo(
    () =>
      Object.values(branchColFilters).some((v) => v && v.length > 0) || branchSort !== null,
    [branchColFilters, branchSort]
  );

  const setBranchColFilter = (col: string, vals: string[], isAll: boolean) => {
    setBranchColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
  };

  const effectiveImportBranchId = useMemo(() => {
    if (defaultImportBranchId && allBranches.some((b) => b.id === defaultImportBranchId)) {
      return defaultImportBranchId;
    }
    return getFirstSelectedBranchId(filters.selectedBranchId, allBranches);
  }, [defaultImportBranchId, allBranches, filters.selectedBranchId]);

  useEffect(() => {
    if (!masterShortcut) return;
    if (masterShortcut.tab === 'import' && canImport) {
      setTab('import');
      if (masterShortcut.importKind) {
        setImportKind(masterShortcut.importKind);
        setImportPreview(null);
      }
    } else if (masterShortcut.tab !== 'import') {
      setTab(masterShortcut.tab);
      if (masterShortcut.scope === 'product') {
        setImportKind('master-product');
      }
    }
  }, [masterShortcut, canImport]);

  // On-demand unmapped item codes: ONLY populated from mst-sales cache when viewing Sales scope
  const unmappedItemCodesInTx = useMemo(() => {
    if (activeScope !== 'sales' && activeScope !== 'all') return [];
    if (activeCacheKey === 'mst-sales' && cachedPayload && 'unmappedItemCodes' in cachedPayload) {
      return cachedPayload.unmappedItemCodes;
    }
    return [];
  }, [activeScope, activeCacheKey, cachedPayload]);

  const [prodLocalSearch, setProdLocalSearch] = useState<string>('');
  const [prodSort, setProdSort] = useState<ExcelSortState>(null);
  const [prodColumnFilters, setProdColumnFilters] = useState<
    Partial<Record<ProductColumnKey, string[]>>
  >({});

  const baseSearchedProducts = useMemo(() => {
    if (activeTab !== 'produk') return [];
    const q = (prodLocalSearch.trim() || filters.searchQuery.trim()).toLowerCase();
    if (!q) return products;
    return products.filter(
      (p) =>
        p.name.toLowerCase().includes(q) ||
        p.itemCode.toLowerCase().includes(q) ||
        p.sku.toLowerCase().includes(q) ||
        p.dept.toLowerCase().includes(q) ||
        p.subdept.toLowerCase().includes(q) ||
        p.category.toLowerCase().includes(q) ||
        p.subcategory.toLowerCase().includes(q) ||
        (p.tag ?? '').toLowerCase().includes(q) ||
        (p.status ?? 'Active').toLowerCase().includes(q)
    );
  }, [activeTab, products, prodLocalSearch, filters.searchQuery]);

  // Pre-build Set lookup per active column filter
  const activeColFilterSets = useMemo(() => {
    const entries: Array<[ProductColumnKey, Set<string>]> = [];
    for (const key of PRODUCT_COLUMN_KEYS) {
      const vals = prodColumnFilters[key];
      if (vals && vals.length > 0) {
        entries.push([key, new Set(vals)]);
      }
    }
    return entries;
  }, [prodColumnFilters]);

  // Lazy cascading Excel-like unique options per column (computed only when popover opens)
  const getProductColumnOptions = (targetCol: ProductColumnKey): ExcelFilterOption[] => {
    if (activeTab !== 'produk') return [];
    const counts = new Map<string, { label: string; count: number; searchText: string }>();
    for (const p of baseSearchedProducts) {
      let matchesOther = true;
      for (const [filterKey, filterSet] of activeColFilterSets) {
        if (filterKey === targetCol) continue;
        if (!filterSet.has(getProductColumnValue(p, filterKey))) {
          matchesOther = false;
          break;
        }
      }
      if (!matchesOther) continue;
      const val = getProductColumnValue(p, targetCol);
      const existing = counts.get(val);
      if (existing) {
        existing.count += 1;
      } else {
        const label =
          targetCol === 'costPrice'
            ? formatIDR(Number(val) || 0)
            : targetCol === 'sku'
              ? `${val} — ${p.name}`
              : targetCol === 'name'
                ? `${p.sku || p.itemCode} — ${val}`
                : val;
        counts.set(val, {
          label,
          count: 1,
          searchText: `${val} ${label} ${p.sku || p.itemCode} ${p.name}`,
        });
      }
    }

    const currentlySelected = prodColumnFilters[targetCol] ?? [];
    for (const sel of currentlySelected) {
      if (!counts.has(sel)) {
        counts.set(sel, {
          label: targetCol === 'costPrice' ? formatIDR(Number(sel) || 0) : sel,
          count: 0,
          searchText: sel,
        });
      }
    }

    const opts = Array.from(counts.entries()).map(([value, info]) => ({
      value,
      label: info.label,
      rightText: info.count.toLocaleString('id-ID'),
      searchText: info.searchText,
    }));

    if (targetCol === 'costPrice') {
      opts.sort((a, b) => (Number(a.value) || 0) - (Number(b.value) || 0));
    } else {
      opts.sort((a, b) =>
        a.label.localeCompare(b.label, 'id', { numeric: true, sensitivity: 'base' })
      );
    }
    return opts;
  };

  const filteredProducts = useMemo(() => {
    if (activeTab !== 'produk') return [];
    let list =
      activeColFilterSets.length === 0
        ? baseSearchedProducts
        : baseSearchedProducts.filter((p) =>
            activeColFilterSets.every(([colKey, set]) =>
              set.has(getProductColumnValue(p, colKey))
            )
          );

    if (prodSort) {
      const key = prodSort.col as ProductColumnKey;
      const mult = prodSort.dir === 'asc' ? 1 : -1;
      list = [...list].sort((a, b) => {
        if (key === 'costPrice') {
          return ((a.costPrice || 0) - (b.costPrice || 0)) * mult;
        }
        const av = getProductColumnValue(a, key);
        const bv = getProductColumnValue(b, key);
        return av.localeCompare(bv, 'id', { numeric: true, sensitivity: 'base' }) * mult;
      });
    }

    return list;
  }, [activeTab, baseSearchedProducts, activeColFilterSets, prodSort]);

  const handleProductColFilter = (col: ProductColumnKey, values: string[], isAll = false) => {
    setProdColumnFilters((prev) => {
      const next = { ...prev };
      if (isAll || values.length === 0) {
        delete next[col];
      } else {
        next[col] = values;
      }
      return next;
    });
  };

  const hasActiveProdFilters =
    Boolean(prodLocalSearch.trim()) ||
    Boolean(prodSort) ||
    activeColFilterSets.length > 0;

  const handleResetAllProdFilters = () => {
    setProdLocalSearch('');
    setProdSort(null);
    setProdColumnFilters({});
  };

  const MASTER_PAGE_SIZE = 50;
  const [prodPage, setProdPage] = useState<number>(1);
  const [targetPage, setTargetPage] = useState<number>(1);
  const [targetSearch, setTargetSearch] = useState<string>('');
  const [monthlyTargetColFilters, setMonthlyTargetColFilters] = useState<Record<string, string[]>>({});
  const [monthlyTargetSort, setMonthlyTargetSort] = useState<ExcelSortState>(null);
  const [itemTargetColFilters, setItemTargetColFilters] = useState<Record<string, string[]>>({});
  const [itemTargetSort, setItemTargetSort] = useState<ExcelSortState>(null);
  const [previewColFilters, setPreviewColFilters] = useState<Record<string, string[]>>({});
  const [previewSort, setPreviewSort] = useState<ExcelSortState>(null);

  useEffect(() => {
    setPreviewColFilters({});
    setPreviewSort(null);
  }, [importPreview]);

  useEffect(() => {
    setProdPage(1);
  }, [filters.searchQuery, prodLocalSearch, prodColumnFilters, prodSort, products.length]);

  useEffect(() => {
    setTargetPage(1);
  }, [filters.searchQuery, targetSearch, itemTargetColFilters, itemTargetSort, products.length]);

  const paginatedProducts = useMemo(() => {
    const start = (prodPage - 1) * MASTER_PAGE_SIZE;
    return filteredProducts.slice(start, start + MASTER_PAGE_SIZE);
  }, [filteredProducts, prodPage]);

  const itemTargetByCodeMap = useMemo(
    () => new Map(itemTargets.map((t) => [t.itemCode, t])),
    [itemTargets]
  );

  const baseTargetProducts = useMemo(() => {
    if (activeTab !== 'target') return [];
    const q = (targetSearch.trim() || filters.searchQuery.trim()).toLowerCase();
    if (!q) return products;
    return products.filter(
      (p) =>
        p.name.toLowerCase().includes(q) ||
        p.itemCode.toLowerCase().includes(q) ||
        p.sku.toLowerCase().includes(q) ||
        p.subdept.toLowerCase().includes(q) ||
        p.category.toLowerCase().includes(q)
    );
  }, [activeTab, products, targetSearch, filters.searchQuery]);

  const getItemTargetMetrics = (prod: Product) => {
    const draft = itemTargetDrafts[prod.itemCode] ?? itemTargetByCodeMap.get(prod.itemCode);
    const targetNs = draft?.targetNs ?? 0;
    const targetGmPct = draft?.targetGmPct ?? 0;
    const targetGp = draft?.targetGp ?? Math.round((targetNs * targetGmPct) / 100);
    return { targetNs, targetGmPct, targetGp };
  };

  const filteredTargetProducts = useMemo(() => {
    if (activeTab !== 'target') return [];
    const rows = baseTargetProducts.filter((prod) => {
      const m = getItemTargetMetrics(prod);
      if (!matchColumnFilterValue(prod.sku || prod.itemCode, itemTargetColFilters.sku)) return false;
      if (!matchColumnFilterValue(prod.name, itemTargetColFilters.name)) return false;
      if (!matchColumnFilterValue(m.targetNs, itemTargetColFilters.targetNs)) return false;
      if (!matchColumnFilterValue(m.targetGmPct, itemTargetColFilters.targetGmPct)) return false;
      if (!matchColumnFilterValue(m.targetGp, itemTargetColFilters.targetGp)) return false;
      return true;
    });

    if (!itemTargetSort) return rows;
    const mult = itemTargetSort.dir === 'asc' ? 1 : -1;
    return [...rows].sort((a, b) => {
      if (itemTargetSort.col === 'sku') {
        return (a.sku || a.itemCode).localeCompare(b.sku || b.itemCode, 'id', { numeric: true }) * mult;
      }
      if (itemTargetSort.col === 'name') {
        return a.name.localeCompare(b.name, 'id', { numeric: true }) * mult;
      }
      const ma = getItemTargetMetrics(a);
      const mb = getItemTargetMetrics(b);
      if (itemTargetSort.col === 'targetNs') return (ma.targetNs - mb.targetNs) * mult;
      if (itemTargetSort.col === 'targetGmPct') return (ma.targetGmPct - mb.targetGmPct) * mult;
      if (itemTargetSort.col === 'targetGp') return (ma.targetGp - mb.targetGp) * mult;
      return 0;
    });
  }, [
    activeTab,
    baseTargetProducts,
    itemTargetColFilters,
    itemTargetSort,
    itemTargetDrafts,
    itemTargetByCodeMap,
  ]);

  const hasActiveItemTargetFilters = useMemo(
    () =>
      Object.values(itemTargetColFilters).some((v) => v && v.length > 0) || itemTargetSort !== null,
    [itemTargetColFilters, itemTargetSort]
  );

  const setItemTargetColFilter = (col: string, vals: string[], isAll: boolean) => {
    setItemTargetColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
  };

  const paginatedTargetProducts = useMemo(() => {
    const start = (targetPage - 1) * MASTER_PAGE_SIZE;
    return filteredTargetProducts.slice(start, start + MASTER_PAGE_SIZE);
  }, [filteredTargetProducts, targetPage]);

  const filteredPreviewRows = useMemo(() => {
    if (!importPreview) return [];
    const activeEntries = Object.entries(previewColFilters).filter(
      ([, vals]) => vals && vals.length > 0
    );
    let rows =
      activeEntries.length === 0
        ? importPreview.previewRows
        : importPreview.previewRows.filter((row) =>
            activeEntries.every(([colIdxStr, allowed]) =>
              matchColumnFilterValue(row[Number(colIdxStr)], allowed)
            )
          );

    if (previewSort) {
      const cIdx = Number(previewSort.col);
      const mult = previewSort.dir === 'asc' ? 1 : -1;
      rows = [...rows].sort((a, b) => {
        const av = a[cIdx] ?? '';
        const bv = b[cIdx] ?? '';
        if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * mult;
        return String(av).localeCompare(String(bv), 'id', { numeric: true }) * mult;
      });
    }
    return rows;
  }, [importPreview, previewColFilters, previewSort]);

  const hasActivePreviewFilters = useMemo(
    () =>
      Object.values(previewColFilters).some((v) => v && v.length > 0) || previewSort !== null,
    [previewColFilters, previewSort]
  );

  const setPreviewColFilter = (col: string, vals: string[], isAll: boolean) => {
    setPreviewColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
  };

  const explicitPerfCount = useMemo(() => {
    if (activeScope !== 'sales' && activeScope !== 'all') return 0;
    if (activeCacheKey === 'mst-sales' && cachedPayload && 'explicitPerfCount' in cachedPayload) {
      return cachedPayload.explicitPerfCount;
    }
    return dailyPerfRecords.filter((r) => r.source !== 'tx-aggregated').length;
  }, [activeScope, activeCacheKey, cachedPayload, dailyPerfRecords]);

  const openAddProduct = (prefillCode?: string, prefillName?: string) => {
    setEditingProduct(null);
    const code = prefillCode || `${Math.floor(1000000 + Math.random() * 8999999)}`;
    setProdForm({
      itemCode: code,
      sku: code,
      name: prefillName || '',
      dept: 'FOOD',
      subdept: 'PHARMACEUTICAL & HONEY',
      category: 'TRADITIONAL MEDICINE',
      subcategory: 'GENERAL',
      baseUom: 'PC',
      costPrice: 15000,
      sellPrice: 22000,
      minStock: 15,
      tag: 'B',
      status: 'Active',
      initialStock: 30,
    });
    setProductModalOpen(true);
  };

  const openEditProduct = (p: Product) => {
    setEditingProduct(p);
    const unifiedSku = p.sku || p.itemCode;
    setProdForm({
      itemCode: unifiedSku,
      sku: unifiedSku,
      name: p.name,
      dept: p.dept,
      subdept: p.subdept,
      category: p.category,
      subcategory: p.subcategory,
      baseUom: p.baseUom,
      costPrice: p.costPrice,
      sellPrice: p.sellPrice,
      minStock: p.minStock,
      tag: p.tag ?? '',
      status: p.status === 'Inactive' ? 'Inactive' : 'Active',
      initialStock: 0,
    });
    setProductModalOpen(true);
  };

  const handleSaveProduct = (e: React.FormEvent) => {
    e.preventDefault();
    const resolvedSku = (prodForm.sku || prodForm.itemCode).trim();
    if (!prodForm.name.trim() || !resolvedSku) return;

    if (editingProduct) {
      updateProduct({
        ...editingProduct,
        itemCode: resolvedSku,
        sku: resolvedSku,
        name: prodForm.name.trim(),
        dept: prodForm.dept.trim().toUpperCase(),
        subdept: prodForm.subdept.trim().toUpperCase(),
        category: prodForm.category.trim().toUpperCase(),
        subcategory: prodForm.subcategory.trim().toUpperCase(),
        baseUom: prodForm.baseUom.trim().toUpperCase() || 'PC',
        costPrice: Math.max(0, Number(prodForm.costPrice)),
        sellPrice: Math.max(0, Number(prodForm.sellPrice)),
        minStock: Math.max(1, Number(prodForm.minStock)),
        tag: prodForm.tag.trim().toUpperCase(),
        status: prodForm.status === 'Inactive' ? 'Inactive' : 'Active',
      });
    } else {
      const stockByBranch: Record<string, number> = {};
      branches.forEach((b) => {
        stockByBranch[b.id] = Math.max(0, Number(prodForm.initialStock));
      });
      addProduct({
        itemCode: resolvedSku,
        sku: resolvedSku,
        name: prodForm.name.trim(),
        dept: prodForm.dept.trim().toUpperCase(),
        subdept: prodForm.subdept.trim().toUpperCase(),
        category: prodForm.category.trim().toUpperCase(),
        subcategory: prodForm.subcategory.trim().toUpperCase(),
        baseUom: prodForm.baseUom.trim().toUpperCase() || 'PC',
        costPrice: Math.max(0, Number(prodForm.costPrice)),
        sellPrice: Math.max(0, Number(prodForm.sellPrice)),
        minStock: Math.max(1, Number(prodForm.minStock)),
        tag: prodForm.tag.trim().toUpperCase(),
        status: prodForm.status === 'Inactive' ? 'Inactive' : 'Active',
        stockByBranch,
      });
    }
    setProductModalOpen(false);
  };

  const openAddBranch = () => {
    setEditingBranch(null);
    const defaultCat: BranchCategory = branchCategoryFilter === 'Warehouse' ? 'Warehouse' : 'Toko';
    setBranchForm({
      code:
        defaultCat === 'Warehouse'
          ? `WH-DC0${branchCategoryCounts.warehouse + 1}`
          : `OUT-0${branchCategoryCounts.toko + 1}`,
      name: '',
      city: '',
      manager: '',
      category: defaultCat,
      storeType: 'New Store',
      status: 'aktif',
    });
    setBranchModalOpen(true);
  };

  const openEditBranch = (b: Branch) => {
    setEditingBranch(b);
    setBranchForm({
      code: b.code,
      name: b.name,
      city: b.city,
      manager: b.manager,
      category: b.category === 'Warehouse' ? 'Warehouse' : 'Toko',
      storeType: b.storeType,
      status: b.status,
    });
    setBranchModalOpen(true);
  };

  const handleSaveBranch = (e: React.FormEvent) => {
    e.preventDefault();
    if (!branchForm.name.trim() || !branchForm.code.trim()) return;
    if (editingBranch) {
      updateBranch({
        ...editingBranch,
        code: branchForm.code.trim().toUpperCase(),
        name: branchForm.name.trim(),
        city: branchForm.city.trim(),
        manager: branchForm.manager.trim(),
        category: branchForm.category,
        storeType: branchForm.storeType,
        status: branchForm.status,
      });
    } else {
      addBranch({
        code: branchForm.code.trim().toUpperCase(),
        name: branchForm.name.trim(),
        city: branchForm.city.trim() || 'Surabaya',
        manager:
          branchForm.manager.trim() ||
          (branchForm.category === 'Warehouse' ? 'Kepala Gudang / DC' : 'Kepala Toko'),
        category: branchForm.category,
        storeType: branchForm.storeType,
        status: branchForm.status,
      });
    }
    setBranchModalOpen(false);
  };

  const getDraftForBranch = (branchId: string): SalesTarget => {
    if (targetDrafts[branchId]) return targetDrafts[branchId];
    return (
      targets.find((t) => t.branchId === branchId) ?? {
        branchId,
        dailySpdTarget: 3000000,
        dailyStdTarget: 15,
        apcTarget: 200000,
      }
    );
  };

  const updateDraftField = (
    branchId: string,
    field: 'dailySpdTarget' | 'dailyStdTarget' | 'apcTarget',
    val: number
  ) => {
    const current = getDraftForBranch(branchId);
    const updated = { ...current, [field]: Math.max(0, val) };
    if (field === 'dailySpdTarget' || field === 'dailyStdTarget') {
      updated.apcTarget =
        updated.dailyStdTarget > 0
          ? Math.round(updated.dailySpdTarget / updated.dailyStdTarget)
          : updated.apcTarget;
    }
    setTargetDrafts((prev) => ({ ...prev, [branchId]: updated }));
  };

  const updateMonthlyTargetField = (
    branchId: string,
    monthKey: string,
    field: 'targetNs' | 'targetGp',
    val: number
  ) => {
    const current = getDraftForBranch(branchId);
    const prevMonthly = current.monthlyTargets ?? {};
    const existing = prevMonthly[monthKey] ?? { targetNs: 0, targetGp: 0 };
    const updated: SalesTarget = {
      ...current,
      monthlyTargets: {
        ...prevMonthly,
        [monthKey]: {
          ...existing,
          [field]: Math.max(0, val),
        },
      },
    };
    setTargetDrafts((prev) => ({ ...prev, [branchId]: updated }));
  };

  const getItemTargetDraft = (prod: Product): ItemTarget => {
    if (itemTargetDrafts[prod.itemCode]) return itemTargetDrafts[prod.itemCode];
    const found = itemTargetByCodeMap.get(prod.itemCode);
    if (found) return found;
    const gmPct = prod.sellPrice > 0 ? ((prod.sellPrice - prod.costPrice) / prod.sellPrice) * 100 : 30;
    return {
      id: `itgt-${prod.itemCode}-all`,
      itemCode: prod.itemCode,
      branchId: 'all',
      targetNs: 25000000,
      targetGmPct: Number(gmPct.toFixed(2)),
      targetGp: Math.round((25000000 * gmPct) / 100),
    };
  };

  const updateItemTargetDraft = (
    prod: Product,
    field: 'targetNs' | 'targetGmPct',
    val: number
  ) => {
    const current = getItemTargetDraft(prod);
    const next = { ...current, [field]: Math.max(0, val) };
    next.targetGp = Math.round((next.targetNs * next.targetGmPct) / 100);
    setItemTargetDrafts((prev) => ({ ...prev, [prod.itemCode]: next }));
  };

  // Handle single or multiple Excel / CSV File Upload & Parsing inside Web Worker (zero UI freeze)
  const processSelectedFiles = async (rawFiles: File[]) => {
    const files = rawFiles.filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (files.length === 0) {
      if (rawFiles.length > 0) {
        pushToast('Format file harus .xlsx, .xls, atau .csv.', 'warning');
      }
      return;
    }

    setIsParsing(true);
    setParseStage(
      files.length > 1
        ? `Menyiapkan ${files.length} file...`
        : 'Membaca file...'
    );
    const t0 = performance.now();
    const isMulti = files.length > 1;
    const batchLabel = isMulti
      ? `${files.length} file (${files
          .slice(0, 2)
          .map((f) => f.name)
          .join(', ')}${files.length > 2 ? `, +${files.length - 2} lainnya` : ''})`
      : files[0].name;
    const branchNameLookup = new Map<string, string>(allBranches.map((b) => [b.id, b.name]));

    try {
      const formatElapsed = () => {
        const sec = (performance.now() - t0) / 1000;
        return ` · diproses ${sec.toFixed(2).replace('.', ',')} dtk`;
      };

      const makeStageReporter = (idx: number, fileName: string) => (stage: string) => {
        setParseStage(
          isMulti ? `File ${idx + 1}/${files.length} (${fileName}): ${stage}` : stage
        );
      };

      const failedFileNames: string[] = [];

      if (importKind === 'master-product') {
        const mergedByCode = new Map<string, Product>();
        let workingExisting = [...products];
        let totalSkipped = 0;
        const fileBreakdown: ImportFileBreakdownItem[] = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              {
                task: 'master-product',
                branches: allBranches,
                existingProducts: workingExisting,
              },
              makeStageReporter(idx, file.name)
            );
            if (parsed.products.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            totalSkipped += parsed.skippedRows;
            parsed.products.forEach((p) => {
              mergedByCode.set((p.sku || p.itemCode).trim().toLowerCase(), p);
            });
            workingExisting = Array.from(
              new Map([
                ...workingExisting.map((p) => [(p.sku || p.itemCode).trim().toLowerCase(), p] as const),
                ...Array.from(mergedByCode.entries()),
              ]).values()
            );
            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.products.length,
              coveredDates: [],
              branchLabels: [],
              summaryText: `${parsed.products.length.toLocaleString('id-ID')} produk siap diimpor/diperbarui (${parsed.skippedRows} baris kosong dilewati)`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        const combinedProducts = Array.from(mergedByCode.values());
        if (combinedProducts.length === 0) {
          pushToast('Tidak ada baris Master Produk yang terbaca dari file yang dipilih.', 'warning');
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati (kosong/format tidak cocok): ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        setImportPreview({
          kind: 'master-product',
          fileName: batchLabel,
          fileBreakdown,
          summaryText: `${combinedProducts.length.toLocaleString('id-ID')} produk siap diimpor/diperbarui dari ${fileBreakdown.length} file (${totalSkipped} baris kosong dilewati)${formatElapsed()}`,
          unmappedCodes: [],
          productsToImport: combinedProducts,
          previewHeaders: ['SKU', 'Product Name', 'Dept', 'Subdept', 'Category', 'Subcategory', 'HPP', 'Tag', 'Status'],
          previewRows: combinedProducts
            .slice(0, 6)
            .map((p) => [
              p.sku || p.itemCode,
              p.name,
              p.dept,
              p.subdept,
              p.category,
              p.subcategory,
              formatIDR(p.costPrice),
              p.tag || '-',
              p.status || 'Active',
            ]),
        });
      } else if (importKind === 'customer-invoices') {
        const combinedTx: Transaction[] = [];
        const autoProdMap = new Map<string, Product>();
        const allCoveredDates = new Set<string>();
        const allUnmapped = new Set<string>();
        let totalLineCount = 0;
        let totalMappedLines = 0;
        let totalSubcatMapped = 0;
        let totalSkippedZero = 0;
        let anyHistoryFormat = false;
        const fileBreakdown: ImportFileBreakdownItem[] = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              {
                task: 'customer-invoices',
                branches: allBranches,
                masterProducts: products,
                defaultBranchId: effectiveImportBranchId,
              },
              makeStageReporter(idx, file.name)
            );
            if (parsed.transactions.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            for (let i = 0; i < parsed.transactions.length; i++) {
              combinedTx.push(parsed.transactions[i]);
            }
            parsed.autoCreatedProducts.forEach((p) => {
              const k = p.itemCode.trim().toLowerCase();
              if (!autoProdMap.has(k)) autoProdMap.set(k, p);
            });
            parsed.coveredDates.forEach((d) => allCoveredDates.add(d));
            parsed.unmappedCodes.forEach((c) => allUnmapped.add(c));
            totalLineCount += parsed.lineCount;
            totalMappedLines += parsed.mappedLineCount;
            totalSubcatMapped += parsed.subcatMappedCount;
            totalSkippedZero += parsed.skippedZeroRows;
            if (parsed.isHistoryFormat) anyHistoryFormat = true;

            const fileBranches = new Set<string>();
            parsed.transactions.forEach((tx) => {
              fileBranches.add(branchNameLookup.get(tx.branchId) ?? tx.branchId);
            });
            const fKindLabel = parsed.isHistoryFormat ? 'baris History Sales' : 'invoice';
            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.transactions.length,
              coveredDates: parsed.coveredDates,
              branchLabels: Array.from(fileBranches),
              summaryText: `${parsed.transactions.length.toLocaleString('id-ID')} ${fKindLabel} (${parsed.lineCount.toLocaleString('id-ID')} baris item) terdeteksi · ${parsed.mappedLineCount}/${parsed.lineCount} baris terpetakan`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        if (combinedTx.length === 0) {
          pushToast(
            'Tidak ada transaksi sales yang terbaca. Periksa kolom Date/Periode, SKU/Item Name, serta Net Sales DPP/Total.',
            'warning'
          );
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati (kosong/format tidak cocok): ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        const sortedDates = Array.from(allCoveredDates).sort();
        const minD = sortedDates[0] ?? '';
        const maxD = sortedDates[sortedDates.length - 1] ?? '';
        const dateInfo =
          sortedDates.length > 0
            ? `${minD} s/d ${maxD} (${sortedDates.length} hari kerja)`
            : undefined;
        const zeroNote =
          totalSkippedZero > 0
            ? ` · ${totalSkippedZero} baris bernilai 0 dilewati`
            : '';
        const subcatNote =
          totalSubcatMapped > 0
            ? ` · ${totalSubcatMapped} via Subcategory Master`
            : '';
        const autoProdList = Array.from(autoProdMap.values());
        const autoProdNote =
          autoProdList.length > 0
            ? ` · +${autoProdList.length} item baru ke Master Produk`
            : '';
        const kindLabel = anyHistoryFormat ? 'baris History Sales' : 'invoice';
        setImportPreview({
          kind: 'customer-invoices',
          fileName: batchLabel,
          fileBreakdown,
          summaryText: `${combinedTx.length.toLocaleString('id-ID')} ${kindLabel} (${totalLineCount.toLocaleString('id-ID')} baris item) dari ${fileBreakdown.length} file · ${totalMappedLines}/${totalLineCount} baris terpetakan${subcatNote}${autoProdNote}${zeroNote}${formatElapsed()}`,
          coveredDateInfo: dateInfo,
          unmappedCodes: Array.from(allUnmapped),
          txToImport: combinedTx,
          autoCreatedProductsToImport: autoProdList,
          previewHeaders: [
            anyHistoryFormat ? 'Ref / Periode' : 'Order No.',
            'Date',
            'SKU',
            'Product Name',
            'Category (Master / Subcategory)',
            'Net Sales (DPP)',
          ],
          previewRows: combinedTx.slice(0, 6).map((tx) => {
            const first = tx.items[0];
            const lookup = first ? productByItemCode.get(first.itemCode.toLowerCase()) : null;
            const catLabel = lookup
              ? `${lookup.subdept} → ${lookup.category}`
              : first?.dept && first?.category
                ? `${first.subdept || first.dept} → ${first.category} (via Subcategory)`
                : 'BELUM TERPETAKAN';
            return [
              tx.receiptNo,
              tx.dateISO,
              first?.itemCode ?? '-',
              first?.productName ?? '-',
              catLabel,
              formatIDR(tx.totalDpp > 0 ? tx.totalDpp : tx.totalAmount),
            ];
          }),
        });
      } else if (importKind === 'targets') {
        const combinedItemTargets: ItemTarget[] = [];
        const combinedBranchTargets: SalesTarget[] = [];
        const fileBreakdown: ImportFileBreakdownItem[] = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              {
                task: 'targets',
                branches: allBranches,
                existingBranchTargets: targets,
              },
              makeStageReporter(idx, file.name)
            );
            if (parsed.itemTargets.length === 0 && parsed.branchTargets.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            combinedItemTargets.push(...parsed.itemTargets);
            combinedBranchTargets.push(...parsed.branchTargets);
            const fBranches = new Set<string>();
            parsed.branchTargets.forEach((t) =>
              fBranches.add(branchNameLookup.get(t.branchId) ?? t.branchId)
            );
            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.itemTargets.length + parsed.branchTargets.length,
              coveredDates: [],
              branchLabels: Array.from(fBranches),
              summaryText: `${parsed.itemTargets.length} target item & ${parsed.branchTargets.length} target SPD outlet`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        if (combinedItemTargets.length === 0 && combinedBranchTargets.length === 0) {
          pushToast('Tidak ada baris target yang terbaca dari file yang dipilih.', 'warning');
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati: ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        setImportPreview({
          kind: 'targets',
          fileName: batchLabel,
          fileBreakdown,
          summaryText: `${combinedItemTargets.length} target item (NS & GM%) dan ${combinedBranchTargets.length} target SPD outlet dari ${fileBreakdown.length} file${formatElapsed()}`,
          unmappedCodes: [],
          itemTargetsToImport: combinedItemTargets,
          branchTargetsToImport: combinedBranchTargets,
          previewHeaders: ['SKU', 'Toko', 'Target NS', 'Target GM%', 'Target GP'],
          previewRows: combinedItemTargets.slice(0, 6).map((t) => [
            t.itemCode,
            allBranches.find((b) => b.id === t.branchId)?.name ?? 'Semua Toko',
            formatIDR(t.targetNs),
            `${t.targetGmPct.toFixed(1)}%`,
            formatIDR(t.targetGp),
          ]),
        });
      } else if (importKind === 'daily-sales-perf') {
        const workingBranches = [...allBranches];
        const discoveredMap = new Map<string, Branch>();
        const mergedPerfMap = new Map<string, DailySalesPerfRecord>();
        const allDates = new Set<string>();
        const allOutlets = new Set<string>();
        const detectedPeriods: string[] = [];
        let totalSkippedSubtotal = 0;
        let totalSkippedZero = 0;
        const fileBreakdown: ImportFileBreakdownItem[] = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              {
                task: 'daily-sales-perf',
                existingBranches: workingBranches,
              },
              makeStageReporter(idx, file.name)
            );
            if (parsed.records.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            totalSkippedSubtotal += parsed.skippedSubtotalRows;
            totalSkippedZero += parsed.skippedZeroRows;
            if (parsed.detectedPeriod) detectedPeriods.push(parsed.detectedPeriod);
            parsed.distinctDates.forEach((d) => allDates.add(d));
            parsed.outletNames.forEach((o) => allOutlets.add(o));
            parsed.discoveredBranches.forEach((b) => {
              if (!discoveredMap.has(b.id) && !workingBranches.some((eb) => eb.id === b.id)) {
                discoveredMap.set(b.id, b);
                workingBranches.push(b);
              }
            });
            parsed.records.forEach((rec) => {
              const key = `${rec.branchId.trim()}::${rec.dateISO.trim()}`;
              const prev = mergedPerfMap.get(key);
              if (!prev) {
                mergedPerfMap.set(key, rec.id === key ? rec : { ...rec, id: key });
              } else {
                const spdActual = rec.spdActual > 0 ? rec.spdActual : prev.spdActual;
                const stdActual = rec.stdActual > 0 ? rec.stdActual : prev.stdActual;
                const rawApc = rec.apcActual > 0 ? rec.apcActual : prev.apcActual;
                const apcActual =
                  rawApc > 0
                    ? rawApc
                    : spdActual > 0 && stdActual > 0
                      ? Math.round((spdActual / stdActual + Number.EPSILON) * 100) / 100
                      : 0;
                mergedPerfMap.set(key, {
                  ...prev,
                  ...rec,
                  id: key,
                  spdActual,
                  stdActual,
                  apcActual,
                  spdLm: rec.spdLm > 0 ? rec.spdLm : prev.spdLm,
                  spdLy: rec.spdLy > 0 ? rec.spdLy : prev.spdLy,
                  stdLm: rec.stdLm > 0 ? rec.stdLm : prev.stdLm,
                  stdLy: rec.stdLy > 0 ? rec.stdLy : prev.stdLy,
                  apcLm: rec.apcLm > 0 ? rec.apcLm : prev.apcLm,
                  apcLy: rec.apcLy > 0 ? rec.apcLy : prev.apcLy,
                  spdGrowthLmPct: rec.spdGrowthLmPct ?? prev.spdGrowthLmPct,
                  spdGrowthLyPct: rec.spdGrowthLyPct ?? prev.spdGrowthLyPct,
                  stdGrowthLmPct: rec.stdGrowthLmPct ?? prev.stdGrowthLmPct,
                  stdGrowthLyPct: rec.stdGrowthLyPct ?? prev.stdGrowthLyPct,
                  apcGrowthLmPct: rec.apcGrowthLmPct ?? prev.apcGrowthLmPct,
                  apcGrowthLyPct: rec.apcGrowthLyPct ?? prev.apcGrowthLyPct,
                });
              }
            });

            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.records.length,
              coveredDates: parsed.distinctDates,
              branchLabels: parsed.outletNames,
              summaryText: `${parsed.records.length} baris outlet×hari (${parsed.distinctDates.length} hari · ${parsed.outletNames.length} outlet${parsed.detectedPeriod ? ` · ${parsed.detectedPeriod}` : ''})`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        const combinedRecords = Array.from(mergedPerfMap.values()).sort((a, b) => {
          if (a.dateISO !== b.dateISO) return a.dateISO.localeCompare(b.dateISO);
          return a.siteName.localeCompare(b.siteName);
        });
        if (combinedRecords.length === 0) {
          pushToast('Tidak ada baris SPD, STD & APC yang terbaca. Pastikan kolom Site dan DO Date valid.', 'warning');
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati: ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        const sortedDates = Array.from(allDates).sort();
        const minD = sortedDates[0] ?? '';
        const maxD = sortedDates[sortedDates.length - 1] ?? '';
        const dateInfo =
          sortedDates.length > 0
            ? `${minD} s/d ${maxD} (${sortedDates.length} hari kerja)`
            : undefined;
        const discoveredList = Array.from(discoveredMap.values());
        const newOutletNote =
          discoveredList.length > 0
            ? ` · +${discoveredList.length} outlet baru (${discoveredList.slice(0, 5).map((b) => b.name).join(', ')}${discoveredList.length > 5 ? ', ...' : ''}) akan didaftarkan otomatis`
            : '';
        const zeroNote =
          totalSkippedZero > 0
            ? ` · ${totalSkippedZero} baris bernilai 0 dilewati`
            : '';
        const periodSummary = Array.from(new Set(detectedPeriods)).slice(0, 3).join(', ');
        setImportPreview({
          kind: 'daily-sales-perf',
          fileName: batchLabel,
          fileBreakdown,
          summaryText: `${combinedRecords.length.toLocaleString('id-ID')} baris outlet×hari dari ${fileBreakdown.length} file (${sortedDates.length} hari kerja · ${allOutlets.size} outlet${periodSummary ? ` · ${periodSummary}${detectedPeriods.length > 3 ? ', ...' : ''}` : ''} · ${totalSkippedSubtotal} subtotal dilewati${zeroNote})${newOutletNote}${formatElapsed()}`,
          coveredDateInfo: dateInfo,
          unmappedCodes: [],
          perfRecordsToImport: combinedRecords,
          discoveredBranchesToImport: discoveredList,
          previewHeaders: [
            'DO Date',
            'Toko',
            'SPD Actual',
            'SPD LM',
            'SPD LY',
            'STD Actual',
            'APC Actual',
          ],
          previewRows: combinedRecords.slice(0, 8).map((rec) => [
            rec.dateISO,
            rec.siteName,
            formatIDR(rec.spdActual),
            formatIDR(rec.spdLm),
            rec.spdLy > 0 ? formatIDR(rec.spdLy) : '-',
            rec.stdActual.toLocaleString('id-ID'),
            formatIDR(rec.apcActual),
          ]),
        });
      } else {
        const isExplicitOos = importKind === 'oos-report';
        const combinedSnaps: DailyStockSnapshot[] = [];
        const allCoveredDates = new Set<string>();
        const allUnmapped = new Set<string>();
        let totalMapped = 0;
        const fileBreakdown: ImportFileBreakdownItem[] = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              {
                task: 'daily-stock',
                branches: allBranches,
                masterProducts: products,
              },
              makeStageReporter(idx, file.name)
            );
            if (parsed.snapshots.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            const snapsToPush = isExplicitOos
              ? parsed.snapshots
                  .filter((s) => s.qty === 0 || parsed.isOosReport)
                  .map((s) => ({ ...s, qty: 0, isOosReport: true }))
              : parsed.snapshots;
            if (snapsToPush.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            for (let i = 0; i < snapsToPush.length; i++) {
              combinedSnaps.push(snapsToPush[i]);
            }
            totalMapped += parsed.mappedCount;
            parsed.coveredDates.forEach((d) => allCoveredDates.add(d));
            parsed.unmappedCodes.forEach((c) => allUnmapped.add(c));
            const fBranches = new Set<string>();
            snapsToPush.forEach((s) =>
              fBranches.add(branchNameLookup.get(s.branchId) ?? s.branchId)
            );
            fileBreakdown.push({
              fileName: file.name,
              rowCount: snapsToPush.length,
              coveredDates: parsed.coveredDates,
              branchLabels: Array.from(fBranches),
              summaryText: isExplicitOos
                ? parsed.isOosByItemMatrix
                  ? `${snapsToPush.length.toLocaleString('id-ID')} kejadian OOS (YES) dari ${(parsed.scannedItemCount ?? 0).toLocaleString('id-ID')} item · ${parsed.detectedSite || Array.from(fBranches).join(', ')} (${parsed.detectedPeriod || `${parsed.coveredDates.length} tgl`})`
                  : `${snapsToPush.length.toLocaleString('id-ID')} baris OOS / stok 0 (${parsed.mappedCount.toLocaleString('id-ID')} cocok Master Produk)`
                : `${snapsToPush.length.toLocaleString('id-ID')} baris stok harian (${parsed.mappedCount.toLocaleString('id-ID')} cocok Master Produk)`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        if (combinedSnaps.length === 0) {
          pushToast(
            isExplicitOos
              ? 'Tidak ada baris OOS (stok 0) yang terbaca dari file yang dipilih.'
              : 'Tidak ada baris stok harian yang terbaca dari file yang dipilih.',
            'warning'
          );
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati: ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        const sortedDates = Array.from(allCoveredDates).sort();
        const minD = sortedDates[0] ?? '';
        const maxD = sortedDates[sortedDates.length - 1] ?? '';
        const dateInfo =
          sortedDates.length > 0
            ? `${minD} s/d ${maxD} (${sortedDates.length} tanggal)`
            : undefined;
        setImportPreview({
          kind: isExplicitOos ? 'oos-report' : 'daily-stock',
          fileName: batchLabel,
          fileBreakdown,
          summaryText: isExplicitOos
            ? `${combinedSnaps.length.toLocaleString('id-ID')} baris data OOS (stok 0) dari ${fileBreakdown.length} file (${totalMapped.toLocaleString('id-ID')} cocok Master Produk)${formatElapsed()}`
            : `${combinedSnaps.length.toLocaleString('id-ID')} baris stok harian dari ${fileBreakdown.length} file (${totalMapped.toLocaleString('id-ID')} cocok dengan Master Produk)${formatElapsed()}`,
          coveredDateInfo: dateInfo,
          unmappedCodes: Array.from(allUnmapped),
          stockToImport: combinedSnaps,
          previewHeaders: isExplicitOos
            ? ['Tanggal', 'Toko', 'SKU', 'Nama Produk', 'Tag', 'Status', 'Qty']
            : ['Tanggal', 'Toko', 'SKU', 'Category (Lookup Master)', 'Qty'],
          previewRows: combinedSnaps.slice(0, 6).map((s) => {
            const lookup = productByItemCode.get(s.itemCode.toLowerCase());
            if (isExplicitOos) {
              return [
                s.dateISO,
                allBranches.find((b) => b.id === s.branchId)?.name ?? s.branchId,
                s.itemCode,
                lookup?.name ?? s.itemName ?? '-',
                s.tag || lookup?.tag || '-',
                s.status || lookup?.status || 'Active',
                s.qty,
              ];
            }
            return [
              s.dateISO,
              allBranches.find((b) => b.id === s.branchId)?.name ?? s.branchId,
              s.itemCode,
              lookup?.category ?? 'BELUM TERPETAKAN',
              s.qty,
            ];
          }),
        });
      }
    } catch {
      pushToast('Gagal membaca file Excel/CSV. Pastikan format kolom valid.', 'warning');
    } finally {
      setIsParsing(false);
      setParseStage('');
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selected = Array.from(e.target.files ?? []);
    if (selected.length === 0) return;
    await processSelectedFiles(selected);
  };

  const handleCommitImport = async () => {
    if (!importPreview || isCommittingImport) return;
    setIsCommittingImport(true);
    await new Promise((resolve) => window.setTimeout(resolve, 0));

    try {
      const branchNameMap = new Map<string, string>(allBranches.map((b) => [b.id, b.name]));
      let rowCount = 0;
      const dateSet = new Set<string>();
      const branchLabelSet = new Set<string>();

      if (importPreview.kind === 'master-product' && importPreview.productsToImport) {
        importMasterProducts(importPreview.productsToImport, importMode);
        rowCount = importPreview.productsToImport.length;
      } else if (importPreview.kind === 'customer-invoices' && importPreview.txToImport) {
        importTransactions(
          importPreview.txToImport,
          importMode,
          importPreview.autoCreatedProductsToImport
        );
        rowCount = importPreview.txToImport.length;
        for (let i = 0; i < importPreview.txToImport.length; i++) {
          const t = importPreview.txToImport[i];
          if (t.dateISO) dateSet.add(t.dateISO);
          branchLabelSet.add(branchNameMap.get(t.branchId) ?? t.branchId);
        }
      } else if (importPreview.kind === 'targets') {
        const items = importPreview.itemTargetsToImport ?? [];
        const brTargets = importPreview.branchTargetsToImport ?? [];
        importTargets(items, brTargets, importMode);
        rowCount = items.length + brTargets.length;
        for (let i = 0; i < brTargets.length; i++) {
          const t = brTargets[i];
          branchLabelSet.add(branchNameMap.get(t.branchId) ?? t.branchId);
        }
      } else if (
        (importPreview.kind === 'daily-stock' || importPreview.kind === 'oos-report') &&
        importPreview.stockToImport
      ) {
        const isOosOnly =
          importPreview.kind === 'oos-report' ||
          (importPreview.stockToImport.length > 0 &&
            importPreview.stockToImport.every((s) => Boolean(s.isOosReport)));
        importDailyStock(importPreview.stockToImport, importMode, { isOosReport: isOosOnly });
        rowCount = importPreview.stockToImport.length;
        for (let i = 0; i < importPreview.stockToImport.length; i++) {
          const s = importPreview.stockToImport[i];
          if (s.dateISO) dateSet.add(s.dateISO);
          branchLabelSet.add(branchNameMap.get(s.branchId) ?? s.branchId);
        }
      } else if (importPreview.kind === 'daily-sales-perf' && importPreview.perfRecordsToImport) {
        importDailySalesPerformance(
          importPreview.perfRecordsToImport,
          importPreview.discoveredBranchesToImport ?? [],
          importMode
        );
        rowCount = importPreview.perfRecordsToImport.length;
        for (let i = 0; i < importPreview.perfRecordsToImport.length; i++) {
          const r = importPreview.perfRecordsToImport[i];
          if (r.dateISO) dateSet.add(r.dateISO);
          if (r.siteName) branchLabelSet.add(r.siteName);
        }
      }

      if (importPreview.fileBreakdown && importPreview.fileBreakdown.length > 0) {
        importPreview.fileBreakdown.forEach((item) => {
          recordUploadLog({
            fileName: item.fileName,
            importKind: importPreview.kind,
            importMode,
            rowCount: item.rowCount,
            coveredDates: item.coveredDates,
            branchLabels: item.branchLabels,
            summaryText: item.summaryText,
          });
        });
      } else {
        recordUploadLog({
          fileName: importPreview.fileName,
          importKind: importPreview.kind,
          importMode,
          rowCount,
          coveredDates: Array.from(dateSet),
          branchLabels: Array.from(branchLabelSet),
          summaryText: importPreview.summaryText,
        });
      }
      invalidateSubmenu('mst-monitoring');
      if (importPreview.kind === 'master-product') {
        invalidateSubmenu('mst-harga');
        if (activeCacheKey !== 'mst-sales') invalidateSubmenu('mst-sales');
      }
      setImportPreview(null);
      // Keep active submenu mounted (status: 'ready') without flashing full-page skeleton loader
      refresh();
    } finally {
      setIsCommittingImport(false);
    }
  };

  if (isInitialLoading) {
    const scopeLabel =
      activeScope === 'sales'
        ? 'Memuat Master Data Sales...'
        : activeScope === 'stok'
          ? 'Memuat Master Data Stok Harian...'
          : 'Memuat Master Data Produk & Target...';
    return <MasterSkeletonLoader variant="master-table" label={scopeLabel} />;
  }

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            {activeScope === 'sales'
              ? 'Master Data Sales'
              : activeScope === 'stok'
                ? 'Master Data Stok Harian'
                : activeScope === 'product'
                  ? 'Master Data Produk & Target'
                  : 'Master Data & Import'}
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <MasterRefreshButton
            isRefreshing={isRefreshing}
            lastFetchedAtISO={lastFetchedAtISO}
            onRefresh={refresh}
          />
          {activeScope === 'stok' && (
            <button
              type="button"
              onClick={() => setActiveMenu('report-stok')}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
            >
              <span>Buka Report Inventory →</span>
            </button>
          )}

          {canEditMaster && activeTab === 'produk' && (
            <button
              type="button"
              onClick={() => openAddProduct()}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs sm:text-sm font-semibold transition-colors"
            >
              <Plus className="w-4 h-4" />
              <span>Tambah Produk</span>
            </button>
          )}

          {canEditMaster && activeTab === 'cabang' && (
            <button
              type="button"
              onClick={openAddBranch}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs sm:text-sm font-semibold transition-colors"
            >
              <Plus className="w-4 h-4" />
              <span>Tambah Toko / Warehouse</span>
            </button>
          )}
        </div>
      </div>

      {/* Warning Banner if any uploaded SKU is not yet in Master Produk */}
      {unmappedItemCodesInTx.length > 0 && (
        <div className="bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900/60 rounded-2xl p-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-start gap-2.5">
            <AlertTriangle className="w-4 h-4 text-amber-600 dark:text-amber-400 mt-0.5 shrink-0" />
            <div className="text-xs text-amber-900 dark:text-amber-200">
              <strong>{unmappedItemCodesInTx.length} SKU</strong> dari transaksi impor belum memiliki pemetaan di Master Produk:{' '}
              <span className="font-mono-num">
                {unmappedItemCodesInTx.slice(0, 4).map((u) => u.itemCode).join(', ')}
              </span>
            </div>
          </div>
          {canEditMaster && (
            <button
              type="button"
              onClick={() =>
                openAddProduct(unmappedItemCodesInTx[0].itemCode, unmappedItemCodesInTx[0].name)
              }
              className="px-3 py-1.5 rounded-xl bg-amber-600 text-white text-xs font-semibold hover:bg-amber-700"
            >
              Petakan Item Pertama
            </button>
          )}
        </div>
      )}

      {/* Sumber Data Report & Pembersihan Data */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
              Sumber Data yang Ditampilkan di Report
            </div>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              {defaultSnapshotMeta ? (
                <>
                  Data Default Aplikasi tersimpan:{' '}
                  <span className="font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                    {new Date(defaultSnapshotMeta.savedAtISO).toLocaleString('id-ID')}
                  </span>{' '}
                  ({defaultSnapshotMeta.productCount.toLocaleString('id-ID')} produk ·{' '}
                  {defaultSnapshotMeta.txCount.toLocaleString('id-ID')} transaksi ·{' '}
                  {defaultSnapshotMeta.branchCount} toko/warehouse).
                </>
              ) : (
                <>
                  Simpan semua data hasil upload saat ini sebagai Data Default Aplikasi, atau kosongkan data bila ingin mulai dari 0.
                </>
              )}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {canEditMaster && (
              <button
                type="button"
                disabled={isSavingDefault}
                onClick={async () => {
                  setIsSavingDefault(true);
                  try {
                    await saveCurrentDataAsDefault();
                  } finally {
                    setIsSavingDefault(false);
                  }
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#CFC49E] dark:border-indigo-700/60 bg-[#FDF9EC] dark:bg-indigo-950/40 text-[#5C4E0E] dark:text-indigo-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-indigo-900/50 text-xs font-semibold transition-colors disabled:opacity-60"
              >
                {isSavingDefault ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <BookmarkCheck className="w-3.5 h-3.5" />
                )}
                <span>
                  {isSavingDefault
                    ? 'Menyimpan Data Default...'
                    : 'Jadikan Semua Data Saat Ini sebagai Default'}
                </span>
              </button>
            )}
          </div>
        </div>

        <div
          className={`grid grid-cols-1 sm:grid-cols-2 ${
            activeScope === 'all'
              ? 'lg:grid-cols-5'
              : activeScope === 'sales'
                ? 'lg:grid-cols-3'
                : 'lg:grid-cols-2'
          } gap-2.5 text-xs`}
        >
          {(
            [
              {
                key: 'dailyperf' as const,
                scopes: ['all', 'sales'] as const,
                label: 'Import SPD, STD & APC',
                count: `${explicitPerfCount.toLocaleString('id-ID')} baris harian`,
              },
              {
                key: 'transactions' as const,
                scopes: ['all', 'sales'] as const,
                label: 'Transaksi Penjualan',
                count: `${transactions.length.toLocaleString('id-ID')} invoice`,
              },
              {
                key: 'hist' as const,
                scopes: ['all', 'sales'] as const,
                label: 'Histori 2024–2026',
                count: `${histBaselines.length} baris baseline`,
              },
              {
                key: 'products' as const,
                scopes: ['all', 'product'] as const,
                label: 'Master Produk & Target Item',
                count: `${products.length} SKU`,
              },
              {
                key: 'stock' as const,
                scopes: ['all', 'stok'] as const,
                label: 'Snapshot Stok Harian (OOS)',
                count: `${dailyStockSnapshots.length.toLocaleString('id-ID')} baris`,
              },
            ].filter((item) => (item.scopes as readonly string[]).includes(activeScope))
          ).map((item) => (
            <div
              key={item.key}
              className="flex items-center justify-between gap-2 px-3 py-2 rounded-xl bg-slate-50 dark:bg-slate-800/70 border border-slate-200/70 dark:border-slate-700/70"
            >
              <div className="min-w-0">
                <div className="font-semibold text-slate-700 dark:text-slate-200 truncate">
                  {item.label}
                </div>
                <div className="text-[11px] font-mono-num text-slate-500 dark:text-slate-400">
                  {item.count}
                </div>
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Segmented Navigation Tabs (Filtered by active Master submenu scope) */}
      <div className="inline-flex flex-wrap items-center gap-1 p-1.5 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800">
        {(
          [
            ...(activeScope === 'all' || activeScope === 'product'
              ? [{ id: 'produk' as const, label: 'Master Produk', icon: Package, count: products.length }]
              : []),
            ...(activeScope === 'all' || activeScope === 'sales'
              ? [{ id: 'cabang' as const, label: 'Master Toko & Warehouse', icon: Store, count: branches.length }]
              : []),
            ...(activeScope === 'all' || activeScope === 'product'
              ? [{ id: 'target' as const, label: 'Target Item (GM%) & SPD', icon: Target, count: itemTargets.length }]
              : []),
            ...(canImport
              ? [
                  {
                    id: 'import' as const,
                    label:
                      activeScope === 'sales'
                        ? 'Import Sales & SPD'
                        : activeScope === 'stok'
                          ? 'Import Stok Harian'
                          : activeScope === 'product'
                            ? 'Import Produk & Target'
                            : 'Import Data (Excel/CSV)',
                    icon: UploadCloud,
                  },
                ]
              : []),
          ] as ReadonlyArray<{
            id: MasterTab;
            label: string;
            icon: typeof Package;
            count?: number;
          }>
        ).map((item) => {
          const Icon = item.icon;
          const active = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => setTab(item.id)}
              className={`inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs sm:text-sm font-medium transition-colors whitespace-nowrap ${
                active
                  ? 'bg-[#F9A602] text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
              }`}
            >
              <Icon className="w-4 h-4" />
              <span>{item.label}</span>
              {typeof item.count === 'number' && (
                <span
                  className={`text-[11px] font-mono-num ${
                    active ? 'text-indigo-100' : 'text-slate-400'
                  }`}
                >
                  ({item.count})
                </span>
              )}
            </button>
          );
        })}
      </div>

      {/* TAB 1: MASTER PRODUK (SKU, Product Name, Dept, Subdept, Category, Subcategory) */}
      {activeTab === 'produk' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 space-y-4">
          {/* Quick Search & Active Column Filter Toolbar */}
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={prodLocalSearch}
                  onChange={(e) => setProdLocalSearch(e.target.value)}
                  placeholder="Cari SKU, Nama Produk, Dept, Category, Tag..."
                  className="pl-8 pr-7 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-slate-800 dark:text-slate-100 w-64 sm:w-80 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                />
                {prodLocalSearch && (
                  <button
                    type="button"
                    onClick={() => setProdLocalSearch('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
                    aria-label="Hapus pencarian"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              <span className="text-xs text-slate-500 dark:text-slate-400 font-mono-num">
                Menampilkan <strong className="text-slate-800 dark:text-white">{filteredProducts.length.toLocaleString('id-ID')}</strong> dari{' '}
                {products.length.toLocaleString('id-ID')} produk
              </span>
            </div>

            {hasActiveProdFilters && (
              <button
                type="button"
                onClick={handleResetAllProdFilters}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE9D4] dark:hover:bg-slate-700 transition-colors self-start sm:self-auto"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Reset Semua Filter</span>
              </button>
            )}
          </div>

          {(activeColFilterSets.length > 0 || prodSort) && (
            <div className="flex flex-wrap items-center gap-1.5 text-xs">
              {prodSort && (
                <button
                  type="button"
                  onClick={() => setProdSort(null)}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 text-[#5C4E0E] dark:text-[#FACC15] font-medium hover:opacity-80 cursor-pointer"
                >
                  <span>
                    Urut: {PRODUCT_COLUMN_LABELS[prodSort.col as ProductColumnKey] ?? prodSort.col} (
                    {prodSort.col === 'costPrice'
                      ? prodSort.dir === 'asc'
                        ? 'Terkecil → Terbesar'
                        : 'Terbesar → Terkecil'
                      : prodSort.dir === 'asc'
                        ? 'A → Z'
                        : 'Z → A'}
                    )
                  </span>
                  <X className="w-3 h-3" />
                </button>
              )}
              {activeColFilterSets.map(([colKey, valSet]) => (
                <button
                  key={colKey}
                  type="button"
                  onClick={() => handleProductColFilter(colKey, [], true)}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-medium hover:opacity-80 cursor-pointer"
                >
                  <span>
                    {PRODUCT_COLUMN_LABELS[colKey]}: {valSet.size} dipilih
                  </span>
                  <X className="w-3 h-3" />
                </button>
              ))}
            </div>
          )}

          <FreezeTableContainer maxHeightClass="max-h-[calc(100vh-280px)]">
            <table className="w-full text-left border-separate border-spacing-0 text-xs sm:text-sm min-w-[1100px]">
              <thead>
                <tr className="text-xs">
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[132px] min-w-[132px] max-w-[132px] py-2.5 px-3`}
                  >
                    <ExcelHeaderFilter
                      label="SKU"
                      colKey="sku"
                      getOptions={() => getProductColumnOptions('sku')}
                      selectedValues={prodColumnFilters.sku ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('sku', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari SKU..."
                    />
                  </th>
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-[132px] w-[248px] min-w-[248px] max-w-[248px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                  >
                    <ExcelHeaderFilter
                      label="Product Name"
                      colKey="name"
                      getOptions={() => getProductColumnOptions('name')}
                      selectedValues={prodColumnFilters.name ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('name', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari nama produk..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[130px]`}>
                    <ExcelHeaderFilter
                      label="Dept"
                      colKey="dept"
                      getOptions={() => getProductColumnOptions('dept')}
                      selectedValues={prodColumnFilters.dept ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('dept', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari dept..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[155px]`}>
                    <ExcelHeaderFilter
                      label="Subdept"
                      colKey="subdept"
                      getOptions={() => getProductColumnOptions('subdept')}
                      selectedValues={prodColumnFilters.subdept ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('subdept', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari subdept..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[155px]`}>
                    <ExcelHeaderFilter
                      label="Category"
                      colKey="category"
                      getOptions={() => getProductColumnOptions('category')}
                      selectedValues={prodColumnFilters.category ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('category', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari category..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[155px]`}>
                    <ExcelHeaderFilter
                      label="Subcategory"
                      colKey="subcategory"
                      getOptions={() => getProductColumnOptions('subcategory')}
                      selectedValues={prodColumnFilters.subcategory ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('subcategory', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari subcategory..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[125px]`}>
                    <ExcelHeaderFilter
                      label="HPP"
                      colKey="costPrice"
                      align="right"
                      isNumeric
                      getOptions={() => getProductColumnOptions('costPrice')}
                      selectedValues={prodColumnFilters.costPrice ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('costPrice', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari HPP..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[100px]`}>
                    <ExcelHeaderFilter
                      label="Tag"
                      colKey="tag"
                      align="center"
                      getOptions={() => getProductColumnOptions('tag')}
                      selectedValues={prodColumnFilters.tag ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('tag', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari tag..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[105px]`}>
                    <ExcelHeaderFilter
                      label="Status"
                      colKey="status"
                      align="center"
                      getOptions={() => getProductColumnOptions('status')}
                      selectedValues={prodColumnFilters.status ?? []}
                      onApplyFilter={(vals, isAll) => handleProductColFilter('status', vals, isAll)}
                      sortState={prodSort}
                      onSortChange={setProdSort}
                      searchPlaceholder="Cari status..."
                    />
                  </th>
                  {canEditMaster && (
                    <th className={`${FREEZE_TH_CORNER_RIGHT} w-[84px] min-w-[84px] py-2.5 px-3 text-right`}>
                      Aksi
                    </th>
                  )}
                </tr>
              </thead>
              <tbody>
                {paginatedProducts.length === 0 ? (
                  <tr>
                    <td
                      colSpan={canEditMaster ? 10 : 9}
                      className="py-10 text-center text-xs text-slate-400"
                    >
                      Tidak ada produk yang cocok dengan filter yang dipilih.
                    </td>
                  </tr>
                ) : (
                  paginatedProducts.map((p) => {
                    const roleGrp = resolveRoleCategoryGroup(p.tag, tagRules);
                    const prodStatus = p.status === 'Inactive' ? 'Inactive' : 'Active';
                    return (
                      <tr
                        key={p.id}
                        className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                      >
                        <td
                          className={`${FREEZE_TD_LEFT} left-0 w-[132px] min-w-[132px] max-w-[132px] py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-[#F59E0B] whitespace-nowrap truncate`}
                        >
                          {p.sku || p.itemCode}
                        </td>
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-[132px] w-[248px] min-w-[248px] max-w-[248px] py-2.5 px-3`}
                        >
                          <div className="font-semibold text-slate-800 dark:text-slate-100 truncate">
                            {p.name}
                          </div>
                          <div className="text-[11px] text-slate-400 font-mono-num truncate">
                            {p.baseUom}
                            {p.sellPrice > 0 ? ` · HJ ${formatIDR(p.sellPrice)}` : ''}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-xs font-medium text-slate-700 dark:text-slate-200 whitespace-nowrap">
                          {p.dept}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-xs text-slate-600 dark:text-slate-300 whitespace-nowrap">
                          {p.subdept}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-xs text-slate-600 dark:text-slate-300 whitespace-nowrap">
                          {p.category}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">
                          {p.subcategory}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-right font-mono-num text-xs font-semibold text-slate-800 dark:text-slate-100 whitespace-nowrap">
                          {formatIDR(p.costPrice)}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-center whitespace-nowrap">
                          <div className="font-mono-num text-xs font-bold text-[#5C4E0E] dark:text-amber-300">
                            {p.tag || '-'}
                          </div>
                          {roleGrp && (
                            <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                              {roleGrp}
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-center whitespace-nowrap">
                          <span
                            className={`text-xs font-semibold ${
                              prodStatus === 'Active'
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : 'text-rose-600 dark:text-rose-400'
                            }`}
                          >
                            {prodStatus}
                          </span>
                        </td>
                        {canEditMaster && (
                          <td
                            className={`${FREEZE_TD_RIGHT} w-[84px] min-w-[84px] py-2.5 px-3 text-right whitespace-nowrap`}
                          >
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => openEditProduct(p)}
                                className="p-1.5 rounded-lg text-slate-500 hover:text-[#F9A602] hover:bg-indigo-50 dark:hover:bg-indigo-950/50 transition-colors cursor-pointer"
                                title="Edit Master Produk"
                              >
                                <Pencil className="w-4 h-4" />
                              </button>
                              <button
                                type="button"
                                onClick={() => deleteProduct(p.id)}
                                className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                                title="Hapus Produk"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </FreezeTableContainer>
          <TablePagination
            currentPage={prodPage}
            totalItems={filteredProducts.length}
            pageSize={MASTER_PAGE_SIZE}
            onPageChange={setProdPage}
            unitLabel="produk"
          />
        </div>
      )}

      {/* TAB 2: MASTER TOKO & WAREHOUSE (with Toko / Warehouse category + Default Template) */}
      {activeTab === 'cabang' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-[#E8E2CC] dark:border-slate-800">
            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { id: 'ALL' as const, label: `Semua (${branchCategoryCounts.all})` },
                  { id: 'Toko' as const, label: `Toko (${branchCategoryCounts.toko})` },
                  { id: 'Warehouse' as const, label: `Warehouse (${branchCategoryCounts.warehouse})` },
                ] as const
              ).map((item) => {
                const active = branchCategoryFilter === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => setBranchCategoryFilter(item.id)}
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold transition-colors ${
                      active
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                    }`}
                  >
                    {item.id === 'Warehouse' ? (
                      <Warehouse className="w-3.5 h-3.5" />
                    ) : item.id === 'Toko' ? (
                      <Store className="w-3.5 h-3.5" />
                    ) : null}
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {defaultBranchesSavedAtISO && (
                <span className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                  Template tersimpan: {new Date(defaultBranchesSavedAtISO).toLocaleString('id-ID')}
                </span>
              )}
              {canEditMaster && (
                <button
                  type="button"
                  disabled={isSavingBranchTemplate}
                  onClick={async () => {
                    setIsSavingBranchTemplate(true);
                    try {
                      await saveBranchesAsDefaultTemplate();
                    } finally {
                      setIsSavingBranchTemplate(false);
                    }
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#CFC49E] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors disabled:opacity-60"
                >
                  {isSavingBranchTemplate ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <BookmarkCheck className="w-3.5 h-3.5" />
                  )}
                  <span>Simpan sebagai Template Default</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => exportBranchesTemplateXLSX(branches)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors"
              >
                <Download className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>Unduh Template (.xlsx)</span>
              </button>
              {hasActiveBranchFilters && (
                <button
                  type="button"
                  onClick={() => {
                    setBranchColFilters({});
                    setBranchSort(null);
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors cursor-pointer"
                >
                  <RotateCcw className="w-3 h-3" />
                  <span>Reset Filter</span>
                </button>
              )}
            </div>
          </div>

          <FreezeTableContainer maxHeightClass="max-h-[calc(100vh-280px)]">
            <table className="w-full text-left border-separate border-spacing-0 min-w-[920px] text-xs sm:text-sm">
              <thead>
                <tr className="text-xs">
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[100px] min-w-[100px] max-w-[100px] py-2.5 px-3`}
                  >
                    <ExcelHeaderFilter
                      label="Kode"
                      colKey="code"
                      getOptions={() => buildColumnFilterOptions(baseBranchesByCat, (b) => b.code)}
                      selectedValues={branchColFilters.code ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('code', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari kode..."
                    />
                  </th>
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-[100px] w-[200px] min-w-[200px] max-w-[200px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                  >
                    <ExcelHeaderFilter
                      label="Toko"
                      colKey="name"
                      getOptions={() => buildColumnFilterOptions(baseBranchesByCat, (b) => b.name)}
                      selectedValues={branchColFilters.name ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('name', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari toko..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[125px]`}>
                    <ExcelHeaderFilter
                      label="Kategori"
                      colKey="category"
                      getOptions={() =>
                        buildColumnFilterOptions(baseBranchesByCat, (b) =>
                          b.category === 'Warehouse' ? 'Warehouse' : 'Toko'
                        )
                      }
                      selectedValues={branchColFilters.category ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('category', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari kategori..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[130px]`}>
                    <ExcelHeaderFilter
                      label="Kota"
                      colKey="city"
                      getOptions={() => buildColumnFilterOptions(baseBranchesByCat, (b) => b.city)}
                      selectedValues={branchColFilters.city ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('city', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari kota..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[165px]`}>
                    <ExcelHeaderFilter
                      label="Klasifikasi (MTD/YTD)"
                      colKey="storeType"
                      getOptions={() =>
                        buildColumnFilterOptions(baseBranchesByCat, (b) =>
                          b.category === 'Warehouse' ? 'DC / Gudang' : b.storeType
                        )
                      }
                      selectedValues={branchColFilters.storeType ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('storeType', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari klasifikasi..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[155px]`}>
                    <ExcelHeaderFilter
                      label="PIC / Kepala"
                      colKey="manager"
                      getOptions={() => buildColumnFilterOptions(baseBranchesByCat, (b) => b.manager)}
                      selectedValues={branchColFilters.manager ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('manager', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari PIC..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[110px]`}>
                    <ExcelHeaderFilter
                      label="Status"
                      colKey="status"
                      getOptions={() =>
                        buildColumnFilterOptions(baseBranchesByCat, (b) =>
                          b.status === 'aktif' ? 'Aktif' : 'Nonaktif'
                        )
                      }
                      selectedValues={branchColFilters.status ?? []}
                      onApplyFilter={(vals, isAll) => setBranchColFilter('status', vals, isAll)}
                      sortState={branchSort}
                      onSortChange={setBranchSort}
                      searchPlaceholder="Cari status..."
                    />
                  </th>
                  {canEditMaster && (
                    <th className={`${FREEZE_TH_CORNER_RIGHT} w-[88px] min-w-[88px] py-2.5 px-3 text-right`}>
                      Aksi
                    </th>
                  )}
                </tr>
              </thead>
              <tbody className="text-sm">
                {filteredBranches.map((b) => {
                  const cat: BranchCategory = b.category === 'Warehouse' ? 'Warehouse' : 'Toko';
                  return (
                    <tr
                      key={b.id}
                      className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                    >
                      <td
                        className={`${FREEZE_TD_LEFT} left-0 w-[100px] min-w-[100px] max-w-[100px] py-3 px-3 font-mono-num font-semibold text-[#5C4E0E] dark:text-[#F59E0B] whitespace-nowrap truncate`}
                      >
                        {b.code}
                      </td>
                      <td
                        className={`${FREEZE_TD_LEFT_EDGE} left-[100px] w-[200px] min-w-[200px] max-w-[200px] py-3 px-3 font-semibold text-slate-900 dark:text-white truncate`}
                      >
                        {b.name}
                      </td>
                      <td className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                        <span
                          className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold ${
                            cat === 'Warehouse'
                              ? 'bg-[#DDD5B8]/70 text-[#5C4E0E] dark:bg-amber-950/50 dark:text-amber-300'
                              : 'bg-indigo-50 text-[#F9A602] dark:bg-indigo-950/50 dark:text-indigo-300'
                          }`}
                        >
                          {cat === 'Warehouse' ? (
                            <Warehouse className="w-3 h-3" />
                          ) : (
                            <Store className="w-3 h-3" />
                          )}
                          <span>{cat}</span>
                        </span>
                      </td>
                      <td className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {b.city}
                      </td>
                      <td className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-xs font-semibold whitespace-nowrap">
                        <span
                          className={
                            b.storeType === 'New Store'
                              ? 'text-[#F9A602] dark:text-indigo-400'
                              : 'text-slate-600 dark:text-slate-300'
                          }
                        >
                          {cat === 'Warehouse' ? 'DC / Gudang' : b.storeType}
                        </span>
                      </td>
                      <td className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {b.manager}
                      </td>
                      <td className="py-3 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                        <span
                          className={`text-xs font-semibold ${
                            b.status === 'aktif'
                              ? 'text-emerald-600 dark:text-emerald-400'
                              : 'text-slate-400'
                          }`}
                        >
                          {b.status === 'aktif' ? 'Aktif' : 'Nonaktif'}
                        </span>
                      </td>
                      {canEditMaster && (
                        <td
                          className={`${FREEZE_TD_RIGHT} w-[88px] min-w-[88px] py-3 px-3 text-right whitespace-nowrap`}
                        >
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => openEditBranch(b)}
                              className="p-1.5 rounded-lg text-slate-500 hover:text-[#F9A602] hover:bg-indigo-50 dark:hover:bg-indigo-950/50 transition-colors cursor-pointer"
                              title="Edit Toko / Warehouse"
                            >
                              <Pencil className="w-4 h-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => deleteBranch(b.id)}
                              className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                              title="Hapus Toko / Warehouse"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        </td>
                      )}
                    </tr>
                  );
                })}
                {filteredBranches.length === 0 && (
                  <tr>
                    <td
                      colSpan={canEditMaster ? 8 : 7}
                      className="py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                    >
                      Tidak ada data untuk kategori {branchCategoryFilter} yang cocok dengan filter saat ini.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </FreezeTableContainer>
        </div>
      )}

      {/* TAB 3: TARGET SPD TOKO + TARGET ITEM & GM% */}
      {activeTab === 'target' && (
        <div className="space-y-6">
          {/* Target SPD per Toko */}
          <div>
            <h2 className="text-base font-bold text-slate-900 dark:text-white mb-3">
              Target SPD, STD &amp; APC per Toko
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {branches.map((b) => {
                const draft = getDraftForBranch(b.id);
                return (
                  <div
                    key={b.id}
                    className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 space-y-4"
                  >
                    <div className="flex items-center justify-between">
                      <div>
                        <h3 className="text-sm font-bold text-slate-900 dark:text-white">
                          {b.name}
                        </h3>
                        <p className="text-xs text-slate-400">
                          {b.code} · {b.storeType}
                        </p>
                      </div>
                      {canEditMaster && (
                        <button
                          type="button"
                          onClick={() => upsertTarget(draft)}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                        >
                          <Save className="w-3.5 h-3.5" />
                          <span>Simpan</span>
                        </button>
                      )}
                    </div>

                    <div className="grid grid-cols-3 gap-2.5">
                      <div>
                        <label className="block text-[11px] font-medium text-slate-500 mb-1">
                          Target SPD (Rp)
                        </label>
                        <input
                          type="number"
                          min={100000}
                          step={50000}
                          disabled={!canEditMaster}
                          value={draft.dailySpdTarget}
                          onChange={(e) =>
                            updateDraftField(b.id, 'dailySpdTarget', Number(e.target.value))
                          }
                          className="w-full px-2.5 py-1.5 text-xs font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/50 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-medium text-slate-500 mb-1">
                          Target STD
                        </label>
                        <input
                          type="number"
                          min={1}
                          disabled={!canEditMaster}
                          value={draft.dailyStdTarget}
                          onChange={(e) =>
                            updateDraftField(b.id, 'dailyStdTarget', Number(e.target.value))
                          }
                          className="w-full px-2.5 py-1.5 text-xs font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/50 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                        />
                      </div>

                      <div>
                        <label className="block text-[11px] font-medium text-slate-500 mb-1">
                          Target APC
                        </label>
                        <input
                          type="number"
                          min={1000}
                          disabled={!canEditMaster}
                          value={draft.apcTarget}
                          onChange={(e) =>
                            updateDraftField(b.id, 'apcTarget', Number(e.target.value))
                          }
                          className="w-full px-2.5 py-1.5 text-xs font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/50 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                        />
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Target Bulanan NS & GP per Toko (Jan–Des) untuk akurasi Target MTD & YTD Sales Perform */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                Target Bulanan NS &amp; GP per Toko (Jan–Des {monthlyTargetYear})
              </h2>
              <div className="flex items-center gap-2">
                {(() => {
                  const yrNum = Number(monthlyTargetYear) || 2026;
                  const { startDate, endDate } = yearToRangeISO(yrNum);
                  return (
                    <SingleCalendarRangePicker
                      startDate={startDate}
                      endDate={endDate}
                      displayLabel={`Tahun ${yrNum}`}
                      onChangeRange={(_, endISO) => {
                        const { year } = extractYearMonthFromISO(endISO);
                        setMonthlyTargetYear(String(year));
                      }}
                      buttonClassName="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                    />
                  );
                })()}
                {canEditMaster && (
                  <button
                    type="button"
                    onClick={() => {
                      branches
                        .filter((b) => b.category !== 'Warehouse')
                        .forEach((b) => upsertTarget(getDraftForBranch(b.id)));
                    }}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>Simpan Semua Target Bulanan</span>
                  </button>
                )}
              </div>
            </div>

            {(() => {
              const storeBranches = branches.filter((b) => b.category !== 'Warehouse');
              const setMonthlyFilter = (col: string, vals: string[], isAll: boolean) => {
                setMonthlyTargetColFilters((prev) => {
                  const next = { ...prev };
                  if (isAll || vals.length === 0) delete next[col];
                  else next[col] = vals;
                  return next;
                });
              };
              const getBranchAnnualNs = (bId: string) => {
                const draft = getDraftForBranch(bId);
                return Array.from({ length: 12 }, (_, idx) => {
                  const mm = String(idx + 1).padStart(2, '0');
                  return draft.monthlyTargets?.[`${monthlyTargetYear}-${mm}`]?.targetNs ?? 0;
                }).reduce((s, v) => s + v, 0);
              };
              const visibleStoreBranches = storeBranches
                .filter((b) => {
                  if (!matchColumnFilterValue(b.name, monthlyTargetColFilters.branch)) return false;
                  if (!matchColumnFilterValue(getBranchAnnualNs(b.id), monthlyTargetColFilters.total)) {
                    return false;
                  }
                  for (let idx = 0; idx < 12; idx++) {
                    const mCol = `m${idx + 1}`;
                    const allowed = monthlyTargetColFilters[mCol];
                    if (allowed && allowed.length > 0) {
                      const mm = String(idx + 1).padStart(2, '0');
                      const val =
                        getDraftForBranch(b.id).monthlyTargets?.[`${monthlyTargetYear}-${mm}`]?.targetNs ?? 0;
                      if (!matchColumnFilterValue(val, allowed)) return false;
                    }
                  }
                  return true;
                })
                .sort((a, b) => {
                  if (!monthlyTargetSort) return 0;
                  const mult = monthlyTargetSort.dir === 'asc' ? 1 : -1;
                  if (monthlyTargetSort.col === 'branch') {
                    return a.name.localeCompare(b.name, 'id', { numeric: true }) * mult;
                  }
                  if (monthlyTargetSort.col === 'total') {
                    return (getBranchAnnualNs(a.id) - getBranchAnnualNs(b.id)) * mult;
                  }
                  if (monthlyTargetSort.col.startsWith('m')) {
                    const mm = String(Number(monthlyTargetSort.col.slice(1))).padStart(2, '0');
                    const av =
                      getDraftForBranch(a.id).monthlyTargets?.[`${monthlyTargetYear}-${mm}`]?.targetNs ?? 0;
                    const bv =
                      getDraftForBranch(b.id).monthlyTargets?.[`${monthlyTargetYear}-${mm}`]?.targetNs ?? 0;
                    return (av - bv) * mult;
                  }
                  return 0;
                });
              const hasMonthlyFilters =
                Object.values(monthlyTargetColFilters).some((v) => v && v.length > 0) ||
                monthlyTargetSort !== null;

              return (
                <>
                  {hasMonthlyFilters && (
                    <div className="mb-2 flex justify-end">
                      <button
                        type="button"
                        onClick={() => {
                          setMonthlyTargetColFilters({});
                          setMonthlyTargetSort(null);
                        }}
                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors cursor-pointer"
                      >
                        <RotateCcw className="w-3 h-3" />
                        <span>Reset Filter</span>
                      </button>
                    </div>
                  )}
                  <FreezeTableContainer maxHeightClass="max-h-[440px]">
                    <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[1480px]">
                      <thead>
                        <tr>
                          <th
                            className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[160px] min-w-[160px] max-w-[160px] py-2.5 px-2.5 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                          >
                            <ExcelHeaderFilter
                              label="Toko / Metrik"
                              colKey="branch"
                              getOptions={() => buildColumnFilterOptions(storeBranches, (b) => b.name)}
                              selectedValues={monthlyTargetColFilters.branch ?? []}
                              onApplyFilter={(vals, isAll) => setMonthlyFilter('branch', vals, isAll)}
                              sortState={monthlyTargetSort}
                              onSortChange={setMonthlyTargetSort}
                              searchPlaceholder="Cari toko..."
                            />
                          </th>
                          {['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agt', 'Sep', 'Okt', 'Nov', 'Des'].map(
                            (lbl, idx) => {
                              const mm = String(idx + 1).padStart(2, '0');
                              const mCol = `m${idx + 1}`;
                              return (
                                <th key={lbl} className={`${FREEZE_TH_BASE} py-2.5 px-2 min-w-[118px]`}>
                                  <ExcelHeaderFilter
                                    label={`${lbl} ${monthlyTargetYear.slice(2)} (${mm})`}
                                    colKey={mCol}
                                    align="right"
                                    isNumeric
                                    getOptions={() =>
                                      buildColumnFilterOptions(
                                        storeBranches,
                                        (b) =>
                                          getDraftForBranch(b.id).monthlyTargets?.[`${monthlyTargetYear}-${mm}`]
                                            ?.targetNs ?? 0,
                                        { isNumeric: true, formatLabel: (v) => formatIDR(Number(v) || 0) }
                                      )
                                    }
                                    selectedValues={monthlyTargetColFilters[mCol] ?? []}
                                    onApplyFilter={(vals, isAll) => setMonthlyFilter(mCol, vals, isAll)}
                                    sortState={monthlyTargetSort}
                                    onSortChange={setMonthlyTargetSort}
                                    searchPlaceholder="Cari nilai NS..."
                                  />
                                </th>
                              );
                            }
                          )}
                          <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[140px] font-bold`}>
                            <ExcelHeaderFilter
                              label="Total Setahun"
                              colKey="total"
                              align="right"
                              isNumeric
                              getOptions={() =>
                                buildColumnFilterOptions(storeBranches, (b) => getBranchAnnualNs(b.id), {
                                  isNumeric: true,
                                  formatLabel: (v) => formatIDR(Number(v) || 0),
                                })
                              }
                              selectedValues={monthlyTargetColFilters.total ?? []}
                              onApplyFilter={(vals, isAll) => setMonthlyFilter('total', vals, isAll)}
                              sortState={monthlyTargetSort}
                              onSortChange={setMonthlyTargetSort}
                              searchPlaceholder="Cari total NS..."
                            />
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {visibleStoreBranches.map((b) => {
                          const draft = getDraftForBranch(b.id);
                          const months = Array.from({ length: 12 }, (_, idx) => {
                            const mm = String(idx + 1).padStart(2, '0');
                            const mKey = `${monthlyTargetYear}-${mm}`;
                            return { mKey, val: draft.monthlyTargets?.[mKey] ?? { targetNs: 0, targetGp: 0 } };
                          });
                          const totalNs = months.reduce((s, m) => s + m.val.targetNs, 0);
                          const totalGp = months.reduce((s, m) => s + m.val.targetGp, 0);
                          return (
                            <React.Fragment key={b.id}>
                              <tr className="group bg-white dark:bg-[#0B1021]">
                                <td
                                  className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[160px] min-w-[160px] max-w-[160px] py-2 px-2.5 font-bold text-slate-900 dark:text-white`}
                                >
                                  <div className="truncate">{b.name}</div>
                                  <div className="text-[10px] font-semibold text-[#F9A602]">Target NS (Rp)</div>
                                </td>
                                {months.map(({ mKey, val }) => (
                                  <td
                                    key={`${mKey}-ns`}
                                    className="py-1.5 px-1 text-right border-b border-r border-[#E8E2CC] dark:border-[#1E293B]"
                                  >
                                    <input
                                      type="number"
                                      min={0}
                                      step={1000000}
                                      disabled={!canEditMaster}
                                      value={val.targetNs || ''}
                                      placeholder="0"
                                      onChange={(e) =>
                                        updateMonthlyTargetField(b.id, mKey, 'targetNs', Number(e.target.value) || 0)
                                      }
                                      className="w-24 px-2 py-1 text-right text-[11px] font-mono-num rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                                    />
                                  </td>
                                ))}
                                <td className="py-2 px-2.5 text-right border-b border-[#E8E2CC] dark:border-[#1E293B] font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap">
                                  {formatIDR(totalNs)}
                                </td>
                              </tr>
                              <tr className="bg-[#FAF5E4] dark:bg-[#111827]">
                                <td className="sticky left-0 z-20 w-[160px] min-w-[160px] max-w-[160px] py-1.5 px-2.5 bg-[#FAF5E4] dark:bg-[#111827] border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)] text-[10px] font-semibold text-emerald-700 dark:text-emerald-400">
                                  ↳ Target GP (Rp)
                                </td>
                                {months.map(({ mKey, val }) => (
                                  <td
                                    key={`${mKey}-gp`}
                                    className="py-1.5 px-1 text-right border-b border-r border-[#E8E2CC] dark:border-[#1E293B]"
                                  >
                                    <input
                                      type="number"
                                      min={0}
                                      step={1000000}
                                      disabled={!canEditMaster}
                                      value={val.targetGp || ''}
                                      placeholder="0"
                                      onChange={(e) =>
                                        updateMonthlyTargetField(b.id, mKey, 'targetGp', Number(e.target.value) || 0)
                                      }
                                      className="w-24 px-2 py-1 text-right text-[11px] font-mono-num rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-emerald-800 dark:text-emerald-300 disabled:opacity-60"
                                    />
                                  </td>
                                ))}
                                <td className="py-1.5 px-2.5 text-right border-b border-[#E8E2CC] dark:border-[#1E293B] font-mono-num font-semibold text-emerald-700 dark:text-emerald-300 whitespace-nowrap">
                                  {formatIDR(totalGp)}
                                  {totalNs > 0 && (
                                    <span className="block text-[10px] text-slate-500">
                                      GM {((totalGp / totalNs) * 100).toFixed(2)}%
                                    </span>
                                  )}
                                </td>
                              </tr>
                            </React.Fragment>
                          );
                        })}
                      </tbody>
                    </table>
                  </FreezeTableContainer>
                </>
              );
            })()}
          </div>

          {/* Target per Item & GM% */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6">
            <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
              <h2 className="text-base font-bold text-slate-900 dark:text-white">
                Target Bulanan per Item &amp; GM% ({filteredTargetProducts.length} item)
              </h2>
              <div className="flex flex-wrap items-center gap-3">
                <input
                  type="text"
                  value={targetSearch}
                  onChange={(e) => setTargetSearch(e.target.value)}
                  placeholder="Cari SKU / Nama / Category..."
                  className="px-3 py-1.5 text-xs rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-slate-800 dark:text-slate-100 w-56"
                />
                {hasActiveItemTargetFilters && (
                  <button
                    type="button"
                    onClick={() => {
                      setItemTargetColFilters({});
                      setItemTargetSort(null);
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors cursor-pointer"
                  >
                    <RotateCcw className="w-3 h-3" />
                    <span>Reset Filter</span>
                  </button>
                )}
                {canImport && (
                  <button
                    type="button"
                    onClick={() => {
                      setImportKind('targets');
                      setTab('import');
                    }}
                    className="text-xs font-semibold text-[#F9A602] hover:underline whitespace-nowrap"
                  >
                    Import Masal via Excel/CSV →
                  </button>
                )}
              </div>
            </div>

            <FreezeTableContainer maxHeightClass="max-h-[calc(100vh-280px)]">
              <table className="w-full text-left border-separate border-spacing-0 text-xs sm:text-sm min-w-[920px]">
                <thead>
                  <tr className="text-xs">
                    <th
                      className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[124px] min-w-[124px] max-w-[124px] py-2.5 px-3`}
                    >
                      <ExcelHeaderFilter
                        label="SKU"
                        colKey="sku"
                        getOptions={() =>
                          buildColumnFilterOptions(baseTargetProducts, (p) => p.sku || p.itemCode)
                        }
                        selectedValues={itemTargetColFilters.sku ?? []}
                        onApplyFilter={(vals, isAll) => setItemTargetColFilter('sku', vals, isAll)}
                        sortState={itemTargetSort}
                        onSortChange={setItemTargetSort}
                        searchPlaceholder="Cari SKU..."
                      />
                    </th>
                    <th
                      className={`${FREEZE_TH_CORNER_LEFT} left-[124px] w-[250px] min-w-[250px] max-w-[250px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                    >
                      <ExcelHeaderFilter
                        label="Produk & Subdept"
                        colKey="name"
                        getOptions={() => buildColumnFilterOptions(baseTargetProducts, (p) => p.name)}
                        selectedValues={itemTargetColFilters.name ?? []}
                        onApplyFilter={(vals, isAll) => setItemTargetColFilter('name', vals, isAll)}
                        sortState={itemTargetSort}
                        onSortChange={setItemTargetSort}
                        searchPlaceholder="Cari produk..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[170px]`}>
                      <ExcelHeaderFilter
                        label="Target NS (Rp)"
                        colKey="targetNs"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildColumnFilterOptions(
                            baseTargetProducts,
                            (p) => getItemTargetMetrics(p).targetNs,
                            { isNumeric: true, formatLabel: (v) => formatIDR(Number(v) || 0) }
                          )
                        }
                        selectedValues={itemTargetColFilters.targetNs ?? []}
                        onApplyFilter={(vals, isAll) => setItemTargetColFilter('targetNs', vals, isAll)}
                        sortState={itemTargetSort}
                        onSortChange={setItemTargetSort}
                        searchPlaceholder="Cari Target NS..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[130px]`}>
                      <ExcelHeaderFilter
                        label="Target GM%"
                        colKey="targetGmPct"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildColumnFilterOptions(
                            baseTargetProducts,
                            (p) => getItemTargetMetrics(p).targetGmPct,
                            { isNumeric: true, formatLabel: (v) => `${v}%` }
                          )
                        }
                        selectedValues={itemTargetColFilters.targetGmPct ?? []}
                        onApplyFilter={(vals, isAll) =>
                          setItemTargetColFilter('targetGmPct', vals, isAll)
                        }
                        sortState={itemTargetSort}
                        onSortChange={setItemTargetSort}
                        searchPlaceholder="Cari GM%..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[165px]`}>
                      <ExcelHeaderFilter
                        label="Target GP (Otomatis)"
                        colKey="targetGp"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildColumnFilterOptions(
                            baseTargetProducts,
                            (p) => getItemTargetMetrics(p).targetGp,
                            { isNumeric: true, formatLabel: (v) => formatIDR(Number(v) || 0) }
                          )
                        }
                        selectedValues={itemTargetColFilters.targetGp ?? []}
                        onApplyFilter={(vals, isAll) => setItemTargetColFilter('targetGp', vals, isAll)}
                        sortState={itemTargetSort}
                        onSortChange={setItemTargetSort}
                        searchPlaceholder="Cari Target GP..."
                      />
                    </th>
                    {canEditMaster && (
                      <th className={`${FREEZE_TH_CORNER_RIGHT} w-[88px] min-w-[88px] py-2.5 px-3 text-right`}>
                        Aksi
                      </th>
                    )}
                  </tr>
                </thead>
                <tbody>
                  {paginatedTargetProducts.length === 0 ? (
                    <tr>
                      <td
                        colSpan={canEditMaster ? 6 : 5}
                        className="py-10 text-center text-xs text-slate-400"
                      >
                        Tidak ada item target yang cocok dengan filter saat ini.
                      </td>
                    </tr>
                  ) : (
                    paginatedTargetProducts.map((prod) => {
                      const draft = getItemTargetDraft(prod);
                      return (
                        <tr
                          key={prod.id}
                          className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                        >
                          <td
                            className={`${FREEZE_TD_LEFT} left-0 w-[124px] min-w-[124px] max-w-[124px] py-2.5 px-3 font-mono-num font-semibold text-[#5C4E0E] dark:text-[#F59E0B] whitespace-nowrap truncate`}
                          >
                            {prod.sku || prod.itemCode}
                          </td>
                          <td
                            className={`${FREEZE_TD_LEFT_EDGE} left-[124px] w-[250px] min-w-[250px] max-w-[250px] py-2.5 px-3`}
                          >
                            <div className="font-medium text-slate-800 dark:text-slate-100 truncate">
                              {prod.name}
                            </div>
                            <div className="text-[11px] text-slate-400 truncate">
                              {prod.subdept} · {prod.category}
                            </div>
                          </td>
                          <td className="py-2.5 px-3 text-right border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                            <input
                              type="number"
                              min={0}
                              step={500000}
                              disabled={!canEditMaster}
                              value={draft.targetNs}
                              onChange={(e) =>
                                updateItemTargetDraft(prod, 'targetNs', Number(e.target.value))
                              }
                              className="w-36 px-2.5 py-1 text-right text-xs font-mono-num rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                            />
                          </td>
                          <td className="py-2.5 px-3 text-right border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                            <input
                              type="number"
                              min={0}
                              max={99}
                              step={0.5}
                              disabled={!canEditMaster}
                              value={draft.targetGmPct}
                              onChange={(e) =>
                                updateItemTargetDraft(prod, 'targetGmPct', Number(e.target.value))
                              }
                              className="w-20 px-2.5 py-1 text-right text-xs font-mono-num rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-slate-900 dark:text-white disabled:opacity-60"
                            />
                          </td>
                          <td className="py-2.5 px-3 text-right border-b border-r border-[#E8E2CC] dark:border-[#1E293B] font-mono-num text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap">
                            {formatIDR(draft.targetGp)}
                          </td>
                          {canEditMaster && (
                            <td
                              className={`${FREEZE_TD_RIGHT} w-[88px] min-w-[88px] py-2.5 px-3 text-right whitespace-nowrap`}
                            >
                              <button
                                type="button"
                                onClick={() => upsertItemTarget(draft)}
                                className="px-3 py-1 rounded-lg bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 text-xs font-semibold hover:bg-indigo-100 cursor-pointer"
                              >
                                Simpan
                              </button>
                            </td>
                          )}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </FreezeTableContainer>
            <TablePagination
              currentPage={targetPage}
              totalItems={filteredTargetProducts.length}
              pageSize={MASTER_PAGE_SIZE}
              onPageChange={setTargetPage}
              unitLabel="item"
            />
          </div>
        </div>
      )}

      {/* TAB 4: UNIFIED IMPORT DATA (EXCEL .xlsx/.xls & CSV) */}
      {activeTab === 'import' && canImport && (
        <div className="space-y-5">
          {/* Scoped Import Workflow Cards */}
          {(() => {
            const allCards = [
              {
                id: 'customer-invoices' as const,
                scopes: ['all', 'sales'] as const,
                title: '1. Import Transaksi Sales',
                desc: 'Format CUSTOMER INVOICES (pakai Net Sales DPP) & History Sales 2024/2025 (auto-map Dept/Cat via Subcategory).',
              },
              {
                id: 'daily-sales-perf' as const,
                scopes: ['all', 'sales'] as const,
                title: activeScope === 'sales' ? '2. Import SPD, STD & APC' : '5. Import SPD, STD & APC',
                desc: 'Mendukung format ERP (Actual/LM/LY) & format Pivot per Toko tahun 2024/2025 (Months, TANGGAL, Hijriyah, kolom toko SPD/STD/APC).',
              },
              {
                id: 'master-product' as const,
                scopes: ['all', 'product'] as const,
                title: activeScope === 'product' ? '1. Import Master Produk' : '2. Import Master Produk',
                desc: 'Pemetaan SKU (kolom Item Code otomatis dibaca sebagai SKU), Product Name, Dept, Subdept, Category & Subcategory.',
              },
              {
                id: 'targets' as const,
                scopes: ['all', 'product'] as const,
                title: activeScope === 'product' ? '2. Import Target Item & SPD' : '3. Import Target Item & SPD',
                desc: 'Target NS & GM% per SKU serta target SPD, STD & APC per toko.',
              },
              {
                id: 'daily-stock' as const,
                scopes: ['all', 'stok'] as const,
                title: activeScope === 'stok' ? '1. Import Stok Harian' : '4. Import Stok Harian',
                desc: 'Snapshot stok harian lengkap per tanggal, outlet & SKU untuk hitung Stok & DSI.',
              },
              {
                id: 'oos-report' as const,
                scopes: ['all', 'stok'] as const,
                title: activeScope === 'stok' ? '2. Import OOS (Stok 0)' : '6. Import OOS (Stok 0)',
                desc: 'Khusus data Report OOS format tarikan internal: OUT OF STOCK BY ITEM (Site, Period, matriks tanggal 1–31 Tag & OOS YES/NO) maupun format daftar OUT OF STOCK harian. Tidak menimpa stok positif DSI.',
              },
            ].filter((c) => (c.scopes as readonly string[]).includes(activeScope));

            return (
              <div
                className={`grid grid-cols-1 ${
                  allCards.length === 1
                    ? 'sm:grid-cols-1 max-w-xl'
                    : allCards.length === 2
                      ? 'sm:grid-cols-2'
                      : 'sm:grid-cols-2 lg:grid-cols-3'
                } gap-3.5`}
              >
                {allCards.map((card) => {
                  const selected = importKind === card.id;
                  return (
                    <button
                      key={card.id}
                      type="button"
                      onClick={() => {
                        setImportKind(card.id);
                        setImportPreview(null);
                      }}
                      className={`text-left p-4 rounded-2xl border transition-all ${
                        selected
                          ? 'bg-indigo-50/70 dark:bg-indigo-950/40 border-[#F9A602] shadow-sm'
                          : 'bg-white dark:bg-slate-900 border-slate-200/80 dark:border-slate-800 hover:border-slate-300'
                      }`}
                    >
                      <div className="flex items-center gap-2 mb-1.5">
                        <FileSpreadsheet
                          className={`w-4 h-4 ${
                            selected ? 'text-[#F9A602]' : 'text-slate-400'
                          }`}
                        />
                        <span className="text-xs font-bold text-slate-900 dark:text-white">
                          {card.title}
                        </span>
                      </div>
                      <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-relaxed">
                        {card.desc}
                      </p>
                    </button>
                  );
                })}
              </div>
            );
          })()}

          {/* Upload Dropzone + Template Download */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-base font-bold text-slate-900 dark:text-white">
                Unggah File Excel (.xlsx / .xls) atau CSV
              </h2>

              <div className="flex flex-wrap items-center gap-2">
                {importKind === 'customer-invoices' && allBranches.length > 0 && (
                  <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                    <span className="text-[11px] font-medium text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      Outlet Default:
                    </span>
                    <select
                      value={effectiveImportBranchId}
                      onChange={(e) => {
                        setDefaultImportBranchId(e.target.value);
                        setImportPreview(null);
                      }}
                      title="Digunakan jika file (seperti History Sales 2024/2025) tidak memiliki kolom Site/Outlet"
                      className="bg-transparent text-xs font-semibold text-slate-800 dark:text-slate-100 focus:outline-none"
                    >
                      {allBranches.map((b) => (
                        <option key={b.id} value={b.id} className="bg-white dark:bg-slate-900">
                          {b.name}
                        </option>
                      ))}
                    </select>
                  </div>
                )}

                <div className="inline-flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                  <button
                    type="button"
                    onClick={() => setImportMode('merge')}
                    title="Jika tanggal/periode sudah ada sebelumnya, hanya tanggal tersebut yang di-refresh; tanggal dan bulan lain tetap dipertahankan."
                    className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                      importMode === 'merge'
                        ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                        : 'text-slate-500 dark:text-slate-400'
                    }`}
                  >
                    Refresh Periode Sama
                  </button>
                  <button
                    type="button"
                    onClick={() => setImportMode('replace')}
                    className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                      importMode === 'replace'
                        ? 'bg-white dark:bg-slate-900 text-rose-600 shadow-xs'
                        : 'text-slate-500 dark:text-slate-400'
                    }`}
                  >
                    Ganti Data Lama
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => downloadTemplateXLSX(importKind)}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5 text-[#F9A602]" />
                  <span>Unduh Contoh Template (.xlsx)</span>
                </button>
              </div>
            </div>

            <div
              onClick={() => fileInputRef.current?.click()}
              onDragOver={(e) => {
                e.preventDefault();
                if (!isDraggingFiles) setIsDraggingFiles(true);
              }}
              onDragLeave={() => setIsDraggingFiles(false)}
              onDrop={(e) => {
                e.preventDefault();
                setIsDraggingFiles(false);
                const dropped = Array.from(e.dataTransfer.files ?? []);
                if (dropped.length > 0) void processSelectedFiles(dropped);
              }}
              className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-colors ${
                isDraggingFiles
                  ? 'border-[#F9A602] bg-indigo-50/70 dark:bg-indigo-950/30'
                  : 'border-slate-200 dark:border-slate-700 hover:border-[#F9A602] bg-slate-50/50 dark:bg-slate-800/30'
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept=".xlsx,.xls,.csv"
                onChange={handleFileChange}
                className="hidden"
              />
              <UploadCloud className="w-8 h-8 text-[#F9A602] mx-auto mb-2" />
              <div className="text-sm font-semibold text-slate-800 dark:text-slate-100">
                {isParsing
                  ? parseStage || 'Membaca & memetakan file...'
                  : 'Klik untuk memilih satu atau beberapa file .xlsx, .xls, atau .csv (atau seret & lepas di sini)'}
              </div>
              <p className="text-xs text-slate-400 mt-1">
                {importKind === 'customer-invoices'
                  ? 'Bisa pilih banyak file sekaligus (Ctrl/Shift+Klik). Mendukung CUSTOMER INVOICES (DPP) & History Sales 2024/2025. Baris 0 dilewati; periode sama di-refresh'
                  : importKind === 'daily-stock'
                    ? 'Bisa pilih banyak file sekaligus. Sertakan Tanggal, Site/Outlet, SKU (kolom Item Code otomatis dibaca sebagai SKU), dan Qty stok'
                    : importKind === 'oos-report'
                      ? 'Bisa pilih banyak file sekaligus (multi-toko). Mendukung format tarikan internal OUT OF STOCK BY ITEM (Site:, Period:, matriks tanggal 1–31 Tag & OOS YES/NO) maupun format OUT OF STOCK harian'
                      : importKind === 'targets'
                      ? 'Bisa pilih banyak file sekaligus. Sertakan Site, SKU (Item Code), Target NS, Target GM%, serta Target SPD/STD/APC'
                      : importKind === 'daily-sales-perf'
                        ? 'Bisa pilih banyak file sekaligus (mis. Jan–Okt 2026 sekaligus). Mendukung format ERP & Pivot per Toko (multi-sheet). Net Sales DPP & GP tetap terjaga'
                        : 'Bisa pilih banyak file sekaligus. Sertakan SKU (Item Code), Product Name, Dept, Subdept, Category, dan Subcategory'}
              </p>
            </div>

            {/* Preview Panel */}
            {importPreview && (
              <div className="border border-slate-200 dark:border-slate-700 rounded-2xl p-4 space-y-4 bg-slate-50/60 dark:bg-slate-800/40">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex items-start gap-2.5">
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 mt-0.5 shrink-0" />
                    <div>
                      <div className="text-sm font-bold text-slate-900 dark:text-white">
                        Pratinjau: {importPreview.fileName}
                      </div>
                      <div className="text-xs text-slate-600 dark:text-slate-300 mt-0.5">
                        {importPreview.summaryText}
                      </div>
                      {importPreview.coveredDateInfo && (
                        <div className="text-[11px] font-medium text-[#F9A602] dark:text-indigo-400 mt-1 font-mono-num">
                          Periode terbaca: {importPreview.coveredDateInfo} ·{' '}
                          {importMode === 'merge'
                            ? 'Mode Refresh Periode Sama (periode lain dipertahankan)'
                            : 'Mode Ganti Semua Data Lama'}
                        </div>
                      )}
                      {importPreview.fileBreakdown && importPreview.fileBreakdown.length > 1 && (
                        <div className="flex flex-wrap gap-1.5 mt-2">
                          {importPreview.fileBreakdown.map((fb, idx) => (
                            <span
                              key={`${fb.fileName}-${idx}`}
                              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-[10px] font-medium bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300"
                            >
                              <FileSpreadsheet className="w-3 h-3 text-emerald-600 shrink-0" />
                              <span className="truncate max-w-[180px]">{fb.fileName}</span>
                              <span className="font-mono-num text-slate-400">
                                ({fb.rowCount.toLocaleString('id-ID')})
                              </span>
                            </span>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={isCommittingImport}
                      onClick={() => setImportPreview(null)}
                      className="px-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300 disabled:opacity-50"
                    >
                      Batal
                    </button>
                    <button
                      type="button"
                      disabled={isCommittingImport}
                      onClick={() => {
                        void handleCommitImport();
                      }}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm disabled:opacity-60"
                    >
                      {isCommittingImport && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                      <span>
                        {isCommittingImport ? 'Menyimpan Data...' : 'Terapkan & Update Data'}
                      </span>
                    </button>
                  </div>
                </div>

                {importPreview.unmappedCodes.length > 0 && (
                  <div className="text-xs text-amber-700 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-900 rounded-xl px-3 py-2">
                    Catatan: {importPreview.unmappedCodes.length} SKU belum ada di Master Produk (
                    <span className="font-mono-num">
                      {importPreview.unmappedCodes.slice(0, 6).join(', ')}
                    </span>
                    ). Anda tetap dapat mengimpor dan memetakannya kapan saja di tab Master Produk.
                  </div>
                )}

                {hasActivePreviewFilters && (
                  <div className="flex justify-end">
                    <button
                      type="button"
                      onClick={() => {
                        setPreviewColFilters({});
                        setPreviewSort(null);
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors cursor-pointer"
                    >
                      <RotateCcw className="w-3 h-3" />
                      <span>Reset Filter Preview</span>
                    </button>
                  </div>
                )}

                <FreezeTableContainer maxHeightClass="max-h-[420px]">
                  <table className="w-full text-left border-separate border-spacing-0 text-xs">
                    <thead>
                      <tr>
                        {importPreview.previewHeaders.map((h, hIdx) => {
                          const colKey = String(hIdx);
                          const isFirst = hIdx === 0;
                          const isNumericCol =
                            importPreview.previewRows.length > 0 &&
                            importPreview.previewRows.every(
                              (row) => row[hIdx] === '' || typeof row[hIdx] === 'number'
                            );
                          return (
                            <th
                              key={`${h}-${hIdx}`}
                              className={
                                isFirst
                                  ? `${FREEZE_TH_CORNER_LEFT} left-0 w-[160px] min-w-[160px] max-w-[200px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`
                                  : `${FREEZE_TH_BASE} py-2.5 px-3 min-w-[125px]`
                              }
                            >
                              <ExcelHeaderFilter
                                label={h}
                                colKey={colKey}
                                isNumeric={isNumericCol}
                                getOptions={() =>
                                  buildColumnFilterOptions(
                                    importPreview.previewRows,
                                    (row) => row[hIdx],
                                    { isNumeric: isNumericCol }
                                  )
                                }
                                selectedValues={previewColFilters[colKey] ?? []}
                                onApplyFilter={(vals, isAll) => setPreviewColFilter(colKey, vals, isAll)}
                                sortState={previewSort}
                                onSortChange={setPreviewSort}
                                searchPlaceholder={`Cari ${h}...`}
                              />
                            </th>
                          );
                        })}
                      </tr>
                    </thead>
                    <tbody>
                      {filteredPreviewRows.length === 0 ? (
                        <tr>
                          <td
                            colSpan={Math.max(1, importPreview.previewHeaders.length)}
                            className="py-8 text-center text-slate-400"
                          >
                            Tidak ada baris preview yang cocok dengan filter saat ini.
                          </td>
                        </tr>
                      ) : (
                        filteredPreviewRows.map((r, rIdx) => (
                          <tr
                            key={rIdx}
                            className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                          >
                            {r.map((cell, cIdx) => (
                              <td
                                key={cIdx}
                                className={
                                  cIdx === 0
                                    ? `${FREEZE_TD_LEFT_EDGE} left-0 w-[160px] min-w-[160px] max-w-[200px] py-2 px-3 font-medium text-slate-800 dark:text-slate-100 whitespace-nowrap truncate`
                                    : 'py-2 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-slate-700 dark:text-slate-200 whitespace-nowrap'
                                }
                              >
                                {cell}
                              </td>
                            ))}
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </FreezeTableContainer>
              </div>
            )}
          </div>
        </div>
      )}

      {/* PRODUCT MODAL (SKU, Product Name, Dept, Subdept, Category, Subcategory) */}
      {productModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-[1px]"
          onClick={() => setProductModalOpen(false)}
        >
          <form
            onSubmit={handleSaveProduct}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-xl rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-xl p-6 space-y-4 max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold text-slate-900 dark:text-white">
                {editingProduct ? 'Edit Master Produk' : 'Tambah Master Produk'}
              </h3>
              <button
                type="button"
                onClick={() => setProductModalOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  SKU (Kode Produk)
                </label>
                <input
                  type="text"
                  required
                  value={prodForm.sku}
                  onChange={(e) =>
                    setProdForm({ ...prodForm, sku: e.target.value, itemCode: e.target.value })
                  }
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Satuan (UOM)
                </label>
                <input
                  type="text"
                  value={prodForm.baseUom}
                  onChange={(e) => setProdForm({ ...prodForm, baseUom: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                Nama Produk
              </label>
              <input
                type="text"
                required
                placeholder="Contoh: MINYAK ZAITUN BORGES EV 250 ML"
                value={prodForm.name}
                onChange={(e) => setProdForm({ ...prodForm, name: e.target.value })}
                className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
              />
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Dept (Department)
                </label>
                <input
                  type="text"
                  required
                  value={prodForm.dept}
                  onChange={(e) => setProdForm({ ...prodForm, dept: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Subdept (Subdepartment)
                </label>
                <input
                  type="text"
                  required
                  value={prodForm.subdept}
                  onChange={(e) => setProdForm({ ...prodForm, subdept: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Category
                </label>
                <input
                  type="text"
                  required
                  value={prodForm.category}
                  onChange={(e) => setProdForm({ ...prodForm, category: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Subcategory
                </label>
                <input
                  type="text"
                  required
                  value={prodForm.subcategory}
                  onChange={(e) => setProdForm({ ...prodForm, subcategory: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Harga Beli (HPP)
                </label>
                <input
                  type="number"
                  min={0}
                  required
                  value={prodForm.costPrice}
                  onChange={(e) =>
                    setProdForm({ ...prodForm, costPrice: Number(e.target.value) })
                  }
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Harga Jual
                </label>
                <input
                  type="number"
                  min={0}
                  required
                  value={prodForm.sellPrice}
                  onChange={(e) =>
                    setProdForm({ ...prodForm, sellPrice: Number(e.target.value) })
                  }
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Min. Stok / Toko
                </label>
                <input
                  type="number"
                  min={1}
                  required
                  value={prodForm.minStock}
                  onChange={(e) =>
                    setProdForm({ ...prodForm, minStock: Number(e.target.value) })
                  }
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Tag Product
                </label>
                <select
                  value={prodForm.tag}
                  onChange={(e) => setProdForm({ ...prodForm, tag: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                >
                  <option value="">-- Tanpa Tag --</option>
                  {tagRules.map((tr) => (
                    <option key={tr.id} value={tr.tag}>
                      {tr.tag} — {tr.description}
                    </option>
                  ))}
                </select>
                {prodForm.tag && (
                  <p className="mt-1 text-[11px] text-[#7A6A22] dark:text-slate-400">
                    Role Group: <strong>{resolveRoleCategoryGroup(prodForm.tag, tagRules) || 'LAINNYA'}</strong>
                  </p>
                )}
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Status Produk
                </label>
                <select
                  value={prodForm.status}
                  onChange={(e) =>
                    setProdForm({
                      ...prodForm,
                      status: e.target.value as 'Active' | 'Inactive',
                    })
                  }
                  className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                >
                  <option value="Active">Active</option>
                  <option value="Inactive">Inactive</option>
                </select>
              </div>
            </div>

            {!editingProduct && (
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Stok Awal per Toko
                </label>
                <input
                  type="number"
                  min={0}
                  value={prodForm.initialStock}
                  onChange={(e) =>
                    setProdForm({ ...prodForm, initialStock: Number(e.target.value) })
                  }
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setProductModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-sm font-medium text-slate-600 dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-sm font-semibold"
              >
                Simpan Master Produk
              </button>
            </div>
          </form>
        </div>
      )}

      {/* BRANCH MODAL */}
      {branchModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-[1px]"
          onClick={() => setBranchModalOpen(false)}
        >
          <form
            onSubmit={handleSaveBranch}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-xl p-6 space-y-4"
          >
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                {editingBranch ? 'Edit Master Toko / Warehouse' : 'Tambah Toko / Warehouse Baru'}
              </h3>
              <button
                type="button"
                onClick={() => setBranchModalOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Kategori Lokasi
                </label>
                <select
                  value={branchForm.category}
                  onChange={(e) =>
                    setBranchForm({
                      ...branchForm,
                      category: e.target.value as BranchCategory,
                    })
                  }
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                >
                  <option value="Toko">Toko</option>
                  <option value="Warehouse">Warehouse</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Kode {branchForm.category}
                </label>
                <input
                  type="text"
                  required
                  value={branchForm.code}
                  onChange={(e) => setBranchForm({ ...branchForm, code: e.target.value })}
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                Nama {branchForm.category}
              </label>
              <input
                type="text"
                required
                placeholder={
                  branchForm.category === 'Warehouse'
                    ? 'Contoh: Warehouse DC Pusat'
                    : 'Contoh: Outlet Ngagel'
                }
                value={branchForm.name}
                onChange={(e) => setBranchForm({ ...branchForm, name: e.target.value })}
                className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Kota
                </label>
                <input
                  type="text"
                  required
                  value={branchForm.city}
                  onChange={(e) => setBranchForm({ ...branchForm, city: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  {branchForm.category === 'Warehouse' ? 'PIC / Kepala Gudang' : 'Kepala Toko'}
                </label>
                <input
                  type="text"
                  required
                  value={branchForm.manager}
                  onChange={(e) => setBranchForm({ ...branchForm, manager: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Klasifikasi (MTD/YTD)
                </label>
                <select
                  value={branchForm.storeType}
                  onChange={(e) =>
                    setBranchForm({
                      ...branchForm,
                      storeType: e.target.value as StoreType,
                    })
                  }
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                >
                  <option value="Same Store">Same Store</option>
                  <option value="New Store">New Store</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1">
                  Status
                </label>
                <select
                  value={branchForm.status}
                  onChange={(e) =>
                    setBranchForm({
                      ...branchForm,
                      status: e.target.value as 'aktif' | 'nonaktif',
                    })
                  }
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white"
                >
                  <option value="aktif">Aktif</option>
                  <option value="nonaktif">Nonaktif</option>
                </select>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setBranchModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-sm font-medium text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-sm font-semibold"
              >
                Simpan {branchForm.category}
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
