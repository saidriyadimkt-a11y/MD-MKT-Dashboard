import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  Download,
  Filter,
  FolderTree,
  Layers,
  RotateCcw,
  Search,
  Truck,
  TrendingUp,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import { TargetMonthRangePicker, formatTargetMonthsSummary } from '../common/TargetMonthRangePicker';
import { ExcelColumnFilter, type ExcelFilterOption } from '../common/ExcelColumnFilter';
import { ExcelHeaderFilter, type ExcelSortState } from '../common/ExcelHeaderFilter';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import {
  TargetPlanningPeriodData,
  combineSameAndNewStoreItems,
  computeTargetItemDerived,
  exportWorkbookXLSX,
  formatPeriodKey,
  loadTargetPeriodData,
} from '../../utils/promoMerchEngine';
import { deduplicateTransactions } from '../../utils/salesDedup';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from '../../utils/gmMetrics';
import { loadPurchaseOrderStore } from '../../utils/purchaseOrderEngine';
import { loadProductViewSpecs } from '../../utils/productViewEngine';
import { formatIDR } from '../../utils/formatters';
import type { DisplayUnit, Product } from '../../types/retail';

function fmtForecastMoney(val: number, unit: DisplayUnit): string {
  if (!Number.isFinite(val)) return unit === 'full' ? 'Rp 0' : '0';
  if (unit === 'million') {
    const m = val / 1_000_000;
    return `${m.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} Jt`;
  }
  if (unit === 'billion') {
    const b = val / 1_000_000_000;
    return `${b.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} M`;
  }
  return formatIDR(val);
}

type ForecastViewMode = 'hierarchy' | 'supplier';

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

function shiftDaysISO(iso: string, delta: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, (m || 1) - 1, (d || 1) + delta));
  return dt.toISOString().slice(0, 10);
}

function getDefaultMtdHistoryRange(): { startISO: string; endISO: string } {
  const ref = REFERENCE_TODAY_ISO;
  const yesterday = shiftDaysISO(ref, -1);
  const monthStart = `${yesterday.slice(0, 7)}-01`;
  return { startISO: monthStart <= yesterday ? monthStart : yesterday, endISO: yesterday };
}

function formatShortPeriodLabel(periodKey: string): string {
  const [yStr, mStr] = periodKey.split('-');
  const mIdx = Math.max(0, Math.min(11, (Number(mStr) || 1) - 1));
  return `${SHORT_MONTHS[mIdx]} ${String(yStr).slice(-2)}`;
}

function formatHistoryHeaderLabel(startISO: string, endISO: string): string {
  const [sy, sm] = startISO.split('-').map(Number);
  const [ey, em] = endISO.split('-').map(Number);
  const sMon = SHORT_MONTHS[Math.max(0, Math.min(11, (sm || 1) - 1))];
  const eMon = SHORT_MONTHS[Math.max(0, Math.min(11, (em || 1) - 1))];
  const sy2 = String(sy || '').slice(-2);
  const ey2 = String(ey || '').slice(-2);
  if (sy === ey && sm === em) return `${sMon} ${sy2}`;
  if (sy === ey) return `${sMon}-${eMon} ${sy2}`;
  return `${sMon} ${sy2}-${eMon} ${ey2}`;
}

interface MonthTargetMetrics {
  qty: number;
  ns: number;
  gp: number;
}

interface ForecastLeafItem {
  key: string;
  itemCode: string;
  itemName: string;
  tag: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  supplier: string;
  stokToko: number;
  stokDc: number;
  totalStok: number;
  historyQty: number;
  historyNs: number;
  historyGp: number;
  targetsByMonth: Record<string, MonthTargetMetrics>;
}

interface ForecastTreeNode {
  id: string;
  label: string;
  level: number;
  isLeaf: boolean;
  childCount: number;
  itemCode?: string;
  tag?: string;
  stokToko: number;
  stokDc: number;
  totalStok: number;
  historyQty: number;
  historyNs: number;
  historyGp: number;
  targetsByMonth: Record<string, MonthTargetMetrics>;
  children: ForecastTreeNode[];
}

function sumNodesInto(
  target: Record<string, MonthTargetMetrics>,
  source: Record<string, MonthTargetMetrics>,
  periodKeys: string[]
) {
  for (let i = 0; i < periodKeys.length; i++) {
    const pk = periodKeys[i];
    const s = source[pk];
    if (!s) continue;
    if (!target[pk]) target[pk] = { qty: 0, ns: 0, gp: 0 };
    target[pk].qty += s.qty;
    target[pk].ns += s.ns;
    target[pk].gp += s.gp;
  }
}

function fmtInt(val: number): string {
  if (!Number.isFinite(val)) return '0';
  return Math.round(val).toLocaleString('id-ID');
}

export const ForecastView: React.FC = () => {
  const {
    products,
    transactions,
    branches,
    dailyStockSnapshots,
    isTransactionsPartial,
    ensureTransactionRangesLoaded,
    dateBounds,
    settings,
  } = useRetailStore();
  const displayUnit = settings.displayUnit;

  const defaultHist = useMemo(() => getDefaultMtdHistoryRange(), []);
  const [historyStartISO, setHistoryStartISO] = useState<string>(defaultHist.startISO);
  const [historyEndISO, setHistoryEndISO] = useState<string>(defaultHist.endISO);

  const initialYear = Number((dateBounds.endISO || REFERENCE_TODAY_ISO).slice(0, 4)) || 2026;
  const initialMonth = Number((dateBounds.endISO || REFERENCE_TODAY_ISO).slice(5, 7)) || 12;

  const [selectedYear, setSelectedYear] = useState<number>(initialYear);
  const [selectedMonths, setSelectedMonths] = useState<number[]>([initialMonth]);
  const [viewMode, setViewMode] = useState<ForecastViewMode>('hierarchy');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [expandedIds, setExpandedIds] = useState<Set<string>>(() => new Set());
  const [excelSort, setExcelSort] = useState<ExcelSortState>(null);
  const [colFilters, setColFilters] = useState<Record<string, string[]>>({});

  const setHeaderColFilter = (colKey: string, vals: string[], isAll: boolean) => {
    setColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[colKey];
      else next[colKey] = vals;
      return next;
    });
  };

  const [filters, setFilters] = useState<{
    dept: string[];
    subdept: string[];
    category: string[];
    subcategory: string[];
    supplier: string[];
  }>({
    dept: [],
    subdept: [],
    category: [],
    subcategory: [],
    supplier: [],
  });

  const [targetDataByPeriod, setTargetDataByPeriod] = useState<
    Record<string, TargetPlanningPeriodData | null>
  >({});
  const [isLoadingTargets, setIsLoadingTargets] = useState<boolean>(false);
  const [isLoadingHistory, setIsLoadingHistory] = useState<boolean>(false);
  const [supplierByCode, setSupplierByCode] = useState<Map<string, string>>(() => new Map());

  const selectedPeriodKeys = useMemo(() => {
    const sorted = [...selectedMonths].sort((a, b) => a - b);
    return sorted.map((m) => formatPeriodKey(selectedYear, m));
  }, [selectedYear, selectedMonths]);

  // Auto-fetch missing historical transactions when history range changes
  useEffect(() => {
    if (!isTransactionsPartial || !historyStartISO || !historyEndISO) return;
    let cancelled = false;
    setIsLoadingHistory(true);
    void ensureTransactionRangesLoaded([{ start: historyStartISO, end: historyEndISO }]).finally(
      () => {
        if (!cancelled) setIsLoadingHistory(false);
      }
    );
    return () => {
      cancelled = true;
    };
  }, [isTransactionsPartial, historyStartISO, historyEndISO, ensureTransactionRangesLoaded]);

  // Hydrate Supplier Mapping (from PO, RO, and Product Specs)
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      const [poStore, specs] = await Promise.all([
        loadPurchaseOrderStore().catch(() => ({ jwp: [], po: [], ro: [], kendala: {} })),
        loadProductViewSpecs().catch(() => ({})),
      ]);
      if (cancelled) return;

      const map = new Map<string, string>();
      const setCode = (code: string | undefined, sup: string | undefined) => {
        const s = (sup || '').trim();
        if (!code || !s) return;
        const ex = normalizeItemCodeExact(code);
        const lo = normalizeItemCodeLoose(code);
        if (ex) map.set(ex, s);
        if (lo && !map.has(lo)) map.set(lo, s);
      };

      // Latest RO then latest PO (PO takes precedence when newer or present)
      for (const ro of poStore.ro) {
        if (ro.supplierName) setCode(ro.itemCode, ro.supplierName);
      }
      for (const po of poStore.po) {
        if (po.supplierName) setCode(po.itemCode, po.supplierName);
      }
      for (const [code, spec] of Object.entries(specs)) {
        if (spec?.supplier) {
          const ex = normalizeItemCodeExact(code);
          if (ex && !map.has(ex)) setCode(code, spec.supplier);
        }
      }
      setSupplierByCode(map);
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  // Load Target Simulation data for all selected period keys
  useEffect(() => {
    let cancelled = false;
    if (selectedPeriodKeys.length === 0) {
      setTargetDataByPeriod({});
      return;
    }
    setIsLoadingTargets(true);
    void (async () => {
      try {
        const results = await Promise.all(
          selectedPeriodKeys.map(async (pk) => {
            const d = await loadTargetPeriodData(pk, 'store').catch(() => undefined);
            return [pk, d ?? null] as const;
          })
        );
        if (cancelled) return;
        const nextMap: Record<string, TargetPlanningPeriodData | null> = {};
        for (const [pk, d] of results) {
          nextMap[pk] = d;
        }
        setTargetDataByPeriod(nextMap);
      } finally {
        if (!cancelled) setIsLoadingTargets(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [selectedPeriodKeys]);

  // Product lookup maps
  const productLookup = useMemo(() => {
    const byExact = new Map<string, Product>();
    const byLoose = new Map<string, Product>();
    const byName = new Map<string, Product>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (p.itemCode) {
        const ex = normalizeItemCodeExact(p.itemCode);
        byExact.set(ex, p);
        byLoose.set(normalizeItemCodeLoose(ex), p);
      }
      if (p.sku) {
        const ex = normalizeItemCodeExact(p.sku);
        if (!byExact.has(ex)) byExact.set(ex, p);
        const lo = normalizeItemCodeLoose(ex);
        if (!byLoose.has(lo)) byLoose.set(lo, p);
      }
      if (p.name) {
        byName.set(normalizeProductNameKey(p.name), p);
      }
    }
    return { byExact, byLoose, byName };
  }, [products]);

  const resolveSupplier = (itemCode: string): string => {
    const ex = normalizeItemCodeExact(itemCode);
    const lo = normalizeItemCodeLoose(itemCode);
    return (ex ? supplierByCode.get(ex) : undefined) ?? (lo ? supplierByCode.get(lo) : undefined) ?? '(Tanpa Supplier)';
  };

  // Compute History Qty, NS, GP per itemCode across selected history range
  const historyData = useMemo(() => {
    const map = new Map<string, { qty: number; ns: number; gp: number }>();
    let matchedTxCount = 0;
    let minTxISO = '';
    let maxTxISO = '';
    if (!historyStartISO || !historyEndISO) {
      return { map, matchedTxCount, minTxISO, maxTxISO };
    }
    const deduped = deduplicateTransactions(transactions);
    for (let i = 0; i < deduped.length; i++) {
      const tx = deduped[i];
      if (!tx.dateISO) continue;
      if (!minTxISO || tx.dateISO < minTxISO) minTxISO = tx.dateISO;
      if (!maxTxISO || tx.dateISO > maxTxISO) maxTxISO = tx.dateISO;
      if (tx.status === 'Retur') continue;
      if (tx.dateISO < historyStartISO || tx.dateISO > historyEndISO) continue;
      matchedTxCount++;
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const codeKey = normalizeItemCodeExact(it.itemCode || it.sku);
        const looseKey = normalizeItemCodeLoose(it.itemCode || it.sku);
        const prod =
          (codeKey ? productLookup.byExact.get(codeKey) : undefined) ??
          (looseKey ? productLookup.byLoose.get(looseKey) : undefined) ??
          productLookup.byName.get(normalizeProductNameKey(it.productName));

        const { costPrice, hasDailyCost } = resolveProductDailyCost(prod, tx.dateISO);
        const { ns, gp, qty } = resolveLineNsAndGp(it, costPrice, hasDailyCost, tx.dateISO, 0.33);

        const prodLoose = prod?.itemCode ? normalizeItemCodeLoose(prod.itemCode) : '';
        const canonicalKey =
          prodLoose || looseKey || codeKey || normalizeProductNameKey(it.productName);
        if (!canonicalKey) continue;
        const prev = map.get(canonicalKey);
        if (prev) {
          prev.qty += qty;
          prev.ns += ns;
          prev.gp += gp;
        } else {
          map.set(canonicalKey, { qty, ns, gp });
        }
      }
    }
    return { map, matchedTxCount, minTxISO, maxTxISO };
  }, [transactions, historyStartISO, historyEndISO, productLookup]);

  // Latest stock per (looseItemCode, branchId) — identical to Product View
  const latestStockByItemBranch = useMemo(() => {
    const map = new Map<string, Map<string, { dateISO: string; qty: number }>>();
    for (let i = 0; i < dailyStockSnapshots.length; i++) {
      const s = dailyStockSnapshots[i];
      const key = normalizeItemCodeLoose(s.itemCode);
      if (!key) continue;
      let bMap = map.get(key);
      if (!bMap) {
        bMap = new Map();
        map.set(key, bMap);
      }
      const prev = bMap.get(s.branchId);
      if (!prev || s.dateISO > prev.dateISO) {
        bMap.set(s.branchId, {
          dateISO: s.dateISO,
          qty: Number(s.qty) || 0,
        });
      }
    }
    return map;
  }, [dailyStockSnapshots]);

  // Combine Target Simulation items across all selected months + attach History metrics & current Stock
  const allForecastItems = useMemo<ForecastLeafItem[]>(() => {
    const itemMap = new Map<string, ForecastLeafItem>();

    for (let mIdx = 0; mIdx < selectedPeriodKeys.length; mIdx++) {
      const pk = selectedPeriodKeys[mIdx];
      const periodData = targetDataByPeriod[pk];
      if (!periodData) continue;
      const combinedRows = combineSameAndNewStoreItems(
        periodData.sameStore?.items ?? [],
        periodData.newStore?.items ?? []
      );
      for (let i = 0; i < combinedRows.length; i++) {
        const row = combinedRows[i];
        const derived = computeTargetItemDerived(row);
        const code = (row.itemCode || '').trim();
        const key = normalizeItemCodeLoose(code) || normalizeItemCodeExact(code) || code.toLowerCase();
        if (!key) continue;

        const prod =
          productLookup.byExact.get(normalizeItemCodeExact(code)) ??
          productLookup.byLoose.get(normalizeItemCodeLoose(code));
        const hist = historyData.map.get(key) ?? { qty: 0, ns: 0, gp: 0 };

        let leaf = itemMap.get(key);
        if (!leaf) {
          const stockBranchMap =
            latestStockByItemBranch.get(normalizeItemCodeLoose(prod?.itemCode || code)) ??
            latestStockByItemBranch.get(key);
          let stokToko = 0;
          let stokDc = 0;
          if (branches.length > 0 && (stockBranchMap || prod)) {
            for (let bIdx = 0; bIdx < branches.length; bIdx++) {
              const b = branches[bIdx];
              const snap = stockBranchMap?.get(b.id);
              const qty = snap ? snap.qty : Number(prod?.stockByBranch?.[b.id]) || 0;
              const isWarehouse =
                (b.category || '').toLowerCase() === 'warehouse' ||
                b.code === 'DC' ||
                b.code === 'AA000';
              if (isWarehouse) stokDc += qty;
              else stokToko += qty;
            }
          } else {
            stokToko = row.stokToko ?? 0;
            stokDc = row.stokDc ?? 0;
          }
          const totalStok = Math.max(0, stokToko + stokDc);

          leaf = {
            key,
            itemCode: code,
            itemName: prod?.name || row.itemName || code,
            tag: (prod?.tag || row.tag || '-').trim() || '-',
            dept: (prod?.dept || row.dept || '').trim() || '(Tanpa Dept)',
            subdept: (prod?.subdept || row.subdept || '').trim() || '(Tanpa Subdept)',
            category: (prod?.category || row.category || '').trim() || '(Tanpa Category)',
            subcategory: (prod?.subcategory || row.subcategory || '').trim() || '(Tanpa Subcategory)',
            supplier: resolveSupplier(code),
            stokToko,
            stokDc,
            totalStok,
            historyQty: hist.qty,
            historyNs: hist.ns,
            historyGp: hist.gp,
            targetsByMonth: {},
          };
          itemMap.set(key, leaf);
        }

        if (!leaf.targetsByMonth[pk]) {
          leaf.targetsByMonth[pk] = { qty: 0, ns: 0, gp: 0 };
        }
        leaf.targetsByMonth[pk].qty += derived.targetQty;
        leaf.targetsByMonth[pk].ns += derived.targetNs;
        leaf.targetsByMonth[pk].gp += derived.targetGp;
      }
    }

    return Array.from(itemMap.values());
  }, [selectedPeriodKeys, targetDataByPeriod, productLookup, historyData, supplierByCode, latestStockByItemBranch, branches]);

  // Cascading Excel filter options
  const filterOptions = useMemo(() => {
    const deptSet = new Map<string, number>();
    const subdeptSet = new Map<string, number>();
    const catSet = new Map<string, number>();
    const subcatSet = new Map<string, number>();
    const supSet = new Map<string, number>();

    const fDept = filters.dept.length > 0 ? new Set(filters.dept) : null;
    const fSubdept = filters.subdept.length > 0 ? new Set(filters.subdept) : null;
    const fCat = filters.category.length > 0 ? new Set(filters.category) : null;

    for (let i = 0; i < allForecastItems.length; i++) {
      const it = allForecastItems[i];
      deptSet.set(it.dept, (deptSet.get(it.dept) ?? 0) + 1);
      supSet.set(it.supplier, (supSet.get(it.supplier) ?? 0) + 1);
      if (!fDept || fDept.has(it.dept)) {
        subdeptSet.set(it.subdept, (subdeptSet.get(it.subdept) ?? 0) + 1);
        if (!fSubdept || fSubdept.has(it.subdept)) {
          catSet.set(it.category, (catSet.get(it.category) ?? 0) + 1);
          if (!fCat || fCat.has(it.category)) {
            subcatSet.set(it.subcategory, (subcatSet.get(it.subcategory) ?? 0) + 1);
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
      dept: toOpts(deptSet),
      subdept: toOpts(subdeptSet),
      category: toOpts(catSet),
      subcategory: toOpts(subcatSet),
      supplier: toOpts(supSet),
    };
  }, [allForecastItems, filters.dept, filters.subdept, filters.category]);

  const applyFilter = (
    key: keyof typeof filters,
    nextValues: string[],
    isAllSelected: boolean
  ) => {
    const resolved = isAllSelected || nextValues.length === 0 ? [] : nextValues;
    setFilters((prev) => {
      const next = { ...prev, [key]: resolved };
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

  const hasActiveFilter =
    filters.dept.length > 0 ||
    filters.subdept.length > 0 ||
    filters.category.length > 0 ||
    filters.subcategory.length > 0 ||
    filters.supplier.length > 0 ||
    Object.keys(colFilters).length > 0 ||
    searchTerm.trim() !== '';

  const filteredItems = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const fDept = filters.dept.length > 0 ? new Set(filters.dept) : null;
    const fSubdept = filters.subdept.length > 0 ? new Set(filters.subdept) : null;
    const fCat = filters.category.length > 0 ? new Set(filters.category) : null;
    const fSubcat = filters.subcategory.length > 0 ? new Set(filters.subcategory) : null;
    const fSup = filters.supplier.length > 0 ? new Set(filters.supplier) : null;

    return allForecastItems.filter((it) => {
      if (fDept && !fDept.has(it.dept)) return false;
      if (fSubdept && !fSubdept.has(it.subdept)) return false;
      if (fCat && !fCat.has(it.category)) return false;
      if (fSubcat && !fSubcat.has(it.subcategory)) return false;
      if (fSup && !fSup.has(it.supplier)) return false;
      if (q) {
        const hit =
          it.itemCode.toLowerCase().includes(q) ||
          it.itemName.toLowerCase().includes(q) ||
          it.dept.toLowerCase().includes(q) ||
          it.subdept.toLowerCase().includes(q) ||
          it.category.toLowerCase().includes(q) ||
          it.subcategory.toLowerCase().includes(q) ||
          it.supplier.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [allForecastItems, filters, searchTerm]);

  // Build hierarchical tree depending on viewMode ('hierarchy': Dept->Subdept->Cat->Subcat->Item | 'supplier': Supplier->Subcategory->Item)
  const treeRoots = useMemo<ForecastTreeNode[]>(() => {
    const groupLevels: Array<(it: ForecastLeafItem) => string> =
      viewMode === 'supplier'
        ? [(it) => it.supplier, (it) => it.subcategory]
        : [(it) => it.dept, (it) => it.subdept, (it) => it.category, (it) => it.subcategory];

    const getNodeMetric = (n: ForecastTreeNode, key: string): number => {
      if (key === 'stok-toko') return n.stokToko;
      if (key === 'stok-dc') return n.stokDc;
      if (key === 'stok-total') return n.totalStok;
      if (key === 'qty-hist') return n.historyQty;
      if (key === 'ns-hist') return n.historyNs;
      if (key === 'gp-hist') return n.historyGp;
      if (key === 'qty-total') {
        return selectedPeriodKeys.reduce((acc, pk) => acc + (n.targetsByMonth[pk]?.qty ?? 0), 0);
      }
      if (key === 'ns-total') {
        return selectedPeriodKeys.reduce((acc, pk) => acc + (n.targetsByMonth[pk]?.ns ?? 0), 0);
      }
      if (key === 'gp-total') {
        return selectedPeriodKeys.reduce((acc, pk) => acc + (n.targetsByMonth[pk]?.gp ?? 0), 0);
      }
      if (key.startsWith('qty-')) return n.targetsByMonth[key.slice(4)]?.qty ?? 0;
      if (key.startsWith('ns-')) return n.targetsByMonth[key.slice(3)]?.ns ?? 0;
      if (key.startsWith('gp-')) return n.targetsByMonth[key.slice(3)]?.gp ?? 0;
      return 0;
    };

    const sortNodes = (nodes: ForecastTreeNode[]): ForecastTreeNode[] => {
      return nodes.sort((a, b) => {
        if (!excelSort) return a.label.localeCompare(b.label, 'id');
        if (excelSort.col === 'label') {
          const cmp = a.label.localeCompare(b.label, 'id');
          return excelSort.dir === 'asc' ? cmp : -cmp;
        }
        const av = getNodeMetric(a, excelSort.col);
        const bv = getNodeMetric(b, excelSort.col);
        if (av !== bv) return excelSort.dir === 'asc' ? av - bv : bv - av;
        return a.label.localeCompare(b.label, 'id');
      });
    };

    const buildLevel = (
      items: ForecastLeafItem[],
      depth: number,
      parentId: string
    ): ForecastTreeNode[] => {
      if (depth >= groupLevels.length) {
        const leaves: ForecastTreeNode[] = items.map((it) => ({
          id: `${parentId}::item::${it.key}`,
          label: it.itemName,
          level: depth,
          isLeaf: true,
          childCount: 0,
          itemCode: it.itemCode,
          tag: it.tag,
          stokToko: it.stokToko,
          stokDc: it.stokDc,
          totalStok: it.totalStok,
          historyQty: it.historyQty,
          historyNs: it.historyNs,
          historyGp: it.historyGp,
          targetsByMonth: it.targetsByMonth,
          children: [],
        }));
        return sortNodes(leaves);
      }

      const buckets = new Map<string, ForecastLeafItem[]>();
      const getter = groupLevels[depth];
      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        const key = getter(it);
        const arr = buckets.get(key);
        if (arr) arr.push(it);
        else buckets.set(key, [it]);
      }

      const nodes: ForecastTreeNode[] = [];
      buckets.forEach((groupItems, groupName) => {
        const nodeId = `${parentId}::L${depth}::${groupName}`;
        const children = buildLevel(groupItems, depth + 1, nodeId);
        let stokToko = 0;
        let stokDc = 0;
        let totalStok = 0;
        let historyQty = 0;
        let historyNs = 0;
        let historyGp = 0;
        const targetsByMonth: Record<string, MonthTargetMetrics> = {};
        for (let i = 0; i < children.length; i++) {
          const ch = children[i];
          stokToko += ch.stokToko;
          stokDc += ch.stokDc;
          totalStok += ch.totalStok;
          historyQty += ch.historyQty;
          historyNs += ch.historyNs;
          historyGp += ch.historyGp;
          sumNodesInto(targetsByMonth, ch.targetsByMonth, selectedPeriodKeys);
        }
        nodes.push({
          id: nodeId,
          label: groupName,
          level: depth,
          isLeaf: false,
          childCount: children.length,
          stokToko,
          stokDc,
          totalStok,
          historyQty,
          historyNs,
          historyGp,
          targetsByMonth,
          children,
        });
      });

      return sortNodes(nodes);
    };

    const roots = buildLevel(filteredItems, 0, viewMode);
    const activeEntries = Object.entries(colFilters).filter(([, vals]) => vals.length > 0);
    if (activeEntries.length === 0) return roots;
    return roots.filter((r) => {
      for (const [colKey, allowed] of activeEntries) {
        if (colKey === 'label') {
          if (!allowed.includes(r.label)) return false;
          continue;
        }
        let val = 0;
        if (colKey === 'stok-toko') val = r.stokToko;
        else if (colKey === 'stok-dc') val = r.stokDc;
        else if (colKey === 'stok-total') val = r.totalStok;
        else if (colKey === 'qty-hist') val = r.historyQty;
        else if (colKey === 'ns-hist') val = r.historyNs;
        else if (colKey === 'gp-hist') val = r.historyGp;
        else if (colKey === 'qty-total') {
          val = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.qty ?? 0), 0);
        } else if (colKey === 'ns-total') {
          val = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.ns ?? 0), 0);
        } else if (colKey === 'gp-total') {
          val = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.gp ?? 0), 0);
        } else if (colKey.startsWith('qty-')) val = r.targetsByMonth[colKey.slice(4)]?.qty ?? 0;
        else if (colKey.startsWith('ns-')) val = r.targetsByMonth[colKey.slice(3)]?.ns ?? 0;
        else if (colKey.startsWith('gp-')) val = r.targetsByMonth[colKey.slice(3)]?.gp ?? 0;

        const formatted =
          colKey.startsWith('qty-') || colKey.startsWith('stok-') ? fmtInt(val) : formatIDR(val);
        if (!allowed.includes(formatted)) return false;
      }
      return true;
    });
  }, [filteredItems, viewMode, selectedPeriodKeys, excelSort, colFilters]);

  // Reset expand state when switching view mode
  useEffect(() => {
    setExpandedIds(new Set());
  }, [viewMode]);

  const toggleExpand = (id: string) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const expandAll = () => {
    const allIds = new Set<string>();
    const walk = (nodes: ForecastTreeNode[]) => {
      for (const n of nodes) {
        if (!n.isLeaf) {
          allIds.add(n.id);
          walk(n.children);
        }
      }
    };
    walk(treeRoots);
    setExpandedIds(allIds);
  };

  const collapseAll = () => {
    setExpandedIds(new Set());
  };

  // Flatten visible rows for rendering
  const visibleRows = useMemo(() => {
    const out: ForecastTreeNode[] = [];
    const walk = (nodes: ForecastTreeNode[]) => {
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        out.push(n);
        if (!n.isLeaf && expandedIds.has(n.id)) {
          walk(n.children);
        }
      }
    };
    walk(treeRoots);
    return out;
  }, [treeRoots, expandedIds]);

  // Grand Totals
  const grandTotals = useMemo(() => {
    let stokToko = 0;
    let stokDc = 0;
    let totalStok = 0;
    let historyQty = 0;
    let historyNs = 0;
    let historyGp = 0;
    const targetsByMonth: Record<string, MonthTargetMetrics> = {};
    for (let i = 0; i < treeRoots.length; i++) {
      const r = treeRoots[i];
      stokToko += r.stokToko;
      stokDc += r.stokDc;
      totalStok += r.totalStok;
      historyQty += r.historyQty;
      historyNs += r.historyNs;
      historyGp += r.historyGp;
      sumNodesInto(targetsByMonth, r.targetsByMonth, selectedPeriodKeys);
    }
    return { stokToko, stokDc, totalStok, historyQty, historyNs, historyGp, targetsByMonth };
  }, [treeRoots, selectedPeriodKeys]);

  const historyHeaderLabel = useMemo(
    () => formatHistoryHeaderLabel(historyStartISO, historyEndISO),
    [historyStartISO, historyEndISO]
  );

  const targetRangeHeaderLabel = useMemo(
    () => formatTargetMonthsSummary(selectedYear, selectedMonths),
    [selectedYear, selectedMonths]
  );

  const getHeaderColOptions = (colKey: string): ExcelFilterOption[] => {
    const seen = new Set<string>();
    const opts: ExcelFilterOption[] = [];
    for (let i = 0; i < treeRoots.length; i++) {
      const r = treeRoots[i];
      let valStr = r.label;
      if (colKey !== 'label') {
        let num = 0;
        if (colKey === 'stok-toko') num = r.stokToko;
        else if (colKey === 'stok-dc') num = r.stokDc;
        else if (colKey === 'stok-total') num = r.totalStok;
        else if (colKey === 'qty-hist') num = r.historyQty;
        else if (colKey === 'ns-hist') num = r.historyNs;
        else if (colKey === 'gp-hist') num = r.historyGp;
        else if (colKey === 'qty-total') {
          num = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.qty ?? 0), 0);
        } else if (colKey === 'ns-total') {
          num = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.ns ?? 0), 0);
        } else if (colKey === 'gp-total') {
          num = selectedPeriodKeys.reduce((acc, pk) => acc + (r.targetsByMonth[pk]?.gp ?? 0), 0);
        } else if (colKey.startsWith('qty-')) num = r.targetsByMonth[colKey.slice(4)]?.qty ?? 0;
        else if (colKey.startsWith('ns-')) num = r.targetsByMonth[colKey.slice(3)]?.ns ?? 0;
        else if (colKey.startsWith('gp-')) num = r.targetsByMonth[colKey.slice(3)]?.gp ?? 0;
        valStr =
          colKey.startsWith('qty-') || colKey.startsWith('stok-') ? fmtInt(num) : formatIDR(num);
      }
      if (!seen.has(valStr)) {
        seen.add(valStr);
        opts.push({ value: valStr, label: valStr });
      }
    }
    return opts.sort((a, b) => a.label.localeCompare(b.label, 'id', { numeric: true }));
  };

  const showTotalTargetCol = selectedPeriodKeys.length > 1;
  const subColsPerMetric = 1 + selectedPeriodKeys.length + (showTotalTargetCol ? 1 : 0);

  const handleExportExcel = () => {
    const rows = filteredItems.map((it) => {
      const base: Record<string, string | number> = {
        Supplier: it.supplier,
        Dept: it.dept,
        Subdept: it.subdept,
        Category: it.category,
        Subcategory: it.subcategory,
        SKU: it.itemCode,
        'Item Name': it.itemName,
        Tag: it.tag,
        'Stok Toko': Math.round(it.stokToko),
        'Stok DC': Math.round(it.stokDc),
        'Total Stok': Math.round(it.totalStok),
        [`QTY ${historyHeaderLabel}`]: Math.round(it.historyQty),
      };
      let sumQty = 0;
      let sumNs = 0;
      let sumGp = 0;
      for (const pk of selectedPeriodKeys) {
        const m = it.targetsByMonth[pk] ?? { qty: 0, ns: 0, gp: 0 };
        const lbl = formatShortPeriodLabel(pk);
        base[`QTY ${lbl}`] = Math.round(m.qty);
        sumQty += m.qty;
      }
      if (showTotalTargetCol) base[`QTY ${targetRangeHeaderLabel}`] = Math.round(sumQty);

      base[`NS ${historyHeaderLabel}`] = Math.round(it.historyNs);
      for (const pk of selectedPeriodKeys) {
        const m = it.targetsByMonth[pk] ?? { qty: 0, ns: 0, gp: 0 };
        const lbl = formatShortPeriodLabel(pk);
        base[`NS ${lbl}`] = Math.round(m.ns);
        sumNs += m.ns;
      }
      if (showTotalTargetCol) base[`NS ${targetRangeHeaderLabel}`] = Math.round(sumNs);

      base[`GP ${historyHeaderLabel}`] = Math.round(it.historyGp);
      for (const pk of selectedPeriodKeys) {
        const m = it.targetsByMonth[pk] ?? { qty: 0, ns: 0, gp: 0 };
        const lbl = formatShortPeriodLabel(pk);
        base[`GP ${lbl}`] = Math.round(m.gp);
        sumGp += m.gp;
      }
      if (showTotalTargetCol) base[`GP ${targetRangeHeaderLabel}`] = Math.round(sumGp);
      return base;
    });

    void exportWorkbookXLSX(
      `Forecast_Target_Item_${selectedYear}_${selectedMonths.join('-')}.xlsx`,
      [{ name: 'Forecast Target', rows }]
    );
  };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Header + Controls (No Subtitle) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 sm:px-5 py-3.5 shadow-xs">
        <div className="flex items-center justify-between gap-2 flex-nowrap overflow-x-auto no-scrollbar">
          <div className="flex items-center gap-2 shrink-0">
            <div className="w-8 h-8 rounded-xl bg-[#FAF5E4] dark:bg-[#F9A602]/15 text-[#7A6A22] dark:text-[#F9A602] flex items-center justify-center shrink-0">
              <TrendingUp className="w-4 h-4" />
            </div>
            <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight whitespace-nowrap">
              Forecast
            </h1>
            <span className="px-2 py-0.5 rounded-full text-[11px] font-mono-num font-bold bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-800 dark:text-amber-300 whitespace-nowrap">
              {filteredItems.length.toLocaleString('id-ID')} Item
            </span>
            {(isLoadingTargets || isLoadingHistory) ? (
              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-medium bg-amber-100/80 dark:bg-amber-500/15 text-[#7A6A22] dark:text-amber-300 animate-pulse whitespace-nowrap">
                {isLoadingTargets && isLoadingHistory
                  ? 'Memuat target & histori...'
                  : isLoadingTargets
                    ? 'Memuat target...'
                    : 'Memuat histori...'}
              </span>
            ) : (
              historyData.matchedTxCount === 0 && (
                <span
                  title={
                    historyData.minTxISO && historyData.maxTxISO
                      ? `Data transaksi item tersedia: ${historyData.minTxISO} s.d. ${historyData.maxTxISO}`
                      : 'Belum ada transaksi item tersimpan di database lokal.'
                  }
                  className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-medium bg-rose-500/10 text-rose-600 dark:bg-rose-500/15 dark:text-rose-300 whitespace-nowrap"
                >
                  {historyData.minTxISO && historyData.maxTxISO
                    ? `0 struk (${historyData.minTxISO.slice(0, 7)}..${historyData.maxTxISO.slice(0, 7)})`
                    : '0 struk histori'}
                </span>
              )
            )}
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            {/* View Mode Toggle: Struktur Produk vs Per Supplier */}
            <div className="inline-flex rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 p-0.5">
              <button
                type="button"
                onClick={() => setViewMode('hierarchy')}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                  viewMode === 'hierarchy'
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                    : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                }`}
              >
                <FolderTree className="w-3.5 h-3.5" />
                <span>Dept → Item</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('supplier')}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                  viewMode === 'supplier'
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                    : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                }`}
              >
                <Truck className="w-3.5 h-3.5" />
                <span>Per Supplier</span>
              </button>
            </div>

            {/* Single-Column Periodic History Date Picker */}
            <SingleCalendarRangePicker
              prefixLabel="Histori:"
              startDate={historyStartISO}
              endDate={historyEndISO}
              onChangeRange={(s, e) => {
                setHistoryStartISO(s);
                setHistoryEndISO(e);
              }}
              buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-100 font-mono-num text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            />

            {/* Target Month Range Calendar Picker */}
            <TargetMonthRangePicker
              year={selectedYear}
              selectedMonths={selectedMonths}
              onChange={(yr, mos) => {
                setSelectedYear(yr);
                setSelectedMonths(mos);
              }}
            />

            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
            >
              <Download className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
              <span>Export</span>
            </button>

            <TableRefreshButton size="xs" />
          </div>
        </div>
      </div>

      {/* Table Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
        {/* Standardized Excel-Style Filter Bar (Single Row) */}
        <div className="px-3.5 py-2 bg-[#FAF6EF] dark:bg-slate-800/80 border-b border-[#E8E2CC] dark:border-slate-700 flex items-center justify-between gap-2 flex-nowrap overflow-x-auto no-scrollbar">
          <div className="flex items-center gap-1.5 shrink-0">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-0.5 shrink-0">
              <Filter className="w-3 h-3 text-[#5E5CE6] dark:text-[#F9A602]" />
              <span>Filter:</span>
            </span>
            {viewMode === 'supplier' && (
              <ExcelColumnFilter
                variant="pill"
                label="Supplier"
                shortLabel="Supplier"
                options={filterOptions.supplier}
                selectedValues={filters.supplier}
                emptyMeansAll
                onApply={(vals, isAll) => applyFilter('supplier', vals, isAll)}
              />
            )}
            <ExcelColumnFilter
              variant="pill"
              label="Dept"
              shortLabel="Dept"
              options={filterOptions.dept}
              selectedValues={filters.dept}
              emptyMeansAll
              onApply={(vals, isAll) => applyFilter('dept', vals, isAll)}
            />
            <ExcelColumnFilter
              variant="pill"
              label="Subdept"
              shortLabel="Subdept"
              options={filterOptions.subdept}
              selectedValues={filters.subdept}
              emptyMeansAll
              onApply={(vals, isAll) => applyFilter('subdept', vals, isAll)}
            />
            <ExcelColumnFilter
              variant="pill"
              label="Category"
              shortLabel="Category"
              options={filterOptions.category}
              selectedValues={filters.category}
              emptyMeansAll
              onApply={(vals, isAll) => applyFilter('category', vals, isAll)}
            />
            <ExcelColumnFilter
              variant="pill"
              label="Subcategory"
              shortLabel="Subcategory"
              options={filterOptions.subcategory}
              selectedValues={filters.subcategory}
              emptyMeansAll
              onApply={(vals, isAll) => applyFilter('subcategory', vals, isAll)}
            />
            {viewMode === 'hierarchy' && (
              <ExcelColumnFilter
                variant="pill"
                label="Supplier"
                shortLabel="Supplier"
                options={filterOptions.supplier}
                selectedValues={filters.supplier}
                emptyMeansAll
                onApply={(vals, isAll) => applyFilter('supplier', vals, isAll)}
              />
            )}
            {hasActiveFilter && (
              <button
                type="button"
                onClick={() => {
                  setFilters({ dept: [], subdept: [], category: [], subcategory: [], supplier: [] });
                  setColFilters({});
                  setExcelSort(null);
                  setSearchTerm('');
                }}
                title="Reset Filter"
                className="inline-flex items-center gap-1 px-1.5 py-1 text-[11px] font-semibold text-[#5E5CE6] dark:text-[#F9A602] hover:underline whitespace-nowrap shrink-0 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset</span>
              </button>
            )}
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <div className="relative shrink-0">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Cari SKU / Item..."
                className="w-36 xl:w-44 pl-7 pr-6 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] text-[#5C4E0E] dark:text-slate-100 outline-none focus:border-[#7A6A22] dark:focus:border-[#F9A602]"
              />
              {searchTerm && (
                <button
                  type="button"
                  onClick={() => setSearchTerm('')}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3 h-3" />
                </button>
              )}
            </div>
            <button
              type="button"
              onClick={expandAll}
              title="Buka Semua"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Layers className="w-3 h-3" />
              <span>Buka</span>
            </button>
            <button
              type="button"
              onClick={collapseAll}
              title="Tutup Semua"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <span>Tutup</span>
            </button>
          </div>
        </div>

        {/* Freeze Panes Table */}
        <div className="max-h-[calc(100vh-250px)] overflow-auto">
          <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
            <thead className="sticky top-0 z-30">
              {/* Header Row 1: Metric Groups */}
              <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th
                  rowSpan={2}
                  className="sticky left-0 top-0 z-40 min-w-[310px] max-w-[380px] bg-[#DDD5B8] dark:bg-[#151C2C] border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2.5 whitespace-nowrap shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]"
                >
                  <ExcelHeaderFilter
                    label={viewMode === 'supplier' ? 'Supplier' : 'Department'}
                    colKey="label"
                    align="left"
                    getOptions={() => getHeaderColOptions('label')}
                    selectedValues={colFilters.label ?? []}
                    onApplyFilter={(vals, isAll) => setHeaderColFilter('label', vals, isAll)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                </th>
                <th
                  colSpan={3}
                  className="border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2 text-center whitespace-nowrap"
                >
                  STOK
                </th>
                <th
                  colSpan={subColsPerMetric}
                  className="border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2 text-center whitespace-nowrap"
                >
                  SALES QTY
                </th>
                <th
                  colSpan={subColsPerMetric}
                  className="border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2 text-center whitespace-nowrap"
                >
                  NET SALES (DPP)
                </th>
                <th
                  colSpan={subColsPerMetric}
                  className="border-b border-[#C9BE98] dark:border-[#263044] px-3 py-2 text-center whitespace-nowrap"
                >
                  GROSS PROFIT (GP)
                </th>
              </tr>

              {/* Header Row 2: Stock + Period History + Target Months with Excel Filter & Sort */}
              <tr className="bg-[#EAE3CB] dark:bg-[#1B2438] text-[#5C4E0E] dark:text-slate-200 font-semibold">
                {[
                  { label: 'Stok Toko', colKey: 'stok-toko' },
                  { label: 'Stok DC', colKey: 'stok-dc' },
                  { label: 'Total Stok', colKey: 'stok-total' },
                ].map(({ label, colKey }) => (
                  <th
                    key={colKey}
                    className={`border-b border-r border-[#C9BE98]/80 dark:border-[#263044] px-2.5 py-2 text-right whitespace-nowrap min-w-[100px] ${
                      colKey === 'stok-total' ? 'font-bold' : ''
                    }`}
                  >
                    <ExcelHeaderFilter
                      label={label}
                      colKey={colKey}
                      align="right"
                      isNumeric
                      getOptions={() => getHeaderColOptions(colKey)}
                      selectedValues={colFilters[colKey] ?? []}
                      onApplyFilter={(vals, isAll) => setHeaderColFilter(colKey, vals, isAll)}
                      sortState={excelSort}
                      onSortChange={setExcelSort}
                    />
                  </th>
                ))}
                {(['QTY', 'NS', 'GP'] as const).map((metricKey, mIdx) => {
                  const prefix = metricKey.toLowerCase();
                  const histKey = `${prefix}-hist`;
                  const totalKey = `${prefix}-total`;
                  return (
                    <React.Fragment key={metricKey}>
                      <th className="border-b border-r border-[#C9BE98]/80 dark:border-[#263044] px-2.5 py-2 text-right whitespace-nowrap min-w-[115px]">
                        <ExcelHeaderFilter
                          label={historyHeaderLabel}
                          colKey={histKey}
                          align="right"
                          isNumeric
                          getOptions={() => getHeaderColOptions(histKey)}
                          selectedValues={colFilters[histKey] ?? []}
                          onApplyFilter={(vals, isAll) => setHeaderColFilter(histKey, vals, isAll)}
                          sortState={excelSort}
                          onSortChange={setExcelSort}
                        />
                      </th>
                      {selectedPeriodKeys.map((pk) => {
                        const colKey = `${prefix}-${pk}`;
                        return (
                          <th
                            key={`${metricKey}-${pk}`}
                            className="border-b border-r border-[#C9BE98]/80 dark:border-[#263044] px-2.5 py-2 text-right whitespace-nowrap min-w-[115px] text-[#7A6A22] dark:text-[#FACC15]"
                          >
                            <ExcelHeaderFilter
                              label={formatShortPeriodLabel(pk)}
                              colKey={colKey}
                              align="right"
                              isNumeric
                              getOptions={() => getHeaderColOptions(colKey)}
                              selectedValues={colFilters[colKey] ?? []}
                              onApplyFilter={(vals, isAll) => setHeaderColFilter(colKey, vals, isAll)}
                              sortState={excelSort}
                              onSortChange={setExcelSort}
                            />
                          </th>
                        );
                      })}
                      {showTotalTargetCol && (
                        <th
                          className={`border-b ${
                            mIdx < 2 ? 'border-r' : ''
                          } border-[#C9BE98]/80 dark:border-[#263044] px-2.5 py-2 text-right whitespace-nowrap min-w-[120px] font-bold`}
                        >
                          <ExcelHeaderFilter
                            label={targetRangeHeaderLabel}
                            colKey={totalKey}
                            align="right"
                            isNumeric
                            getOptions={() => getHeaderColOptions(totalKey)}
                            selectedValues={colFilters[totalKey] ?? []}
                            onApplyFilter={(vals, isAll) => setHeaderColFilter(totalKey, vals, isAll)}
                            sortState={excelSort}
                            onSortChange={setExcelSort}
                          />
                        </th>
                      )}
                    </React.Fragment>
                  );
                })}
              </tr>
            </thead>

            <tbody>
              {visibleRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={4 + subColsPerMetric * 3}
                    className="py-12 px-4 text-center text-xs text-slate-500 dark:text-slate-400 bg-white dark:bg-[#0B1021]"
                  >
                    {isLoadingTargets
                      ? 'Memuat data target dari Target Simulation...'
                      : 'Belum ada data item target pada periode bulan yang dipilih di Target Simulation.'}
                  </td>
                </tr>
              ) : (
                visibleRows.map((node) => {
                  const isOpen = expandedIds.has(node.id);
                  const padLeft = 12 + node.level * 18;
                  const rowBg = node.isLeaf
                    ? 'bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4]/60 dark:hover:bg-[#151C2C]'
                    : node.level === 0
                      ? 'bg-[#FDF9EC] dark:bg-[#111827] hover:bg-[#FAF5E4] dark:hover:bg-[#1B2438] font-bold'
                      : 'bg-[#FAF6EF]/80 dark:bg-[#0F172A] hover:bg-[#FAF5E4] dark:hover:bg-[#1B2438] font-semibold';

                  const stickyBg = node.isLeaf
                    ? 'bg-white dark:bg-[#0B1021] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C]'
                    : node.level === 0
                      ? 'bg-[#FDF9EC] dark:bg-[#111827] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#1B2438]'
                      : 'bg-[#FAF6EF] dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#1B2438]';

                  let totalTargetQty = 0;
                  let totalTargetNs = 0;
                  let totalTargetGp = 0;
                  for (const pk of selectedPeriodKeys) {
                    const m = node.targetsByMonth[pk];
                    if (m) {
                      totalTargetQty += m.qty;
                      totalTargetNs += m.ns;
                      totalTargetGp += m.gp;
                    }
                  }

                  return (
                    <tr
                      key={node.id}
                      onClick={() => {
                        if (!node.isLeaf) toggleExpand(node.id);
                      }}
                      className={`group transition-colors ${!node.isLeaf ? 'cursor-pointer' : ''} ${rowBg}`}
                    >
                      <td
                        style={{ paddingLeft: `${padLeft}px` }}
                        className={`sticky left-0 z-20 min-w-[310px] max-w-[380px] py-2 pr-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.12)] ${stickyBg}`}
                      >
                        <div className="flex items-center gap-1.5 min-w-0">
                          {!node.isLeaf ? (
                            <span className="text-[#7A6A22] dark:text-[#F9A602] shrink-0">
                              {isOpen ? (
                                <ChevronDown className="w-3.5 h-3.5" />
                              ) : (
                                <ChevronRight className="w-3.5 h-3.5" />
                              )}
                            </span>
                          ) : (
                            <span className="w-3.5 shrink-0" />
                          )}

                          {node.isLeaf ? (
                            <div className="flex items-center gap-1.5 min-w-0">
                              <span className="font-mono-num text-[11px] font-bold text-[#7A6A22] dark:text-[#F59E0B] shrink-0">
                                {node.itemCode}
                              </span>
                              {node.tag && node.tag !== '-' && (
                                <span className="px-1.5 py-0.2 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-200 shrink-0">
                                  {node.tag}
                                </span>
                              )}
                              <span className="truncate text-slate-800 dark:text-slate-100" title={node.label}>
                                {node.label}
                              </span>
                            </div>
                          ) : (
                            <div className="flex items-center gap-1.5 min-w-0">
                              <span className="truncate text-[#5C4E0E] dark:text-slate-100" title={node.label}>
                                {node.label}
                              </span>
                              <span className="px-1.5 py-0.2 rounded-full text-[10px] font-mono-num bg-[#EAE3CB] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 shrink-0">
                                {node.childCount}
                              </span>
                            </div>
                          )}
                        </div>
                      </td>

                      {/* STOK */}
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                        {fmtInt(node.stokToko)}
                      </td>
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                        {fmtInt(node.stokDc)}
                      </td>
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                        {fmtInt(node.totalStok)}
                      </td>

                      {/* SALES QTY */}
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                        {fmtInt(node.historyQty)}
                      </td>
                      {selectedPeriodKeys.map((pk) => (
                        <td
                          key={`q-${node.id}-${pk}`}
                          className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-[#FACC15]"
                        >
                          {fmtInt(node.targetsByMonth[pk]?.qty ?? 0)}
                        </td>
                      ))}
                      {showTotalTargetCol && (
                        <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                          {fmtInt(totalTargetQty)}
                        </td>
                      )}

                      {/* NET SALES (DPP) */}
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                        {fmtForecastMoney(node.historyNs, displayUnit)}
                      </td>
                      {selectedPeriodKeys.map((pk) => (
                        <td
                          key={`n-${node.id}-${pk}`}
                          className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-[#FACC15]"
                        >
                          {fmtForecastMoney(node.targetsByMonth[pk]?.ns ?? 0, displayUnit)}
                        </td>
                      ))}
                      {showTotalTargetCol && (
                        <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                          {fmtForecastMoney(totalTargetNs, displayUnit)}
                        </td>
                      )}

                      {/* GROSS PROFIT (GP) */}
                      <td className="border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap">
                        {fmtForecastMoney(node.historyGp, displayUnit)}
                      </td>
                      {selectedPeriodKeys.map((pk, pIdx) => (
                        <td
                          key={`g-${node.id}-${pk}`}
                          className={`border-b ${
                            showTotalTargetCol || pIdx < selectedPeriodKeys.length - 1 ? 'border-r' : ''
                          } border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-[#FACC15]`}
                        >
                          {fmtForecastMoney(node.targetsByMonth[pk]?.gp ?? 0, displayUnit)}
                        </td>
                      ))}
                      {showTotalTargetCol && (
                        <td className="border-b border-[#EFE9D4]/70 dark:border-[#1E293B] px-2.5 py-2 text-right font-mono-num font-bold whitespace-nowrap">
                          {fmtForecastMoney(totalTargetGp, displayUnit)}
                        </td>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>

            {visibleRows.length > 0 && (
              <tfoot className="sticky bottom-0 z-20">
                <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-white font-bold">
                  <td className="sticky left-0 z-30 bg-[#DDD5B8] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2.5 whitespace-nowrap shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                    Grand Total ({filteredItems.length.toLocaleString('id-ID')} SKU)
                  </td>

                  {/* STOK */}
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtInt(grandTotals.stokToko)}
                  </td>
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtInt(grandTotals.stokDc)}
                  </td>
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtInt(grandTotals.totalStok)}
                  </td>

                  {/* QTY */}
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtInt(grandTotals.historyQty)}
                  </td>
                  {selectedPeriodKeys.map((pk) => (
                    <td
                      key={`gt-q-${pk}`}
                      className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-[#FACC15]"
                    >
                      {fmtInt(grandTotals.targetsByMonth[pk]?.qty ?? 0)}
                    </td>
                  ))}
                  {showTotalTargetCol && (
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                      {fmtInt(
                        selectedPeriodKeys.reduce(
                          (s, pk) => s + (grandTotals.targetsByMonth[pk]?.qty ?? 0),
                          0
                        )
                      )}
                    </td>
                  )}

                  {/* NS */}
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtForecastMoney(grandTotals.historyNs, displayUnit)}
                  </td>
                  {selectedPeriodKeys.map((pk) => (
                    <td
                      key={`gt-n-${pk}`}
                      className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-[#FACC15]"
                    >
                      {fmtForecastMoney(grandTotals.targetsByMonth[pk]?.ns ?? 0, displayUnit)}
                    </td>
                  ))}
                  {showTotalTargetCol && (
                    <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                      {fmtForecastMoney(
                        selectedPeriodKeys.reduce(
                          (s, pk) => s + (grandTotals.targetsByMonth[pk]?.ns ?? 0),
                          0
                        ),
                        displayUnit
                      )}
                    </td>
                  )}

                  {/* GP */}
                  <td className="border-t-2 border-r border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                    {fmtForecastMoney(grandTotals.historyGp, displayUnit)}
                  </td>
                  {selectedPeriodKeys.map((pk, pIdx) => (
                    <td
                      key={`gt-g-${pk}`}
                      className={`border-t-2 ${
                        showTotalTargetCol || pIdx < selectedPeriodKeys.length - 1 ? 'border-r' : ''
                      } border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-[#FACC15]`}
                    >
                      {fmtForecastMoney(grandTotals.targetsByMonth[pk]?.gp ?? 0, displayUnit)}
                    </td>
                  ))}
                  {showTotalTargetCol && (
                    <td className="border-t-2 border-[#C9BE98] dark:border-[#263044] px-2.5 py-2.5 text-right font-mono-num whitespace-nowrap">
                      {fmtForecastMoney(
                        selectedPeriodKeys.reduce(
                          (s, pk) => s + (grandTotals.targetsByMonth[pk]?.gp ?? 0),
                          0
                        ),
                        displayUnit
                      )}
                    </td>
                  )}
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
    </div>
  );
};
