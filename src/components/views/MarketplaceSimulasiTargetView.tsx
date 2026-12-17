import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Calendar,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Download,
  Edit3,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  Loader2,
  Plus,
  RotateCcw,
  Save,
  Search,
  Send,
  ShoppingBag,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  canUserEditData,
  canUserImportData,
  isViewOnlyPermissions,
} from '../../utils/permissionUtils';
import { isUsahaUtamaBersaudaraAlias } from '../../utils/branchFilter';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { formatIDR, formatPercent } from '../../utils/formatters';
import { normalizeItemCodeLoose } from '../../utils/gmMetrics';
import {
  hydrateMarketplaceSalesDatasetFromApi,
  readMarketplaceSalesDataset,
  resolveMarketplaceRecordCosts,
  totalMarketplaceCost,
} from '../../utils/marketplaceSalesEngine';
import type { MarketplaceSalesDataset } from '../../utils/marketplaceSalesEngine';
import {
  buildMasterTagItemIndex,
  normalizeTagCode,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import {
  createEmptyYearData,
  hydrateMasterTargetFromApi,
  readMasterTargetStore,
  writeMasterTargetStore,
  type MonthCode,
} from '../../utils/masterTargetStorage';
import { ExcelColumnFilter, ExcelFilterOption } from '../common/ExcelColumnFilter';
import { TablePagination } from '../common/TablePagination';
import {
  MONTHS_ID_MP,
  MONTHS_SHORT_ID_MP,
  MP_TARGET_SYNC_EVENT,
  MpEditablePlatform,
  MpPlatformTab,
  MpTargetComputedRow,
  MpTargetItemRow,
  MpTargetPeriodData,
  MpTargetStoreMap,
  combineMpPlatformRows,
  computeMpTargetRow,
  createEmptyMpPeriodData,
  downloadMpTargetTemplateXlsx,
  exportMpTargetXlsx,
  getDefaultFeesForPlatform,
  getMpPeriodMonthLabels,
  loadMpTargetStore,
  parseMpTargetImportFile,
  saveMpTargetStore,
} from '../../utils/marketplaceTargetEngine';

const PAGE_SIZE = 50;

type SortKey =
  | 'sku'
  | 'productName'
  | 'price'
  | 'hpp'
  | 'targetQty'
  | 'targetSales'
  | 'gmPct'
  | 'targetGrossProfit'
  | 'totalCost'
  | 'netProfit'
  | 'netGmPct';

function fmtNum(v: number, digits = 0): string {
  if (!Number.isFinite(v) || v === 0) return '-';
  return v.toLocaleString('id-ID', {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  });
}

function fmtNumAlways(v: number, digits = 0): string {
  if (!Number.isFinite(v)) return '0';
  return v.toLocaleString('id-ID', {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  });
}

function fmtPct(v: number): string {
  if (!Number.isFinite(v)) return '0,00%';
  return `${v.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function fmtRoas(v: number): string {
  if (!Number.isFinite(v) || v <= 0) return '-';
  return v.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function getLatestDailyVal(
  map: Record<string, number> | undefined,
  periodKey: string,
  fallback: number
): number {
  if (!map) return fallback;
  let bestDt = '';
  let bestVal = 0;
  for (const [dt, val] of Object.entries(map)) {
    if (val > 0 && dt.startsWith(periodKey) && dt >= bestDt) {
      bestDt = dt;
      bestVal = val;
    }
  }
  if (bestVal > 0) return bestVal;
  let anyDt = '';
  let anyVal = 0;
  for (const [dt, val] of Object.entries(map)) {
    if (val > 0 && dt >= anyDt) {
      anyDt = dt;
      anyVal = val;
    }
  }
  return anyVal > 0 ? anyVal : fallback;
}

export const MarketplaceSimulasiTargetView: React.FC = () => {
  const { products, branches, dailyStockSnapshots, dateBounds, currentUser, pushToast } =
    useRetailStore();
  const canExport = currentUser?.permissions.canExport ?? false;
  const canImport = canUserImportData(currentUser?.permissions);
  const canEdit = canUserEditData(currentUser?.permissions);
  const canDeleteData =
    !isViewOnlyPermissions(currentUser?.permissions) &&
    (currentUser?.role === 'super_admin' || Boolean(currentUser?.permissions.canClearData));

  const initialPeriod = useMemo(
    () => resolveActiveYearMonth(dateBounds.endISO),
    [dateBounds.endISO]
  );
  const [selectedYear, setSelectedYear] = useState<number>(initialPeriod.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialPeriod.month);

  const prevGlobalEndRef = useRef(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
    }
  }, [dateBounds.endISO]);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const mLabels = useMemo(() => getMpPeriodMonthLabels(periodKey), [periodKey]);

  // Platform tab: Shopee | Tokped & TikTok | All MP
  const [activePlatform, setActivePlatform] = useState<MpPlatformTab>('shopee');
  const [isEditMode, setIsEditMode] = useState(false);

  // Month-Year Picker popover (portal)
  const [periodPopoverOpen, setPeriodPopoverOpen] = useState(false);
  const [pickerYear, setPickerYear] = useState<number>(selectedYear);
  const periodTriggerRef = useRef<HTMLButtonElement | null>(null);
  const periodPickerRef = useRef<HTMLDivElement | null>(null);
  const [periodPos, setPeriodPos] = useState<{ top: number; left: number }>({ top: 0, left: 0 });

  // Saved periods popover (portal, no native <select>)
  const [savedPopoverOpen, setSavedPopoverOpen] = useState(false);
  const savedTriggerRef = useRef<HTMLButtonElement | null>(null);
  const savedPopoverRef = useRef<HTMLDivElement | null>(null);
  const [savedPos, setSavedPos] = useState<{ top: number; left: number }>({ top: 0, left: 0 });

  // Store map & Marketplace sales dataset (for history NS, GP, Biaya)
  const [storeMap, setStoreMap] = useState<MpTargetStoreMap>({});
  const [mpSalesData, setMpSalesData] = useState<MarketplaceSalesDataset>(() =>
    readMarketplaceSalesDataset()
  );
  const [isLoading, setIsLoading] = useState(true);
  const [isDirty, setIsDirty] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [isPosting, setIsPosting] = useState(false);

  // Import state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isImporting, setIsImporting] = useState(false);

  // Add SKU Portal Popover
  const [addPickerOpen, setAddPickerOpen] = useState(false);
  const [addSearch, setAddSearch] = useState('');
  const addTriggerRef = useRef<HTMLButtonElement | null>(null);
  const addPopoverRef = useRef<HTMLDivElement | null>(null);
  const [addPopoverPos, setAddPopoverPos] = useState<{ top: number; left: number; width: number }>({
    top: 0,
    left: 0,
    width: 380,
  });

  // Filters (AGENTS.md ExcelColumnFilter)
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedRoles, setSelectedRoles] = useState<string[]>([]);
  const [selectedTags, setSelectedTags] = useState<string[]>([]);
  const [selectedKet, setSelectedKet] = useState<string[]>([]);
  const [selectedSkus, setSelectedSkus] = useState<string[]>([]);
  const [sortKey, setSortKey] = useState<SortKey | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [page, setPage] = useState(1);

  const masterTagIndex = useMemo(() => buildMasterTagItemIndex(), []);

  // Hydrate store & Marketplace sales dataset
  const hydrateAll = useCallback(async (silent = false) => {
    if (!silent) setIsLoading(true);
    try {
      const [loadedStore, loadedSales] = await Promise.all([
        loadMpTargetStore(),
        hydrateMarketplaceSalesDatasetFromApi().catch(() => readMarketplaceSalesDataset()),
      ]);
      setStoreMap(loadedStore);
      setMpSalesData(loadedSales);
      setIsDirty(false);
    } finally {
      if (!silent) setIsLoading(false);
    }
  }, []);

  useEffect(() => {
    void hydrateAll(false);
    const onSync = () => void hydrateAll(true);
    const onFocusOrVisible = () => {
      if (document.visibilityState === 'visible' && !isDirty) {
        void hydrateAll(true);
      }
    };
    window.addEventListener(MP_TARGET_SYNC_EVENT, onSync);
    window.addEventListener('mdmkt:global-refresh', onSync);
    window.addEventListener('focus', onFocusOrVisible);
    document.addEventListener('visibilitychange', onFocusOrVisible);
    const poll = window.setInterval(onFocusOrVisible, 30000);
    return () => {
      window.removeEventListener(MP_TARGET_SYNC_EVENT, onSync);
      window.removeEventListener('mdmkt:global-refresh', onSync);
      window.removeEventListener('focus', onFocusOrVisible);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
      window.clearInterval(poll);
    };
  }, [hydrateAll, isDirty]);

  // Close popovers on outside click
  useEffect(() => {
    if (!periodPopoverOpen && !savedPopoverOpen && !addPickerOpen) return;
    const onDown = (e: MouseEvent) => {
      const t = e.target as Node;
      if (
        periodPopoverOpen &&
        periodPickerRef.current &&
        !periodPickerRef.current.contains(t) &&
        periodTriggerRef.current &&
        !periodTriggerRef.current.contains(t)
      ) {
        setPeriodPopoverOpen(false);
      }
      if (
        savedPopoverOpen &&
        savedPopoverRef.current &&
        !savedPopoverRef.current.contains(t) &&
        savedTriggerRef.current &&
        !savedTriggerRef.current.contains(t)
      ) {
        setSavedPopoverOpen(false);
      }
      if (
        addPickerOpen &&
        addPopoverRef.current &&
        !addPopoverRef.current.contains(t) &&
        addTriggerRef.current &&
        !addTriggerRef.current.contains(t)
      ) {
        setAddPickerOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [periodPopoverOpen, savedPopoverOpen, addPickerOpen]);

  // Update Add SKU portal coordinates
  const openAddSkuPicker = () => {
    if (addTriggerRef.current) {
      const rect = addTriggerRef.current.getBoundingClientRect();
      const width = Math.min(400, window.innerWidth - 24);
      const left = Math.max(12, Math.min(rect.right - width, window.innerWidth - width - 12));
      const top = Math.min(rect.bottom + 6, window.innerHeight - 360);
      setAddPopoverPos({ top: Math.max(12, top), left, width });
    }
    setAddSearch('');
    setAddPickerOpen((v) => !v);
  };

  const currentPeriodData: MpTargetPeriodData = useMemo(
    () => storeMap[periodKey] ?? createEmptyMpPeriodData(periodKey),
    [storeMap, periodKey]
  );

  const savedPeriodEntries = useMemo(() => {
    return Object.values(storeMap)
      .filter((p) => (p.shopee?.length ?? 0) + (p.tokpedTiktok?.length ?? 0) > 0)
      .sort((a, b) => b.periodKey.localeCompare(a.periodKey))
      .map((p) => ({
        periodKey: p.periodKey,
        label: getMpPeriodMonthLabels(p.periodKey).curFull,
        skuCount: (p.shopee?.length ?? 0) + (p.tokpedTiktok?.length ?? 0),
        posted: Boolean(p.postedAtISO),
      }));
  }, [storeMap]);

  // Live Master HPP & Master Stok UUB lookup maps (auto-sync on every render/period change)
  const uubBranch = useMemo(
    () =>
      branches.find(
        (b) =>
          b.name.trim().toUpperCase() === 'UUB' ||
          b.code.trim().toUpperCase() === 'UUB' ||
          isUsahaUtamaBersaudaraAlias(b.name)
      ) ?? null,
    [branches]
  );

  const masterHppByKey = useMemo(() => {
    const map = new Map<string, number>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const key = normalizeItemCodeLoose(p.itemCode || p.sku);
      if (!key) continue;
      const hpp = Math.round(getLatestDailyVal(p.dailyCostByDate, periodKey, p.costPrice || 0));
      if (hpp > 0) map.set(key, hpp);
    }
    return map;
  }, [products, periodKey]);

  const uubStockByKey = useMemo(() => {
    const map = new Map<string, number>();
    if (!uubBranch) return map;
    const uubId = uubBranch.id;

    // 1. Seed from Master Product stockByBranch[UUB]
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const key = normalizeItemCodeLoose(p.itemCode || p.sku);
      if (!key) continue;
      const qty = p.stockByBranch?.[uubId];
      if (typeof qty === 'number' && Number.isFinite(qty)) {
        map.set(key, Math.max(0, Math.round(qty)));
      }
    }

    // 2. Override with latest dailyStockSnapshots for UUB (prefer selected period, else latest overall)
    const latestInPeriod = new Map<string, { dateISO: string; qty: number }>();
    const latestOverall = new Map<string, { dateISO: string; qty: number }>();
    for (let i = 0; i < dailyStockSnapshots.length; i++) {
      const snap = dailyStockSnapshots[i];
      if (snap.branchId !== uubId) continue;
      const key = normalizeItemCodeLoose(snap.itemCode);
      if (!key) continue;
      const qty = Math.max(0, Math.round(Number(snap.qty) || 0));
      const dt = snap.dateISO || '';
      const prevAll = latestOverall.get(key);
      if (!prevAll || dt >= prevAll.dateISO) {
        latestOverall.set(key, { dateISO: dt, qty });
      }
      if (dt.startsWith(periodKey)) {
        const prevPer = latestInPeriod.get(key);
        if (!prevPer || dt >= prevPer.dateISO) {
          latestInPeriod.set(key, { dateISO: dt, qty });
        }
      }
    }
    latestOverall.forEach((val, key) => map.set(key, val.qty));
    latestInPeriod.forEach((val, key) => map.set(key, val.qty));
    return map;
  }, [uubBranch, products, dailyStockSnapshots, periodKey]);

  const hydrateRowWithMaster = useCallback(
    (row: MpTargetItemRow): MpTargetItemRow => {
      const key = normalizeItemCodeLoose(row.sku);
      if (!key) return row;
      const masterHpp = masterHppByKey.get(key);
      const uubStock = uubStockByKey.get(key);
      return {
        ...row,
        hpp: masterHpp !== undefined && masterHpp > 0 ? masterHpp : row.hpp,
        stokOnline: uubStock !== undefined ? uubStock : 0,
      };
    },
    [masterHppByKey, uubStockByKey]
  );

  // Active platform computed rows (always hydrated with live Master HPP & Stok UUB)
  const computedRows: MpTargetComputedRow[] = useMemo(() => {
    if (activePlatform === 'shopee') {
      return (currentPeriodData.shopee ?? []).map((r) => computeMpTargetRow(hydrateRowWithMaster(r)));
    }
    if (activePlatform === 'tokped-tiktok') {
      return (currentPeriodData.tokpedTiktok ?? []).map((r) =>
        computeMpTargetRow(hydrateRowWithMaster(r))
      );
    }
    return combineMpPlatformRows(
      (currentPeriodData.shopee ?? []).map(hydrateRowWithMaster),
      (currentPeriodData.tokpedTiktok ?? []).map(hydrateRowWithMaster)
    );
  }, [activePlatform, currentPeriodData, hydrateRowWithMaster]);

  // Filter options
  const roleOptions: ExcelFilterOption[] = useMemo(() => {
    const s = new Set<string>();
    computedRows.forEach((r) => s.add(r.productRole || '-'));
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [computedRows]);

  const tagOptions: ExcelFilterOption[] = useMemo(() => {
    const s = new Set<string>();
    computedRows.forEach((r) => s.add(r.tag || '-'));
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [computedRows]);

  const ketOptions: ExcelFilterOption[] = useMemo(
    () => [
      { value: 'OK (Untung)', label: 'OK (Untung)' },
      { value: 'NOK (Rugi)', label: 'NOK (Rugi)' },
    ],
    []
  );

  const skuOptions: ExcelFilterOption[] = useMemo(
    () =>
      computedRows.map((r) => ({
        value: r.sku,
        label: `${r.sku} — ${r.productName}`,
      })),
    [computedRows]
  );

  // Filtered + sorted rows
  const filteredRows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const rs = new Set(selectedRoles);
    const ts = new Set(selectedTags);
    const ks = new Set(selectedKet);
    const ss = new Set(selectedSkus);

    const list = computedRows.filter((r) => {
      if (rs.size > 0 && !rs.has(r.productRole || '-')) return false;
      if (ts.size > 0 && !ts.has(r.tag || '-')) return false;
      if (ks.size > 0 && !ks.has(r.keterangan)) return false;
      if (ss.size > 0 && !ss.has(r.sku)) return false;
      if (q) {
        if (
          !r.sku.toLowerCase().includes(q) &&
          !r.productName.toLowerCase().includes(q) &&
          !r.productRole.toLowerCase().includes(q)
        ) {
          return false;
        }
      }
      return true;
    });

    if (!sortKey) return list;
    const dir = sortDir === 'asc' ? 1 : -1;
    return [...list].sort((a, b) => {
      switch (sortKey) {
        case 'sku':
          return dir * a.sku.localeCompare(b.sku, 'id-ID', { numeric: true });
        case 'productName':
          return dir * a.productName.localeCompare(b.productName, 'id-ID');
        case 'price':
          return dir * (a.price - b.price);
        case 'hpp':
          return dir * (a.hpp - b.hpp);
        case 'targetQty':
          return dir * (a.targetQty - b.targetQty);
        case 'targetSales':
          return dir * (a.targetSales - b.targetSales);
        case 'gmPct':
          return dir * (a.gmPct - b.gmPct);
        case 'targetGrossProfit':
          return dir * (a.targetGrossProfit - b.targetGrossProfit);
        case 'totalCost':
          return dir * (a.totalCost - b.totalCost);
        case 'netProfit':
          return dir * (a.netProfit - b.netProfit);
        case 'netGmPct':
          return dir * (a.netGmPct - b.netGmPct);
        default:
          return 0;
      }
    });
  }, [
    computedRows,
    searchTerm,
    selectedRoles,
    selectedTags,
    selectedKet,
    selectedSkus,
    sortKey,
    sortDir,
  ]);

  useEffect(() => {
    setPage(1);
  }, [periodKey, activePlatform, searchTerm, selectedRoles, selectedTags, selectedKet, selectedSkus]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pageRows = useMemo(
    () => filteredRows.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE),
    [filteredRows, safePage]
  );

  // Resume KPIs: 4 TARGET (NS, GP, GM%, Biaya) + 4 HISTORY (NS, GP, GM%, Biaya)
  const resumeKpi = useMemo(() => {
    let targetSales = 0;
    let targetGp = 0;
    let targetCost = 0;
    let targetNetProfit = 0;
    let targetAds = 0;
    let targetQty = 0;
    let targetVisitor = 0;
    let productDilihat = 0;
    let qtyM2 = 0;
    let qtyM1 = 0;
    let nsM2 = 0;
    let nsM1 = 0;
    let stokOnline = 0;
    let histGpFromRows = 0;
    let histCostFromRows = 0;

    for (let i = 0; i < filteredRows.length; i++) {
      const r = filteredRows[i];
      targetSales += r.targetSales;
      targetGp += r.targetGrossProfit;
      targetCost += r.totalCost;
      targetNetProfit += r.netProfit;
      targetAds += r.targetAdsBudget;
      targetQty += r.targetQty;
      targetVisitor += r.targetVisitor;
      productDilihat += r.productDilihat;
      qtyM2 += r.qtyM2;
      qtyM1 += r.qtyM1;
      nsM2 += r.nsM2;
      nsM1 += r.nsM1;
      stokOnline += r.stokOnline;

      const avgRowHistNs = r.nsM1 > 0 && r.nsM2 > 0 ? (r.nsM1 + r.nsM2) / 2 : r.nsM1 || r.nsM2;
      const gmRatio = r.gmPct / 100;
      histGpFromRows += avgRowHistNs * gmRatio;
      const costPctRatio =
        (r.adsAllocationPct + r.adminFeePct + r.ongkirExtraPct + r.promoExtraPct) / 100;
      histCostFromRows += avgRowHistNs * costPctRatio;
    }

    const targetGmPct = targetSales > 0 ? (targetGp / targetSales) * 100 : 0;
    const targetNetGmPct = targetSales > 0 ? (targetNetProfit / targetSales) * 100 : 0;
    const targetCostPct = targetSales > 0 ? (targetCost / targetSales) * 100 : 0;

    // Also pull actual Marketplace daily history (M-1) from marketplaceSalesEngine for selected platform
    const matchChannel = (ch: 'shopee' | 'tokopedia' | 'tiktok'): boolean => {
      if (activePlatform === 'shopee') return ch === 'shopee';
      if (activePlatform === 'tokped-tiktok') return ch === 'tokopedia' || ch === 'tiktok';
      return true;
    };

    let dailyHistNsM1 = 0;
    let dailyHistCostM1 = 0;
    for (let i = 0; i < (mpSalesData.dailyRecords?.length ?? 0); i++) {
      const rec = mpSalesData.dailyRecords[i];
      if (!matchChannel(rec.channel)) continue;
      if (!rec.dateISO || !rec.dateISO.startsWith(mLabels.m1PeriodKey)) continue;
      dailyHistNsM1 += rec.netSales || 0;
      dailyHistCostM1 += totalMarketplaceCost(
        resolveMarketplaceRecordCosts(rec, mpSalesData.feeRateConfig)
      );
    }

    const rowHistAvgNs = nsM1 > 0 && nsM2 > 0 ? Math.round((nsM1 + nsM2) / 2) : Math.round(nsM1 || nsM2);
    const histNs = rowHistAvgNs > 0 ? rowHistAvgNs : Math.round(dailyHistNsM1);
    const histGmRatio =
      rowHistAvgNs > 0
        ? histGpFromRows / rowHistAvgNs
        : targetGmPct > 0
          ? targetGmPct / 100
          : 0.3;
    const histGp = rowHistAvgNs > 0 ? Math.round(histGpFromRows) : Math.round(histNs * histGmRatio);
    const histGmPct = histNs > 0 ? (histGp / histNs) * 100 : 0;
    const histCost =
      dailyHistCostM1 > 0 && rowHistAvgNs === 0
        ? Math.round(dailyHistCostM1)
        : rowHistAvgNs > 0
          ? Math.round(
              dailyHistNsM1 > 0 && dailyHistCostM1 > 0
                ? rowHistAvgNs * (dailyHistCostM1 / dailyHistNsM1)
                : histCostFromRows
            )
          : 0;
    const histCostPct = histNs > 0 ? (histCost / histNs) * 100 : 0;
    const histBasisLabel =
      nsM1 > 0 && nsM2 > 0
        ? `Avg ${mLabels.m2Short}–${mLabels.m1Short}`
        : nsM1 > 0
          ? mLabels.m1Short
          : nsM2 > 0
            ? mLabels.m2Short
            : `Report MP ${mLabels.m1Short}`;

    return {
      targetSales,
      targetGp,
      targetGmPct,
      targetNetGmPct,
      targetCost,
      targetCostPct,
      targetNetProfit,
      targetAds,
      targetQty,
      targetVisitor,
      productDilihat,
      qtyM2,
      qtyM1,
      nsM2,
      nsM1,
      stokOnline,
      histNs,
      histGp,
      histGmPct,
      histCost,
      histCostPct,
      histBasisLabel,
    };
  }, [filteredRows, mpSalesData, activePlatform, mLabels]);

  const hasActiveFilter =
    searchTerm.trim().length > 0 ||
    selectedRoles.length > 0 ||
    selectedTags.length > 0 ||
    selectedKet.length > 0 ||
    selectedSkus.length > 0;

  const resetFilters = () => {
    setSearchTerm('');
    setSelectedRoles([]);
    setSelectedTags([]);
    setSelectedKet([]);
    setSelectedSkus([]);
  };

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) {
      if (sortDir === 'desc') setSortDir('asc');
      else setSortKey(null);
    } else {
      setSortKey(key);
      setSortDir('desc');
    }
  };

  const renderSortIcon = (key: SortKey) => {
    if (sortKey !== key) return <ArrowUpDown className="w-2.5 h-2.5 opacity-45" />;
    return sortDir === 'asc' ? (
      <ArrowUp className="w-2.5 h-2.5 text-[#5E5CE6] dark:text-[#F9A602]" />
    ) : (
      <ArrowDown className="w-2.5 h-2.5 text-[#5E5CE6] dark:text-[#F9A602]" />
    );
  };

  // Mutate editable platform rows helper
  const updatePlatformRows = (
    platform: MpEditablePlatform,
    updater: (rows: MpTargetItemRow[]) => MpTargetItemRow[]
  ) => {
    setStoreMap((prev) => {
      const existing = prev[periodKey] ?? createEmptyMpPeriodData(periodKey);
      const list = platform === 'shopee' ? existing.shopee ?? [] : existing.tokpedTiktok ?? [];
      const nextList = updater(list);
      return {
        ...prev,
        [periodKey]: {
          ...existing,
          shopee: platform === 'shopee' ? nextList : existing.shopee ?? [],
          tokpedTiktok: platform === 'tokped-tiktok' ? nextList : existing.tokpedTiktok ?? [],
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
  };

  const handleFieldEdit = (
    rowId: string,
    field: keyof MpTargetItemRow,
    rawVal: string,
    isText = false
  ) => {
    if (!canEdit || activePlatform === 'all-mp') return;
    updatePlatformRows(activePlatform, (rows) =>
      rows.map((r) => {
        if (r.id !== rowId) return r;
        if (isText) {
          return { ...r, [field]: rawVal.toUpperCase() };
        }
        const cleaned = rawVal.trim().replace(',', '.');
        const num = cleaned === '' ? 0 : Number(cleaned);
        if (!Number.isFinite(num) || num < 0) return r;
        return { ...r, [field]: num };
      })
    );
  };

  const handleDeleteRow = (rowId: string) => {
    if (!canDeleteData || activePlatform === 'all-mp') return;
    updatePlatformRows(activePlatform, (rows) => rows.filter((r) => r.id !== rowId));
  };

  const handleDeleteTableData = async () => {
    if (!canDeleteData || computedRows.length === 0) return;
    const isFilteredSubset = hasActiveFilter && filteredRows.length > 0 && filteredRows.length < computedRows.length;
    const targetCount = isFilteredSubset ? filteredRows.length : computedRows.length;
    const confirmMsg = isFilteredSubset
      ? `Hapus ${targetCount.toLocaleString('id-ID')} SKU yang sedang tampil (terfilter) pada ${platformLabel} periode ${mLabels.curFull}?`
      : `Hapus seluruh ${targetCount.toLocaleString('id-ID')} SKU pada tabel Detail Alokasi Item (${platformLabel} · ${mLabels.curFull})?`;

    if (!window.confirm(confirmMsg)) return;

    const removeSkuKeys = new Set(
      filteredRows.map((r) => normalizeItemCodeLoose(r.sku) || r.sku.trim().toLowerCase())
    );
    const filterList = (list: MpTargetItemRow[]) =>
      isFilteredSubset
        ? list.filter((r) => !removeSkuKeys.has(normalizeItemCodeLoose(r.sku) || r.sku.trim().toLowerCase()))
        : [];

    const existing = storeMap[periodKey] ?? createEmptyMpPeriodData(periodKey);
    const nextPeriod: MpTargetPeriodData = {
      ...existing,
      shopee:
        activePlatform === 'shopee' || activePlatform === 'all-mp'
          ? filterList(existing.shopee ?? [])
          : existing.shopee ?? [],
      tokpedTiktok:
        activePlatform === 'tokped-tiktok' || activePlatform === 'all-mp'
          ? filterList(existing.tokpedTiktok ?? [])
          : existing.tokpedTiktok ?? [],
      updatedAtISO: new Date().toISOString(),
    };

    const nextMap: MpTargetStoreMap = {
      ...storeMap,
      [periodKey]: nextPeriod,
    };

    setIsSaving(true);
    try {
      await saveMpTargetStore(nextMap);
      setStoreMap(nextMap);
      setIsDirty(false);
      pushToast(
        `${targetCount.toLocaleString('id-ID')} SKU pada ${platformLabel} (${mLabels.curFull}) berhasil dihapus.`,
        'info'
      );
    } catch {
      pushToast('Gagal menghapus data tabel Detail Alokasi Item.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  // Add SKU from Master Product
  const productSearchResults = useMemo(() => {
    const q = addSearch.trim().toLowerCase();
    const existingKeys = new Set(
      (activePlatform === 'shopee'
        ? currentPeriodData.shopee
        : activePlatform === 'tokped-tiktok'
          ? currentPeriodData.tokpedTiktok
          : []
      ).map((r) => normalizeItemCodeLoose(r.sku))
    );
    return products
      .filter((p) => {
        const code = (p.itemCode || p.sku || '').trim();
        if (!code || existingKeys.has(normalizeItemCodeLoose(code))) return false;
        if (!q) return true;
        return code.toLowerCase().includes(q) || (p.name || '').toLowerCase().includes(q);
      })
      .slice(0, 60);
  }, [products, addSearch, activePlatform, currentPeriodData]);

  const handleAddProductSku = (p: (typeof products)[number]) => {
    const targetPlat: MpEditablePlatform =
      activePlatform === 'all-mp' ? 'shopee' : activePlatform;
    const defaults = getDefaultFeesForPlatform(targetPlat);
    const code = (p.itemCode || p.sku || '').trim();
    const loose = normalizeItemCodeLoose(code);
    const tagHit = masterTagIndex.lookup(code, code, p.name);
    const tag = normalizeTagCode(tagHit?.tag || p.tag) || '-';
    const role = tagHit?.roleGroup || resolveRoleCategoryGroup(tag) || 'TRAFFIC';

    // Lookup M-2 and M-1 SKU sales history from marketplaceSalesEngine
    const matchCh = (ch: 'shopee' | 'tokopedia' | 'tiktok') =>
      targetPlat === 'shopee' ? ch === 'shopee' : ch === 'tokopedia' || ch === 'tiktok';
    let qtyM2 = 0;
    let nsM2 = 0;
    let qtyM1 = 0;
    let nsM1 = 0;
    for (const sr of mpSalesData.skuRecords ?? []) {
      if (!matchCh(sr.channel)) continue;
      if (normalizeItemCodeLoose(sr.skuCode) !== loose) continue;
      if (sr.periodKey === mLabels.m2PeriodKey) {
        qtyM2 += sr.qtySold || 0;
        nsM2 += sr.netSales || 0;
      } else if (sr.periodKey === mLabels.m1PeriodKey) {
        qtyM1 += sr.qtySold || 0;
        nsM1 += sr.netSales || 0;
      }
    }

    const uubStock = uubStockByKey.get(loose) ?? 0;
    const price = Math.round(getLatestDailyVal(p.dailySellPriceByDate, periodKey, p.sellPrice || 0));
    const hpp =
      masterHppByKey.get(loose) ??
      Math.round(getLatestDailyVal(p.dailyCostByDate, periodKey, p.costPrice || 0));
    const estTargetQty = qtyM1 > 0 ? Math.round(qtyM1 * 1.1) : qtyM2 > 0 ? Math.round(qtyM2) : 10;

    const newRow: MpTargetItemRow = {
      id: `${targetPlat}::${loose || code}`,
      productRole: role,
      sku: code,
      productName: p.name || code,
      tag,
      avgKompetitor: 0,
      price,
      hargaCoret: 0,
      diskon: 0,
      hpp,
      qtyM2: Math.round(qtyM2),
      qtyM1: Math.round(qtyM1),
      targetQty: estTargetQty,
      nsM2: Math.round(nsM2),
      nsM1: Math.round(nsM1),
      adsAllocationPct: defaults.adsAllocationPct,
      targetCvrPct: defaults.targetCvrPct,
      biayaPerPesanan: defaults.biayaPerPesanan,
      adminFeePct: defaults.adminFeePct,
      ongkirExtraPct: defaults.ongkirExtraPct,
      promoExtraPct: defaults.promoExtraPct,
      stokOnline: uubStock,
    };

    updatePlatformRows(targetPlat, (rows) => [newRow, ...rows]);
    if (activePlatform === 'all-mp') {
      setActivePlatform(targetPlat);
    }
    setIsEditMode(true);
    setAddPickerOpen(false);
  };

  // Import Excel/CSV directly into active platform (Shopee or Tokped & TikTok)
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    const targetPlat: MpEditablePlatform =
      activePlatform === 'all-mp' ? 'shopee' : activePlatform;

    setIsImporting(true);
    try {
      const imported = (await parseMpTargetImportFile(file, targetPlat)).map(hydrateRowWithMaster);
      if (imported.length === 0) {
        pushToast('Tidak ada baris valid ditemukan di file Excel.', 'warning');
        return;
      }
      updatePlatformRows(targetPlat, () => imported);
      if (activePlatform === 'all-mp') setActivePlatform(targetPlat);
      pushToast(
        `Berhasil import ${imported.length.toLocaleString('id-ID')} SKU ke ${targetPlat === 'shopee' ? 'Shopee' : 'Tokped & TikTok'} (${mLabels.curFull}). Klik Simpan Target untuk menyimpan permanen.`,
        'success'
      );
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal import file Excel.', 'warning');
    } finally {
      setIsImporting(false);
    }
  };

  // Save Target
  const handleSaveTarget = async () => {
    if (!canEdit) return;
    setIsSaving(true);
    try {
      const res = await saveMpTargetStore(storeMap);
      setIsDirty(false);
      pushToast(
        res.syncedToDb
          ? `Simulasi Target Marketplace (${mLabels.curFull}) berhasil disimpan ke database & tersinkron ke semua perangkat.`
          : `Simulasi Target Marketplace (${mLabels.curFull}) tersimpan lokal (belum tersinkron ke server${res.error ? `: ${res.error}` : ''}).`,
        res.syncedToDb ? 'success' : 'warning'
      );
    } catch {
      pushToast('Gagal menyimpan Simulasi Target Marketplace.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  // Posting Target -> Saves & writes monthly Marketplace target into Master Target Marketplace
  const handlePostTarget = async () => {
    if (!canEdit) return;
    const allRows = combineMpPlatformRows(
      (currentPeriodData.shopee ?? []).map(hydrateRowWithMaster),
      (currentPeriodData.tokpedTiktok ?? []).map(hydrateRowWithMaster)
    );
    if (allRows.length === 0) {
      pushToast('Belum ada data SKU untuk diposting.', 'warning');
      return;
    }

    setIsPosting(true);
    try {
      // Update posted metadata in MP target store
      const postedAtISO = new Date().toISOString();
      const postedBy = currentUser?.fullName || currentUser?.username || 'Admin';
      const nextMap: MpTargetStoreMap = {
        ...storeMap,
        [periodKey]: {
          ...currentPeriodData,
          postedAtISO,
          postedBy,
          updatedAtISO: postedAtISO,
        },
      };
      const saveRes = await saveMpTargetStore(nextMap);
      setStoreMap(nextMap);
      setIsDirty(false);

      // Sync monthly Marketplace per-platform totals into Master Target (channel = 'marketplace')
      // Shopee -> 'mp-shopee', Tokped/TikTok -> 'mp-tiktok-tokped'; All Platform is auto-summed from both.
      await hydrateMasterTargetFromApi('marketplace').catch(() => undefined);
      const monthCode = String(selectedMonth).padStart(2, '0') as MonthCode;
      const yearKey = String(selectedYear);
      const mtStore = readMasterTargetStore('marketplace');
      const yearData = mtStore.years[yearKey] ?? createEmptyYearData();
      const daysInMonth = new Date(selectedYear, selectedMonth, 0).getDate();

      const shopeeComputed = (currentPeriodData.shopee ?? []).map((r) =>
        computeMpTargetRow(hydrateRowWithMaster(r))
      );
      const tokpedComputed = (currentPeriodData.tokpedTiktok ?? []).map((r) =>
        computeMpTargetRow(hydrateRowWithMaster(r))
      );
      const sumPlatformCell = (rows: typeof shopeeComputed) => ({
        storeCount: 1,
        hk: daysInMonth,
        struk: rows.reduce((s, r) => s + r.targetQty, 0),
        ns: Math.round(rows.reduce((s, r) => s + r.targetSales, 0) / 1.11),
        gp: Math.round(rows.reduce((s, r) => s + r.targetGrossProfit, 0)),
      });

      const nextSameExtra = { ...(yearData.sameStoreExtra ?? {}) };
      delete nextSameExtra[monthCode];

      const updatedYearData = {
        ...yearData,
        branches: {
          ...(yearData.branches ?? {}),
          'mp-shopee': {
            ...(yearData.branches?.['mp-shopee'] ?? {}),
            [monthCode]: sumPlatformCell(shopeeComputed),
          },
          'mp-tiktok-tokped': {
            ...(yearData.branches?.['mp-tiktok-tokped'] ?? {}),
            [monthCode]: sumPlatformCell(tokpedComputed),
          },
        },
        sameStoreExtra: nextSameExtra,
      };
      const mtRes = await writeMasterTargetStore(
        {
          version: 1,
          years: {
            ...mtStore.years,
            [yearKey]: updatedYearData,
          },
        },
        'marketplace'
      );

      pushToast(
        saveRes.syncedToDb && mtRes.syncedToDb
          ? `Target Marketplace ${mLabels.curFull} (${allRows.length.toLocaleString('id-ID')} SKU) berhasil diposting ke Master Target & tersinkron ke database.`
          : `Target Marketplace ${mLabels.curFull} (${allRows.length.toLocaleString('id-ID')} SKU) diposting lokal (sebagian belum tersinkron ke server).`,
        saveRes.syncedToDb && mtRes.syncedToDb ? 'success' : 'warning'
      );
    } catch {
      pushToast('Gagal memposting Target Marketplace.', 'warning');
    } finally {
      setIsPosting(false);
    }
  };

  const platformLabel =
    activePlatform === 'shopee'
      ? 'Shopee'
      : activePlatform === 'tokped-tiktok'
        ? 'Tokped & TikTok'
        : 'All MP';

  const canInlineEdit = canEdit && isEditMode && activePlatform !== 'all-mp';
  const canDirectEditTargetQty = canEdit && activePlatform !== 'all-mp';

  return (
    <div className="space-y-3.5">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleFileImport}
        className="hidden"
      />

      {/* 1. UNIFIED SINGLE-ROW HEADER: Platform Selector (Left) + Period (Month-Year) & Actions (Far Right) */}
      <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 px-3 py-2 shadow-2xs">
        <div className="flex items-center justify-between gap-2 overflow-x-auto no-scrollbar">
          {/* Left: Platform Selector (Shopee, Tokped & TikTok, All MP) */}
          <div className="flex items-center gap-2 shrink-0">
            <div className="inline-flex items-center p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800/90 border border-[#E8E2CC] dark:border-slate-700">
              {(
                [
                  { id: 'shopee', label: 'Shopee' },
                  { id: 'tokped-tiktok', label: 'Tokped & TikTok' },
                  { id: 'all-mp', label: 'All MP' },
                ] as Array<{ id: MpPlatformTab; label: string }>
              ).map((tab) => {
                const isActive = activePlatform === tab.id;
                const cnt =
                  tab.id === 'shopee'
                    ? currentPeriodData.shopee?.length ?? 0
                    : tab.id === 'tokped-tiktok'
                      ? currentPeriodData.tokpedTiktok?.length ?? 0
                      : combineMpPlatformRows(
                          currentPeriodData.shopee ?? [],
                          currentPeriodData.tokpedTiktok ?? []
                        ).length;
                return (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setActivePlatform(tab.id)}
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-[11px] font-bold transition-all whitespace-nowrap cursor-pointer ${
                      isActive
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                        : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                    }`}
                  >
                    <span>{tab.label}</span>
                    {cnt > 0 && (
                      <span
                        className={`px-1.5 py-0.2 rounded-full text-[9px] font-mono-num ${
                          isActive
                            ? 'bg-white/60 text-[#3B2314] dark:bg-slate-950/20 dark:text-slate-950'
                            : 'bg-slate-200/80 dark:bg-slate-700 text-slate-600 dark:text-slate-300'
                        }`}
                      >
                        {cnt}
                      </span>
                    )}
                  </button>
                );
              })}
            </div>

            {currentPeriodData.postedAtISO && (
              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-50 border border-emerald-200 text-emerald-700 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-300 whitespace-nowrap">
                <CheckCircle2 className="w-3 h-3" />
                POSTED
              </span>
            )}
          </div>

          {/* Far Right (Single Row): Month-Year Picker + Edit/Revisi + Tersimpan + Simpan + Posting */}
          <div className="flex items-center gap-1.5 shrink-0">
            {/* Month & Year Picker ONLY (No Day-by-Day Date Picker) */}
            <button
              ref={periodTriggerRef}
              type="button"
              onClick={() => {
                if (periodTriggerRef.current) {
                  const rect = periodTriggerRef.current.getBoundingClientRect();
                  setPeriodPos({
                    top: rect.bottom + 6,
                    left: Math.max(12, Math.min(rect.right - 240, window.innerWidth - 252)),
                  });
                }
                setPickerYear(selectedYear);
                setPeriodPopoverOpen((v) => !v);
              }}
              className="inline-flex items-center gap-1.5 h-8 px-2.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap cursor-pointer"
            >
              <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>{mLabels.curFull}</span>
              <ChevronDown className="w-3 h-3 opacity-60" />
            </button>

            {periodPopoverOpen &&
              typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={periodPickerRef}
                  style={{ position: 'fixed', top: periodPos.top, left: periodPos.left, zIndex: 9999 }}
                  className="w-60 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-3"
                >
                  <div className="flex items-center justify-between mb-2">
                    <button
                      type="button"
                      onClick={() => setPickerYear((y) => y - 1)}
                      className="p-1 rounded-lg hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300 cursor-pointer"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <span className="text-xs font-bold font-mono-num text-[#3B2314] dark:text-white">
                      {pickerYear}
                    </span>
                    <button
                      type="button"
                      onClick={() => setPickerYear((y) => y + 1)}
                      className="p-1 rounded-lg hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300 cursor-pointer"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>
                  <div className="grid grid-cols-3 gap-1.5">
                    {MONTHS_SHORT_ID_MP.map((mLabel, idx) => {
                      const mNum = idx + 1;
                      const pk = `${pickerYear}-${String(mNum).padStart(2, '0')}`;
                      const isSel = pickerYear === selectedYear && mNum === selectedMonth;
                      const hasSaved = savedPeriodEntries.some((sp) => sp.periodKey === pk);
                      return (
                        <button
                          key={mLabel}
                          type="button"
                          onClick={() => {
                            setSelectedYear(pickerYear);
                            setSelectedMonth(mNum);
                            setPeriodPopoverOpen(false);
                          }}
                          className={`relative py-1.5 rounded-xl text-[11px] font-semibold transition-colors cursor-pointer ${
                            isSel
                              ? 'bg-[#5E5CE6] dark:bg-[#F9A602] text-white dark:text-slate-950'
                              : 'bg-[#FAF5E4]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE7CC] dark:hover:bg-slate-700'
                          }`}
                        >
                          {mLabel}
                          {hasSaved && (
                            <span
                              className={`absolute top-1 right-1 w-1.5 h-1.5 rounded-full ${
                                isSel ? 'bg-white dark:bg-slate-950' : 'bg-emerald-500'
                              }`}
                            />
                          )}
                        </button>
                      );
                    })}
                  </div>
                </div>,
                document.body
              )}

            {/* Edit / Revisi Target */}
            <button
              type="button"
              onClick={() => setIsEditMode((v) => !v)}
              className={`inline-flex items-center gap-1 h-8 px-2.5 rounded-xl border text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
                isEditMode
                  ? 'bg-amber-100 border-amber-400 text-amber-900 dark:bg-amber-950/70 dark:border-amber-600 dark:text-amber-300'
                  : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE7CC] dark:hover:bg-slate-700'
              }`}
            >
              <Edit3 className="w-3 h-3" />
              <span>Edit / Revisi</span>
            </button>

            {/* Panggil Target Tersimpan Popover (Portal, No Native <select>) */}
            <button
              ref={savedTriggerRef}
              type="button"
              onClick={() => {
                if (savedTriggerRef.current) {
                  const rect = savedTriggerRef.current.getBoundingClientRect();
                  setSavedPos({
                    top: rect.bottom + 6,
                    left: Math.max(12, Math.min(rect.right - 240, window.innerWidth - 252)),
                  });
                }
                setSavedPopoverOpen((v) => !v);
              }}
              className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE7CC] dark:hover:bg-slate-700 whitespace-nowrap cursor-pointer"
            >
              <FolderOpen className="w-3 h-3" />
              <span>Tersimpan ({savedPeriodEntries.length})</span>
              <ChevronDown className="w-3 h-3 opacity-60" />
            </button>

            {savedPopoverOpen &&
              typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={savedPopoverRef}
                  style={{ position: 'fixed', top: savedPos.top, left: savedPos.left, zIndex: 9999 }}
                  className="w-60 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-2"
                >
                  {savedPeriodEntries.length === 0 ? (
                    <div className="px-3 py-4 text-center text-[11px] text-slate-400">
                      Belum ada target tersimpan.
                    </div>
                  ) : (
                    <div className="max-h-60 overflow-y-auto space-y-1">
                      {savedPeriodEntries.map((sp) => (
                        <button
                          key={sp.periodKey}
                          type="button"
                          onClick={() => {
                            const [y, m] = sp.periodKey.split('-').map(Number);
                            setSelectedYear(y);
                            setSelectedMonth(m);
                            setSavedPopoverOpen(false);
                          }}
                          className={`w-full flex items-center justify-between px-2.5 py-1.5 rounded-xl text-[11px] font-semibold transition-colors cursor-pointer ${
                            sp.periodKey === periodKey
                              ? 'bg-indigo-50 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300'
                              : 'hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[#3B2314] dark:text-slate-200'
                          }`}
                        >
                          <span>{sp.label}</span>
                          <span className="text-[10px] font-mono-num text-slate-500">
                            {sp.skuCount} SKU{sp.posted ? ' · ✓' : ''}
                          </span>
                        </button>
                      ))}
                    </div>
                  )}
                </div>,
                document.body
              )}

            {/* Simpan Target */}
            <button
              type="button"
              onClick={() => void handleSaveTarget()}
              disabled={isSaving || !canEdit}
              className="inline-flex items-center gap-1 h-8 px-3 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold whitespace-nowrap transition-colors disabled:opacity-60 cursor-pointer"
            >
              {isSaving ? (
                <Loader2 className="w-3 h-3 animate-spin" />
              ) : (
                <Save className="w-3 h-3" />
              )}
              <span>Simpan{isDirty ? ' *' : ''}</span>
            </button>

            {/* Posting Target */}
            <button
              type="button"
              onClick={() => void handlePostTarget()}
              disabled={isPosting || computedRows.length === 0 || !canEdit}
              className="inline-flex items-center gap-1 h-8 px-3 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-[11px] font-bold whitespace-nowrap shadow-2xs transition-colors cursor-pointer"
            >
              {isPosting ? (
                <Loader2 className="w-3 h-3 animate-spin" />
              ) : (
                <Send className="w-3 h-3" />
              )}
              <span>{currentPeriodData.postedAtISO ? 'Posting Ulang' : 'Posting Target'}</span>
            </button>
          </div>
        </div>
      </div>

      {/* 2. RESUME KPI CARDS (PALING ATAS): 4 TARGET (NS, GP, GM%, BIAYA) + 4 HISTORY (NS, GP, GM%, BIAYA) */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-3">
        {/* Target Resume (4 Cards) */}
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
          {[
            {
              label: `Target NS (${mLabels.curShort})`,
              val: formatIDR(resumeKpi.targetSales),
              sub: `${fmtNumAlways(resumeKpi.targetQty)} pcs`,
              accent: 'text-[#5C4E0E] dark:text-white',
            },
            {
              label: 'Target GP',
              val: formatIDR(resumeKpi.targetGp),
              sub: `Net: ${formatIDR(resumeKpi.targetNetProfit)}`,
              accent: 'text-[#5C4E0E] dark:text-white',
            },
            {
              label: 'Target GM%',
              val: formatPercent(resumeKpi.targetGmPct, false, 2),
              sub: `Net GM: ${formatPercent(resumeKpi.targetNetGmPct, false, 2)}`,
              accent: 'text-emerald-700 dark:text-emerald-300',
            },
            {
              label: 'Target Biaya',
              val: formatIDR(resumeKpi.targetCost),
              sub: `${formatPercent(resumeKpi.targetCostPct, false, 2)} dari NS`,
              accent: 'text-rose-700 dark:text-rose-300',
            },
          ].map((k) => (
            <div
              key={k.label}
              className="bg-[#FAF5E4]/85 dark:bg-slate-900 rounded-xl border border-[#DDD5B8] dark:border-indigo-900/50 p-3 shadow-2xs"
            >
              <div className="text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300 truncate">
                {k.label}
              </div>
              <div className={`mt-1 text-sm sm:text-base font-bold font-mono-num truncate ${k.accent}`}>
                {k.val}
              </div>
              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                {k.sub}
              </div>
            </div>
          ))}
        </div>

        {/* History Resume (4 Cards) */}
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
          {[
            {
              label: 'History NS',
              val: formatIDR(resumeKpi.histNs),
              sub: resumeKpi.histBasisLabel,
              accent: 'text-[#5C4E0E] dark:text-white',
            },
            {
              label: 'History GP',
              val: formatIDR(resumeKpi.histGp),
              sub: resumeKpi.histBasisLabel,
              accent: 'text-[#5C4E0E] dark:text-white',
            },
            {
              label: 'History GM%',
              val: formatPercent(resumeKpi.histGmPct, false, 2),
              sub: `${resumeKpi.histBasisLabel} · Margin`,
              accent: 'text-sky-700 dark:text-sky-300',
            },
            {
              label: 'History Biaya',
              val: formatIDR(resumeKpi.histCost),
              sub: `${formatPercent(resumeKpi.histCostPct, false, 2)} dari NS`,
              accent: 'text-amber-700 dark:text-amber-300',
            },
          ].map((k) => (
            <div
              key={k.label}
              className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-3 shadow-2xs"
            >
              <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400 truncate">
                {k.label}
              </div>
              <div className={`mt-1 text-sm sm:text-base font-bold font-mono-num truncate ${k.accent}`}>
                {k.val}
              </div>
              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                {k.sub}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* 3. TABEL DETAIL ALOKASI ITEM (37 KOLOM FORMAT EXCEL MARKETPLACE) */}
      <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 shadow-sm overflow-hidden">
        {/* Clean Minimalist Table Header Bar (Icon + Title + Badges + Table Tools) */}
        <div className="px-4 py-2.5 bg-[#FAF5E4]/60 dark:bg-slate-900/90 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <ShoppingBag className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
            <h2 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
              Detail Alokasi Item
            </h2>
            <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold bg-indigo-100/80 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300">
              {filteredRows.length.toLocaleString('id-ID')} SKU
            </span>
            <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-white dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-amber-300">
              {platformLabel}
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Cari Item Code / Item Name..."
                className="h-8 w-48 sm:w-56 pl-8 pr-7 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-xs text-slate-700 dark:text-slate-200 placeholder:text-slate-400 focus:outline-none focus:border-[#5E5CE6]"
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

            {canEdit && (
              <button
                ref={addTriggerRef}
                type="button"
                onClick={openAddSkuPicker}
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-[11px] font-semibold shadow-2xs transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah SKU</span>
              </button>
            )}

            {canImport && (
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                disabled={isImporting}
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
              >
                {isImporting ? (
                  <Loader2 className="w-3 h-3 animate-spin" />
                ) : (
                  <Upload className="w-3 h-3 text-[#5E5CE6]" />
                )}
                <span>Import</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => downloadMpTargetTemplateXlsx(periodKey)}
              className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
            >
              <FileSpreadsheet className="w-3 h-3 text-emerald-600 dark:text-emerald-400" />
              <span>Template</span>
            </button>

            {canExport && (
              <button
                type="button"
                onClick={() => exportMpTargetXlsx(filteredRows, periodKey, platformLabel)}
                disabled={filteredRows.length === 0}
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 disabled:opacity-50 transition-colors cursor-pointer"
              >
                <Download className="w-3 h-3 text-sky-600 dark:text-sky-400" />
                <span>Export</span>
              </button>
            )}

            {canDeleteData && (
              <button
                type="button"
                onClick={() => void handleDeleteTableData()}
                disabled={isSaving || computedRows.length === 0}
                title={`Hapus data tabel (${platformLabel} · ${mLabels.curFull})`}
                aria-label="Hapus data tabel"
                className="inline-flex items-center justify-center h-8 w-8 rounded-xl border border-rose-200 dark:border-rose-900/60 bg-rose-50/80 dark:bg-rose-950/30 hover:bg-rose-100 dark:hover:bg-rose-950/60 text-rose-600 dark:text-rose-400 disabled:opacity-40 disabled:cursor-not-allowed transition-colors cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* AGENTS.md Standardized Excel Filter Bar */}
        <div className="px-4 py-2 bg-slate-50/70 dark:bg-slate-900/50 border-b border-[#E8E2CC]/80 dark:border-slate-800 flex flex-wrap items-center gap-2">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400">
            <Filter className="w-3 h-3 text-[#5E5CE6]" />
            Filter:
          </span>

          <ExcelColumnFilter
            label="Product Role"
            shortLabel="Role"
            options={roleOptions}
            selectedValues={selectedRoles}
            onApply={(vals, isAll) => setSelectedRoles(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Tag"
            shortLabel="Tag"
            options={tagOptions}
            selectedValues={selectedTags}
            onApply={(vals, isAll) => setSelectedTags(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Keterangan"
            shortLabel="Ket"
            options={ketOptions}
            selectedValues={selectedKet}
            onApply={(vals, isAll) => setSelectedKet(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Item"
            shortLabel="Item"
            options={skuOptions}
            selectedValues={selectedSkus}
            widthClass="w-80"
            onApply={(vals, isAll) => setSelectedSkus(isAll ? [] : vals)}
          />

          {hasActiveFilter && (
            <button
              type="button"
              onClick={resetFilters}
              className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#5E5CE6] hover:text-indigo-700 dark:text-indigo-400 px-1.5 py-1 cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Reset Filter</span>
            </button>
          )}
        </div>

        {/* 37-Column Data Table */}
        {isLoading ? (
          <div className="py-16 flex items-center justify-center gap-2 text-xs text-slate-500">
            <Loader2 className="w-4 h-4 animate-spin text-[#5E5CE6]" />
            <span>Memuat Simulasi Target Marketplace...</span>
          </div>
        ) : (
          <div className="overflow-x-auto max-h-[62vh] overflow-y-auto">
            <table className="w-full text-[11px] border-collapse">
              <thead className="sticky top-0 z-20">
                <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                  <th className="px-2.5 py-2 text-left min-w-[88px]">Product Role</th>
                  <th className="sticky left-0 z-30 bg-[#FAF5E4] dark:bg-slate-900 px-2.5 py-2 text-left w-[94px] min-w-[94px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('sku')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Item Code</span>
                      {renderSortIcon('sku')}
                    </button>
                  </th>
                  <th className="sticky left-[94px] z-30 bg-[#FAF5E4] dark:bg-slate-900 px-2.5 py-2 text-left min-w-[200px] max-w-[240px] border-r border-[#E8E2CC] dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() => toggleSort('productName')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Item Name</span>
                      {renderSortIcon('productName')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-center min-w-[46px]">Tag</th>
                  <th className="px-2 py-2 text-right min-w-[92px]">Avg Kompetitor</th>
                  <th className="px-2 py-2 text-right min-w-[86px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('price')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Harga Jual</span>
                      {renderSortIcon('price')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[82px]">Harga Coret</th>
                  <th className="px-2 py-2 text-right min-w-[74px] bg-amber-100/80 dark:bg-amber-950/50 text-amber-900 dark:text-amber-300">
                    Diskon
                  </th>
                  <th className="px-2 py-2 text-right min-w-[84px]">Harga Final</th>
                  <th className="px-2 py-2 text-right min-w-[80px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('hpp')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>HPP</span>
                      {renderSortIcon('hpp')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[66px]">Qty {mLabels.m2Short}</th>
                  <th className="px-2 py-2 text-right min-w-[66px]">Qty {mLabels.m1Short}</th>
                  <th className="px-2 py-2 text-right min-w-[78px] bg-indigo-50/80 dark:bg-indigo-950/50 text-[#5E5CE6] dark:text-indigo-300">
                    <button
                      type="button"
                      onClick={() => toggleSort('targetQty')}
                      className="inline-flex items-center gap-1 cursor-pointer"
                    >
                      <span>Target Qty</span>
                      {renderSortIcon('targetQty')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[96px]">Total Simulasi</th>
                  <th className="px-2 py-2 text-right min-w-[94px]">
                    NS {mLabels.m2Short} {mLabels.m2Year2}
                  </th>
                  <th className="px-2 py-2 text-right min-w-[94px]">
                    NS {mLabels.m1Short} {mLabels.m1Year2}
                  </th>
                  <th className="px-2 py-2 text-right min-w-[104px] bg-indigo-50/80 dark:bg-indigo-950/50 text-[#5E5CE6] dark:text-indigo-300">
                    <button
                      type="button"
                      onClick={() => toggleSort('targetSales')}
                      className="inline-flex items-center gap-1 cursor-pointer"
                    >
                      <span>Target Sales {mLabels.curShort}</span>
                      {renderSortIcon('targetSales')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[66px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('gmPct')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>GM%</span>
                      {renderSortIcon('gmPct')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[96px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('targetGrossProfit')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Target GP</span>
                      {renderSortIcon('targetGrossProfit')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[90px]">Ads Allocation %</th>
                  <th className="px-2 py-2 text-right min-w-[96px]">Target Ads Budget</th>
                  <th className="px-2 py-2 text-right min-w-[84px]">Roas Prospektif</th>
                  <th className="px-2 py-2 text-right min-w-[84px]">Roas Konservatif</th>
                  <th className="px-2 py-2 text-right min-w-[84px]">Roas Kompetitif</th>
                  <th className="px-2 py-2 text-right min-w-[86px] bg-amber-200/80 dark:bg-amber-900/50 text-amber-950 dark:text-amber-200">
                    Rugi Roas (BEP)
                  </th>
                  <th className="px-2 py-2 text-right min-w-[74px]">Target CVR</th>
                  <th className="px-2 py-2 text-right min-w-[80px]">Target Visitor</th>
                  <th className="px-2 py-2 text-right min-w-[86px]">Product di lihat</th>
                  <th className="px-2 py-2 text-right min-w-[94px] bg-rose-100/75 dark:bg-rose-950/50 text-rose-900 dark:text-rose-200">
                    Biaya per pesanan
                  </th>
                  <th className="px-2 py-2 text-right min-w-[74px] bg-rose-100/75 dark:bg-rose-950/50 text-rose-900 dark:text-rose-200">
                    Admin Fee
                  </th>
                  <th className="px-2 py-2 text-right min-w-[78px] bg-rose-100/75 dark:bg-rose-950/50 text-rose-900 dark:text-rose-200">
                    Ongkir Extra
                  </th>
                  <th className="px-2 py-2 text-right min-w-[78px] bg-rose-100/75 dark:bg-rose-950/50 text-rose-900 dark:text-rose-200">
                    Promo Extra
                  </th>
                  <th className="px-2 py-2 text-right min-w-[94px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('totalCost')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Total Cost</span>
                      {renderSortIcon('totalCost')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right min-w-[94px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('netProfit')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Net Profit</span>
                      {renderSortIcon('netProfit')}
                    </button>
                  </th>
                  <th
                    className="px-2 py-2 text-right min-w-[90px] bg-sky-100/80 dark:bg-sky-950/50 text-sky-900 dark:text-sky-200"
                    title="Otomatis dari Master > Stok (UUB)"
                  >
                    Stok UUB
                  </th>
                  <th className="px-2 py-2 text-right min-w-[66px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('netGmPct')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>GM%</span>
                      {renderSortIcon('netGmPct')}
                    </button>
                  </th>
                  <th className="px-2.5 py-2 text-center min-w-[96px]">Keterangan</th>
                  {canInlineEdit && canDeleteData && <th className="px-1.5 py-2 text-center w-8" />}
                </tr>
              </thead>

              <tbody className="divide-y divide-[#E8E2CC]/60 dark:divide-slate-800/80">
                {pageRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={canInlineEdit && canDeleteData ? 38 : 37}
                      className="py-14 text-center text-xs text-slate-500 dark:text-slate-400"
                    >
                      Belum ada data SKU untuk {platformLabel} ({mLabels.curFull}). Klik{' '}
                      <span className="font-semibold text-[#5E5CE6]">Import</span> atau{' '}
                      <span className="font-semibold text-[#5E5CE6]">+ Tambah SKU</span>.
                    </td>
                  </tr>
                ) : (
                  pageRows.map((row) => {
                    const isOk = row.keterangan === 'OK (Untung)';
                    const inputCls =
                      'w-20 h-6 px-1.5 text-right rounded-md border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-900 font-mono-num text-[11px] font-semibold text-[#3B2314] dark:text-white focus:outline-none focus:border-[#5E5CE6]';
                    const pctInputCls =
                      'w-14 h-6 px-1 text-right rounded-md border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-900 font-mono-num text-[11px] font-semibold text-[#3B2314] dark:text-white focus:outline-none focus:border-[#5E5CE6]';

                    return (
                      <tr
                        key={row.id}
                        className="group hover:bg-[#FAF5E4]/50 dark:hover:bg-slate-800/45 transition-colors whitespace-nowrap"
                      >
                        {/* 1. Product Role */}
                        <td className="px-2.5 py-1.5 font-semibold text-slate-700 dark:text-slate-300">
                          {canInlineEdit ? (
                            <input
                              type="text"
                              value={row.productRole}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'productRole', e.target.value, true)
                              }
                              className="w-24 h-6 px-1.5 rounded-md border border-indigo-300 dark:border-indigo-700 bg-white dark:bg-slate-900 text-[11px] font-semibold"
                            />
                          ) : (
                            row.productRole
                          )}
                        </td>

                        {/* 2. SKU (Sticky) */}
                        <td className="sticky left-0 z-10 bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/95 px-2.5 py-1.5 font-mono-num font-semibold text-[#7A6A22] dark:text-[#F9A602]">
                          {row.sku}
                        </td>

                        {/* 3. Item Name (Sticky) */}
                        <td
                          className="sticky left-[94px] z-10 bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/95 px-2.5 py-1.5 max-w-[240px] truncate font-medium text-[#3B2314] dark:text-slate-100 border-r border-[#E8E2CC] dark:border-slate-800"
                          title={row.productName}
                        >
                          {row.productName}
                        </td>

                        {/* 4. TAG */}
                        <td className="px-2 py-1.5 text-center">
                          <span className="inline-flex items-center justify-center min-w-[22px] px-1.5 py-0.5 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-100 dark:bg-slate-800 text-[10px] font-bold text-slate-700 dark:text-slate-200">
                            {row.tag}
                          </span>
                        </td>

                        {/* 5. Avg Kompetitor */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-300">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              value={row.avgKompetitor || ''}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'avgKompetitor', e.target.value)
                              }
                              className={inputCls}
                            />
                          ) : (
                            fmtNum(row.avgKompetitor)
                          )}
                        </td>

                        {/* 6. Price */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-[#3B2314] dark:text-slate-100">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              value={row.price || ''}
                              onChange={(e) => handleFieldEdit(row.id, 'price', e.target.value)}
                              className={inputCls}
                            />
                          ) : (
                            fmtNum(row.price)
                          )}
                        </td>

                        {/* 7. Harga Coret */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-400">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              value={row.hargaCoret || ''}
                              onChange={(e) => handleFieldEdit(row.id, 'hargaCoret', e.target.value)}
                              className={inputCls}
                            />
                          ) : (
                            fmtNum(row.hargaCoret)
                          )}
                        </td>

                        {/* 8. Diskon */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-amber-800 dark:text-amber-300">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              value={row.diskon || ''}
                              onChange={(e) => handleFieldEdit(row.id, 'diskon', e.target.value)}
                              className={inputCls}
                            />
                          ) : (
                            fmtNum(row.diskon)
                          )}
                        </td>

                        {/* 9. Harga Final */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-[#3B2314] dark:text-white">
                          {fmtNum(row.hargaFinal)}
                        </td>

                        {/* 10. HPP (Otomatis dari Master HPP) */}
                        <td
                          className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-300"
                          title="Otomatis dari Master HPP"
                        >
                          {fmtNum(row.hpp)}
                        </td>

                        {/* 11-12. Qty M-2, Qty M-1 */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-400">
                          {fmtNumAlways(row.qtyM2)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-400">
                          {fmtNumAlways(row.qtyM1)}
                        </td>

                        {/* 13. Target Qty (editable manual khusus user dengan akses Edit Data di Master User) */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-bold text-[#5E5CE6] dark:text-indigo-300 bg-indigo-50/20 dark:bg-indigo-950/15">
                          {canDirectEditTargetQty ? (
                            <input
                              type="number"
                              min={0}
                              value={row.targetQty || ''}
                              onChange={(e) => handleFieldEdit(row.id, 'targetQty', e.target.value)}
                              title="Edit manual Target Qty (khusus user dengan akses Edit Data)"
                              className="w-16 h-6 px-1.5 text-right rounded-md border border-[#5E5CE6] bg-white dark:bg-slate-900 font-mono-num text-[11px] font-bold text-[#5E5CE6] dark:text-indigo-200 focus:outline-none"
                            />
                          ) : (
                            fmtNumAlways(row.targetQty)
                          )}
                        </td>

                        {/* 14. Total Simulasi */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-slate-700 dark:text-slate-200">
                          {fmtNum(row.totalSimulasi)}
                        </td>

                        {/* 15-16. NS M-2, NS M-1 */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-500 dark:text-slate-400">
                          {fmtNum(row.nsM2)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-500 dark:text-slate-400">
                          {fmtNum(row.nsM1)}
                        </td>

                        {/* 17. Target Sales */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-bold text-[#5E5CE6] dark:text-indigo-300 bg-indigo-50/20 dark:bg-indigo-950/15">
                          {fmtNum(row.targetSales)}
                        </td>

                        {/* 18. GM% */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-emerald-700 dark:text-emerald-300">
                          {fmtPct(row.gmPct)}
                        </td>

                        {/* 19. Target Gross Profit */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-[#3B2314] dark:text-slate-100">
                          {fmtNum(row.targetGrossProfit)}
                        </td>

                        {/* 20. Ads Allocation % */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-700 dark:text-slate-300">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              step={0.5}
                              value={row.adsAllocationPct}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'adsAllocationPct', e.target.value)
                              }
                              className={pctInputCls}
                            />
                          ) : (
                            fmtPct(row.adsAllocationPct)
                          )}
                        </td>

                        {/* 21. Target Ads Budget */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-700 dark:text-slate-300">
                          {fmtNum(row.targetAdsBudget)}
                        </td>

                        {/* 22-25. ROAS Prospektif, Konservatif, Kompetitif, Rugi Roas (BEP) */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-300">
                          {fmtRoas(row.roasProspektif)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-300">
                          {fmtRoas(row.roasKonservatif)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-300">
                          {fmtRoas(row.roasKompetitif)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num font-bold text-amber-800 dark:text-amber-300 bg-amber-50/40 dark:bg-amber-950/20">
                          {fmtRoas(row.bepRoas)}
                        </td>

                        {/* 26-28. Target CVR, Target Visitor, Product di lihat */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-700 dark:text-slate-300">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              step={0.5}
                              value={row.targetCvrPct}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'targetCvrPct', e.target.value)
                              }
                              className={pctInputCls}
                            />
                          ) : (
                            fmtPct(row.targetCvrPct)
                          )}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-700 dark:text-slate-300">
                          {fmtNum(row.targetVisitor)}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-slate-600 dark:text-slate-400">
                          {fmtNum(row.productDilihat)}
                        </td>

                        {/* 29-32. Biaya per pesanan, Admin Fee, Ongkir Extra, Promo Extra */}
                        <td className="px-2 py-1.5 text-right font-mono-num text-rose-700 dark:text-rose-300 bg-rose-50/20 dark:bg-rose-950/10">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              value={row.biayaPerPesanan}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'biayaPerPesanan', e.target.value)
                              }
                              className="w-16 h-6 px-1 text-right rounded-md border border-rose-300 dark:border-rose-700 bg-white dark:bg-slate-900 font-mono-num text-[11px]"
                            />
                          ) : (
                            fmtNum(row.biayaPerPesanan)
                          )}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-rose-700 dark:text-rose-300 bg-rose-50/20 dark:bg-rose-950/10">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              step={0.25}
                              value={row.adminFeePct}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'adminFeePct', e.target.value)
                              }
                              className={pctInputCls}
                            />
                          ) : (
                            fmtPct(row.adminFeePct)
                          )}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-rose-700 dark:text-rose-300 bg-rose-50/20 dark:bg-rose-950/10">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              step={0.25}
                              value={row.ongkirExtraPct}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'ongkirExtraPct', e.target.value)
                              }
                              className={pctInputCls}
                            />
                          ) : (
                            fmtPct(row.ongkirExtraPct)
                          )}
                        </td>
                        <td className="px-2 py-1.5 text-right font-mono-num text-rose-700 dark:text-rose-300 bg-rose-50/20 dark:bg-rose-950/10">
                          {canInlineEdit ? (
                            <input
                              type="number"
                              min={0}
                              step={0.25}
                              value={row.promoExtraPct}
                              onChange={(e) =>
                                handleFieldEdit(row.id, 'promoExtraPct', e.target.value)
                              }
                              className={pctInputCls}
                            />
                          ) : (
                            fmtPct(row.promoExtraPct)
                          )}
                        </td>

                        {/* 33. Total Cost */}
                        <td className="px-2 py-1.5 text-right font-mono-num font-semibold text-rose-700 dark:text-rose-300">
                          {fmtNum(row.totalCost)}
                        </td>

                        {/* 34. Net Profit */}
                        <td
                          className={`px-2 py-1.5 text-right font-mono-num font-bold ${
                            row.netProfit >= 0
                              ? 'text-emerald-700 dark:text-emerald-300'
                              : 'text-rose-600 dark:text-rose-400'
                          }`}
                        >
                          {fmtNumAlways(row.netProfit)}
                        </td>

                        {/* 35. Stok UUB (Otomatis dari Master > Stok UUB) */}
                        <td
                          className="px-2 py-1.5 text-right font-mono-num font-semibold text-sky-800 dark:text-sky-300 bg-sky-50/25 dark:bg-sky-950/15"
                          title="Otomatis dari Master > Stok UUB"
                        >
                          {fmtNumAlways(row.stokOnline)}
                        </td>

                        {/* 36. GM% (Net Margin %) */}
                        <td
                          className={`px-2 py-1.5 text-right font-mono-num font-bold ${
                            isOk
                              ? 'text-emerald-700 dark:text-emerald-300'
                              : 'text-rose-600 dark:text-rose-400'
                          }`}
                        >
                          {fmtPct(row.netGmPct)}
                        </td>

                        {/* 37. Keterangan */}
                        <td className="px-2.5 py-1.5 text-center">
                          <span
                            className={`inline-flex px-2 py-0.5 rounded-full text-[10px] font-bold border ${
                              isOk
                                ? 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800'
                                : 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800'
                            }`}
                          >
                            {row.keterangan}
                          </span>
                        </td>

                        {canInlineEdit && canDeleteData && (
                          <td className="px-1.5 py-1.5 text-center">
                            <button
                              type="button"
                              onClick={() => handleDeleteRow(row.id)}
                              className="p-1 rounded-md text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 cursor-pointer"
                              title="Hapus baris"
                            >
                              <Trash2 className="w-3 h-3" />
                            </button>
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>

              {/* Sticky Summary Footer */}
              {filteredRows.length > 0 && (
                <tfoot className="sticky bottom-0 z-20 bg-[#FAF5E4] dark:bg-slate-900 border-t-2 border-[#DDD5B8] dark:border-slate-700 font-bold text-[#3B2314] dark:text-white whitespace-nowrap">
                  <tr>
                    <td className="px-2.5 py-2">TOTAL</td>
                    <td className="sticky left-0 z-30 bg-[#FAF5E4] dark:bg-slate-900 px-2.5 py-2 font-mono-num">
                      {filteredRows.length} SKU
                    </td>
                    <td className="sticky left-[94px] z-30 bg-[#FAF5E4] dark:bg-slate-900 px-2.5 py-2 border-r border-[#E8E2CC] dark:border-slate-700">
                      {platformLabel}
                    </td>
                    <td colSpan={7} />
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.qtyM2)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.qtyM1)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-[#5E5CE6] dark:text-indigo-300">
                      {fmtNumAlways(resumeKpi.targetQty)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.targetSales)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.nsM2)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.nsM1)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-[#5E5CE6] dark:text-indigo-300">
                      {fmtNumAlways(resumeKpi.targetSales)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-emerald-700 dark:text-emerald-300">
                      {fmtPct(resumeKpi.targetGmPct)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.targetGp)}
                    </td>
                    <td />
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.targetAds)}
                    </td>
                    <td colSpan={5} />
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.targetVisitor)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num">
                      {fmtNumAlways(resumeKpi.productDilihat)}
                    </td>
                    <td colSpan={4} />
                    <td className="px-2 py-2 text-right font-mono-num text-rose-700 dark:text-rose-300">
                      {fmtNumAlways(resumeKpi.targetCost)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-emerald-700 dark:text-emerald-300">
                      {fmtNumAlways(resumeKpi.targetNetProfit)}
                    </td>
                    <td className="px-2 py-2 text-right font-mono-num text-sky-800 dark:text-sky-300">
                      {fmtNumAlways(resumeKpi.stokOnline)}
                    </td>
                    <td
                      className={`px-2 py-2 text-right font-mono-num ${
                        resumeKpi.targetNetGmPct >= 5
                          ? 'text-emerald-700 dark:text-emerald-300'
                          : 'text-rose-600 dark:text-rose-400'
                      }`}
                    >
                      {fmtPct(resumeKpi.targetNetGmPct)}
                    </td>
                    <td className="px-2.5 py-2 text-center">
                      <span
                        className={`inline-flex px-2 py-0.5 rounded-full text-[10px] font-bold ${
                          resumeKpi.targetNetGmPct >= 5
                            ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300'
                            : 'bg-rose-100 text-rose-800 dark:bg-rose-950 dark:text-rose-300'
                        }`}
                      >
                        {resumeKpi.targetNetGmPct >= 5 ? 'OK (Untung)' : 'NOK (Rugi)'}
                      </span>
                    </td>
                    {canInlineEdit && canDeleteData && <td />}
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        )}

        {/* Pagination */}
        <div className="px-4 py-2 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/30 dark:bg-slate-900/60">
          <TablePagination
            currentPage={safePage}
            totalItems={filteredRows.length}
            pageSize={PAGE_SIZE}
            onPageChange={setPage}
            unitLabel="SKU"
          />
        </div>
      </div>

      {/* Portal Add SKU Picker (z-[9999] so never clipped by tables) */}
      {addPickerOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={addPopoverRef}
            style={{
              position: 'fixed',
              top: addPopoverPos.top,
              left: addPopoverPos.left,
              width: addPopoverPos.width,
              zIndex: 9999,
            }}
            className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="p-2.5 border-b border-[#E8E2CC] dark:border-slate-800">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  autoFocus
                  value={addSearch}
                  onChange={(e) => setAddSearch(e.target.value)}
                  placeholder="Cari Item Code atau Item Name..."
                  className="w-full h-8 pl-8 pr-7 rounded-xl border border-indigo-300 dark:border-indigo-700 bg-slate-50 dark:bg-slate-950 text-xs text-slate-800 dark:text-white focus:outline-none focus:border-[#5E5CE6]"
                />
                {addSearch && (
                  <button
                    type="button"
                    onClick={() => setAddSearch('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            </div>
            <div className="max-h-72 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
              {productSearchResults.length === 0 ? (
                <div className="py-8 text-center text-xs text-slate-400">
                  Tidak ada SKU cocok.
                </div>
              ) : (
                productSearchResults.map((p) => {
                  const code = (p.itemCode || p.sku || '').trim();
                  return (
                    <button
                      key={p.id}
                      type="button"
                      onClick={() => handleAddProductSku(p)}
                      className="w-full px-3 py-2 flex items-center justify-between gap-2 text-left hover:bg-indigo-50/70 dark:hover:bg-slate-800 transition-colors cursor-pointer"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 text-xs">
                          <span className="font-mono-num font-bold text-[#7A6A22] dark:text-[#F9A602]">
                            {code}
                          </span>
                          <span className="font-medium text-slate-800 dark:text-slate-100 truncate">
                            {p.name}
                          </span>
                        </div>
                        <div className="text-[10px] text-slate-400">
                          Harga Jual: {formatIDR(p.sellPrice || 0)} · HPP: {formatIDR(p.costPrice || 0)}
                        </div>
                      </div>
                      <Plus className="w-3.5 h-3.5 text-[#5E5CE6] shrink-0" />
                    </button>
                  );
                })
              )}
            </div>
          </div>,
          document.body
        )}
    </div>
  );
};
