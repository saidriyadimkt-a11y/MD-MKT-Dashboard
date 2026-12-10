import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Calculator,
  Calendar,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Filter,
  Layers,
  Loader2,
  PackageCheck,
  RotateCcw,
  Save,
  Search,
  SlidersHorizontal,
  Sparkles,
  Store,
  Trash2,
  Upload,
  Wallet,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserEditData, canUserImportData } from '../../utils/permissionUtils';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { formatIDR } from '../../utils/formatters';
import { canonicalizeSiteName, isUsahaUtamaBersaudaraAlias } from '../../utils/branchFilter';
import {
  buildMasterTagItemIndex,
  normalizeTagCode,
  readTagProductRules,
  TagProductRule,
} from '../../utils/tagProductRules';
import { ExcelColumnFilter, ExcelFilterOption } from '../common/ExcelColumnFilter';
import { TablePagination } from '../common/TablePagination';
import {
  DEFAULT_SITE_PARAMS,
  MINOR_MPKM_SYNC_EVENT,
  MinorMpkmItemRecord,
  MinorMpkmPeriodData,
  MinorMpkmSiteColumn,
  MinorMpkmSiteDefaults,
  MinorMpkmStoreMap,
  MinorMpkmStoreParam,
  ParsedMaxQtyFileResult,
  PbStatusCode,
  PkmCalculationResult,
  buildEmptyPeriodData,
  calculatePkmRow,
  downloadMinorMpkmTemplateXlsx,
  loadMinorMpkmStore,
  makeCustomSiteId,
  makeShortSiteLabel,
  matchSiteToBranch,
  migrateUsahaUtamaToUub,
  parseMaxQtyDeterminationFile,
  resolveRecordKey,
  saveMinorMpkmStore,
} from '../../utils/minorMpkmEngine';

const MONTHS_ID = [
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
] as const;

const MONTHS_SHORT_ID = [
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
] as const;

const PAGE_SIZE = 50;

type EditableField =
  | 'minor'
  | 'mpkm'
  | 'nPlus'
  | 'leadTime'
  | 'safetyStock'
  | 'mindis'
  | 'saranMinorOverride'
  | 'oosDays';

type SortKey =
  | 'itemCode'
  | 'itemName'
  | 'oh'
  | 'sales'
  | 'asq'
  | 'mpkmExist'
  | 'saranMpkm'
  | 'pkmExist'
  | 'rpMpkm'
  | 'pbQty'
  | 'toDays'
  | 'dsiMpkmDays';

interface ImportQueueItem {
  parsed: ParsedMaxQtyFileResult;
  targetSiteId: string;
  targetSiteName: string;
}

interface StoreComputedRow {
  recordKey: string;
  itemCode: string;
  itemName: string;
  baseUom: string;
  tag: string;
  tagRule: TagProductRule | null;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  oh: number;
  totalSalesQty: number;
  autoOosDays: number;
  effectiveOosDays: number;
  hpp: number;
  sellPrice: number;
  param: MinorMpkmStoreParam;
  effectiveLt: number;
  effectiveSs: number;
  effectiveMindis: number;
  calc: PkmCalculationResult;
  hasManualOrImportedData: boolean;
}

function fmtInputNum(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '';
  if (Number.isInteger(val)) return String(val);
  return val.toFixed(2).replace(/\.?0+$/, '');
}

function fmtDecimal(val: number | null | undefined, digits = 2): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: digits,
  });
}

function fmtInt(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return Math.round(val).toLocaleString('id-ID');
}

function tagBadgeClass(tag: string): string {
  const t = tag.trim().toUpperCase();
  if (t === 'O' || t === '1') {
    return 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800';
  }
  if (t === 'F' || t === '3' || t === 'A') {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (t === 'M' || t === 'B') {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800';
  }
  if (t === 'K') {
    return 'bg-sky-50 text-sky-700 border-sky-200 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800';
  }
  if (t === 'H' || t === 'D' || t === 'N' || t === 'X') {
    return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800';
  }
  return 'bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700';
}

function pbStatusBadgeClass(status: PbStatusCode): string {
  switch (status) {
    case 'PB_ORDER':
      return 'bg-emerald-100 text-emerald-800 border-emerald-200 dark:bg-emerald-950/70 dark:text-emerald-300 dark:border-emerald-800';
    case 'BKL_PO_TOKO':
      return 'bg-sky-100 text-sky-800 border-sky-200 dark:bg-sky-950/70 dark:text-sky-300 dark:border-sky-800';
    case 'NO_PB_BELOW_MINOR':
      return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800';
    case 'NON_PB_TAG':
      return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800';
    default:
      return 'bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-400 dark:border-slate-700';
  }
}

function getLatestDailyPrice(
  dailyMap: Record<string, number> | undefined,
  periodPrefix: string,
  fallback: number
): number {
  if (!dailyMap) return fallback;
  let bestDate = '';
  let bestVal = 0;
  for (const [dt, val] of Object.entries(dailyMap)) {
    if (!(val > 0)) continue;
    if (dt.startsWith(periodPrefix) && dt >= bestDate) {
      bestDate = dt;
      bestVal = val;
    }
  }
  if (bestVal > 0) return bestVal;
  let overallDate = '';
  let overallVal = 0;
  for (const [dt, val] of Object.entries(dailyMap)) {
    if (val > 0 && dt >= overallDate) {
      overallDate = dt;
      overallVal = val;
    }
  }
  return overallVal > 0 ? overallVal : fallback;
}

export const MinorMpkmView: React.FC = () => {
  const {
    products,
    branches,
    transactions,
    dailyStockSnapshots,
    dateBounds,
    currentUser,
    pushToast,
  } = useRetailStore();

  const initialYM = useMemo(() => resolveActiveYearMonth(dateBounds.endISO), [dateBounds.endISO]);
  const [selectedYear, setSelectedYear] = useState<number>(initialYM.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialYM.month);
  const [periodPopoverOpen, setPeriodPopoverOpen] = useState(false);
  const [pickerYear, setPickerYear] = useState<number>(initialYM.year);
  const periodPickerRef = useRef<HTMLDivElement | null>(null);

  const prevGlobalEndRef = useRef(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
      setPickerYear(next.year);
    }
  }, [dateBounds.endISO]);

  useEffect(() => {
    if (!periodPopoverOpen) return;
    const onDown = (e: MouseEvent) => {
      if (periodPickerRef.current && !periodPickerRef.current.contains(e.target as Node)) {
        setPeriodPopoverOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [periodPopoverOpen]);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const periodLabel = `${MONTHS_ID[selectedMonth - 1]} ${selectedYear}`;
  const daysInSelectedMonth = useMemo(
    () => new Date(selectedYear, selectedMonth, 0).getDate(),
    [selectedYear, selectedMonth]
  );

  // Persistent store map
  const [storeMap, setStoreMap] = useState<MinorMpkmStoreMap>({});
  const [isLoading, setIsLoading] = useState(true);
  const [isDirty, setIsDirty] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  // Active Single Store Selection (Pilihan Toko)
  const [activeSiteId, setActiveSiteId] = useState<string>('');

  // Formula & Default Parameter Panel toggle
  const [paramsPanelOpen, setParamsPanelOpen] = useState(false);

  // Import state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [importQueue, setImportQueue] = useState<ImportQueueItem[] | null>(null);
  const [importPeriodYear, setImportPeriodYear] = useState<number>(selectedYear);
  const [importPeriodMonth, setImportPeriodMonth] = useState<number>(selectedMonth);
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');

  // Filters (AGENTS.md ExcelColumnFilter standard)
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedSubcategories, setSelectedSubcategories] = useState<string[]>([]);
  const [selectedTags, setSelectedTags] = useState<string[]>([]);
  const [selectedPbStatuses, setSelectedPbStatuses] = useState<string[]>([]);
  const [selectedFillStatus, setSelectedFillStatus] = useState<string[]>([]);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);

  // Sort & Pagination
  const [sortKey, setSortKey] = useState<SortKey | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [page, setPage] = useState(1);

  const canImport = canUserImportData(currentUser?.permissions);
  const canEdit = canUserEditData(currentUser?.permissions);

  const hydrate = useCallback(async () => {
    setIsLoading(true);
    try {
      const loaded = await loadMinorMpkmStore();
      const { nextStore, changed } = migrateUsahaUtamaToUub(loaded, branches);
      setStoreMap(nextStore);
      setIsDirty(false);
      if (changed) {
        void saveMinorMpkmStore(nextStore).catch(() => {});
      }
    } finally {
      setIsLoading(false);
    }
  }, [branches]);

  // Also run UUB migration if branches arrive after initial store load
  useEffect(() => {
    if (isLoading || branches.length === 0) return;
    const { nextStore, changed } = migrateUsahaUtamaToUub(storeMap, branches);
    if (changed) {
      setStoreMap(nextStore);
      void saveMinorMpkmStore(nextStore).catch(() => {});
    }
  }, [branches, isLoading, storeMap]);

  useEffect(() => {
    void hydrate();
    const onSync = () => void hydrate();
    window.addEventListener(MINOR_MPKM_SYNC_EVENT, onSync);
    window.addEventListener('mdmkt:global-refresh', onSync);
    return () => {
      window.removeEventListener(MINOR_MPKM_SYNC_EVENT, onSync);
      window.removeEventListener('mdmkt:global-refresh', onSync);
    };
  }, [hydrate]);

  const savedPeriodKeys = useMemo(
    () =>
      Object.keys(storeMap)
        .filter((k) => Object.keys(storeMap[k]?.records ?? {}).length > 0)
        .sort((a, b) => b.localeCompare(a)),
    [storeMap]
  );

  const currentPeriodData: MinorMpkmPeriodData = useMemo(
    () => storeMap[periodKey] ?? buildEmptyPeriodData(periodKey),
    [storeMap, periodKey]
  );

  // All stores / sites available in Store Selector Bar
  const allSiteColumns: MinorMpkmSiteColumn[] = useMemo(() => {
    const cols: MinorMpkmSiteColumn[] = [];
    const seenIds = new Set<string>();
    const activeBranches = branches.filter((b) => b.status !== 'nonaktif');

    for (const b of activeBranches) {
      seenIds.add(b.id);
      cols.push({
        siteId: b.id,
        siteName: b.name,
        shortLabel: makeShortSiteLabel(b.name),
        branchId: b.id,
      });
    }
    for (const extra of currentPeriodData.extraSites ?? []) {
      // Never expose legacy "Usaha Utama Bersaudara" duplicate site alongside UUB
      if (
        isUsahaUtamaBersaudaraAlias(extra.siteName) ||
        isUsahaUtamaBersaudaraAlias(extra.shortLabel)
      ) {
        continue;
      }
      if (!seenIds.has(extra.siteId)) {
        seenIds.add(extra.siteId);
        cols.push(extra);
      }
    }
    return cols;
  }, [branches, currentPeriodData.extraSites]);

  // Auto-select first active store whenever site list loads or activeSiteId is missing
  useEffect(() => {
    if (allSiteColumns.length === 0) return;
    if (!activeSiteId || !allSiteColumns.some((s) => s.siteId === activeSiteId)) {
      setActiveSiteId(allSiteColumns[0].siteId);
    }
  }, [allSiteColumns, activeSiteId]);

  const activeSite = useMemo(
    () => allSiteColumns.find((s) => s.siteId === activeSiteId) ?? allSiteColumns[0] ?? null,
    [allSiteColumns, activeSiteId]
  );

  const activeBranchObj = useMemo(
    () => (activeSite?.branchId ? branches.find((b) => b.id === activeSite.branchId) ?? null : null),
    [branches, activeSite]
  );

  const isActiveSiteWarehouse = activeBranchObj?.category === 'Warehouse';

  const activeSiteDefaults: MinorMpkmSiteDefaults = useMemo(() => {
    if (!activeSite) return DEFAULT_SITE_PARAMS;
    return {
      ...DEFAULT_SITE_PARAMS,
      ...(currentPeriodData.siteDefaults?.[activeSite.siteId] ?? {}),
    };
  }, [activeSite, currentPeriodData.siteDefaults]);

  // Master Tag Product rules & item index
  const { tagRulesMap, masterTagIndex } = useMemo(() => {
    const rules = readTagProductRules();
    const map = new Map<string, TagProductRule>();
    for (const r of rules) {
      const code = r.tag.trim().toUpperCase();
      if (code) map.set(code, r);
    }
    return {
      tagRulesMap: map,
      masterTagIndex: buildMasterTagItemIndex(rules),
    };
  }, []);

  // Per-site filled SKU counts (for badge on each Store Selector pill)
  const filledCountBySite = useMemo(() => {
    const counts = new Map<string, number>();
    const recs = Object.values(currentPeriodData.records ?? {});
    for (let i = 0; i < recs.length; i++) {
      const bySite = recs[i].bySite ?? {};
      for (const [sid, p] of Object.entries(bySite)) {
        if (
          p &&
          (p.minor !== null ||
            p.mpkm !== null ||
            p.nPlus !== null ||
            p.leadTime !== null ||
            (p.safetyStock !== undefined && p.safetyStock !== null) ||
            (p.mindis !== undefined && p.mindis !== null))
        ) {
          counts.set(sid, (counts.get(sid) ?? 0) + 1);
        }
      }
    }
    return counts;
  }, [currentPeriodData.records]);

  // Automatic Master Sales & HK per selected store for selected period
  const salesStatsForActiveSite = useMemo(() => {
    const qtyByKey = new Map<string, number>();
    const activeDatesSet = new Set<string>();
    const prefix = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
    const targetBranchId = activeSite?.branchId;

    if (targetBranchId) {
      for (let i = 0; i < transactions.length; i++) {
        const tx = transactions[i];
        if (!tx.dateISO || !tx.dateISO.startsWith(prefix)) continue;
        if (tx.status === 'Retur') continue;
        // For Warehouse: combine all active store demand (Grosir + TO ke toko per Slide 1 & 2)
        if (!isActiveSiteWarehouse && tx.branchId !== targetBranchId) continue;
        activeDatesSet.add(tx.dateISO.slice(0, 10));
        for (let j = 0; j < tx.items.length; j++) {
          const it = tx.items[j];
          const key = resolveRecordKey(it.itemCode || it.sku || it.productId);
          if (!key) continue;
          qtyByKey.set(key, (qtyByKey.get(key) ?? 0) + (Number(it.qty) || 0));
        }
      }
    }

    const autoHk = activeDatesSet.size > 0 ? activeDatesSet.size : daysInSelectedMonth;
    return { qtyByKey, autoHk, activeTxDays: activeDatesSet.size };
  }, [transactions, selectedYear, selectedMonth, activeSite?.branchId, isActiveSiteWarehouse, daysInSelectedMonth]);

  const effectiveHk = useMemo(() => {
    if (
      activeSiteDefaults.hkOverride !== null &&
      Number.isFinite(activeSiteDefaults.hkOverride) &&
      activeSiteDefaults.hkOverride > 0
    ) {
      return Math.round(activeSiteDefaults.hkOverride);
    }
    return salesStatsForActiveSite.autoHk;
  }, [activeSiteDefaults.hkOverride, salesStatsForActiveSite.autoHk]);

  // Automatic Master Stock: Latest OH & OOS Days in selected period for selected store
  const stockStatsForActiveSite = useMemo(() => {
    const latestOhByKey = new Map<string, { dateISO: string; qty: number }>();
    const oosDatesByKey = new Map<string, Set<string>>();
    const prefix = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
    const targetBranchId = activeSite?.branchId;

    if (targetBranchId) {
      for (let i = 0; i < dailyStockSnapshots.length; i++) {
        const snap = dailyStockSnapshots[i];
        if (snap.branchId !== targetBranchId) continue;
        if (!snap.dateISO || !snap.dateISO.startsWith(prefix)) continue;
        const key = resolveRecordKey(snap.itemCode);
        if (!key) continue;
        const qty = Number(snap.qty) || 0;
        const prev = latestOhByKey.get(key);
        if (!prev || snap.dateISO >= prev.dateISO) {
          latestOhByKey.set(key, { dateISO: snap.dateISO, qty });
        }
        if (qty <= 0 || snap.isOosReport) {
          let set = oosDatesByKey.get(key);
          if (!set) {
            set = new Set<string>();
            oosDatesByKey.set(key, set);
          }
          set.add(snap.dateISO.slice(0, 10));
        }
      }
    }

    return { latestOhByKey, oosDatesByKey };
  }, [dailyStockSnapshots, selectedYear, selectedMonth, activeSite?.branchId]);

  // Build unified computed rows for the currently selected store ONLY
  const storeRows: StoreComputedRow[] = useMemo(() => {
    if (!activeSite) return [];
    const siteId = activeSite.siteId;
    const branchId = activeSite.branchId;
    const periodRecords = currentPeriodData.records ?? {};
    const rowsMap = new Map<string, StoreComputedRow>();

    const buildRow = (
      key: string,
      itemCode: string,
      itemName: string,
      baseUom: string,
      rawTag: string,
      dept: string,
      subdept: string,
      category: string,
      subcategory: string,
      fallbackStock: number,
      hpp: number,
      sellPrice: number,
      saved?: MinorMpkmItemRecord
    ): StoreComputedRow => {
      const sp: MinorMpkmStoreParam = saved?.bySite?.[siteId] ?? {
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
        safetyStock: null,
        mindis: null,
      };

      const masterTagHit = masterTagIndex.lookup(itemCode, itemCode, itemName);
      const resolvedTag =
        normalizeTagCode(saved?.tag || masterTagHit?.tag || rawTag) ||
        (saved?.tag || rawTag || '-').trim().toUpperCase() ||
        '-';
      const tagRule = tagRulesMap.get(resolvedTag) ?? null;

      const latestSnap = stockStatsForActiveSite.latestOhByKey.get(key);
      const oh = latestSnap ? Math.max(0, latestSnap.qty) : Math.max(0, fallbackStock);
      const totalSalesQty = salesStatsForActiveSite.qtyByKey.get(key) ?? 0;
      const autoOosDays = stockStatsForActiveSite.oosDatesByKey.get(key)?.size ?? 0;
      const effectiveOosDays =
        sp.oosDays !== undefined && sp.oosDays !== null && Number.isFinite(sp.oosDays)
          ? Math.max(0, Math.round(sp.oosDays))
          : autoOosDays;

      const effectiveLt =
        sp.leadTime !== null && Number.isFinite(sp.leadTime)
          ? sp.leadTime
          : activeSiteDefaults.leadTime;
      const effectiveSs =
        sp.safetyStock !== undefined && sp.safetyStock !== null && Number.isFinite(sp.safetyStock)
          ? sp.safetyStock
          : activeSiteDefaults.safetyStock;
      const effectiveMindis =
        sp.mindis !== undefined && sp.mindis !== null && Number.isFinite(sp.mindis)
          ? sp.mindis
          : activeSiteDefaults.mindis;

      const growthPct =
        sp.growthPct !== undefined && sp.growthPct !== null && Number.isFinite(sp.growthPct)
          ? sp.growthPct
          : activeSiteDefaults.growthPct;
      const growthDays =
        sp.growthDays !== undefined && sp.growthDays !== null && Number.isFinite(sp.growthDays)
          ? sp.growthDays
          : activeSiteDefaults.growthDays;

      const asqFallback =
        sp.asq !== undefined && sp.asq !== null
          ? sp.asq
          : saved?.asq !== undefined && saved?.asq !== null
            ? saved.asq
            : null;

      const calc = calculatePkmRow({
        totalSalesQty,
        hk: effectiveHk,
        oosDays: effectiveOosDays,
        asqFallback,
        oh,
        minorExist: sp.minor,
        mpkmExist: sp.mpkm,
        nPlusExist: sp.nPlus,
        saranMinorOverride: sp.saranMinorOverride ?? null,
        lt: effectiveLt,
        ss: effectiveSs,
        mindis: effectiveMindis,
        growthPct,
        growthDays,
        hpp,
        sellPrice,
        tag: resolvedTag,
        tagRule,
        isWarehouse: isActiveSiteWarehouse,
      });

      const hasManualOrImportedData =
        sp.minor !== null ||
        sp.mpkm !== null ||
        sp.nPlus !== null ||
        sp.leadTime !== null ||
        (sp.safetyStock !== undefined && sp.safetyStock !== null) ||
        (sp.mindis !== undefined && sp.mindis !== null);

      return {
        recordKey: key,
        itemCode,
        itemName,
        baseUom: baseUom || 'Pcs',
        tag: resolvedTag,
        tagRule,
        dept: dept || 'LAINNYA',
        subdept: subdept || 'LAINNYA',
        category: category || 'LAINNYA',
        subcategory: subcategory || 'LAINNYA',
        oh,
        totalSalesQty,
        autoOosDays,
        effectiveOosDays,
        hpp,
        sellPrice,
        param: sp,
        effectiveLt,
        effectiveSs,
        effectiveMindis,
        calc,
        hasManualOrImportedData,
      };
    };

    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const code = (p.itemCode || p.sku || '').trim();
      if (!code) continue;
      const key = resolveRecordKey(code);
      const saved = periodRecords[key];
      const fallbackStock = branchId ? Number(p.stockByBranch?.[branchId] ?? 0) : 0;
      const hpp = getLatestDailyPrice(p.dailyCostByDate, periodKey, Number(p.costPrice) || 0);
      const sellPrice = getLatestDailyPrice(
        p.dailySellPriceByDate,
        periodKey,
        Number(p.sellPrice) || 0
      );

      rowsMap.set(
        key,
        buildRow(
          key,
          code,
          p.name || saved?.itemName || code,
          p.baseUom || saved?.baseUom || 'Pcs',
          p.tag || '',
          (p.dept || 'LAINNYA').trim(),
          (p.subdept || 'LAINNYA').trim(),
          (p.category || 'LAINNYA').trim(),
          (p.subcategory || 'LAINNYA').trim(),
          fallbackStock,
          hpp,
          sellPrice,
          saved
        )
      );
    }

    // Include imported items not yet in master products
    for (const [key, rec] of Object.entries(periodRecords)) {
      if (rowsMap.has(key)) continue;
      rowsMap.set(
        key,
        buildRow(
          key,
          rec.itemCode,
          rec.itemName || rec.itemCode,
          rec.baseUom || 'Pcs',
          rec.tag || '',
          'IMPORT',
          'IMPORT',
          'IMPORT',
          'IMPORT',
          0,
          0,
          0,
          rec
        )
      );
    }

    return Array.from(rowsMap.values()).sort((a, b) => {
      if (a.hasManualOrImportedData !== b.hasManualOrImportedData) {
        return a.hasManualOrImportedData ? -1 : 1;
      }
      if (b.calc.pbQty !== a.calc.pbQty) return b.calc.pbQty - a.calc.pbQty;
      return a.itemCode.localeCompare(b.itemCode, 'id-ID', { numeric: true });
    });
  }, [
    activeSite,
    currentPeriodData.records,
    products,
    periodKey,
    masterTagIndex,
    tagRulesMap,
    stockStatsForActiveSite,
    salesStatsForActiveSite,
    activeSiteDefaults,
    effectiveHk,
    isActiveSiteWarehouse,
  ]);

  // Cascading Excel filter options
  const deptOptions: ExcelFilterOption[] = useMemo(() => {
    const s = new Set<string>();
    storeRows.forEach((r) => s.add(r.dept));
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [storeRows]);

  const subdeptOptions: ExcelFilterOption[] = useMemo(() => {
    const ds = new Set(selectedDepts);
    const s = new Set<string>();
    storeRows.forEach((r) => {
      if (ds.size === 0 || ds.has(r.dept)) s.add(r.subdept);
    });
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [storeRows, selectedDepts]);

  const categoryOptions: ExcelFilterOption[] = useMemo(() => {
    const ds = new Set(selectedDepts);
    const sds = new Set(selectedSubdepts);
    const s = new Set<string>();
    storeRows.forEach((r) => {
      if (ds.size > 0 && !ds.has(r.dept)) return;
      if (sds.size > 0 && !sds.has(r.subdept)) return;
      s.add(r.category);
    });
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [storeRows, selectedDepts, selectedSubdepts]);

  const subcategoryOptions: ExcelFilterOption[] = useMemo(() => {
    const ds = new Set(selectedDepts);
    const sds = new Set(selectedSubdepts);
    const cs = new Set(selectedCategories);
    const s = new Set<string>();
    storeRows.forEach((r) => {
      if (ds.size > 0 && !ds.has(r.dept)) return;
      if (sds.size > 0 && !sds.has(r.subdept)) return;
      if (cs.size > 0 && !cs.has(r.category)) return;
      s.add(r.subcategory);
    });
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [storeRows, selectedDepts, selectedSubdepts, selectedCategories]);

  const tagOptions: ExcelFilterOption[] = useMemo(() => {
    const s = new Set<string>();
    storeRows.forEach((r) => s.add(r.tag));
    return Array.from(s)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [storeRows]);

  const pbStatusOptions: ExcelFilterOption[] = useMemo(
    () => [
      { value: 'PB_ORDER', label: 'Perlu PB (Order)' },
      { value: 'BKL_PO_TOKO', label: 'PO Toko (Tag K / BKL)' },
      { value: 'NO_PB_BELOW_MINOR', label: 'Tidak PB (< Minor)' },
      { value: 'STOCK_SUFFICIENT', label: 'Stok Cukup' },
      { value: 'NON_PB_TAG', label: 'Non-PB (Tag)' },
    ],
    []
  );

  const fillStatusOptions: ExcelFilterOption[] = useMemo(
    () => [
      { value: 'filled', label: 'Sudah Terisi' },
      { value: 'empty', label: 'Belum Terisi' },
    ],
    []
  );

  const itemOptions: ExcelFilterOption[] = useMemo(() => {
    const ds = new Set(selectedDepts);
    const sds = new Set(selectedSubdepts);
    const cs = new Set(selectedCategories);
    const scs = new Set(selectedSubcategories);
    const ts = new Set(selectedTags);
    return storeRows
      .filter((r) => {
        if (ds.size > 0 && !ds.has(r.dept)) return false;
        if (sds.size > 0 && !sds.has(r.subdept)) return false;
        if (cs.size > 0 && !cs.has(r.category)) return false;
        if (scs.size > 0 && !scs.has(r.subcategory)) return false;
        if (ts.size > 0 && !ts.has(r.tag)) return false;
        return true;
      })
      .map((r) => ({
        value: r.recordKey,
        label: `${r.itemCode} — ${r.itemName}`,
      }));
  }, [
    storeRows,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
  ]);

  // Apply filters + sorting
  const filteredRows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const ds = new Set(selectedDepts);
    const sds = new Set(selectedSubdepts);
    const cs = new Set(selectedCategories);
    const scs = new Set(selectedSubcategories);
    const ts = new Set(selectedTags);
    const pbs = new Set(selectedPbStatuses);
    const fs = new Set(selectedFillStatus);
    const its = new Set(selectedItems);

    const list = storeRows.filter((r) => {
      if (ds.size > 0 && !ds.has(r.dept)) return false;
      if (sds.size > 0 && !sds.has(r.subdept)) return false;
      if (cs.size > 0 && !cs.has(r.category)) return false;
      if (scs.size > 0 && !scs.has(r.subcategory)) return false;
      if (ts.size > 0 && !ts.has(r.tag)) return false;
      if (pbs.size > 0 && !pbs.has(r.calc.pbStatus)) return false;
      if (fs.size > 0) {
        const key = r.hasManualOrImportedData ? 'filled' : 'empty';
        if (!fs.has(key)) return false;
      }
      if (its.size > 0 && !its.has(r.recordKey)) return false;
      if (q) {
        if (!r.itemCode.toLowerCase().includes(q) && !r.itemName.toLowerCase().includes(q)) {
          return false;
        }
      }
      return true;
    });

    if (!sortKey) return list;

    const dir = sortDir === 'asc' ? 1 : -1;
    return [...list].sort((a, b) => {
      switch (sortKey) {
        case 'itemCode':
          return dir * a.itemCode.localeCompare(b.itemCode, 'id-ID', { numeric: true });
        case 'itemName':
          return dir * a.itemName.localeCompare(b.itemName, 'id-ID');
        case 'oh':
          return dir * (a.oh - b.oh);
        case 'sales':
          return dir * (a.totalSalesQty - b.totalSalesQty);
        case 'asq':
          return dir * (a.calc.asq - b.calc.asq);
        case 'mpkmExist':
          return dir * ((a.param.mpkm ?? -1) - (b.param.mpkm ?? -1));
        case 'saranMpkm':
          return dir * (a.calc.saranMpkm - b.calc.saranMpkm);
        case 'pkmExist':
          return dir * (a.calc.pkmExist - b.calc.pkmExist);
        case 'rpMpkm':
          return dir * (a.calc.rpMpkm - b.calc.rpMpkm);
        case 'pbQty':
          return dir * (a.calc.pbQty - b.calc.pbQty);
        case 'toDays': {
          const av = a.calc.toDays === null ? -1 : Number.isFinite(a.calc.toDays) ? a.calc.toDays : 999999;
          const bv = b.calc.toDays === null ? -1 : Number.isFinite(b.calc.toDays) ? b.calc.toDays : 999999;
          return dir * (av - bv);
        }
        case 'dsiMpkmDays': {
          const av =
            a.calc.dsiMpkmDays === null
              ? -1
              : Number.isFinite(a.calc.dsiMpkmDays)
                ? a.calc.dsiMpkmDays
                : 999999;
          const bv =
            b.calc.dsiMpkmDays === null
              ? -1
              : Number.isFinite(b.calc.dsiMpkmDays)
                ? b.calc.dsiMpkmDays
                : 999999;
          return dir * (av - bv);
        }
        default:
          return 0;
      }
    });
  }, [
    storeRows,
    searchTerm,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
    selectedPbStatuses,
    selectedFillStatus,
    selectedItems,
    sortKey,
    sortDir,
  ]);

  useEffect(() => {
    setPage(1);
  }, [
    periodKey,
    activeSiteId,
    searchTerm,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
    selectedPbStatuses,
    selectedFillStatus,
    selectedItems,
  ]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pageRows = useMemo(
    () => filteredRows.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE),
    [filteredRows, safePage]
  );

  // KPI summary for active store (reflects active filters!)
  const kpi = useMemo(() => {
    let filledSku = 0;
    let pbSkuCount = 0;
    let totalPbQty = 0;
    let rawanOosCount = 0;
    let totalStockRp = 0;
    let totalRpMpkm = 0;
    let totalRpSaranMpkm = 0;
    let toSum = 0;
    let toCount = 0;
    let dsiMpkmSum = 0;
    let dsiMpkmCount = 0;

    for (let i = 0; i < filteredRows.length; i++) {
      const r = filteredRows[i];
      if (r.hasManualOrImportedData) filledSku++;
      if (r.calc.pbQty > 0) {
        pbSkuCount++;
        totalPbQty += r.calc.pbQty;
      }
      if (
        (r.oh <= 0 && (r.calc.asq > 0 || r.hasManualOrImportedData)) ||
        (r.calc.toDays !== null && Number.isFinite(r.calc.toDays) && r.calc.toDays < r.effectiveLt)
      ) {
        rawanOosCount++;
      }
      totalStockRp += r.calc.stockValueRp;
      totalRpMpkm += r.calc.rpMpkm;
      totalRpSaranMpkm += r.calc.rpSaranMpkm;
      if (r.calc.toDays !== null && Number.isFinite(r.calc.toDays)) {
        toSum += r.calc.toDays;
        toCount++;
      }
      if (r.calc.dsiMpkmDays !== null && Number.isFinite(r.calc.dsiMpkmDays)) {
        dsiMpkmSum += r.calc.dsiMpkmDays;
        dsiMpkmCount++;
      }
    }

    return {
      totalSku: filteredRows.length,
      filledSku,
      pbSkuCount,
      totalPbQty: Math.round(totalPbQty),
      rawanOosCount,
      avgToDays: toCount > 0 ? Math.round((toSum / toCount) * 10) / 10 : null,
      totalStockRp,
      totalRpMpkm,
      totalRpSaranMpkm,
      avgDsiMpkm: dsiMpkmCount > 0 ? Math.round((dsiMpkmSum / dsiMpkmCount) * 10) / 10 : null,
    };
  }, [filteredRows]);

  const hasActiveFilter =
    searchTerm.trim().length > 0 ||
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedSubcategories.length > 0 ||
    selectedTags.length > 0 ||
    selectedPbStatuses.length > 0 ||
    selectedFillStatus.length > 0 ||
    selectedItems.length > 0;

  const resetAllFilters = () => {
    setSearchTerm('');
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedSubcategories([]);
    setSelectedTags([]);
    setSelectedPbStatuses([]);
    setSelectedFillStatus([]);
    setSelectedItems([]);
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

  // Update per-site default formula parameters for ANY store in the per-store parameter table
  const handleSiteDefaultChange = (siteId: string, patch: Partial<MinorMpkmSiteDefaults>) => {
    if (!canEdit || !siteId) return;
    setStoreMap((prev) => {
      const existingPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const prevDef = existingPeriod.siteDefaults?.[siteId] ?? DEFAULT_SITE_PARAMS;
      return {
        ...prev,
        [periodKey]: {
          ...existingPeriod,
          siteDefaults: {
            ...(existingPeriod.siteDefaults ?? {}),
            [siteId]: {
              ...prevDef,
              ...patch,
            },
          },
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
  };

  // Inline cell edit for Minor, MPKM, N+, LT, SS, Mindis, OOS
  const handleCellChange = (row: StoreComputedRow, field: EditableField, rawValue: string) => {
    if (!canEdit || !activeSite) return;
    const trimmed = rawValue.trim();
    let parsed: number | null = null;
    if (trimmed !== '') {
      const num = Number(trimmed.replace(',', '.'));
      if (!Number.isFinite(num) || num < 0) return;
      parsed = Math.round(num * 100) / 100;
    }

    const siteId = activeSite.siteId;
    setStoreMap((prev) => {
      const existingPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const existingRec: MinorMpkmItemRecord = existingPeriod.records[row.recordKey] ?? {
        itemCode: row.itemCode,
        itemName: row.itemName,
        tag: row.tag,
        baseUom: row.baseUom,
        asq: row.calc.asq > 0 ? row.calc.asq : null,
        bySite: {},
      };
      const existingSiteParam: MinorMpkmStoreParam = existingRec.bySite[siteId] ?? {
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
        safetyStock: null,
        mindis: null,
      };

      const updatedRec: MinorMpkmItemRecord = {
        ...existingRec,
        bySite: {
          ...existingRec.bySite,
          [siteId]: {
            ...existingSiteParam,
            [field]: parsed,
          },
        },
      };

      return {
        ...prev,
        [periodKey]: {
          ...existingPeriod,
          records: {
            ...existingPeriod.records,
            [row.recordKey]: updatedRec,
          },
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
  };

  // Apply 1 row's Saran Minor, Saran MPKM, Saran N+ -> Exist
  const handleApplySuggestionRow = (row: StoreComputedRow) => {
    if (!canEdit || !activeSite) return;
    const siteId = activeSite.siteId;
    setStoreMap((prev) => {
      const existingPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const existingRec: MinorMpkmItemRecord = existingPeriod.records[row.recordKey] ?? {
        itemCode: row.itemCode,
        itemName: row.itemName,
        tag: row.tag,
        baseUom: row.baseUom,
        asq: row.calc.asq > 0 ? row.calc.asq : null,
        bySite: {},
      };
      const prevSite = existingRec.bySite[siteId] ?? {
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
        safetyStock: null,
        mindis: null,
      };
      return {
        ...prev,
        [periodKey]: {
          ...existingPeriod,
          records: {
            ...existingPeriod.records,
            [row.recordKey]: {
              ...existingRec,
              bySite: {
                ...existingRec.bySite,
                [siteId]: {
                  ...prevSite,
                  minor: row.calc.saranMinor,
                  mpkm: row.calc.saranMpkm,
                  nPlus: row.calc.saranNPlus,
                  leadTime: row.effectiveLt,
                  safetyStock: row.effectiveSs,
                  mindis: row.effectiveMindis,
                },
              },
            },
          },
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
  };

  // Batch: Apply Saran Minor & Saran MPKM to all filtered rows for active store
  const handleApplyAllSuggestions = () => {
    if (!canEdit || !activeSite || filteredRows.length === 0) return;
    const siteId = activeSite.siteId;
    setStoreMap((prev) => {
      const existingPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const nextRecords = { ...existingPeriod.records };

      for (let i = 0; i < filteredRows.length; i++) {
        const row = filteredRows[i];
        const existingRec: MinorMpkmItemRecord = nextRecords[row.recordKey] ?? {
          itemCode: row.itemCode,
          itemName: row.itemName,
          tag: row.tag,
          baseUom: row.baseUom,
          asq: row.calc.asq > 0 ? row.calc.asq : null,
          bySite: {},
        };
        const prevSite = existingRec.bySite[siteId] ?? {
          minor: null,
          mpkm: null,
          nPlus: null,
          leadTime: null,
          safetyStock: null,
          mindis: null,
        };
        nextRecords[row.recordKey] = {
          ...existingRec,
          bySite: {
            ...existingRec.bySite,
            [siteId]: {
              ...prevSite,
              minor: row.calc.saranMinor,
              mpkm: row.calc.saranMpkm,
              nPlus: row.calc.saranNPlus,
              leadTime: row.effectiveLt,
              safetyStock: row.effectiveSs,
              mindis: row.effectiveMindis,
            },
          },
        };
      }

      return {
        ...prev,
        [periodKey]: {
          ...existingPeriod,
          records: nextRecords,
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
    pushToast(
      `Saran Minor, MPKM & N+ diterapkan ke ${filteredRows.length.toLocaleString('id-ID')} SKU (${activeSite.shortLabel}). Klik Simpan untuk menyimpan permanen.`,
      'info'
    );
  };

  // Batch: Fill default LT / SS / Mindis to empty rows for active store
  const handleFillDefaultsToEmpty = () => {
    if (!canEdit || !activeSite || filteredRows.length === 0) return;
    const siteId = activeSite.siteId;
    let updatedCount = 0;
    setStoreMap((prev) => {
      const existingPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const nextRecords = { ...existingPeriod.records };

      for (let i = 0; i < filteredRows.length; i++) {
        const row = filteredRows[i];
        const existingRec: MinorMpkmItemRecord = nextRecords[row.recordKey] ?? {
          itemCode: row.itemCode,
          itemName: row.itemName,
          tag: row.tag,
          baseUom: row.baseUom,
          asq: row.calc.asq > 0 ? row.calc.asq : null,
          bySite: {},
        };
        const prevSite = existingRec.bySite[siteId] ?? {
          minor: null,
          mpkm: null,
          nPlus: null,
          leadTime: null,
          safetyStock: null,
          mindis: null,
        };
        const needsLt = prevSite.leadTime === null;
        const needsSs = prevSite.safetyStock === undefined || prevSite.safetyStock === null;
        const needsMindis = prevSite.mindis === undefined || prevSite.mindis === null;
        if (!needsLt && !needsSs && !needsMindis) continue;
        updatedCount++;
        nextRecords[row.recordKey] = {
          ...existingRec,
          bySite: {
            ...existingRec.bySite,
            [siteId]: {
              ...prevSite,
              leadTime: needsLt ? activeSiteDefaults.leadTime : prevSite.leadTime,
              safetyStock: needsSs ? activeSiteDefaults.safetyStock : prevSite.safetyStock,
              mindis: needsMindis ? activeSiteDefaults.mindis : prevSite.mindis,
            },
          },
        };
      }

      return {
        ...prev,
        [periodKey]: {
          ...existingPeriod,
          records: nextRecords,
          updatedAtISO: new Date().toISOString(),
        },
      };
    });
    setIsDirty(true);
    pushToast(
      `Default LT/SS/Mindis diisikan ke ${updatedCount.toLocaleString('id-ID')} SKU kosong (${activeSite.shortLabel}).`,
      'info'
    );
  };

  const handleSaveChanges = async () => {
    if (!canEdit) return;
    setIsSaving(true);
    try {
      await saveMinorMpkmStore(storeMap);
      setIsDirty(false);
      pushToast(`Data Minor-MPKM & PKM (${periodLabel}) berhasil disimpan.`, 'success');
    } catch {
      pushToast('Gagal menyimpan data Minor-MPKM.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  const handleClearActiveStoreData = async () => {
    if (!canEdit || !activeSite) return;
    if (
      !window.confirm(
        `Hapus seluruh data input/import Minor-MPKM untuk ${activeSite.siteName} periode ${periodLabel}?`
      )
    ) {
      return;
    }
    const siteId = activeSite.siteId;
    const existingPeriod = storeMap[periodKey] ?? buildEmptyPeriodData(periodKey);
    const nextRecords: Record<string, MinorMpkmItemRecord> = {};
    for (const [k, rec] of Object.entries(existingPeriod.records ?? {})) {
      const nextBySite = { ...(rec.bySite ?? {}) };
      delete nextBySite[siteId];
      if (Object.keys(nextBySite).length > 0) {
        nextRecords[k] = { ...rec, bySite: nextBySite };
      }
    }
    const nextMap: MinorMpkmStoreMap = {
      ...storeMap,
      [periodKey]: {
        ...existingPeriod,
        records: nextRecords,
        updatedAtISO: new Date().toISOString(),
      },
    };
    setStoreMap(nextMap);
    await saveMinorMpkmStore(nextMap);
    setIsDirty(false);
    pushToast(`Data ${activeSite.shortLabel} periode ${periodLabel} berhasil dikosongkan.`, 'info');
  };

  // File import (supports MAX QTY DETERMINATION, PRICE LIST REPORT, and Multi-Store Template)
  const handleFilesSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;

    setIsImporting(true);
    try {
      const parsedQueue: ImportQueueItem[] = [];
      let detectedPeriodKey = '';

      for (const file of files) {
        const parsed = await parseMaxQtyDeterminationFile(file);
        if (!detectedPeriodKey && parsed.periodKey) {
          detectedPeriodKey = parsed.periodKey;
        }
        const canonicalSite = canonicalizeSiteName(parsed.siteName);
        const matchedBranch = matchSiteToBranch(canonicalSite, branches);
        const fallbackSiteId =
          matchedBranch?.id ?? activeSite?.siteId ?? makeCustomSiteId(canonicalSite);
        const fallbackSiteName =
          matchedBranch?.name ?? (canonicalSite || activeSite?.siteName || 'Default Site');

        parsedQueue.push({
          parsed: { ...parsed, siteName: canonicalSite },
          targetSiteId:
            parsed.format === 'multi-store-template'
              ? '__multi__'
              : matchedBranch
                ? matchedBranch.id
                : canonicalSite
                  ? makeCustomSiteId(canonicalSite)
                  : fallbackSiteId,
          targetSiteName:
            parsed.format === 'multi-store-template'
              ? `${parsed.detectedSites.length} Toko`
              : fallbackSiteName,
        });
      }

      if (detectedPeriodKey) {
        const [y, m] = detectedPeriodKey.split('-').map(Number);
        if (y && m) {
          setImportPeriodYear(y);
          setImportPeriodMonth(m);
        }
      } else {
        setImportPeriodYear(selectedYear);
        setImportPeriodMonth(selectedMonth);
      }
      setImportMode('merge');
      setImportQueue(parsedQueue);
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal membaca file import.', 'warning');
    } finally {
      setIsImporting(false);
    }
  };

  const handleConfirmImport = async () => {
    if (!importQueue || importQueue.length === 0) return;
    const targetPeriodKey = `${importPeriodYear}-${String(importPeriodMonth).padStart(2, '0')}`;
    const basePeriod: MinorMpkmPeriodData =
      importMode === 'replace'
        ? buildEmptyPeriodData(targetPeriodKey)
        : {
            ...(storeMap[targetPeriodKey] ?? buildEmptyPeriodData(targetPeriodKey)),
            extraSites: [...(storeMap[targetPeriodKey]?.extraSites ?? [])],
            records: { ...(storeMap[targetPeriodKey]?.records ?? {}) },
          };

    const extraSitesMap = new Map<string, MinorMpkmSiteColumn>();
    basePeriod.extraSites.forEach((s) => extraSitesMap.set(s.siteId, s));

    let totalRowsImported = 0;
    let firstImportedSiteId = '';

    for (const item of importQueue) {
      const { parsed, targetSiteId, targetSiteName } = item;

      if (parsed.format === 'multi-store-template') {
        const siteIdByRawName = new Map<string, string>();
        for (const rawSite of parsed.detectedSites) {
          const matched = matchSiteToBranch(rawSite, branches);
          if (matched) {
            siteIdByRawName.set(rawSite, matched.id);
          } else {
            const cid = makeCustomSiteId(rawSite);
            siteIdByRawName.set(rawSite, cid);
            if (!extraSitesMap.has(cid)) {
              extraSitesMap.set(cid, {
                siteId: cid,
                siteName: rawSite,
                shortLabel: makeShortSiteLabel(rawSite),
              });
            }
          }
        }
        if (!firstImportedSiteId && parsed.detectedSites.length > 0) {
          firstImportedSiteId = siteIdByRawName.get(parsed.detectedSites[0]) ?? '';
        }

        for (const r of parsed.rows) {
          const key = resolveRecordKey(r.itemCode);
          if (!key) continue;
          const prevRec = basePeriod.records[key];
          const nextBySite: Record<string, MinorMpkmStoreParam> = { ...(prevRec?.bySite ?? {}) };

          for (const [rawSite, vals] of Object.entries(r.bySiteName ?? {})) {
            const sid = siteIdByRawName.get(rawSite);
            if (!sid) continue;
            const prevSite = nextBySite[sid] ?? {
              minor: null,
              mpkm: null,
              nPlus: null,
              leadTime: null,
              safetyStock: null,
              mindis: null,
            };
            nextBySite[sid] = {
              minor: vals.minor !== null ? vals.minor : prevSite.minor,
              mpkm: vals.mpkm !== null ? vals.mpkm : prevSite.mpkm,
              nPlus: vals.nPlus !== null ? vals.nPlus : prevSite.nPlus,
              leadTime: vals.leadTime !== null ? vals.leadTime : prevSite.leadTime,
              safetyStock:
                vals.safetyStock !== undefined && vals.safetyStock !== null
                  ? vals.safetyStock
                  : prevSite.safetyStock ?? null,
              mindis:
                vals.mindis !== undefined && vals.mindis !== null
                  ? vals.mindis
                  : prevSite.mindis ?? null,
              asq: r.asq !== null ? r.asq : prevSite.asq,
            };
          }

          basePeriod.records[key] = {
            itemCode: r.itemCode || prevRec?.itemCode || key,
            itemName: r.itemName || prevRec?.itemName || r.itemCode,
            tag: r.tag || prevRec?.tag || '',
            baseUom: r.baseUom || prevRec?.baseUom || '',
            asq: r.asq !== null ? r.asq : prevRec?.asq ?? null,
            bySite: nextBySite,
          };
          totalRowsImported++;
        }
      } else {
        const isBranch = branches.some((b) => b.id === targetSiteId);
        if (!isBranch && !extraSitesMap.has(targetSiteId)) {
          extraSitesMap.set(targetSiteId, {
            siteId: targetSiteId,
            siteName: targetSiteName,
            shortLabel: makeShortSiteLabel(targetSiteName),
          });
        }
        if (!firstImportedSiteId) firstImportedSiteId = targetSiteId;

        for (const r of parsed.rows) {
          const key = resolveRecordKey(r.itemCode);
          if (!key) continue;
          const prevRec = basePeriod.records[key];
          const prevSite = prevRec?.bySite?.[targetSiteId] ?? {
            minor: null,
            mpkm: null,
            nPlus: null,
            leadTime: null,
            safetyStock: null,
            mindis: null,
          };

          basePeriod.records[key] = {
            itemCode: r.itemCode || prevRec?.itemCode || key,
            itemName: r.itemName || prevRec?.itemName || r.itemCode,
            tag: r.tag || prevRec?.tag || '',
            baseUom: r.baseUom || prevRec?.baseUom || '',
            asq: r.asq !== null ? r.asq : prevRec?.asq ?? null,
            bySite: {
              ...(prevRec?.bySite ?? {}),
              [targetSiteId]: {
                minor: r.minor !== null ? r.minor : prevSite.minor,
                mpkm: r.mpkm !== null ? r.mpkm : prevSite.mpkm,
                nPlus: r.nPlus !== null ? r.nPlus : prevSite.nPlus,
                leadTime: r.leadTime !== null ? r.leadTime : prevSite.leadTime,
                safetyStock:
                  r.safetyStock !== null ? r.safetyStock : prevSite.safetyStock ?? null,
                mindis: r.mindis !== null ? r.mindis : prevSite.mindis ?? null,
                asq: r.asq !== null ? r.asq : prevSite.asq,
              },
            },
          };
          totalRowsImported++;
        }
      }
    }

    basePeriod.extraSites = Array.from(extraSitesMap.values());
    basePeriod.updatedAtISO = new Date().toISOString();
    basePeriod.lastImportFileName = importQueue.map((q) => q.parsed.fileName).join(', ');

    const rawNextMap: MinorMpkmStoreMap = {
      ...storeMap,
      [targetPeriodKey]: basePeriod,
    };
    const { nextStore: nextMap } = migrateUsahaUtamaToUub(rawNextMap, branches);

    setIsSaving(true);
    try {
      await saveMinorMpkmStore(nextMap);
      setStoreMap(nextMap);
      setIsDirty(false);
      setSelectedYear(importPeriodYear);
      setSelectedMonth(importPeriodMonth);
      setPickerYear(importPeriodYear);
      if (firstImportedSiteId) {
        setActiveSiteId(firstImportedSiteId);
      }
      setImportQueue(null);
      pushToast(
        `Berhasil import ${totalRowsImported.toLocaleString('id-ID')} baris untuk ${MONTHS_ID[importPeriodMonth - 1]} ${importPeriodYear}.`,
        'success'
      );
    } catch {
      pushToast('Gagal menyimpan hasil import Minor-MPKM.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  // Export current store's full PKM calculation table to XLSX
  const handleExportExcel = () => {
    if (!activeSite || filteredRows.length === 0) {
      pushToast('Tidak ada data untuk diekspor.', 'warning');
      return;
    }

    const headers = [
      'Toko / Site',
      'Periode',
      'Item Code',
      'Item Name',
      'UOM',
      'Tag',
      'Dept',
      'Subdept',
      'OH (Stok)',
      'Sales Qty',
      'HK',
      'OOS (Hr)',
      'ASQ',
      'Minor Exist',
      'MPKM Exist',
      'N+ Exist',
      'LT (Hr)',
      'SS (Hr)',
      'Mindis',
      'Saran Minor',
      'Saran MPKM',
      'Saran N+',
      'PKM Exist (PKM+N+)',
      'Harga Beli (HPP)',
      'Rp. MPKM (PKM×HPP)',
      'PB Raw (PKM-OH)',
      'PB Order (Kelipatan Minor)',
      'Status PB',
      'TO (Hari)',
      'DSI MPKM (Hari)',
    ];

    const dataRows = filteredRows.map((r) => [
      activeSite.siteName,
      periodLabel,
      r.itemCode,
      r.itemName,
      r.baseUom,
      r.tag,
      r.dept,
      r.subdept,
      r.oh,
      r.totalSalesQty,
      effectiveHk,
      r.effectiveOosDays,
      r.calc.asq,
      r.param.minor ?? '',
      r.param.mpkm ?? '',
      r.param.nPlus ?? '',
      r.effectiveLt,
      r.effectiveSs,
      r.effectiveMindis,
      r.calc.saranMinor,
      r.calc.saranMpkm,
      r.calc.saranNPlus,
      r.calc.pkmExist,
      r.hpp,
      r.calc.rpMpkm,
      r.calc.pbRaw,
      r.calc.pbQty,
      r.calc.pbStatusLabel,
      r.calc.toDays !== null && Number.isFinite(r.calc.toDays) ? r.calc.toDays : '',
      r.calc.dsiMpkmDays !== null && Number.isFinite(r.calc.dsiMpkmDays) ? r.calc.dsiMpkmDays : '',
    ]);

    const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'PKM_Minor_MPKM');
    const safeSite = activeSite.shortLabel.replace(/[^a-zA-Z0-9]+/g, '_');
    XLSX.writeFile(wb, `PKM_Minor_MPKM_${safeSite}_${periodKey}.xlsx`);
  };

  const renderSortIcon = (key: SortKey) => {
    if (sortKey !== key) return <ArrowUpDown className="w-3 h-3 opacity-45" />;
    return sortDir === 'asc' ? (
      <ArrowUp className="w-3 h-3 text-[#5E5CE6] dark:text-[#F9A602]" />
    ) : (
      <ArrowDown className="w-3 h-3 text-[#5E5CE6] dark:text-[#F9A602]" />
    );
  };

  return (
    <div className="space-y-4">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        multiple
        onChange={handleFilesSelected}
        className="hidden"
      />

      {/* 1. CLEAN MINIMALIST HEADER (Icon + Main Title + Badges Only — AGENTS.md) */}
      <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="w-9 h-9 rounded-xl bg-[#FAF5E4] dark:bg-[#F9A602]/15 border border-[#E8E2CC] dark:border-[#F9A602]/30 flex items-center justify-center text-[#7A6A22] dark:text-[#F9A602] shrink-0">
            <Calculator className="w-4 h-4" />
          </div>
          <h1 className="font-display text-lg sm:text-xl font-bold text-[#3B2314] dark:text-white tracking-tight">
            PKM &amp; Minor – MPKM Otomatis
          </h1>
          <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-amber-300">
            {periodLabel}
          </span>
          {activeSite && (
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 dark:bg-indigo-950/60 border border-indigo-200 dark:border-indigo-800 text-[#5E5CE6] dark:text-indigo-300">
              <Store className="w-3 h-3" />
              {activeSite.siteName}
            </span>
          )}
          {isDirty && (
            <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-amber-100 dark:bg-amber-950/70 text-amber-800 dark:text-amber-300 border border-amber-300 dark:border-amber-800">
              Belum Disimpan
            </span>
          )}
        </div>

        {/* Action Controls */}
        <div className="flex flex-wrap items-center gap-2">
          {/* Period Picker (Bulan & Tahun) */}
          <div className="relative" ref={periodPickerRef}>
            <button
              type="button"
              onClick={() => {
                setPickerYear(selectedYear);
                setPeriodPopoverOpen((v) => !v);
              }}
              className="inline-flex items-center gap-2 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors cursor-pointer"
            >
              <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>{periodLabel}</span>
              <ChevronDown className="w-3.5 h-3.5 opacity-60" />
            </button>

            {periodPopoverOpen && (
              <div className="absolute right-0 mt-1.5 w-64 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-xl p-3 z-50">
                <div className="flex items-center justify-between mb-2.5">
                  <button
                    type="button"
                    onClick={() => setPickerYear((y) => y - 1)}
                    className="p-1 rounded-lg hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300 cursor-pointer"
                  >
                    <ChevronLeft className="w-4 h-4" />
                  </button>
                  <span className="text-sm font-bold font-mono-num text-[#3B2314] dark:text-white">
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
                  {MONTHS_SHORT_ID.map((mLabel, idx) => {
                    const mNum = idx + 1;
                    const pk = `${pickerYear}-${String(mNum).padStart(2, '0')}`;
                    const isSelected = pickerYear === selectedYear && mNum === selectedMonth;
                    const hasSaved = savedPeriodKeys.includes(pk);
                    return (
                      <button
                        key={mLabel}
                        type="button"
                        onClick={() => {
                          setSelectedYear(pickerYear);
                          setSelectedMonth(mNum);
                          setPeriodPopoverOpen(false);
                        }}
                        className={`relative px-2 py-1.5 rounded-xl text-xs font-semibold transition-colors cursor-pointer ${
                          isSelected
                            ? 'bg-[#5E5CE6] dark:bg-[#F9A602] text-white dark:text-slate-950 shadow-sm'
                            : 'bg-[#FAF5E4]/60 dark:bg-slate-800/70 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE7CC] dark:hover:bg-slate-700'
                        }`}
                      >
                        {mLabel}
                        {hasSaved && (
                          <span
                            className={`absolute top-1 right-1 w-1.5 h-1.5 rounded-full ${
                              isSelected ? 'bg-white dark:bg-slate-950' : 'bg-emerald-500'
                            }`}
                          />
                        )}
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* Toggle Formula & Default Parameter Panel */}
          <button
            type="button"
            onClick={() => setParamsPanelOpen((v) => !v)}
            className={`inline-flex items-center gap-1.5 h-9 px-3 rounded-xl border text-xs font-semibold transition-colors cursor-pointer ${
              paramsPanelOpen
                ? 'bg-[#5E5CE6] border-[#5E5CE6] text-white shadow-sm'
                : 'bg-white dark:bg-slate-900 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5" />
            <span>Parameter &amp; Rumus</span>
          </button>

          {canImport && (
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={isImporting}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm transition-colors disabled:opacity-60 cursor-pointer"
            >
              {isImporting ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Upload className="w-3.5 h-3.5" />
              )}
              <span>Import ERP / Excel</span>
            </button>
          )}

          <button
            type="button"
            onClick={() =>
              downloadMinorMpkmTemplateXlsx(branches, activeSite?.siteName, periodKey)
            }
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
            <span>Template</span>
          </button>

          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
          >
            <Download className="w-3.5 h-3.5 text-sky-600 dark:text-sky-400" />
            <span>Export</span>
          </button>

          {canEdit && (
            <button
              type="button"
              onClick={() => void handleSaveChanges()}
              disabled={isSaving || !isDirty}
              className={`inline-flex items-center gap-1.5 h-9 px-3.5 rounded-xl text-xs font-semibold transition-colors cursor-pointer ${
                isDirty
                  ? 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm'
                  : 'bg-slate-100 dark:bg-slate-800 text-slate-400 dark:text-slate-500 cursor-not-allowed'
              }`}
            >
              {isSaving ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Save className="w-3.5 h-3.5" />
              )}
              <span>Simpan</span>
            </button>
          )}
        </div>
      </div>

      {/* 2. STORE SELECTOR BAR (Pilihan Toko — Hanya Tampilkan Data Toko Terpilih) */}
      <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 px-3.5 py-2.5 flex flex-wrap items-center gap-2 shadow-2xs">
        <span className="inline-flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mr-1">
          <Store className="w-3.5 h-3.5 text-[#5E5CE6] dark:text-[#F9A602]" />
          Pilih Toko:
        </span>
        {allSiteColumns.map((site) => {
          const isActive = activeSite?.siteId === site.siteId;
          const filled = filledCountBySite.get(site.siteId) ?? 0;
          return (
            <button
              key={site.siteId}
              type="button"
              onClick={() => setActiveSiteId(site.siteId)}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold border transition-all cursor-pointer ${
                isActive
                  ? 'bg-[#5E5CE6] dark:bg-[#F9A602] border-[#5E5CE6] dark:border-[#F9A602] text-white dark:text-slate-950 shadow-sm'
                  : 'bg-[#FAF5E4]/60 dark:bg-slate-900 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300 hover:border-[#7A6A22] dark:hover:border-slate-500'
              }`}
            >
              <span>{site.shortLabel}</span>
              {filled > 0 && (
                <span
                  className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num font-bold ${
                    isActive
                      ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                      : 'bg-emerald-100 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300'
                  }`}
                >
                  {filled.toLocaleString('id-ID')}
                </span>
              )}
            </button>
          );
        })}
      </div>

      {/* 3. COLLAPSIBLE PER-STORE PARAMETER & FORMULA PANEL */}
      {paramsPanelOpen && activeSite && (
        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-indigo-200 dark:border-indigo-900/60 p-4 space-y-4 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <SlidersHorizontal className="w-4 h-4 text-[#5E5CE6] dark:text-[#F9A602]" />
              <h2 className="text-sm font-bold text-[#3B2314] dark:text-white">
                Parameter per Toko &amp; Season/Promo
              </h2>
              <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-semibold bg-indigo-50 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300">
                {allSiteColumns.length} Toko · HK Aktif ({activeSite.shortLabel}): {effectiveHk} hr
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {canEdit && (
                <>
                  <button
                    type="button"
                    onClick={handleFillDefaultsToEmpty}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 hover:bg-[#EFE7CC] dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
                  >
                    <Layers className="w-3.5 h-3.5" />
                    <span>Isi Default ({activeSite.shortLabel})</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleApplyAllSuggestions}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold shadow-2xs transition-colors cursor-pointer"
                  >
                    <Sparkles className="w-3.5 h-3.5" />
                    <span>Terapkan Saran ({activeSite.shortLabel})</span>
                  </button>
                </>
              )}
              <button
                type="button"
                onClick={() => setParamsPanelOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>

          {/* Per-Store Parameter Matrix Table (LT, SS, Mindis, HK, Growth%, Hari Growth berbeda-beda tiap toko) */}
          <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-xs border-collapse">
              <thead>
                <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[11px] font-bold text-[#5C4E0E] dark:text-slate-300 border-b border-[#E8E2CC] dark:border-slate-800 whitespace-nowrap">
                  <th className="px-3 py-2 text-left">Toko / Site</th>
                  <th className="px-2 py-2 text-center">LT (Hari)</th>
                  <th className="px-2 py-2 text-center">SS (Hari)</th>
                  <th className="px-2 py-2 text-center">Mindis (Pcs)</th>
                  <th className="px-2 py-2 text-center">HK Override</th>
                  <th className="px-2 py-2 text-center text-[#5E5CE6] dark:text-indigo-300">
                    Growth N+ (%)
                  </th>
                  <th className="px-2 py-2 text-center text-[#5E5CE6] dark:text-indigo-300">
                    Hari Growth N+
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E8E2CC]/60 dark:divide-slate-800">
                {allSiteColumns.map((site) => {
                  const isCurrent = site.siteId === activeSite.siteId;
                  const sDef: MinorMpkmSiteDefaults = {
                    ...DEFAULT_SITE_PARAMS,
                    ...(currentPeriodData.siteDefaults?.[site.siteId] ?? {}),
                  };
                  return (
                    <tr
                      key={site.siteId}
                      className={
                        isCurrent
                          ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                          : 'bg-white dark:bg-[#151C2C] hover:bg-[#FAF5E4]/40 dark:hover:bg-slate-800/40'
                      }
                    >
                      <td className="px-3 py-1.5 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => setActiveSiteId(site.siteId)}
                          className="inline-flex items-center gap-2 font-semibold text-[#3B2314] dark:text-slate-100 hover:text-[#5E5CE6] dark:hover:text-[#F9A602] cursor-pointer"
                        >
                          <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                          <span>{site.shortLabel}</span>
                          {isCurrent && (
                            <span className="px-1.5 py-0.2 rounded-full text-[9px] font-bold bg-[#5E5CE6] dark:bg-[#F9A602] text-white dark:text-slate-950">
                              Aktif
                            </span>
                          )}
                        </button>
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={0}
                          step={1}
                          value={sDef.leadTime}
                          disabled={!canEdit}
                          onChange={(e) =>
                            handleSiteDefaultChange(site.siteId, {
                              leadTime: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-16 h-7 px-2 text-right rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num font-bold text-xs text-[#3B2314] dark:text-white focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={0}
                          step={1}
                          value={sDef.safetyStock}
                          disabled={!canEdit}
                          onChange={(e) =>
                            handleSiteDefaultChange(site.siteId, {
                              safetyStock: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-16 h-7 px-2 text-right rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num font-bold text-xs text-[#3B2314] dark:text-white focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={0}
                          step={1}
                          value={sDef.mindis}
                          disabled={!canEdit}
                          onChange={(e) =>
                            handleSiteDefaultChange(site.siteId, {
                              mindis: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-16 h-7 px-2 text-right rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num font-bold text-xs text-[#3B2314] dark:text-white focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={1}
                          max={31}
                          placeholder="Auto"
                          value={sDef.hkOverride ?? ''}
                          disabled={!canEdit}
                          onChange={(e) => {
                            const v = e.target.value.trim();
                            handleSiteDefaultChange(site.siteId, {
                              hkOverride: v === '' ? null : Math.max(1, Math.min(31, Number(v) || 1)),
                            });
                          }}
                          className="w-16 h-7 px-2 text-right rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num font-bold text-xs text-[#3B2314] dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={0}
                          step={5}
                          value={sDef.growthPct}
                          disabled={!canEdit}
                          onChange={(e) =>
                            handleSiteDefaultChange(site.siteId, {
                              growthPct: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-16 h-7 px-2 text-right rounded-lg border border-indigo-200 dark:border-indigo-800 bg-indigo-50/40 dark:bg-indigo-950/30 font-mono-num font-bold text-xs text-[#5E5CE6] dark:text-indigo-200 focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                      <td className="px-2 py-1.5 text-center">
                        <input
                          type="number"
                          min={0}
                          step={1}
                          value={sDef.growthDays}
                          disabled={!canEdit}
                          onChange={(e) =>
                            handleSiteDefaultChange(site.siteId, {
                              growthDays: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-16 h-7 px-2 text-right rounded-lg border border-indigo-200 dark:border-indigo-800 bg-indigo-50/40 dark:bg-indigo-950/30 font-mono-num font-bold text-xs text-[#5E5CE6] dark:text-indigo-200 focus:outline-none focus:border-[#5E5CE6]"
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Compact Official Formula Reference Cards */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2 pt-2 border-t border-[#E8E2CC]/70 dark:border-slate-800 text-[11px]">
            <div className="rounded-xl bg-[#FAF5E4]/60 dark:bg-slate-900/80 border border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
              <div className="font-bold text-[#5C4E0E] dark:text-[#F9A602]">1. ASQ</div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300 mt-0.5">
                Total Sales ÷ (HK − OOS)
              </div>
            </div>
            <div className="rounded-xl bg-[#FAF5E4]/60 dark:bg-slate-900/80 border border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
              <div className="font-bold text-[#5C4E0E] dark:text-[#F9A602]">2. Saran MPKM</div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300 mt-0.5">
                {`{ASQ × (LT + SS)} + Minor`} (≥ Mindis)
              </div>
            </div>
            <div className="rounded-xl bg-[#FAF5E4]/60 dark:bg-slate-900/80 border border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
              <div className="font-bold text-[#5C4E0E] dark:text-[#F9A602]">3. N+ &amp; Rp. MPKM</div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300 mt-0.5">
                PKM+N+ · Rp.MPKM = PKM × HPP
              </div>
            </div>
            <div className="rounded-xl bg-[#FAF5E4]/60 dark:bg-slate-900/80 border border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
              <div className="font-bold text-[#5C4E0E] dark:text-[#F9A602]">4. Auto PO (PB)</div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300 mt-0.5">
                PKM Exist − OH (≥ Minor, kelipatan)
              </div>
            </div>
            <div className="rounded-xl bg-[#FAF5E4]/60 dark:bg-slate-900/80 border border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
              <div className="font-bold text-[#5C4E0E] dark:text-[#F9A602]">5. TO &amp; DSI MPKM</div>
              <div className="font-mono-num text-slate-700 dark:text-slate-300 mt-0.5">
                TO = OH ÷ ASQ · DSI MPKM = MPKM ÷ ASQ
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 4. COMPACT 6-KPI SUMMARY CARDS (Per Selected Store — Rp. MPKM di Paling Atas) */}
      <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-3">
        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-indigo-200 dark:border-indigo-900/60 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-[#5E5CE6] dark:text-indigo-300">
            <span>Rp. MPKM</span>
            <Wallet className="w-3.5 h-3.5" />
          </div>
          <div className="mt-1">
            <div className="text-base font-bold font-mono-num text-[#3B2314] dark:text-white truncate">
              {kpi.totalRpMpkm > 0 ? formatIDR(kpi.totalRpMpkm) : 'Rp 0'}
            </div>
            {kpi.totalRpSaranMpkm !== kpi.totalRpMpkm && kpi.totalRpSaranMpkm > 0 && (
              <div className="text-[10px] font-mono-num font-semibold text-[#5E5CE6] dark:text-indigo-300 truncate">
                Saran: {formatIDR(kpi.totalRpSaranMpkm)}
              </div>
            )}
          </div>
        </div>

        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
            <span>TOTAL SKU</span>
            <Layers className="w-3.5 h-3.5 text-[#5E5CE6] dark:text-indigo-400" />
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-xl font-bold font-mono-num text-[#3B2314] dark:text-white">
              {kpi.totalSku.toLocaleString('id-ID')}
            </span>
            <span className="text-[11px] font-semibold text-emerald-600 dark:text-emerald-400">
              {kpi.filledSku.toLocaleString('id-ID')} terisi
            </span>
          </div>
        </div>

        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-emerald-200/80 dark:border-emerald-900/50 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-emerald-700 dark:text-emerald-400">
            <span>PERLU PB (ORDER)</span>
            <PackageCheck className="w-3.5 h-3.5" />
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-xl font-bold font-mono-num text-emerald-700 dark:text-emerald-300">
              {kpi.pbSkuCount.toLocaleString('id-ID')}
            </span>
            <span className="text-[11px] font-mono-num font-semibold text-slate-500 dark:text-slate-400">
              {kpi.totalPbQty.toLocaleString('id-ID')} pcs
            </span>
          </div>
        </div>

        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-rose-200/80 dark:border-rose-900/50 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-rose-700 dark:text-rose-400">
            <span>RAWAN OOS (TO &lt; LT)</span>
            <AlertTriangle className="w-3.5 h-3.5" />
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-xl font-bold font-mono-num text-rose-600 dark:text-rose-400">
              {kpi.rawanOosCount.toLocaleString('id-ID')}
            </span>
            <span className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">SKU</span>
          </div>
        </div>

        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
            <span>RATA-RATA TO</span>
            <Calculator className="w-3.5 h-3.5 text-[#F9A602]" />
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-xl font-bold font-mono-num text-[#3B2314] dark:text-white">
              {kpi.avgToDays !== null ? fmtDecimal(kpi.avgToDays, 1) : '-'}
            </span>
            <span className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">hari</span>
          </div>
        </div>

        <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 px-4 py-3">
          <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
            <span>STOK &amp; DSI MPKM</span>
            <CheckCircle2 className="w-3.5 h-3.5 text-sky-600 dark:text-sky-400" />
          </div>
          <div className="mt-1 flex items-baseline justify-between gap-2">
            <span className="text-sm font-bold font-mono-num text-[#3B2314] dark:text-white truncate">
              {kpi.totalStockRp > 0 ? formatIDR(kpi.totalStockRp) : 'Rp 0'}
            </span>
            <span className="text-[11px] font-mono-num font-bold text-sky-700 dark:text-sky-300 shrink-0">
              {kpi.avgDsiMpkm !== null ? `${fmtDecimal(kpi.avgDsiMpkm, 1)} hr` : '-'}
            </span>
          </div>
        </div>
      </div>

      {/* 5. MAIN PER-STORE PKM & MINOR-MPKM TABLE CARD */}
      <div className="rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 shadow-sm overflow-hidden">
        {/* Table Title Bar (Clean Minimalist — Icon + Title + Badges + Search) */}
        <div className="px-4 py-3 bg-[#FAF5E4]/60 dark:bg-slate-900/90 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <Store className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
            <h2 className="text-sm font-bold text-[#3B2314] dark:text-white">
              {activeSite ? activeSite.siteName : 'Tabel PKM & Minor – MPKM'}
            </h2>
            <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold bg-indigo-100/80 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300">
              {filteredRows.length.toLocaleString('id-ID')} SKU
            </span>
            <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-semibold bg-white dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300">
              HK: {effectiveHk} hr
            </span>
            {activeSiteDefaults.growthPct > 0 && activeSiteDefaults.growthDays > 0 && (
              <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-semibold bg-amber-100 dark:bg-amber-950/70 text-amber-800 dark:text-amber-300">
                Season N+: +{activeSiteDefaults.growthPct}% ({activeSiteDefaults.growthDays} hr)
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Cari Item Code / Item Name..."
                className="h-8 w-56 sm:w-64 pl-8 pr-7 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-xs text-slate-700 dark:text-slate-200 placeholder:text-slate-400 focus:outline-none focus:border-[#5E5CE6]"
              />
              {searchTerm && (
                <button
                  type="button"
                  onClick={() => setSearchTerm('')}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            {canEdit && activeSite && (
              <button
                type="button"
                onClick={handleApplyAllSuggestions}
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl bg-emerald-50 hover:bg-emerald-100 dark:bg-emerald-950/50 dark:hover:bg-emerald-950/80 border border-emerald-200 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300 text-[11px] font-semibold transition-colors cursor-pointer"
                title="Salin seluruh Saran Minor, Saran MPKM & Saran N+ ke kolom Exist"
              >
                <Sparkles className="w-3 h-3" />
                <span>Terapkan Saran</span>
              </button>
            )}

            {canEdit && activeSite && (filledCountBySite.get(activeSite.siteId) ?? 0) > 0 && (
              <button
                type="button"
                onClick={() => void handleClearActiveStoreData()}
                className="inline-flex items-center gap-1 h-8 px-2.5 rounded-xl border border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 hover:bg-rose-100 dark:hover:bg-rose-950/60 text-rose-700 dark:text-rose-300 text-[11px] font-semibold transition-colors cursor-pointer"
                title={`Kosongkan data input ${activeSite.shortLabel}`}
              >
                <Trash2 className="w-3 h-3" />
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
            label="Dept"
            shortLabel="Dept"
            options={deptOptions}
            selectedValues={selectedDepts}
            onApply={(vals, isAll) => {
              setSelectedDepts(isAll ? [] : vals);
              setSelectedSubdepts([]);
              setSelectedCategories([]);
              setSelectedSubcategories([]);
              setSelectedItems([]);
            }}
          />

          <ExcelColumnFilter
            label="Subdept"
            shortLabel="Subdept"
            options={subdeptOptions}
            selectedValues={selectedSubdepts}
            onApply={(vals, isAll) => {
              setSelectedSubdepts(isAll ? [] : vals);
              setSelectedCategories([]);
              setSelectedSubcategories([]);
              setSelectedItems([]);
            }}
          />

          <ExcelColumnFilter
            label="Category"
            shortLabel="Cat"
            options={categoryOptions}
            selectedValues={selectedCategories}
            onApply={(vals, isAll) => {
              setSelectedCategories(isAll ? [] : vals);
              setSelectedSubcategories([]);
              setSelectedItems([]);
            }}
          />

          <ExcelColumnFilter
            label="Subcategory"
            shortLabel="Subcat"
            options={subcategoryOptions}
            selectedValues={selectedSubcategories}
            onApply={(vals, isAll) => {
              setSelectedSubcategories(isAll ? [] : vals);
              setSelectedItems([]);
            }}
          />

          <ExcelColumnFilter
            label="Tag"
            shortLabel="Tag"
            options={tagOptions}
            selectedValues={selectedTags}
            onApply={(vals, isAll) => setSelectedTags(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Status PB"
            shortLabel="PB"
            options={pbStatusOptions}
            selectedValues={selectedPbStatuses}
            onApply={(vals, isAll) => setSelectedPbStatuses(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Status Input"
            shortLabel="Input"
            options={fillStatusOptions}
            selectedValues={selectedFillStatus}
            onApply={(vals, isAll) => setSelectedFillStatus(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            label="Item"
            shortLabel="Item"
            options={itemOptions}
            selectedValues={selectedItems}
            widthClass="w-80"
            onApply={(vals, isAll) => setSelectedItems(isAll ? [] : vals)}
          />

          {hasActiveFilter && (
            <button
              type="button"
              onClick={resetAllFilters}
              className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#5E5CE6] hover:text-indigo-700 dark:text-indigo-400 dark:hover:text-indigo-300 px-1.5 py-1 cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Reset Filter</span>
            </button>
          )}
        </div>

        {/* Table Body */}
        {isLoading ? (
          <div className="py-16 flex items-center justify-center gap-2 text-xs text-slate-500">
            <Loader2 className="w-4 h-4 animate-spin text-[#5E5CE6]" />
            <span>Memuat data PKM &amp; Minor – MPKM...</span>
          </div>
        ) : (
          <div className="overflow-x-auto max-h-[64vh] overflow-y-auto">
            <table className="w-full text-xs border-collapse">
              <thead className="sticky top-0 z-20">
                {/* Group Header Row */}
                <tr className="text-[10px] font-bold uppercase tracking-wider border-b border-[#E8E2CC] dark:border-slate-700">
                  <th
                    colSpan={3}
                    className="sticky left-0 z-30 px-3 py-1.5 text-left bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 border-r border-[#E8E2CC] dark:border-slate-700"
                  >
                    Produk
                  </th>
                  <th
                    colSpan={4}
                    className="px-2 py-1.5 text-center bg-sky-50/90 dark:bg-slate-800/95 text-sky-800 dark:text-sky-300 border-r border-[#E8E2CC] dark:border-slate-700"
                  >
                    Data Master (Otomatis)
                  </th>
                  <th
                    colSpan={6}
                    className="px-2 py-1.5 text-center bg-amber-50/95 dark:bg-amber-950/40 text-amber-900 dark:text-amber-300 border-r border-[#E8E2CC] dark:border-slate-700"
                  >
                    Input / Exist (Upload &amp; Edit)
                  </th>
                  <th
                    colSpan={5}
                    className="px-2 py-1.5 text-center bg-indigo-50/95 dark:bg-indigo-950/50 text-[#5E5CE6] dark:text-indigo-300 border-r border-[#E8E2CC] dark:border-slate-700"
                  >
                    Saran Formula PKM Otomatis
                  </th>
                  <th
                    colSpan={3}
                    className="px-2 py-1.5 text-center bg-emerald-50/95 dark:bg-emerald-950/40 text-emerald-800 dark:text-emerald-300"
                  >
                    Auto PO (PB) &amp; Turnover
                  </th>
                </tr>

                {/* Column Header Row */}
                <tr className="text-[11px] font-bold bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                  <th className="sticky left-0 z-30 bg-[#FDF9EC] dark:bg-slate-900 px-3 py-2 text-left w-[96px] min-w-[96px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('itemCode')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Item Code</span>
                      {renderSortIcon('itemCode')}
                    </button>
                  </th>
                  <th className="sticky left-[96px] z-30 bg-[#FDF9EC] dark:bg-slate-900 px-3 py-2 text-left min-w-[210px] max-w-[250px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('itemName')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>Item Name</span>
                      {renderSortIcon('itemName')}
                    </button>
                  </th>
                  <th className="sticky left-[306px] z-30 bg-[#FDF9EC] dark:bg-slate-900 px-2 py-2 text-center w-[54px] min-w-[54px] border-r border-[#E8E2CC] dark:border-slate-700">
                    Tag
                  </th>

                  {/* Master Auto */}
                  <th className="px-2 py-2 text-right bg-sky-50/40 dark:bg-slate-900/90 min-w-[64px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('oh')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="On Hand (Stok Akhir Toko)"
                    >
                      <span>OH</span>
                      {renderSortIcon('oh')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right bg-sky-50/40 dark:bg-slate-900/90 min-w-[64px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('sales')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="Total Sales Qty Periode"
                    >
                      <span>Sales</span>
                      {renderSortIcon('sales')}
                    </button>
                  </th>
                  <th
                    className="px-2 py-2 text-center bg-sky-50/40 dark:bg-slate-900/90 min-w-[56px]"
                    title="Hari Out of Stock (otomatis dari Master Stock, bisa diubah manual)"
                  >
                    OOS
                  </th>
                  <th className="px-2 py-2 text-right bg-sky-50/40 dark:bg-slate-900/90 min-w-[68px] border-r border-[#E8E2CC] dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() => toggleSort('asq')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="ASQ = Total Sales / (HK - OOS)"
                    >
                      <span>ASQ</span>
                      {renderSortIcon('asq')}
                    </button>
                  </th>

                  {/* Editable Input / Exist */}
                  <th className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[66px]">
                    Minor
                  </th>
                  <th className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[70px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('mpkmExist')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                    >
                      <span>MPKM</span>
                      {renderSortIcon('mpkmExist')}
                    </button>
                  </th>
                  <th className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[60px]">
                    N+
                  </th>
                  <th
                    className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[56px]"
                    title="Lead Time (Hari)"
                  >
                    LT
                  </th>
                  <th
                    className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[56px]"
                    title="Safety Stock (Hari)"
                  >
                    SS
                  </th>
                  <th
                    className="px-1.5 py-2 text-center bg-amber-50/40 dark:bg-slate-900/90 min-w-[62px] border-r border-[#E8E2CC] dark:border-slate-700"
                    title="Minimal Display (Pcs) — MPKM wajib ≥ Mindis"
                  >
                    Mindis
                  </th>

                  {/* Saran Formula */}
                  <th
                    className="px-1.5 py-2 text-center bg-indigo-50/40 dark:bg-slate-900/90 min-w-[78px]"
                    title="Saran Minor (bisa diedit manual; otomatis = max(Mindis, ceil(ASQ × LT)))"
                  >
                    Saran Minor
                  </th>
                  <th className="px-2 py-2 text-right bg-indigo-50/40 dark:bg-slate-900/90 min-w-[94px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('saranMpkm')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="Saran MPKM = max(Mindis, ceil(ASQ × (LT + SS) + Minor))"
                    >
                      <span>Saran MPKM</span>
                      {renderSortIcon('saranMpkm')}
                    </button>
                  </th>
                  <th
                    className="px-2 py-2 text-right bg-indigo-50/40 dark:bg-slate-900/90 min-w-[66px]"
                    title="Saran N+ = (ASQ × Growth% × Hari Growth) + Mindis"
                  >
                    Saran N+
                  </th>
                  <th className="px-2 py-2 text-right bg-indigo-50/40 dark:bg-slate-900/90 min-w-[76px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('pkmExist')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="PKM Exist = PKM + N+"
                    >
                      <span>PKM Exist</span>
                      {renderSortIcon('pkmExist')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right bg-indigo-50/40 dark:bg-slate-900/90 min-w-[106px] border-r border-[#E8E2CC] dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() => toggleSort('rpMpkm')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="Rp. MPKM = PKM Exist × Harga Beli (HPP)"
                    >
                      <span>Rp. MPKM</span>
                      {renderSortIcon('rpMpkm')}
                    </button>
                  </th>

                  {/* Automatic PO & Turnover */}
                  <th className="px-2 py-2 text-right bg-emerald-50/40 dark:bg-slate-900/90 min-w-[122px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('pbQty')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="PB = PKM Exist - OH (sesuai kelipatan Minor & Tag Product)"
                    >
                      <span>PB (Order)</span>
                      {renderSortIcon('pbQty')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right bg-emerald-50/40 dark:bg-slate-900/90 min-w-[70px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('toDays')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="Turnover Item = On Hand / ASQ (hari)"
                    >
                      <span>TO (Hr)</span>
                      {renderSortIcon('toDays')}
                    </button>
                  </th>
                  <th className="px-2 py-2 text-right bg-emerald-50/40 dark:bg-slate-900/90 min-w-[82px]">
                    <button
                      type="button"
                      onClick={() => toggleSort('dsiMpkmDays')}
                      className="inline-flex items-center gap-1 hover:text-[#5E5CE6] cursor-pointer"
                      title="DSI MPKM = MPKM / ASQ (hari)"
                    >
                      <span>DSI MPKM</span>
                      {renderSortIcon('dsiMpkmDays')}
                    </button>
                  </th>
                </tr>
              </thead>

              <tbody className="divide-y divide-[#E8E2CC]/60 dark:divide-slate-800/80">
                {pageRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={21}
                      className="py-12 text-center text-xs text-slate-500 dark:text-slate-400"
                    >
                      Tidak ada item yang cocok dengan filter saat ini.
                    </td>
                  </tr>
                ) : (
                  pageRows.map((row) => {
                    const c = row.calc;
                    const toWarnLow =
                      c.toDays !== null && Number.isFinite(c.toDays) && c.toDays < row.effectiveLt;
                    const toWarnHigh =
                      c.toDays !== null && Number.isFinite(c.toDays) && c.toDays > 45;

                    return (
                      <tr
                        key={row.recordKey}
                        className="group hover:bg-[#FAF5E4]/50 dark:hover:bg-slate-800/45 transition-colors"
                      >
                        {/* Sticky 1: Item Code */}
                        <td className="sticky left-0 z-10 bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/95 px-3 py-2 font-mono-num font-semibold text-[#7A6A22] dark:text-[#F9A602] whitespace-nowrap">
                          {row.itemCode}
                        </td>

                        {/* Sticky 2: Item Name */}
                        <td className="sticky left-[96px] z-10 bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/95 px-3 py-2 max-w-[250px]">
                          <div
                            className="font-medium text-[#3B2314] dark:text-slate-100 truncate"
                            title={row.itemName}
                          >
                            {row.itemName}
                          </div>
                          <div className="text-[10px] text-slate-400 dark:text-slate-500 truncate">
                            {row.dept} · {row.baseUom}
                          </div>
                        </td>

                        {/* Sticky 3: Tag */}
                        <td className="sticky left-[306px] z-10 bg-white dark:bg-[#151C2C] group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/95 px-2 py-2 text-center border-r border-[#E8E2CC] dark:border-slate-800">
                          <span
                            title={
                              row.tagRule
                                ? `${row.tagRule.tag}: ${row.tagRule.description} (${row.tagRule.keterangan})`
                                : `Tag ${row.tag}`
                            }
                            className={`inline-flex items-center justify-center min-w-[26px] px-1.5 py-0.5 rounded-md border text-[10px] font-bold ${tagBadgeClass(
                              row.tag
                            )}`}
                          >
                            {row.tag}
                          </span>
                        </td>

                        {/* Master Auto: OH, Sales, OOS, ASQ */}
                        <td
                          className={`px-2 py-2 text-right font-mono-num font-semibold ${
                            row.oh <= 0
                              ? 'text-rose-600 dark:text-rose-400'
                              : 'text-slate-700 dark:text-slate-200'
                          }`}
                        >
                          {fmtInt(row.oh)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num text-slate-700 dark:text-slate-200">
                          {fmtInt(row.totalSalesQty)}
                        </td>
                        <td className="px-1 py-1.5 text-center">
                          <input
                            type="number"
                            min={0}
                            max={effectiveHk}
                            step={1}
                            value={
                              row.param.oosDays !== undefined && row.param.oosDays !== null
                                ? fmtInputNum(row.param.oosDays)
                                : ''
                            }
                            placeholder={String(row.autoOosDays)}
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'oosDays', e.target.value)}
                            className="w-11 h-7 px-1 text-center rounded-lg border border-transparent hover:border-slate-300 dark:hover:border-slate-600 focus:border-[#5E5CE6] bg-transparent focus:bg-white dark:focus:bg-slate-900 font-mono-num text-xs text-slate-700 dark:text-slate-200 placeholder:text-slate-400 focus:outline-none"
                          />
                        </td>
                        <td
                          className="px-2 py-2 text-right font-mono-num font-bold text-sky-700 dark:text-sky-300 border-r border-[#E8E2CC] dark:border-slate-800"
                          title={`Sales (${row.totalSalesQty}) ÷ (HK ${effectiveHk} − OOS ${row.effectiveOosDays} = ${c.effectiveDays} hr)${
                            c.asqSource === 'import' ? ' [ASQ Upload]' : ''
                          }`}
                        >
                          {fmtDecimal(c.asq, 2)}
                        </td>

                        {/* Editable Input / Exist: Minor, MPKM, N+, LT, SS, Mindis */}
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.minor)}
                            placeholder="-"
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'minor', e.target.value)}
                            className="w-14 h-7 px-1.5 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs font-semibold text-[#3B2314] dark:text-white focus:outline-none"
                          />
                        </td>
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.mpkm)}
                            placeholder="-"
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'mpkm', e.target.value)}
                            className="w-16 h-7 px-1.5 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs font-semibold text-[#3B2314] dark:text-white focus:outline-none"
                          />
                        </td>
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.nPlus)}
                            placeholder="0"
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'nPlus', e.target.value)}
                            className="w-13 h-7 px-1.5 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs text-[#3B2314] dark:text-slate-200 focus:outline-none"
                          />
                        </td>
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.leadTime)}
                            placeholder={String(activeSiteDefaults.leadTime)}
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'leadTime', e.target.value)}
                            className="w-12 h-7 px-1 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs text-[#3B2314] dark:text-slate-200 placeholder:text-slate-400 focus:outline-none"
                          />
                        </td>
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.safetyStock)}
                            placeholder={String(activeSiteDefaults.safetyStock)}
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'safetyStock', e.target.value)}
                            className="w-12 h-7 px-1 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs text-[#3B2314] dark:text-slate-200 placeholder:text-slate-400 focus:outline-none"
                          />
                        </td>
                        <td className="px-1 py-1.5 text-center bg-amber-50/20 dark:bg-amber-950/10 border-r border-[#E8E2CC] dark:border-slate-800">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={fmtInputNum(row.param.mindis)}
                            placeholder={String(activeSiteDefaults.mindis)}
                            disabled={!canEdit}
                            onChange={(e) => handleCellChange(row, 'mindis', e.target.value)}
                            className="w-13 h-7 px-1.5 text-right rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/80 focus:border-[#5E5CE6] bg-white/80 dark:bg-slate-900/70 font-mono-num text-xs text-[#3B2314] dark:text-slate-200 placeholder:text-slate-400 focus:outline-none"
                          />
                        </td>

                        {/* Saran Formula Otomatis: Saran Minor (Editable), Saran MPKM, Saran N+, PKM Exist, Rp. MPKM */}
                        <td className="px-1 py-1.5 text-center bg-indigo-50/20 dark:bg-indigo-950/15">
                          <input
                            type="number"
                            min={0}
                            step={1}
                            value={
                              row.param.saranMinorOverride !== undefined &&
                              row.param.saranMinorOverride !== null
                                ? fmtInputNum(row.param.saranMinorOverride)
                                : ''
                            }
                            placeholder={String(c.autoSaranMinor)}
                            disabled={!canEdit}
                            title={
                              c.isSaranMinorEdited
                                ? `Diedit manual (Auto: ${c.autoSaranMinor}). Kosongkan untuk kembali ke otomatis.`
                                : `Otomatis: ${c.autoSaranMinor} (ketik angka untuk mengubah Saran Minor)`
                            }
                            onChange={(e) =>
                              handleCellChange(row, 'saranMinorOverride', e.target.value)
                            }
                            className={`w-15 h-7 px-1.5 text-right rounded-lg border font-mono-num text-xs font-bold focus:outline-none focus:border-[#5E5CE6] ${
                              c.isSaranMinorEdited
                                ? 'border-[#5E5CE6] bg-indigo-50/80 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-200'
                                : 'border-indigo-200/80 dark:border-indigo-900/60 bg-white/80 dark:bg-slate-900/70 text-[#5E5CE6] dark:text-indigo-300 placeholder:text-[#5E5CE6]/80 dark:placeholder:text-indigo-300/80'
                            }`}
                          />
                        </td>
                        <td className="px-2 py-2 text-right bg-indigo-50/20 dark:bg-indigo-950/15">
                          <div className="inline-flex items-center justify-end gap-1.5">
                            <div className="text-right">
                              <div
                                className="font-mono-num font-bold text-[#5E5CE6] dark:text-indigo-300"
                                title={`Raw: ${c.saranMpkmRaw} = {${c.asq} × (${row.effectiveLt}+${row.effectiveSs})} + Minor | Min Mindis: ${row.effectiveMindis}`}
                              >
                                {fmtInt(c.saranMpkm)}
                              </div>
                              {c.mpkmDelta !== null && c.mpkmDelta !== 0 && (
                                <div
                                  className={`text-[10px] font-mono-num font-semibold leading-none ${
                                    c.mpkmDelta > 0
                                      ? 'text-emerald-600 dark:text-emerald-400'
                                      : 'text-amber-600 dark:text-amber-400'
                                  }`}
                                >
                                  {c.mpkmDelta > 0 ? `+${fmtDecimal(c.mpkmDelta, 1)}` : fmtDecimal(c.mpkmDelta, 1)}
                                </div>
                              )}
                            </div>
                            {canEdit && (
                              <button
                                type="button"
                                onClick={() => handleApplySuggestionRow(row)}
                                title="Terapkan Saran Minor, MPKM & N+ ke Exist"
                                className="opacity-0 group-hover:opacity-100 p-1 rounded-md bg-indigo-100 hover:bg-[#5E5CE6] text-[#5E5CE6] hover:text-white dark:bg-indigo-950 dark:text-indigo-300 dark:hover:bg-indigo-600 transition-all cursor-pointer"
                              >
                                <Check className="w-3 h-3" />
                              </button>
                            )}
                          </div>
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num font-semibold text-indigo-600 dark:text-indigo-300 bg-indigo-50/20 dark:bg-indigo-950/15">
                          {fmtInt(c.saranNPlus)}
                        </td>
                        <td className="px-2 py-2 text-right font-mono-num font-bold text-[#3B2314] dark:text-white bg-indigo-50/35 dark:bg-indigo-950/25">
                          {fmtDecimal(c.pkmExist, 1)}
                        </td>
                        <td
                          className="px-2 py-2 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-amber-300 bg-indigo-50/35 dark:bg-indigo-950/25 border-r border-[#E8E2CC] dark:border-slate-800 whitespace-nowrap"
                          title={`PKM (${c.pkmExist}) × Harga Beli (${formatIDR(row.hpp)})`}
                        >
                          {c.rpMpkm > 0 ? formatIDR(c.rpMpkm) : '-'}
                        </td>

                        {/* Auto PO (PB), TO (Hari), DSI MPKM */}
                        <td className="px-2 py-2 text-right bg-emerald-50/15 dark:bg-emerald-950/10">
                          <div className="flex flex-col items-end gap-0.5">
                            <span
                              className={`font-mono-num font-bold ${
                                c.pbQty > 0
                                  ? 'text-emerald-700 dark:text-emerald-300 text-xs'
                                  : 'text-slate-400 dark:text-slate-500'
                              }`}
                            >
                              {c.pbQty > 0 ? fmtInt(c.pbQty) : '0'}
                            </span>
                            <span
                              className={`inline-flex px-1.5 py-0.2 rounded-md border text-[9px] font-semibold whitespace-nowrap ${pbStatusBadgeClass(
                                c.pbStatus
                              )}`}
                            >
                              {c.pbStatusLabel}
                            </span>
                          </div>
                        </td>
                        <td
                          className={`px-2 py-2 text-right font-mono-num font-semibold bg-emerald-50/15 dark:bg-emerald-950/10 ${
                            toWarnLow
                              ? 'text-rose-600 dark:text-rose-400'
                              : toWarnHigh
                                ? 'text-amber-600 dark:text-amber-400'
                                : 'text-slate-700 dark:text-slate-200'
                          }`}
                        >
                          {c.toDays === null
                            ? '-'
                            : !Number.isFinite(c.toDays)
                              ? '∞'
                              : fmtDecimal(c.toDays, 1)}
                        </td>
                        <td
                          className="px-2 py-2 text-right font-mono-num font-semibold text-sky-700 dark:text-sky-300 bg-emerald-50/15 dark:bg-emerald-950/10 whitespace-nowrap"
                          title={`DSI MPKM = Saran MPKM (${c.saranMpkm}) ÷ ASQ (${c.asq})`}
                        >
                          {c.dsiMpkmDays === null
                            ? '-'
                            : !Number.isFinite(c.dsiMpkmDays)
                              ? '∞'
                              : `${fmtDecimal(c.dsiMpkmDays, 1)} hr`}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        )}

        {/* Pagination */}
        <div className="px-4 py-2.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/30 dark:bg-slate-900/60">
          <TablePagination
            currentPage={safePage}
            totalItems={filteredRows.length}
            pageSize={PAGE_SIZE}
            onPageChange={setPage}
            unitLabel="item"
          />
        </div>
      </div>

      {/* 6. IMPORT CONFIRMATION MODAL (No Native <select>) */}
      {importQueue && importQueue.length > 0 && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="w-full max-w-2xl rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden">
            <div className="px-5 py-3.5 bg-[#FAF5E4] dark:bg-slate-800/90 border-b border-[#E8E2CC] dark:border-slate-700 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Upload className="w-4 h-4 text-[#5E5CE6] dark:text-[#F9A602]" />
                <h3 className="text-sm font-bold text-[#3B2314] dark:text-white">
                  Konfirmasi Import Data Minor – MPKM
                </h3>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-indigo-100 dark:bg-indigo-950 text-[#5E5CE6] dark:text-indigo-300">
                  {importQueue.length} File
                </span>
              </div>
              <button
                type="button"
                onClick={() => setImportQueue(null)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-4 max-h-[70vh] overflow-y-auto">
              {/* Target Period & Mode */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 p-3 space-y-2">
                  <div className="text-[11px] font-bold text-[#5C4E0E] dark:text-slate-300">
                    Periode Target
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setImportPeriodYear((y) => y - 1)}
                      className="p-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 cursor-pointer"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="text-xs font-bold font-mono-num text-[#3B2314] dark:text-white">
                      {MONTHS_ID[importPeriodMonth - 1]} {importPeriodYear}
                    </span>
                    <button
                      type="button"
                      onClick={() => setImportPeriodYear((y) => y + 1)}
                      className="p-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 cursor-pointer"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                  <div className="grid grid-cols-6 gap-1">
                    {MONTHS_SHORT_ID.map((ml, i) => (
                      <button
                        key={ml}
                        type="button"
                        onClick={() => setImportPeriodMonth(i + 1)}
                        className={`py-1 rounded-lg text-[10px] font-semibold cursor-pointer ${
                          importPeriodMonth === i + 1
                            ? 'bg-[#5E5CE6] text-white'
                            : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300'
                        }`}
                      >
                        {ml}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 p-3 space-y-2">
                  <div className="text-[11px] font-bold text-[#5C4E0E] dark:text-slate-300">
                    Mode Import
                  </div>
                  <div className="flex gap-2">
                    <button
                      type="button"
                      onClick={() => setImportMode('merge')}
                      className={`flex-1 py-2 px-3 rounded-xl text-xs font-semibold border cursor-pointer ${
                        importMode === 'merge'
                          ? 'bg-indigo-50 dark:bg-indigo-950/60 border-[#5E5CE6] text-[#5E5CE6] dark:text-indigo-300'
                          : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-400'
                      }`}
                    >
                      Gabung / Update
                    </button>
                    <button
                      type="button"
                      onClick={() => setImportMode('replace')}
                      className={`flex-1 py-2 px-3 rounded-xl text-xs font-semibold border cursor-pointer ${
                        importMode === 'replace'
                          ? 'bg-rose-50 dark:bg-rose-950/60 border-rose-500 text-rose-700 dark:text-rose-300'
                          : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-400'
                      }`}
                    >
                      Ganti Periode Ini
                    </button>
                  </div>
                </div>
              </div>

              {/* Parsed Files Mapping List */}
              <div className="space-y-2.5">
                {importQueue.map((item, idx) => (
                  <div
                    key={`${item.parsed.fileName}-${idx}`}
                    className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4]/40 dark:bg-slate-800/50 p-3 space-y-2"
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <FileSpreadsheet className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0" />
                        <span className="text-xs font-bold text-[#3B2314] dark:text-white truncate">
                          {item.parsed.fileName}
                        </span>
                      </div>
                      <span className="px-2 py-0.5 rounded-full text-[10px] font-mono-num font-bold bg-emerald-100 dark:bg-emerald-950 text-emerald-700 dark:text-emerald-300">
                        {item.parsed.rows.length.toLocaleString('id-ID')} SKU
                      </span>
                    </div>

                    {item.parsed.format !== 'multi-store-template' && (
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">
                          Target Toko:
                        </span>
                        {allSiteColumns.map((s) => {
                          const selected = item.targetSiteId === s.siteId;
                          return (
                            <button
                              key={s.siteId}
                              type="button"
                              onClick={() =>
                                setImportQueue((prev) =>
                                  prev
                                    ? prev.map((q, qi) =>
                                        qi === idx
                                          ? { ...q, targetSiteId: s.siteId, targetSiteName: s.siteName }
                                          : q
                                      )
                                    : null
                                )
                              }
                              className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold border transition-colors cursor-pointer ${
                                selected
                                  ? 'bg-[#5E5CE6] border-[#5E5CE6] text-white'
                                  : 'bg-white dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300'
                              }`}
                            >
                              {s.shortLabel}
                            </button>
                          );
                        })}
                        {item.parsed.siteName &&
                          !allSiteColumns.some((s) => s.siteId === item.targetSiteId) && (
                            <span className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-100 dark:bg-amber-950 text-amber-800 dark:text-amber-300 border border-amber-300 dark:border-amber-800">
                              Site Baru: {item.targetSiteName}
                            </span>
                          )}
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>

            <div className="px-5 py-3 bg-slate-50 dark:bg-slate-800/70 border-t border-[#E8E2CC] dark:border-slate-700 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setImportQueue(null)}
                className="h-9 px-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={() => void handleConfirmImport()}
                disabled={isSaving}
                className="inline-flex items-center gap-1.5 h-9 px-4 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm disabled:opacity-60 cursor-pointer"
              >
                {isSaving ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <CheckCircle2 className="w-3.5 h-3.5" />
                )}
                <span>Terapkan Import</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
