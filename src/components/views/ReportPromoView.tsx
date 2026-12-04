import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Calendar,
  Check,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Filter,
  MinusSquare,
  PlusSquare,
  RotateCcw,
  Search,
  Store,
  Tag,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import { Branch, Product } from '../../types/retail';
import {
  MONTHS_ID,
  PPN_DIVISOR,
  SimulasiPromoPeriodData,
  TargetPlanningPeriodData,
  buildDefaultPromoPeriodData,
  computeProgramItemDerived,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
  loadPromoPeriodData,
  loadTargetPeriodData,
} from '../../utils/promoMerchEngine';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from '../../utils/gmMetrics';
import { deduplicateTransactions } from '../../utils/salesDedup';
import {
  encodeSelectedBranchIds,
  formatBranchSelectionLabel,
  isAllBranchesSelected,
  parseSelectedBranchIds,
} from '../../utils/branchFilter';
import { globalLoading } from '../../utils/globalLoading';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';

interface MetricBucket {
  qtyTarget: number;
  qtyLm: number;
  qtyLy: number;
  qtyActual: number;
  nsTarget: number;
  nsLm: number;
  nsLy: number;
  nsActual: number;
  dppTarget: number;
  dppLm: number;
  dppLy: number;
  dppActual: number;
  gpTarget: number;
  gpLm: number;
  gpLy: number;
  gpActual: number;
}

interface ComputedMetricBlock {
  target: number;
  lm: number;
  ly: number;
  actual: number;
  grthLmPct: number | null;
  grthLyPct: number | null;
  achPct: number | null;
}

interface ComputedMetrics {
  contPct: number;
  qty: ComputedMetricBlock;
  ns: ComputedMetricBlock;
  gp: ComputedMetricBlock;
  gm: ComputedMetricBlock;
  raw: MetricBucket;
}

interface PromoItemRow {
  key: string;
  itemCode: string;
  itemName: string;
  mechanism: string;
  metrics: ComputedMetrics;
}

interface MechanismRow {
  mechanism: string;
  isNonPromo: boolean;
  itemCount: number;
  metrics: ComputedMetrics;
  items: PromoItemRow[];
}

interface StoreMechanismRow {
  mechanism: string;
  isNonPromo: boolean;
  itemCount: number;
  metrics: ComputedMetrics;
  items: PromoItemRow[];
}

interface StorePromoRow {
  branchId: string;
  branchName: string;
  branchCode: string;
  mechanismCount: number;
  itemCount: number;
  metrics: ComputedMetrics;
  mechanisms: StoreMechanismRow[];
}

const NON_PROMO_LABEL = 'NON PROMO';
const EXPANDED_ITEMS_PAGE_STEP = 50;

function createEmptyBucket(): MetricBucket {
  return {
    qtyTarget: 0,
    qtyLm: 0,
    qtyLy: 0,
    qtyActual: 0,
    nsTarget: 0,
    nsLm: 0,
    nsLy: 0,
    nsActual: 0,
    dppTarget: 0,
    dppLm: 0,
    dppLy: 0,
    dppActual: 0,
    gpTarget: 0,
    gpLm: 0,
    gpLy: 0,
    gpActual: 0,
  };
}

function addBucket(target: MetricBucket, source: MetricBucket) {
  target.qtyTarget += source.qtyTarget;
  target.qtyLm += source.qtyLm;
  target.qtyLy += source.qtyLy;
  target.qtyActual += source.qtyActual;
  target.nsTarget += source.nsTarget;
  target.nsLm += source.nsLm;
  target.nsLy += source.nsLy;
  target.nsActual += source.nsActual;
  target.dppTarget += source.dppTarget;
  target.dppLm += source.dppLm;
  target.dppLy += source.dppLy;
  target.dppActual += source.dppActual;
  target.gpTarget += source.gpTarget;
  target.gpLm += source.gpLm;
  target.gpLy += source.gpLy;
  target.gpActual += source.gpActual;
}

function calcGrowthPct(actual: number, base: number): number | null {
  if (Math.abs(base) < 1e-6) {
    if (Math.abs(actual) < 1e-6) return null;
    return 100;
  }
  return ((actual - base) / Math.abs(base)) * 100;
}

function calcAchPct(actual: number, target: number): number | null {
  if (Math.abs(target) < 1e-6) return null;
  return (actual / target) * 100;
}

function finalizeMetrics(
  b: MetricBucket,
  totalNsBase: number,
  useTargetForCont: boolean
): ComputedMetrics {
  const gmTarget = computeWeightedGmPct(b.gpTarget, b.dppTarget);
  const gmLm = computeWeightedGmPct(b.gpLm, b.dppLm);
  const gmLy = computeWeightedGmPct(b.gpLy, b.dppLy);
  const gmActual = computeWeightedGmPct(b.gpActual, b.dppActual);

  const contNumerator = useTargetForCont ? b.nsTarget : b.nsActual;
  const contPct = totalNsBase > 0 ? (contNumerator / totalNsBase) * 100 : 0;

  return {
    contPct,
    qty: {
      target: b.qtyTarget,
      lm: b.qtyLm,
      ly: b.qtyLy,
      actual: b.qtyActual,
      grthLmPct: calcGrowthPct(b.qtyActual, b.qtyLm),
      grthLyPct: calcGrowthPct(b.qtyActual, b.qtyLy),
      achPct: calcAchPct(b.qtyActual, b.qtyTarget),
    },
    ns: {
      target: b.nsTarget,
      lm: b.nsLm,
      ly: b.nsLy,
      actual: b.nsActual,
      grthLmPct: calcGrowthPct(b.nsActual, b.nsLm),
      grthLyPct: calcGrowthPct(b.nsActual, b.nsLy),
      achPct: calcAchPct(b.nsActual, b.nsTarget),
    },
    gp: {
      target: b.gpTarget,
      lm: b.gpLm,
      ly: b.gpLy,
      actual: b.gpActual,
      grthLmPct: calcGrowthPct(b.gpActual, b.gpLm),
      grthLyPct: calcGrowthPct(b.gpActual, b.gpLy),
      achPct: calcAchPct(b.gpActual, b.gpTarget),
    },
    gm: {
      target: gmTarget,
      lm: gmLm,
      ly: gmLy,
      actual: gmActual,
      grthLmPct: b.dppLm > 0 || b.dppActual > 0 ? gmActual - gmLm : null,
      grthLyPct: b.dppLy > 0 || b.dppActual > 0 ? gmActual - gmLy : null,
      achPct: gmTarget > 0 ? (gmActual / gmTarget) * 100 : null,
    },
    raw: b,
  };
}

function getDaysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function buildIso(year: number, month: number, day: number): string {
  const clamped = Math.min(Math.max(1, day), getDaysInMonth(year, month));
  return `${year}-${String(month).padStart(2, '0')}-${String(clamped).padStart(2, '0')}`;
}

function formatDateID(iso: string): string {
  if (!iso || iso.length < 10) return '-';
  const [y, m, d] = iso.slice(0, 10).split('-');
  return `${d}/${m}/${y}`;
}

function shiftDays(iso: string, delta: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + delta));
  return dt.toISOString().slice(0, 10);
}

function formatQtyNum(v: number): string {
  if (!Number.isFinite(v) || Math.abs(v) < 0.005) return '-';
  return Math.round(v).toLocaleString('id-ID');
}

function formatMoneyNum(v: number, inMillion: boolean): string {
  if (!Number.isFinite(v) || Math.abs(v) < 0.5) return '-';
  if (inMillion) {
    const m = v / 1_000_000;
    return m.toLocaleString('id-ID', {
      minimumFractionDigits: Math.abs(m) < 10 ? 2 : 1,
      maximumFractionDigits: Math.abs(m) < 10 ? 2 : 1,
    });
  }
  return Math.round(v).toLocaleString('id-ID');
}

function formatPctVal(v: number | null, showSign = false, digits = 1): string {
  if (v === null || !Number.isFinite(v)) return '-';
  const sign = showSign && v > 0 ? '+' : '';
  return `${sign}${v.toLocaleString('id-ID', {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  })}%`;
}

function formatContVal(v: number): string {
  if (!Number.isFinite(v)) return '0,00%';
  return `${v.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function growthClass(v: number | null): string {
  if (v === null || !Number.isFinite(v) || Math.abs(v) < 0.005) {
    return 'text-[#7A6A22]/70 dark:text-slate-500';
  }
  return v >= 0
    ? 'text-slate-900 dark:text-emerald-400 font-semibold'
    : 'text-red-600 dark:text-rose-400 font-semibold';
}

function achClass(v: number | null): string {
  if (v === null || !Number.isFinite(v)) return 'text-[#7A6A22]/70 dark:text-slate-500';
  if (v >= 100) return 'text-slate-900 dark:text-emerald-400 font-bold';
  if (v >= 85) return 'text-amber-700 dark:text-amber-300 font-semibold';
  return 'text-red-600 dark:text-rose-400 font-semibold';
}

function normalizeStoreDisplayName(branch: Branch): string {
  return branch.name.replace(/^Outlet\s+/i, '').trim().toUpperCase();
}

const SUB_COL_LABELS = ['Target', 'LM', 'LY', 'Actual', 'Grth LM', 'Grth LY', 'Ach.'] as const;

export const ReportPromoView: React.FC = () => {
  const {
    products,
    branches,
    accessibleBranches,
    transactions,
    dailyStockSnapshots,
    targets: salesTargets,
    itemTargets,
    hijriCalendar,
    calendarComparisonMode,
    filters,
    currentUser,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? true;

  // Retail store branches only (exclude Warehouse/DC)
  const storeBranches = useMemo(
    () =>
      accessibleBranches.filter(
        (b) => b.category !== 'Warehouse' && !/^WH-/i.test(b.code)
      ),
    [accessibleBranches]
  );

  // Determine default Year / Month / Cut-off Date from transactions or reference date
  const initialDateParts = useMemo(() => {
    const ref = filters.customEndDate || REFERENCE_TODAY_ISO;
    const [y, m, d] = ref.split('-').map(Number);
    return {
      year: y || 2026,
      month: m || 11,
      day: d || 19,
    };
  }, [filters.customEndDate]);

  const [selectedYear, setSelectedYear] = useState<number>(initialDateParts.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialDateParts.month);
  const [cutOffISO, setCutOffISO] = useState<string>(() =>
    buildIso(initialDateParts.year, initialDateParts.month, initialDateParts.day)
  );
  const [displayInMillion, setDisplayInMillion] = useState<boolean>(false);

  // Branch filter (multi-select synced initially with global TopBar filter)
  const [branchFilterEncoded, setBranchFilterEncoded] = useState<string>(
    filters.selectedBranchId || 'all'
  );
  const [branchMenuOpen, setBranchMenuOpen] = useState(false);
  const branchMenuRef = useRef<HTMLDivElement | null>(null);

  // Mechanism & Search filters
  const [mechanismFilter, setMechanismFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');

  // Table 1 expand/collapse state
  const [expandedMechanisms, setExpandedMechanisms] = useState<Record<string, boolean>>({});
  const [expandedVisibleLimit, setExpandedVisibleLimit] = useState<Record<string, number>>({});

  // Table 2 ("Detail Sales per Toko") dedicated interactive filters & 3-level expand state
  const [storeTableMechanism, setStoreTableMechanism] = useState<string>('all');
  const [storeTableItemCode, setStoreTableItemCode] = useState<string>('all');
  const [expandedStores, setExpandedStores] = useState<Record<string, boolean>>({});
  const [expandedStoreMechs, setExpandedStoreMechs] = useState<Record<string, boolean>>({});
  const [expandedStoreMechLimit, setExpandedStoreMechLimit] = useState<Record<string, number>>({});

  // Keep cutOffISO aligned when Year or Month changes
  useEffect(() => {
    setCutOffISO((prev) => {
      const prevDay = Number(prev.slice(8, 10)) || getDaysInMonth(selectedYear, selectedMonth);
      return buildIso(selectedYear, selectedMonth, prevDay);
    });
  }, [selectedYear, selectedMonth]);

  // Sync branch dropdown close on outside click
  useEffect(() => {
    if (!branchMenuOpen) return;
    const onDown = (e: MouseEvent) => {
      if ((e.target as Element | null)?.closest?.('[data-col-filter-popover="true"]')) return;
      if (branchMenuRef.current && !branchMenuRef.current.contains(e.target as Node)) {
        setBranchMenuOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setBranchMenuOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [branchMenuOpen]);

  const periodKey = formatPeriodKey(selectedYear, selectedMonth);
  const [promoData, setPromoData] = useState<SimulasiPromoPeriodData | null>(null);
  const [targetData, setTargetData] = useState<TargetPlanningPeriodData | null>(null);

  // Load saved promo & target data for selected period
  useEffect(() => {
    let cancelled = false;
    const taskId = globalLoading.start('Memuat Report Promo...', 18);
    (async () => {
      try {
        const [loadedPromo, loadedTarget] = await Promise.all([
          loadPromoPeriodData(periodKey),
          loadTargetPeriodData(periodKey),
        ]);
        if (cancelled) return;
        if (loadedPromo && loadedPromo.programItems.length > 0) {
          setPromoData(loadedPromo);
        } else {
          setPromoData(
            buildDefaultPromoPeriodData(
              periodKey,
              shiftDays(cutOffISO, -29),
              cutOffISO,
              products,
              branches,
              transactions,
              dailyStockSnapshots
            )
          );
        }
        setTargetData(loadedTarget ?? null);
      } finally {
        globalLoading.finish(taskId);
      }
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [periodKey, products.length, branches.length]);

  const storeBranchIds = useMemo(() => storeBranches.map((b) => b.id), [storeBranches]);

  const allBranchesSelected = isAllBranchesSelected(branchFilterEncoded);

  const selectedBranchIds = useMemo(() => {
    const parsed = parseSelectedBranchIds(branchFilterEncoded);
    return parsed.length === 0 ? storeBranchIds : parsed;
  }, [branchFilterEncoded, storeBranchIds]);

  const selectedBranchSet = useMemo(() => new Set(selectedBranchIds), [selectedBranchIds]);

  const toggleBranchSelection = (branchId: string) => {
    if (allBranchesSelected) {
      setBranchFilterEncoded(branchId);
      return;
    }
    const next = selectedBranchSet.has(branchId)
      ? selectedBranchIds.filter((id) => id !== branchId)
      : [...selectedBranchIds, branchId];
    setBranchFilterEncoded(encodeSelectedBranchIds(next, storeBranchIds));
  };

  // Indexes for fast product lookup
  const productIndex = useMemo(() => {
    const exactMap = new Map<string, Product>();
    const looseMap = new Map<string, Product>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const ex = normalizeItemCodeExact(p.itemCode);
      const lo = normalizeItemCodeLoose(p.itemCode);
      if (ex) exactMap.set(ex, p);
      if (lo && !looseMap.has(lo)) looseMap.set(lo, p);
      const skuEx = normalizeItemCodeExact(p.sku);
      if (skuEx && !exactMap.has(skuEx)) exactMap.set(skuEx, p);
    }
    return { exactMap, looseMap };
  }, [products]);

  // Hijriyah LY lookup map (Masehi ISO -> LY Masehi ISO)
  const hijriLyByMasehi = useMemo(() => {
    const map = new Map<string, string>();
    for (let i = 0; i < hijriCalendar.length; i++) {
      const entry = hijriCalendar[i];
      if (entry.masehiISO && entry.lyMasehiISO) {
        map.set(entry.masehiISO, entry.lyMasehiISO);
      }
    }
    return map;
  }, [hijriCalendar]);

  // Build date sets for Actual, LM, and LY (MTD from day 1 through cutOffDay)
  const dateWindows = useMemo(() => {
    const cutDay = Math.min(
      Math.max(1, Number(cutOffISO.slice(8, 10)) || getDaysInMonth(selectedYear, selectedMonth)),
      getDaysInMonth(selectedYear, selectedMonth)
    );

    const actualStart = buildIso(selectedYear, selectedMonth, 1);
    const actualEnd = buildIso(selectedYear, selectedMonth, cutDay);

    const lmYear = selectedMonth === 1 ? selectedYear - 1 : selectedYear;
    const lmMonth = selectedMonth === 1 ? 12 : selectedMonth - 1;
    const lmStart = buildIso(lmYear, lmMonth, 1);
    const lmEnd = buildIso(lmYear, lmMonth, cutDay);

    const lyYear = selectedYear - 1;
    const lyStartMasehi = buildIso(lyYear, selectedMonth, 1);
    const lyEndMasehi = buildIso(lyYear, selectedMonth, cutDay);

    const lyDatesSet = new Set<string>();
    if (calendarComparisonMode === 'hijriyah' && hijriLyByMasehi.size > 0) {
      for (let d = 1; d <= cutDay; d++) {
        const iso = buildIso(selectedYear, selectedMonth, d);
        const mapped = hijriLyByMasehi.get(iso);
        if (mapped) {
          lyDatesSet.add(mapped);
        } else {
          lyDatesSet.add(buildIso(lyYear, selectedMonth, d));
        }
      }
    }

    return {
      cutDay,
      daysInMonth: getDaysInMonth(selectedYear, selectedMonth),
      actualStart,
      actualEnd,
      lmStart,
      lmEnd,
      lyStartMasehi,
      lyEndMasehi,
      useHijriLySet: calendarComparisonMode === 'hijriyah' && lyDatesSet.size > 0,
      lyDatesSet,
    };
  }, [selectedYear, selectedMonth, cutOffISO, calendarComparisonMode, hijriLyByMasehi]);

  // Promo Mechanism Assignment Map (SKU exact/loose -> Mechanism Name & Target Metrics)
  const promoRegistry = useMemo(() => {
    const programById = new Map<string, string>();
    const mechanismOrder: string[] = [NON_PROMO_LABEL];
    const mechSeen = new Set<string>([NON_PROMO_LABEL]);

    const promoByCodeExact = new Map<
      string,
      {
        mechanism: string;
        itemCode: string;
        itemName: string;
        targetQty: number;
        targetNs: number;
        targetDpp: number;
        targetGp: number;
      }
    >();
    const promoByCodeLoose = new Map<string, string>();

    if (promoData) {
      promoData.programs.forEach((p) => {
        const name = p.namaProgram.trim().toUpperCase() || 'PROGRAM PROMO';
        programById.set(p.id, name);
        if (!mechSeen.has(name)) {
          mechSeen.add(name);
          mechanismOrder.push(name);
        }
      });

      const progLookup = new Map(promoData.programs.map((p) => [p.id, p]));
      const prodLookupLower = new Map<string, Product>();
      products.forEach((p) => prodLookupLower.set(p.itemCode.trim().toLowerCase(), p));

      promoData.programItems.forEach((item) => {
        const derived = computeProgramItemDerived(
          item,
          progLookup.get(item.programId),
          prodLookupLower
        );
        const mechName =
          programById.get(item.programId) ||
          derived.namaProgram.trim().toUpperCase() ||
          'PROGRAM PROMO';
        if (!mechSeen.has(mechName)) {
          mechSeen.add(mechName);
          mechanismOrder.push(mechName);
        }
        const ex = normalizeItemCodeExact(item.itemCode);
        const lo = normalizeItemCodeLoose(item.itemCode);
        const existing = promoByCodeExact.get(ex);
        if (existing) {
          existing.targetQty += derived.targetQty;
          existing.targetNs += derived.targetNs;
          existing.targetDpp += derived.targetDpp;
          existing.targetGp += derived.targetGp;
        } else {
          promoByCodeExact.set(ex, {
            mechanism: mechName,
            itemCode: item.itemCode.trim(),
            itemName: item.itemName.trim(),
            targetQty: derived.targetQty,
            targetNs: derived.targetNs,
            targetDpp: derived.targetDpp,
            targetGp: derived.targetGp,
          });
        }
        if (lo && !promoByCodeLoose.has(lo)) {
          promoByCodeLoose.set(lo, ex);
        }
      });
    }

    return { mechanismOrder, promoByCodeExact, promoByCodeLoose };
  }, [promoData, products]);

  // Core Aggregation Engine: builds unified item × store buckets so Table 1 and Table 2 reconcile 100%
  const reportCore = useMemo(() => {
    const dedupedTxs = deduplicateTransactions(transactions);
    const activeStoreIds = new Set(storeBranches.map((b) => b.id));

    // Branch weight shares for distributing item-level promo/planning targets accurately across stores
    const branchWeightById = new Map<string, number>();
    let totalBranchWeight = 0;
    storeBranches.forEach((b) => {
      const st = salesTargets.find((t) => t.branchId === b.id);
      const weight = st && st.dailySpdTarget > 0 ? st.dailySpdTarget : 1_000_000;
      branchWeightById.set(b.id, weight);
      totalBranchWeight += weight;
    });
    if (totalBranchWeight <= 0) totalBranchWeight = Math.max(1, storeBranches.length);

    const getBranchShare = (branchId: string): number =>
      (branchWeightById.get(branchId) ?? 0) / totalBranchWeight;

    // Master structure: itemKey -> { itemCode, itemName, mechanism, byBranch: Map<branchId, MetricBucket> }
    const itemStoreMap = new Map<
      string,
      {
        itemCode: string;
        itemName: string;
        mechanism: string;
        byBranch: Map<string, MetricBucket>;
      }
    >();

    const ensureItemBranchBucket = (
      rawItemCode: string,
      rawItemName: string,
      branchId: string
    ): MetricBucket => {
      const ex = normalizeItemCodeExact(rawItemCode);
      const lo = normalizeItemCodeLoose(rawItemCode);
      const promoExactKey = promoRegistry.promoByCodeExact.has(ex)
        ? ex
        : promoRegistry.promoByCodeLoose.get(lo);
      const promoMeta = promoExactKey
        ? promoRegistry.promoByCodeExact.get(promoExactKey)
        : undefined;
      const prod =
        productIndex.exactMap.get(ex) ?? productIndex.looseMap.get(lo);

      const canonicalKey = promoExactKey || ex || lo || rawItemCode.trim().toUpperCase();
      const mechanism = promoMeta ? promoMeta.mechanism : NON_PROMO_LABEL;
      const displayCode = promoMeta?.itemCode || prod?.itemCode || rawItemCode.trim();
      const displayName =
        promoMeta?.itemName || prod?.name || rawItemName.trim() || displayCode;

      let entry = itemStoreMap.get(canonicalKey);
      if (!entry) {
        entry = {
          itemCode: displayCode,
          itemName: displayName,
          mechanism,
          byBranch: new Map<string, MetricBucket>(),
        };
        itemStoreMap.set(canonicalKey, entry);
      }
      let bucket = entry.byBranch.get(branchId);
      if (!bucket) {
        bucket = createEmptyBucket();
        entry.byBranch.set(branchId, bucket);
      }
      return bucket;
    };

    // 1. Aggregate Actual, LM, LY from deduplicated transactions (non-Retur)
    for (let i = 0; i < dedupedTxs.length; i++) {
      const tx = dedupedTxs[i];
      if (tx.status === 'Retur') continue;
      if (!activeStoreIds.has(tx.branchId)) continue;

      const d = tx.dateISO.slice(0, 10);
      const isActual = d >= dateWindows.actualStart && d <= dateWindows.actualEnd;
      const isLm = d >= dateWindows.lmStart && d <= dateWindows.lmEnd;
      const isLy = dateWindows.useHijriLySet
        ? dateWindows.lyDatesSet.has(d)
        : d >= dateWindows.lyStartMasehi && d <= dateWindows.lyEndMasehi;

      if (!isActual && !isLm && !isLy) continue;

      for (let j = 0; j < tx.items.length; j++) {
        const line = tx.items[j];
        const qty = Number(line.qty) || 0;
        const ex = normalizeItemCodeExact(line.itemCode);
        const lo = normalizeItemCodeLoose(line.itemCode);
        const prod = productIndex.exactMap.get(ex) ?? productIndex.looseMap.get(lo);
        const { costPrice, hasDailyCost } = resolveProductDailyCost(prod, d);
        const { ns, gp } = resolveLineNsAndGp(line, costPrice, hasDailyCost);
        const dpp = ns;
        const bucket = ensureItemBranchBucket(line.itemCode, line.productName, tx.branchId);

        if (isActual) {
          bucket.qtyActual += qty;
          bucket.nsActual += ns;
          bucket.dppActual += dpp;
          bucket.gpActual += gp;
        }
        if (isLm) {
          bucket.qtyLm += qty;
          bucket.nsLm += ns;
          bucket.dppLm += dpp;
          bucket.gpLm += gp;
        }
        if (isLy) {
          bucket.qtyLy += qty;
          bucket.nsLy += ns;
          bucket.dppLy += dpp;
          bucket.gpLy += gp;
        }
      }
    }

    // 2. Apply Promo Item Targets from Simulasi Promo (pro-rated to MTD cut-off ratio & distributed by store share)
    const mtdRatio = dateWindows.cutDay / Math.max(1, dateWindows.daysInMonth);
    promoRegistry.promoByCodeExact.forEach((meta) => {
      storeBranches.forEach((br) => {
        const share = getBranchShare(br.id);
        const bucket = ensureItemBranchBucket(meta.itemCode, meta.itemName, br.id);
        bucket.qtyTarget += meta.targetQty * mtdRatio * share;
        bucket.nsTarget += meta.targetNs * mtdRatio * share;
        bucket.dppTarget += meta.targetDpp * mtdRatio * share;
        bucket.gpTarget += meta.targetGp * mtdRatio * share;
      });
    });

    // 3. Apply Non-Promo Targets from Target Planning (if saved) or Master Item Targets or Store Baseline
    const nonPromoTargetAssigned = new Set<string>();
    if (targetData) {
      const sameStoreBranches = storeBranches.filter((b) => b.storeType !== 'New Store');
      const newStoreBranches = storeBranches.filter((b) => b.storeType === 'New Store');

      const distributeScopeItems = (
        scopeItems: TargetPlanningPeriodData['sameStore']['items'],
        scopeBranches: Branch[]
      ) => {
        const activeBranches = scopeBranches.length > 0 ? scopeBranches : storeBranches;
        let scopeWeight = 0;
        activeBranches.forEach((b) => {
          scopeWeight += branchWeightById.get(b.id) ?? 1;
        });
        if (scopeWeight <= 0) scopeWeight = Math.max(1, activeBranches.length);

        scopeItems.forEach((it) => {
          const ex = normalizeItemCodeExact(it.itemCode);
          const lo = normalizeItemCodeLoose(it.itemCode);
          if (promoRegistry.promoByCodeExact.has(ex) || promoRegistry.promoByCodeLoose.has(lo)) {
            return;
          }
          const tQty = Math.max(0, Number(it.targetQty) || 0);
          const tPrice = Math.max(0, Number(it.unitPrice) || 0);
          const tHpp = Math.max(0, Number(it.hpp) || 0);
          const tNs = tQty * tPrice;
          const tDpp = tNs / PPN_DIVISOR;
          const tGp = tDpp - tQty * tHpp;
          if (tQty <= 0 && tNs <= 0) return;

          nonPromoTargetAssigned.add(ex);
          activeBranches.forEach((br) => {
            const share = (branchWeightById.get(br.id) ?? 1) / scopeWeight;
            const bucket = ensureItemBranchBucket(it.itemCode, it.itemName, br.id);
            bucket.qtyTarget += tQty * mtdRatio * share;
            bucket.nsTarget += tNs * mtdRatio * share;
            bucket.dppTarget += tDpp * mtdRatio * share;
            bucket.gpTarget += tGp * mtdRatio * share;
          });
        });
      };

      distributeScopeItems(targetData.sameStore.items, sameStoreBranches);
      distributeScopeItems(targetData.newStore.items, newStoreBranches);
    }

    // Fallback: Master Item Targets for non-promo items not covered by Target Planning
    if (nonPromoTargetAssigned.size === 0 && itemTargets.length > 0) {
      itemTargets.forEach((it) => {
        const ex = normalizeItemCodeExact(it.itemCode);
        const lo = normalizeItemCodeLoose(it.itemCode);
        if (promoRegistry.promoByCodeExact.has(ex) || promoRegistry.promoByCodeLoose.has(lo)) return;
        const prod = productIndex.exactMap.get(ex) ?? productIndex.looseMap.get(lo);
        const unitSell = prod?.sellPrice && prod.sellPrice > 0 ? prod.sellPrice * PPN_DIVISOR : 25000;
        const targetBranches =
          it.branchId === 'all'
            ? storeBranches
            : storeBranches.filter((b) => b.id === it.branchId);
        if (targetBranches.length === 0) return;
        const tNs = Math.max(0, Number(it.targetNs) || 0) * mtdRatio;
        const tDpp = tNs / PPN_DIVISOR;
        const tGp =
          it.targetGp > 0
            ? it.targetGp * mtdRatio
            : tDpp * ((Number(it.targetGmPct) || 30) / 100);
        const tQty = unitSell > 0 ? tNs / unitSell : 0;
        nonPromoTargetAssigned.add(ex);

        let localWeight = 0;
        targetBranches.forEach((b) => {
          localWeight += branchWeightById.get(b.id) ?? 1;
        });
        targetBranches.forEach((br) => {
          const share = localWeight > 0 ? (branchWeightById.get(br.id) ?? 1) / localWeight : 1 / targetBranches.length;
          const bucket = ensureItemBranchBucket(it.itemCode, prod?.name || it.itemCode, br.id);
          bucket.qtyTarget += tQty * share;
          bucket.nsTarget += tNs * share;
          bucket.dppTarget += tDpp * share;
          bucket.gpTarget += tGp * share;
        });
      });
    }

    // Final fallback for Non-Promo items with actual/LM/LY sales that still have 0 target:
    // anchor target gently to 110% of LM or LY (or Actual if neither exists) so Ach. is always meaningful
    itemStoreMap.forEach((entry) => {
      if (entry.mechanism !== NON_PROMO_LABEL) return;
      entry.byBranch.forEach((bucket) => {
        if (bucket.nsTarget > 0 || bucket.qtyTarget > 0) return;
        const baseQty = bucket.qtyLm || bucket.qtyLy || bucket.qtyActual;
        const baseNs = bucket.nsLm || bucket.nsLy || bucket.nsActual;
        const baseDpp = bucket.dppLm || bucket.dppLy || bucket.dppActual;
        const baseGp = bucket.gpLm || bucket.gpLy || bucket.gpActual;
        if (baseNs > 0 || baseQty > 0) {
          bucket.qtyTarget = baseQty * 1.1;
          bucket.nsTarget = baseNs * 1.1;
          bucket.dppTarget = baseDpp * 1.1;
          bucket.gpTarget = baseGp * 1.1;
        }
      });
    });

    return { itemStoreMap };
  }, [
    transactions,
    storeBranches,
    salesTargets,
    promoRegistry,
    productIndex,
    dateWindows,
    targetData,
    itemTargets,
  ]);

  // All available mechanisms for dropdowns
  const allMechanisms = useMemo(() => {
    const set = new Set<string>(promoRegistry.mechanismOrder);
    reportCore.itemStoreMap.forEach((entry) => set.add(entry.mechanism));
    const list = Array.from(set);
    list.sort((a, b) => {
      if (a === NON_PROMO_LABEL) return -1;
      if (b === NON_PROMO_LABEL) return 1;
      return a.localeCompare(b);
    });
    return list;
  }, [promoRegistry.mechanismOrder, reportCore.itemStoreMap]);

  // Build Table 1: Rekap & Detail Per Mekanisme Promo (respecting top filters: branch, mechanism, search)
  const table1Data = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const mechMap = new Map<
      string,
      {
        bucket: MetricBucket;
        items: Array<{
          key: string;
          itemCode: string;
          itemName: string;
          mechanism: string;
          bucket: MetricBucket;
        }>;
      }
    >();

    // Pre-seed configured mechanisms so even 0-actual active programs remain visible when not filtered out
    allMechanisms.forEach((m) => {
      if (mechanismFilter !== 'all' && m !== mechanismFilter) return;
      mechMap.set(m, { bucket: createEmptyBucket(), items: [] });
    });

    reportCore.itemStoreMap.forEach((entry, key) => {
      if (mechanismFilter !== 'all' && entry.mechanism !== mechanismFilter) return;

      if (q) {
        const hit =
          entry.mechanism.toLowerCase().includes(q) ||
          entry.itemCode.toLowerCase().includes(q) ||
          entry.itemName.toLowerCase().includes(q);
        if (!hit) return;
      }

      const agg = createEmptyBucket();
      entry.byBranch.forEach((branchBucket, branchId) => {
        if (!selectedBranchSet.has(branchId)) return;
        addBucket(agg, branchBucket);
      });

      const hasAnyValue =
        agg.qtyTarget > 0 ||
        agg.qtyLm > 0 ||
        agg.qtyLy > 0 ||
        agg.qtyActual > 0 ||
        agg.nsTarget > 0 ||
        agg.nsLm > 0 ||
        agg.nsLy > 0 ||
        agg.nsActual > 0;
      if (!hasAnyValue) return;

      let group = mechMap.get(entry.mechanism);
      if (!group) {
        group = { bucket: createEmptyBucket(), items: [] };
        mechMap.set(entry.mechanism, group);
      }
      addBucket(group.bucket, agg);
      group.items.push({
        key,
        itemCode: entry.itemCode,
        itemName: entry.itemName,
        mechanism: entry.mechanism,
        bucket: agg,
      });
    });

    const grandBucket = createEmptyBucket();
    mechMap.forEach((grp) => addBucket(grandBucket, grp.bucket));

    const useTargetForCont = grandBucket.nsActual <= 0;
    const totalNsBase = useTargetForCont ? grandBucket.nsTarget : grandBucket.nsActual;

    const rows: MechanismRow[] = [];
    mechMap.forEach((grp, mechanism) => {
      if (q && grp.items.length === 0 && !mechanism.toLowerCase().includes(q)) return;
      const itemsSorted: PromoItemRow[] = grp.items
        .sort((a, b) => b.bucket.nsActual - a.bucket.nsActual || b.bucket.nsTarget - a.bucket.nsTarget)
        .map((it) => ({
          key: it.key,
          itemCode: it.itemCode,
          itemName: it.itemName,
          mechanism: it.mechanism,
          metrics: finalizeMetrics(it.bucket, totalNsBase, useTargetForCont),
        }));

      rows.push({
        mechanism,
        isNonPromo: mechanism === NON_PROMO_LABEL,
        itemCount: itemsSorted.length,
        metrics: finalizeMetrics(grp.bucket, totalNsBase, useTargetForCont),
        items: itemsSorted,
      });
    });

    rows.sort((a, b) => {
      if (a.isNonPromo) return -1;
      if (b.isNonPromo) return 1;
      return b.metrics.ns.actual - a.metrics.ns.actual || a.mechanism.localeCompare(b.mechanism);
    });

    const totalMetrics = finalizeMetrics(grandBucket, totalNsBase, useTargetForCont);

    return { rows, totalMetrics };
  }, [allMechanisms, mechanismFilter, searchQuery, reportCore.itemStoreMap, selectedBranchSet]);

  // Available items for Table 2's Item Promo dropdown (filtered by storeTableMechanism)
  const storeTableItemOptions = useMemo(() => {
    const list: Array<{ itemCode: string; itemName: string; mechanism: string }> = [];
    reportCore.itemStoreMap.forEach((entry) => {
      if (storeTableMechanism !== 'all' && entry.mechanism !== storeTableMechanism) return;
      list.push({
        itemCode: entry.itemCode,
        itemName: entry.itemName,
        mechanism: entry.mechanism,
      });
    });
    list.sort((a, b) => a.itemName.localeCompare(b.itemName));
    return list;
  }, [reportCore.itemStoreMap, storeTableMechanism]);

  // Build Table 2: Detail Sales per Toko (3-level hierarchy: Toko -> Mekanisme Promo -> Per Item)
  const table2Data = useMemo(() => {
    const visibleBranches = storeBranches.filter((b) => selectedBranchSet.has(b.id));
    const branchTree = new Map<
      string,
      {
        bucket: MetricBucket;
        mechMap: Map<
          string,
          {
            bucket: MetricBucket;
            items: Array<{
              key: string;
              itemCode: string;
              itemName: string;
              mechanism: string;
              bucket: MetricBucket;
            }>;
          }
        >;
      }
    >();

    visibleBranches.forEach((b) =>
      branchTree.set(b.id, { bucket: createEmptyBucket(), mechMap: new Map() })
    );

    // Effective mechanism filter combines Table 2 selector (or falls back to top mechanismFilter if Table 2 is 'all')
    const effMechanism =
      storeTableMechanism !== 'all'
        ? storeTableMechanism
        : mechanismFilter !== 'all'
          ? mechanismFilter
          : 'all';

    reportCore.itemStoreMap.forEach((entry, key) => {
      if (effMechanism !== 'all' && entry.mechanism !== effMechanism) return;
      if (storeTableItemCode !== 'all' && entry.itemCode !== storeTableItemCode) return;

      entry.byBranch.forEach((bBucket, branchId) => {
        const node = branchTree.get(branchId);
        if (!node) return;
        const hasAnyValue =
          bBucket.qtyTarget > 0 ||
          bBucket.qtyLm > 0 ||
          bBucket.qtyLy > 0 ||
          bBucket.qtyActual > 0 ||
          bBucket.nsTarget > 0 ||
          bBucket.nsLm > 0 ||
          bBucket.nsLy > 0 ||
          bBucket.nsActual > 0;
        if (!hasAnyValue) return;

        addBucket(node.bucket, bBucket);
        let mechGroup = node.mechMap.get(entry.mechanism);
        if (!mechGroup) {
          mechGroup = { bucket: createEmptyBucket(), items: [] };
          node.mechMap.set(entry.mechanism, mechGroup);
        }
        addBucket(mechGroup.bucket, bBucket);
        mechGroup.items.push({
          key,
          itemCode: entry.itemCode,
          itemName: entry.itemName,
          mechanism: entry.mechanism,
          bucket: bBucket,
        });
      });
    });

    const grandBucket = createEmptyBucket();
    branchTree.forEach((node) => addBucket(grandBucket, node.bucket));
    const useTargetForCont = grandBucket.nsActual <= 0;
    const totalNsBase = useTargetForCont ? grandBucket.nsTarget : grandBucket.nsActual;

    const rows: StorePromoRow[] = visibleBranches
      .map((br) => {
        const node = branchTree.get(br.id);
        const nodeBucket = node?.bucket ?? createEmptyBucket();

        const mechanisms: StoreMechanismRow[] = [];
        let totalStoreItems = 0;

        node?.mechMap.forEach((mGrp, mechanism) => {
          const itemsSorted: PromoItemRow[] = mGrp.items
            .sort(
              (a, b) =>
                b.bucket.nsActual - a.bucket.nsActual ||
                b.bucket.nsTarget - a.bucket.nsTarget ||
                a.itemName.localeCompare(b.itemName)
            )
            .map((it) => ({
              key: it.key,
              itemCode: it.itemCode,
              itemName: it.itemName,
              mechanism: it.mechanism,
              metrics: finalizeMetrics(it.bucket, totalNsBase, useTargetForCont),
            }));
          totalStoreItems += itemsSorted.length;

          mechanisms.push({
            mechanism,
            isNonPromo: mechanism === NON_PROMO_LABEL,
            itemCount: itemsSorted.length,
            metrics: finalizeMetrics(mGrp.bucket, totalNsBase, useTargetForCont),
            items: itemsSorted,
          });
        });

        mechanisms.sort((a, b) => {
          if (a.isNonPromo) return -1;
          if (b.isNonPromo) return 1;
          return b.metrics.ns.actual - a.metrics.ns.actual || a.mechanism.localeCompare(b.mechanism);
        });

        return {
          branchId: br.id,
          branchName: normalizeStoreDisplayName(br),
          branchCode: br.code,
          mechanismCount: mechanisms.length,
          itemCount: totalStoreItems,
          metrics: finalizeMetrics(nodeBucket, totalNsBase, useTargetForCont),
          mechanisms,
        };
      })
      .sort(
        (a, b) => b.metrics.ns.actual - a.metrics.ns.actual || a.branchName.localeCompare(b.branchName)
      );

    const totalMetrics = finalizeMetrics(grandBucket, totalNsBase, useTargetForCont);
    return { rows, totalMetrics, effMechanism };
  }, [
    storeBranches,
    selectedBranchSet,
    storeTableMechanism,
    mechanismFilter,
    storeTableItemCode,
    reportCore.itemStoreMap,
  ]);

  // Expand / Collapse helpers — Table 1
  const toggleMechanismExpand = (mech: string) => {
    setExpandedMechanisms((prev) => ({ ...prev, [mech]: !prev[mech] }));
  };

  const allExpanded =
    table1Data.rows.length > 0 &&
    table1Data.rows.every((r) => Boolean(expandedMechanisms[r.mechanism]));

  const handleToggleExpandAll = () => {
    if (allExpanded) {
      setExpandedMechanisms({});
    } else {
      const next: Record<string, boolean> = {};
      table1Data.rows.forEach((r) => {
        next[r.mechanism] = true;
      });
      setExpandedMechanisms(next);
    }
  };

  // Expand / Collapse helpers — Table 2 (Toko -> Mekanisme Promo -> Per Item)
  const toggleStoreExpand = (branchId: string) => {
    setExpandedStores((prev) => ({ ...prev, [branchId]: !prev[branchId] }));
  };

  const toggleStoreMechExpand = (branchId: string, mechanism: string) => {
    const compositeKey = `${branchId}::${mechanism}`;
    setExpandedStoreMechs((prev) => ({ ...prev, [compositeKey]: !prev[compositeKey] }));
  };

  const allStoresExpanded =
    table2Data.rows.length > 0 &&
    table2Data.rows.every((s) => Boolean(expandedStores[s.branchId]));

  const handleToggleExpandAllStores = () => {
    if (allStoresExpanded) {
      setExpandedStores({});
      setExpandedStoreMechs({});
    } else {
      const nextStores: Record<string, boolean> = {};
      table2Data.rows.forEach((s) => {
        nextStores[s.branchId] = true;
      });
      setExpandedStores(nextStores);
    }
  };

  // Export Handlers (Excel & CSV)
  const buildFlatExportRow = (
    label: string,
    subCode: string,
    subName: string,
    m: ComputedMetrics
  ): Record<string, string | number> => ({
    'Mekanisme / Toko': label,
    'Item Code': subCode,
    'Item Name': subName,
    'CONT (%)': Number(m.contPct.toFixed(2)),
    'QTY Target': Math.round(m.qty.target),
    'QTY LM': Math.round(m.qty.lm),
    'QTY LY': Math.round(m.qty.ly),
    'QTY Actual': Math.round(m.qty.actual),
    'QTY Grth LM (%)': m.qty.grthLmPct !== null ? Number(m.qty.grthLmPct.toFixed(2)) : '',
    'QTY Grth LY (%)': m.qty.grthLyPct !== null ? Number(m.qty.grthLyPct.toFixed(2)) : '',
    'QTY Ach (%)': m.qty.achPct !== null ? Number(m.qty.achPct.toFixed(2)) : '',
    'NS Target': Math.round(m.ns.target),
    'NS LM': Math.round(m.ns.lm),
    'NS LY': Math.round(m.ns.ly),
    'NS Actual': Math.round(m.ns.actual),
    'NS Grth LM (%)': m.ns.grthLmPct !== null ? Number(m.ns.grthLmPct.toFixed(2)) : '',
    'NS Grth LY (%)': m.ns.grthLyPct !== null ? Number(m.ns.grthLyPct.toFixed(2)) : '',
    'NS Ach (%)': m.ns.achPct !== null ? Number(m.ns.achPct.toFixed(2)) : '',
    'GP Target': Math.round(m.gp.target),
    'GP LM': Math.round(m.gp.lm),
    'GP LY': Math.round(m.gp.ly),
    'GP Actual': Math.round(m.gp.actual),
    'GP Grth LM (%)': m.gp.grthLmPct !== null ? Number(m.gp.grthLmPct.toFixed(2)) : '',
    'GP Grth LY (%)': m.gp.grthLyPct !== null ? Number(m.gp.grthLyPct.toFixed(2)) : '',
    'GP Ach (%)': m.gp.achPct !== null ? Number(m.gp.achPct.toFixed(2)) : '',
    'GM% Target': Number(m.gm.target.toFixed(2)),
    'GM% LM': Number(m.gm.lm.toFixed(2)),
    'GM% LY': Number(m.gm.ly.toFixed(2)),
    'GM% Actual': Number(m.gm.actual.toFixed(2)),
    'GM% Grth LM (%)': m.gm.grthLmPct !== null ? Number(m.gm.grthLmPct.toFixed(2)) : '',
    'GM% Grth LY (%)': m.gm.grthLyPct !== null ? Number(m.gm.grthLyPct.toFixed(2)) : '',
    'GM% Ach (%)': m.gm.achPct !== null ? Number(m.gm.achPct.toFixed(2)) : '',
  });

  const handleExportExcel = async () => {
    const sheet1Rows: Record<string, string | number>[] = [];
    table1Data.rows.forEach((grp) => {
      sheet1Rows.push(buildFlatExportRow(grp.mechanism, '', `[REKAP ${grp.itemCount} SKU]`, grp.metrics));
      grp.items.forEach((it) => {
        sheet1Rows.push(buildFlatExportRow(grp.mechanism, it.itemCode, it.itemName, it.metrics));
      });
    });
    sheet1Rows.push(buildFlatExportRow('TOTAL', '', '', table1Data.totalMetrics));

    const sheet2Rows: Record<string, string | number>[] = [];
    table2Data.rows.forEach((st) => {
      sheet2Rows.push(
        buildFlatExportRow(
          st.branchName,
          st.branchCode,
          `[REKAP TOKO · ${st.mechanismCount} MEKANISME · ${st.itemCount} SKU]`,
          st.metrics
        )
      );
      st.mechanisms.forEach((mech) => {
        sheet2Rows.push(
          buildFlatExportRow(
            `${st.branchName} › ${mech.mechanism}`,
            '',
            `[REKAP MEKANISME · ${mech.itemCount} SKU]`,
            mech.metrics
          )
        );
        mech.items.forEach((it) => {
          sheet2Rows.push(
            buildFlatExportRow(
              `${st.branchName} › ${mech.mechanism}`,
              it.itemCode,
              it.itemName,
              it.metrics
            )
          );
        });
      });
    });
    sheet2Rows.push(buildFlatExportRow('TOTAL', '', '', table2Data.totalMetrics));

    await exportWorkbookXLSX(`Report_Promo_${periodKey}_CutOff_${cutOffISO}.xlsx`, [
      { name: 'Rekap Mekanisme', rows: sheet1Rows },
      { name: 'Detail Sales per Toko', rows: sheet2Rows },
    ]);
    pushToast(`Report Promo ${formatPeriodLabel(periodKey)} berhasil di-export ke Excel.`, 'success');
  };

  const handleExportCsv = async () => {
    await globalLoading.track('Menyiapkan Export CSV...', async () => {
      const rows: Record<string, string | number>[] = [];
      table1Data.rows.forEach((grp) => {
        rows.push(buildFlatExportRow(grp.mechanism, '', `[REKAP ${grp.itemCount} SKU]`, grp.metrics));
        grp.items.forEach((it) => {
          rows.push(buildFlatExportRow(grp.mechanism, it.itemCode, it.itemName, it.metrics));
        });
      });
      rows.push(buildFlatExportRow('TOTAL', '', '', table1Data.totalMetrics));

      const headers = Object.keys(rows[0] ?? {});
      const escapeCell = (val: unknown) => {
        const s = String(val ?? '');
        return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
      };
      const csv = [
        headers.map(escapeCell).join(','),
        ...rows.map((r) => headers.map((h) => escapeCell(r[h])).join(',')),
      ].join('\n');

      const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Report_Promo_${periodKey}_CutOff_${cutOffISO}.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      pushToast(`Report Promo ${formatPeriodLabel(periodKey)} berhasil di-export ke CSV.`, 'success');
    });
  };

  // Reusable 28 metric cells renderer
  const renderMetricCells = (m: ComputedMetrics, isBold = false) => {
    const baseCell = `border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
      isBold ? 'font-bold' : ''
    }`;
    const groupEndCell = `border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
      isBold ? 'font-bold' : ''
    }`;

    return (
      <>
        {/* QTY (7 cols) */}
        <td className={baseCell}>{formatQtyNum(m.qty.target)}</td>
        <td className={baseCell}>{formatQtyNum(m.qty.lm)}</td>
        <td className={baseCell}>{formatQtyNum(m.qty.ly)}</td>
        <td className={`${baseCell} font-semibold text-[#5C4E0E] dark:text-white`}>
          {formatQtyNum(m.qty.actual)}
        </td>
        <td className={`${baseCell} ${growthClass(m.qty.grthLmPct)}`}>
          {formatPctVal(m.qty.grthLmPct, true, 1)}
        </td>
        <td className={`${baseCell} ${growthClass(m.qty.grthLyPct)}`}>
          {formatPctVal(m.qty.grthLyPct, true, 1)}
        </td>
        <td className={`${groupEndCell} ${achClass(m.qty.achPct)}`}>
          {formatPctVal(m.qty.achPct, false, 1)}
        </td>

        {/* NS (7 cols) */}
        <td className={baseCell}>{formatMoneyNum(m.ns.target, displayInMillion)}</td>
        <td className={baseCell}>{formatMoneyNum(m.ns.lm, displayInMillion)}</td>
        <td className={baseCell}>{formatMoneyNum(m.ns.ly, displayInMillion)}</td>
        <td className={`${baseCell} font-semibold text-[#5C4E0E] dark:text-white`}>
          {formatMoneyNum(m.ns.actual, displayInMillion)}
        </td>
        <td className={`${baseCell} ${growthClass(m.ns.grthLmPct)}`}>
          {formatPctVal(m.ns.grthLmPct, true, 1)}
        </td>
        <td className={`${baseCell} ${growthClass(m.ns.grthLyPct)}`}>
          {formatPctVal(m.ns.grthLyPct, true, 1)}
        </td>
        <td className={`${groupEndCell} ${achClass(m.ns.achPct)}`}>
          {formatPctVal(m.ns.achPct, false, 1)}
        </td>

        {/* GP (7 cols) */}
        <td className={baseCell}>{formatMoneyNum(m.gp.target, displayInMillion)}</td>
        <td className={baseCell}>{formatMoneyNum(m.gp.lm, displayInMillion)}</td>
        <td className={baseCell}>{formatMoneyNum(m.gp.ly, displayInMillion)}</td>
        <td className={`${baseCell} font-semibold text-[#5C4E0E] dark:text-white`}>
          {formatMoneyNum(m.gp.actual, displayInMillion)}
        </td>
        <td className={`${baseCell} ${growthClass(m.gp.grthLmPct)}`}>
          {formatPctVal(m.gp.grthLmPct, true, 1)}
        </td>
        <td className={`${baseCell} ${growthClass(m.gp.grthLyPct)}`}>
          {formatPctVal(m.gp.grthLyPct, true, 1)}
        </td>
        <td className={`${groupEndCell} ${achClass(m.gp.achPct)}`}>
          {formatPctVal(m.gp.achPct, false, 1)}
        </td>

        {/* GM% (7 cols) */}
        <td className={baseCell}>{m.raw.dppTarget > 0 ? formatPctVal(m.gm.target, false, 2) : '-'}</td>
        <td className={baseCell}>{m.raw.dppLm > 0 ? formatPctVal(m.gm.lm, false, 2) : '-'}</td>
        <td className={baseCell}>{m.raw.dppLy > 0 ? formatPctVal(m.gm.ly, false, 2) : '-'}</td>
        <td className={`${baseCell} font-semibold text-[#5C4E0E] dark:text-white`}>
          {m.raw.dppActual > 0 ? formatPctVal(m.gm.actual, false, 2) : '-'}
        </td>
        <td className={`${baseCell} ${growthClass(m.gm.grthLmPct)}`}>
          {formatPctVal(m.gm.grthLmPct, true, 2)}
        </td>
        <td className={`${baseCell} ${growthClass(m.gm.grthLyPct)}`}>
          {formatPctVal(m.gm.grthLyPct, true, 2)}
        </td>
        <td
          className={`border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap ${
            isBold ? 'font-bold' : ''
          } ${achClass(m.gm.achPct)}`}
        >
          {formatPctVal(m.gm.achPct, false, 1)}
        </td>
      </>
    );
  };

  // Shared 2-row sticky header for both tables
  const renderStickyTwoRowHeader = (firstColTitle: string) => (
    <thead>
      <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 font-bold">
        <th
          rowSpan={2}
          className="sticky top-0 left-0 z-30 w-[230px] min-w-[230px] max-w-[230px] bg-[#DDD5B8] dark:bg-[#151C2C] border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left"
        >
          {firstColTitle}
        </th>
        <th
          rowSpan={2}
          className="sticky top-0 left-[230px] z-30 w-[78px] min-w-[78px] max-w-[78px] bg-[#DDD5B8] dark:bg-[#151C2C] border-b border-r-2 border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right shadow-[2px_0_6px_-2px_rgba(0,0,0,0.12)]"
        >
          CONT
        </th>
        <th
          colSpan={7}
          className="sticky top-0 z-20 h-[30px] bg-[#DDD5B8] dark:bg-[#151C2C] border-b border-r-2 border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center uppercase tracking-wider"
        >
          QTY
        </th>
        <th
          colSpan={7}
          className="sticky top-0 z-20 h-[30px] bg-[#E8E2CC] dark:bg-slate-800 border-b border-r-2 border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center uppercase tracking-wider"
        >
          NS {displayInMillion ? '(Juta Rp)' : '(Rp)'}
        </th>
        <th
          colSpan={7}
          className="sticky top-0 z-20 h-[30px] bg-[#DDD5B8] dark:bg-[#151C2C] border-b border-r-2 border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center uppercase tracking-wider"
        >
          GP {displayInMillion ? '(Juta Rp)' : '(Rp)'}
        </th>
        <th
          colSpan={7}
          className="sticky top-0 z-20 h-[30px] bg-[#E8E2CC] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center uppercase tracking-wider"
        >
          GM%
        </th>
      </tr>
      <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
        {(['qty', 'ns', 'gp', 'gm'] as const).flatMap((grp, gIdx) =>
          SUB_COL_LABELS.map((label, sIdx) => {
            const isGroupEnd = sIdx === SUB_COL_LABELS.length - 1 && gIdx < 3;
            return (
              <th
                key={`${grp}-${label}`}
                className={`sticky top-[30px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b ${
                  isGroupEnd
                    ? 'border-r-2 border-r-[#C9BE98] dark:border-r-slate-700'
                    : 'border-r border-r-[#E8E2CC] dark:border-r-slate-700'
                } border-b-[#C9BE98] dark:border-b-slate-700 px-2 py-1.5 text-right whitespace-nowrap min-w-[68px]`}
              >
                {label}
              </th>
            );
          })
        )}
      </tr>
    </thead>
  );

  const monthMinISO = buildIso(selectedYear, selectedMonth, 1);
  const monthMaxISO = buildIso(
    selectedYear,
    selectedMonth,
    getDaysInMonth(selectedYear, selectedMonth)
  );

  const branchSelectionLabel = formatBranchSelectionLabel(storeBranches, branchFilterEncoded);

  return (
    <div className="space-y-5 animate-fade-in">
      {/* ==================== A. HEADER, FILTER & KONTROL ATAS ==================== */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <div className="flex items-center gap-2.5 flex-wrap">
              <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                Report Promo
              </h1>
              <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-lg text-[11px] font-bold bg-[#FAF5E4] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/60 font-mono-num">
                <Calendar className="w-3 h-3" />
                Cut-off: {formatDateID(cutOffISO)}
              </span>
              <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-[10px] font-semibold uppercase tracking-wider bg-[#FDF9EC] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 border border-[#E8E2CC] dark:border-slate-700">
                LY: {calendarComparisonMode === 'hijriyah' ? 'Hijriyah' : 'Masehi'}
              </span>
            </div>
            <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400 mt-0.5">
              Marketing › Promo › Report Promo — Rekap efektivitas mekanisme promosi (QTY, NS, GP, GM%) dan rincian performa sales promo per toko.
            </p>
          </div>

          {/* Export & Unit Controls */}
          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton />
            <div className="inline-flex p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold">
              <button
                type="button"
                onClick={() => setDisplayInMillion(false)}
                className={`px-2.5 py-1.5 rounded-lg transition-colors ${
                  !displayInMillion
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                Full Rp
              </button>
              <button
                type="button"
                onClick={() => setDisplayInMillion(true)}
                className={`px-2.5 py-1.5 rounded-lg transition-colors ${
                  displayInMillion
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                Jutaan
              </button>
            </div>

            {canExport && (
              <>
                <button
                  type="button"
                  onClick={() => void handleExportExcel()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  Export Excel
                </button>
                <button
                  type="button"
                  onClick={() => void handleExportCsv()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-100 text-xs font-semibold transition-colors"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export CSV
                </button>
              </>
            )}
          </div>
        </div>

        {/* Filter Bar */}
        <div className="pt-3 border-t border-[#E8E2CC] dark:border-slate-800 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-2.5">
          {/* Month */}
          <div className="lg:col-span-2">
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Bulan
            </label>
            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(Number(e.target.value))}
              className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              {MONTHS_ID.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
          </div>

          {/* Year */}
          <div className="lg:col-span-1">
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Tahun
            </label>
            <select
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
              className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-100"
            >
              {[2024, 2025, 2026, 2027].map((y) => (
                <option key={y} value={y}>
                  {y}
                </option>
              ))}
            </select>
          </div>

          {/* Cut-off Date */}
          <div className="lg:col-span-2">
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Tanggal Cut-off
            </label>
            <input
              type="date"
              min={monthMinISO}
              max={monthMaxISO}
              value={cutOffISO}
              onChange={(e) => {
                if (e.target.value) setCutOffISO(e.target.value);
              }}
              className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-100"
            />
          </div>

          {/* Toko Multi-Select */}
          <div className="lg:col-span-2 relative" ref={branchMenuRef}>
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Toko
            </label>
            <button
              type="button"
              onClick={() => setBranchMenuOpen((v) => !v)}
              className="w-full flex items-center justify-between gap-1.5 px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              <span className="inline-flex items-center gap-1.5 truncate">
                <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                <span className="truncate">{branchSelectionLabel}</span>
              </span>
              <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
            </button>

            {branchMenuOpen && (
              <ExcelFilterPopover
                className="absolute left-0 top-full mt-1.5 z-40"
                widthClass="w-64"
                options={storeBranches.map((br) => ({
                  value: br.id,
                  label: normalizeStoreDisplayName(br),
                  searchText: `${br.code} ${br.name}`,
                }))}
                selectedValues={
                  allBranchesSelected
                    ? storeBranches.map((b) => b.id)
                    : Array.from(selectedBranchSet)
                }
                onApply={(nextValues, isAll) => {
                  if (isAll || nextValues.length === 0) {
                    setBranchFilterEncoded('all');
                  } else {
                    setBranchFilterEncoded(nextValues.join(','));
                  }
                  setBranchMenuOpen(false);
                }}
                onCancel={() => setBranchMenuOpen(false)}
              />
            )}
          </div>

          {/* Filter Mekanisme Promo */}
          <div className="lg:col-span-2">
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Mekanisme Promo
            </label>
            <select
              value={mechanismFilter}
              onChange={(e) => setMechanismFilter(e.target.value)}
              className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              <option value="all">Semua Mekanisme ({allMechanisms.length})</option>
              {allMechanisms.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          </div>

          {/* Pencarian */}
          <div className="lg:col-span-3">
            <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
              Cari Mekanisme / Item
            </label>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Nama mekanisme, kode, atau item..."
                className="w-full pl-8 pr-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500"
              />
            </div>
          </div>
        </div>
      </div>

      {/* ==================== B. TABEL UTAMA 1 — REKAP & DETAIL PER MEKANISME PROMO ==================== */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
              <Tag className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
              Rekap &amp; Detail Per Mekanisme Promo
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Klik ikon <strong>[+]</strong> / <strong>[-]</strong> untuk membuka rincian item promo per mekanisme. Klik nama mekanisme atau item untuk memfilter tabel rincian per toko di bawah.
            </p>
          </div>

          <div className="flex items-center gap-2">
            <TableRefreshButton size="xs" />
            <button
              type="button"
              onClick={handleToggleExpandAll}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors"
            >
              {allExpanded ? (
                <>
                  <MinusSquare className="w-3.5 h-3.5" />
                  Collapse Semua
                </>
              ) : (
                <>
                  <PlusSquare className="w-3.5 h-3.5" />
                  Expand Semua
                </>
              )}
            </button>
          </div>
        </div>

        <div className="overflow-auto max-h-[60vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            {renderStickyTwoRowHeader('Mekanisme')}
            <tbody>
              {table1Data.rows.length === 0 ? (
                <tr>
                  <td
                    colSpan={30}
                    className="py-10 text-center text-[#7A6A22] dark:text-slate-400"
                  >
                    Tidak ada data promo atau penjualan yang sesuai dengan filter periode &amp; toko aktif.
                  </td>
                </tr>
              ) : (
                table1Data.rows.map((grp) => {
                  const isExpanded = Boolean(expandedMechanisms[grp.mechanism]);
                  const isSelectedForStoreTable =
                    storeTableMechanism === grp.mechanism && storeTableItemCode === 'all';
                  const visibleLimit =
                    expandedVisibleLimit[grp.mechanism] ?? EXPANDED_ITEMS_PAGE_STEP;
                  const visibleItems = isExpanded ? grp.items.slice(0, visibleLimit) : [];
                  const remainingItems = Math.max(0, grp.items.length - visibleItems.length);

                  return (
                    <React.Fragment key={grp.mechanism}>
                      {/* Parent Mechanism Row */}
                      <tr
                        className={`group transition-colors ${
                          isSelectedForStoreTable
                            ? 'bg-[#FAF5E4] dark:bg-indigo-950/40'
                            : 'bg-white hover:bg-[#FDF9EC] dark:bg-slate-900 dark:hover:bg-slate-800/70'
                        }`}
                      >
                        <td
                          className={`sticky left-0 z-10 w-[230px] min-w-[230px] max-w-[230px] border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 ${
                            isSelectedForStoreTable
                              ? 'bg-[#FAF5E4] dark:bg-indigo-950/60'
                              : 'bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800'
                          }`}
                        >
                          <div className="flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => toggleMechanismExpand(grp.mechanism)}
                              aria-label={isExpanded ? 'Collapse mekanisme' : 'Expand mekanisme'}
                              className="w-5 h-5 rounded flex items-center justify-center shrink-0 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-mono-num text-[11px] font-bold"
                            >
                              {isExpanded ? '−' : '+'}
                            </button>
                            <button
                              type="button"
                              onClick={() => {
                                setStoreTableMechanism(grp.mechanism);
                                setStoreTableItemCode('all');
                              }}
                              title={`Filter rincian toko untuk ${grp.mechanism}`}
                              className="flex items-center gap-1.5 min-w-0 text-left hover:underline"
                            >
                              <span
                                className={`font-bold truncate ${
                                  grp.isNonPromo
                                    ? 'text-[#7A6A22] dark:text-slate-300'
                                    : 'text-[#5C4E0E] dark:text-white'
                                }`}
                              >
                                {grp.mechanism}
                              </span>
                              <span className="shrink-0 text-[10px] font-mono-num px-1.5 py-0.5 rounded bg-[#FDF9EC] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-400 border border-[#E8E2CC] dark:border-slate-700">
                                {grp.itemCount}
                              </span>
                            </button>
                          </div>
                        </td>
                        <td
                          className={`sticky left-[230px] z-10 w-[78px] min-w-[78px] max-w-[78px] border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-indigo-300 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.08)] ${
                            isSelectedForStoreTable
                              ? 'bg-[#FAF5E4] dark:bg-indigo-950/60'
                              : 'bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800'
                          }`}
                        >
                          {formatContVal(grp.metrics.contPct)}
                        </td>
                        {renderMetricCells(grp.metrics, true)}
                      </tr>

                      {/* Expanded Child Item Rows */}
                      {isExpanded &&
                        visibleItems.map((it) => {
                          const isItemSelected =
                            storeTableMechanism === grp.mechanism &&
                            storeTableItemCode === it.itemCode;
                          return (
                            <tr
                              key={`${grp.mechanism}-${it.key}`}
                              className={`group transition-colors ${
                                isItemSelected
                                  ? 'bg-[#F6EED5] dark:bg-indigo-950/50'
                                  : 'bg-[#FDFBF5] hover:bg-[#FAF5E4] dark:bg-slate-900/60 dark:hover:bg-slate-800/50'
                              }`}
                            >
                              <td
                                title={`${it.itemCode} — ${it.itemName}`}
                                className={`sticky left-0 z-10 w-[230px] min-w-[230px] max-w-[230px] border-b border-r border-[#E8E2CC] dark:border-slate-800 pl-8 pr-2 py-1.5 ${
                                  isItemSelected
                                    ? 'bg-[#F6EED5] dark:bg-indigo-950/70'
                                    : 'bg-[#FDFBF5] group-hover:bg-[#FAF5E4] dark:bg-slate-950/80 dark:group-hover:bg-slate-800/80'
                                }`}
                              >
                                <button
                                  type="button"
                                  onClick={() => {
                                    setStoreTableMechanism(grp.mechanism);
                                    setStoreTableItemCode(it.itemCode);
                                  }}
                                  className="w-full text-left flex items-center gap-1.5 min-w-0 hover:underline"
                                >
                                  <ChevronRight className="w-3 h-3 shrink-0 text-[#7A6A22]/70 dark:text-slate-500" />
                                  <span className="font-mono-num text-[10px] font-semibold text-[#7A6A22] dark:text-indigo-300 shrink-0">
                                    {it.itemCode}
                                  </span>
                                  <span className="truncate text-[#5C4E0E] dark:text-slate-200">
                                    {it.itemName}
                                  </span>
                                </button>
                              </td>
                              <td
                                className={`sticky left-[230px] z-10 w-[78px] min-w-[78px] max-w-[78px] border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-1.5 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.06)] ${
                                  isItemSelected
                                    ? 'bg-[#F6EED5] dark:bg-indigo-950/70'
                                    : 'bg-[#FDFBF5] group-hover:bg-[#FAF5E4] dark:bg-slate-950/80 dark:group-hover:bg-slate-800/80'
                                }`}
                              >
                                {formatContVal(it.metrics.contPct)}
                              </td>
                              {renderMetricCells(it.metrics, false)}
                            </tr>
                          );
                        })}

                      {/* Load-more row for large expanded mechanisms (keeps DOM light) */}
                      {isExpanded && remainingItems > 0 && (
                        <tr className="bg-[#FDF9EC] dark:bg-slate-900/80">
                          <td
                            colSpan={30}
                            className="border-b border-[#E8E2CC] dark:border-slate-800 px-8 py-2 text-left"
                          >
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedVisibleLimit((prev) => ({
                                  ...prev,
                                  [grp.mechanism]: visibleLimit + EXPANDED_ITEMS_PAGE_STEP,
                                }))
                              }
                              className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#7A6A22] hover:text-[#5C4E0E] dark:text-indigo-400 dark:hover:text-indigo-300"
                            >
                              Tampilkan {Math.min(EXPANDED_ITEMS_PAGE_STEP, remainingItems)} item lagi ({remainingItems} tersisa pada {grp.mechanism})
                            </button>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>
            {table1Data.rows.length > 0 && (
              <tfoot>
                <tr className="bg-[#EFE8CE] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-white font-bold">
                  <td className="sticky bottom-0 left-0 z-20 w-[230px] min-w-[230px] max-w-[230px] bg-[#EFE8CE] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2 text-left uppercase tracking-wide">
                    Total
                  </td>
                  <td className="sticky bottom-0 left-[230px] z-20 w-[78px] min-w-[78px] max-w-[78px] bg-[#EFE8CE] dark:bg-[#151C2C] border-t-2 border-r-2 border-[#C9BE98] dark:border-slate-600 px-2 py-2 text-right font-mono-num shadow-[2px_0_6px_-2px_rgba(0,0,0,0.12)]">
                    {formatContVal(table1Data.totalMetrics.contPct)}
                  </td>
                  {renderMetricCells(table1Data.totalMetrics, true)}
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* ==================== C. TABEL BAGIAN BAWAH — DETAIL SALES PER TOKO ==================== */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <h2 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
              <Store className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
              Detail Sales per Toko
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Klik ikon <strong>[+]</strong> / <strong>[-]</strong> pada baris Toko untuk expand ke Mekanisme Promo, lalu expand lagi untuk melihat rincian per item.
            </p>
          </div>

          {/* Dedicated Filters & Expand All for Table 2 */}
          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" />
            <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
              <Filter className="w-3.5 h-3.5" />
              <span>Filter:</span>
            </div>

            <select
              value={storeTableMechanism}
              onChange={(e) => {
                setStoreTableMechanism(e.target.value);
                setStoreTableItemCode('all');
              }}
              aria-label="Filter Mekanisme Promo Detail Sales per Toko"
              className="px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
            >
              <option value="all">
                {mechanismFilter !== 'all'
                  ? `Ikuti Filter Atas (${mechanismFilter})`
                  : 'Semua Mekanisme'}
              </option>
              {allMechanisms.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>

            <select
              value={storeTableItemCode}
              onChange={(e) => setStoreTableItemCode(e.target.value)}
              aria-label="Filter Item Promo Detail Sales per Toko"
              className="px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 max-w-[260px]"
            >
              <option value="all">Semua Item ({storeTableItemOptions.length})</option>
              {storeTableItemOptions.slice(0, 300).map((it) => (
                <option key={`${it.mechanism}-${it.itemCode}`} value={it.itemCode}>
                  {it.itemCode} — {it.itemName}
                </option>
              ))}
            </select>

            {(storeTableMechanism !== 'all' || storeTableItemCode !== 'all') && (
              <button
                type="button"
                onClick={() => {
                  setStoreTableMechanism('all');
                  setStoreTableItemCode('all');
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                <RotateCcw className="w-3 h-3" />
                Reset
              </button>
            )}

            <button
              type="button"
              onClick={handleToggleExpandAllStores}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors"
            >
              {allStoresExpanded ? (
                <>
                  <MinusSquare className="w-3.5 h-3.5" />
                  Collapse Semua
                </>
              ) : (
                <>
                  <PlusSquare className="w-3.5 h-3.5" />
                  Expand Semua
                </>
              )}
            </button>
          </div>
        </div>

        <div className="overflow-auto max-h-[60vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            {renderStickyTwoRowHeader('Toko')}
            <tbody>
              {table2Data.rows.length === 0 ? (
                <tr>
                  <td
                    colSpan={30}
                    className="py-10 text-center text-[#7A6A22] dark:text-slate-400"
                  >
                    Tidak ada toko aktif pada filter saat ini.
                  </td>
                </tr>
              ) : (
                table2Data.rows.map((st) => {
                  const isStoreExpanded = Boolean(expandedStores[st.branchId]);
                  const hasMechs = st.mechanisms.length > 0;

                  return (
                    <React.Fragment key={st.branchId}>
                      {/* Level 1: Toko Row */}
                      <tr className="group bg-white hover:bg-[#FDF9EC] dark:bg-slate-900 dark:hover:bg-slate-800/70 transition-colors">
                        <td className="sticky left-0 z-10 w-[230px] min-w-[230px] max-w-[230px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 font-bold text-[#5C4E0E] dark:text-white">
                          <div className="flex items-center gap-1.5 min-w-0">
                            <button
                              type="button"
                              disabled={!hasMechs}
                              onClick={() => toggleStoreExpand(st.branchId)}
                              aria-label={
                                isStoreExpanded
                                  ? `Collapse ${st.branchName}`
                                  : `Expand ${st.branchName}`
                              }
                              className={`w-5 h-5 rounded flex items-center justify-center shrink-0 border font-mono-num text-[11px] font-bold transition-colors ${
                                hasMechs
                                  ? 'bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200'
                                  : 'bg-slate-50 dark:bg-slate-900 border-slate-200 dark:border-slate-800 text-slate-300 dark:text-slate-700 cursor-default'
                              }`}
                            >
                              {isStoreExpanded ? '−' : '+'}
                            </button>
                            <button
                              type="button"
                              onClick={() => hasMechs && toggleStoreExpand(st.branchId)}
                              className="flex items-center justify-between gap-1.5 min-w-0 flex-1 text-left"
                            >
                              <span className="truncate">{st.branchName}</span>
                              <span className="text-[10px] font-mono-num font-normal px-1.5 py-0.5 rounded bg-[#FDF9EC] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-400 border border-[#E8E2CC] dark:border-slate-700 shrink-0">
                                {st.mechanismCount}
                              </span>
                            </button>
                          </div>
                        </td>
                        <td className="sticky left-[230px] z-10 w-[78px] min-w-[78px] max-w-[78px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-indigo-300 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.08)]">
                          {formatContVal(st.metrics.contPct)}
                        </td>
                        {renderMetricCells(st.metrics, true)}
                      </tr>

                      {/* Level 2: Mekanisme Promo under Toko */}
                      {isStoreExpanded &&
                        st.mechanisms.map((mech) => {
                          const compositeKey = `${st.branchId}::${mech.mechanism}`;
                          const isMechExpanded = Boolean(expandedStoreMechs[compositeKey]);
                          const visibleLimit =
                            expandedStoreMechLimit[compositeKey] ?? EXPANDED_ITEMS_PAGE_STEP;
                          const visibleItems = isMechExpanded
                            ? mech.items.slice(0, visibleLimit)
                            : [];
                          const remainingItems = Math.max(
                            0,
                            mech.items.length - visibleItems.length
                          );

                          return (
                            <React.Fragment key={compositeKey}>
                              <tr className="group bg-[#FAF6E8] hover:bg-[#F3EBD1] dark:bg-slate-900/80 dark:hover:bg-slate-800/70 transition-colors">
                                <td className="sticky left-0 z-10 w-[230px] min-w-[230px] max-w-[230px] bg-[#FAF6E8] group-hover:bg-[#F3EBD1] dark:bg-slate-900/95 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 pl-6 pr-2 py-1.5">
                                  <div className="flex items-center gap-1.5 min-w-0">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        toggleStoreMechExpand(st.branchId, mech.mechanism)
                                      }
                                      aria-label={
                                        isMechExpanded
                                          ? `Collapse ${mech.mechanism}`
                                          : `Expand ${mech.mechanism}`
                                      }
                                      className="w-4 h-4 rounded flex items-center justify-center shrink-0 bg-white hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 border border-[#C9BE98] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-mono-num text-[10px] font-bold"
                                    >
                                      {isMechExpanded ? '−' : '+'}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        toggleStoreMechExpand(st.branchId, mech.mechanism)
                                      }
                                      className="flex items-center gap-1.5 min-w-0 flex-1 text-left"
                                    >
                                      <span
                                        className={`font-semibold truncate ${
                                          mech.isNonPromo
                                            ? 'text-[#7A6A22] dark:text-slate-300'
                                            : 'text-[#5C4E0E] dark:text-indigo-200'
                                        }`}
                                      >
                                        {mech.mechanism}
                                      </span>
                                      <span className="shrink-0 text-[10px] font-mono-num px-1.5 py-0.5 rounded bg-white/80 dark:bg-slate-800 text-[#7A6A22] dark:text-slate-400 border border-[#E8E2CC] dark:border-slate-700">
                                        {mech.itemCount}
                                      </span>
                                    </button>
                                  </div>
                                </td>
                                <td className="sticky left-[230px] z-10 w-[78px] min-w-[78px] max-w-[78px] bg-[#FAF6E8] group-hover:bg-[#F3EBD1] dark:bg-slate-900/95 dark:group-hover:bg-slate-800 border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-indigo-300 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.06)]">
                                  {formatContVal(mech.metrics.contPct)}
                                </td>
                                {renderMetricCells(mech.metrics, false)}
                              </tr>

                              {/* Level 3: Per Item under Toko › Mekanisme Promo */}
                              {isMechExpanded &&
                                visibleItems.map((it) => (
                                  <tr
                                    key={`${compositeKey}::${it.key}`}
                                    className="group bg-[#FDFBF5] hover:bg-[#FAF5E4] dark:bg-slate-950/60 dark:hover:bg-slate-800/50 transition-colors"
                                  >
                                    <td
                                      title={`${it.itemCode} — ${it.itemName}`}
                                      className="sticky left-0 z-10 w-[230px] min-w-[230px] max-w-[230px] bg-[#FDFBF5] group-hover:bg-[#FAF5E4] dark:bg-slate-950/90 dark:group-hover:bg-slate-800/80 border-b border-r border-[#E8E2CC] dark:border-slate-800 pl-11 pr-2 py-1.5"
                                    >
                                      <div className="flex items-center gap-1.5 min-w-0">
                                        <ChevronRight className="w-3 h-3 shrink-0 text-[#7A6A22]/70 dark:text-slate-500" />
                                        <span className="font-mono-num text-[10px] font-semibold text-[#7A6A22] dark:text-indigo-300 shrink-0">
                                          {it.itemCode}
                                        </span>
                                        <span className="truncate text-[#5C4E0E] dark:text-slate-200">
                                          {it.itemName}
                                        </span>
                                      </div>
                                    </td>
                                    <td className="sticky left-[230px] z-10 w-[78px] min-w-[78px] max-w-[78px] bg-[#FDFBF5] group-hover:bg-[#FAF5E4] dark:bg-slate-950/90 dark:group-hover:bg-slate-800/80 border-b border-r-2 border-r-[#C9BE98] dark:border-r-slate-700 border-b-[#E8E2CC] dark:border-b-slate-800 px-2 py-1.5 text-right font-mono-num text-[#7A6A22] dark:text-slate-400 shadow-[2px_0_6px_-2px_rgba(0,0,0,0.05)]">
                                      {formatContVal(it.metrics.contPct)}
                                    </td>
                                    {renderMetricCells(it.metrics, false)}
                                  </tr>
                                ))}

                              {/* Load-more row for large expanded store-mechanism groups */}
                              {isMechExpanded && remainingItems > 0 && (
                                <tr className="bg-[#FDF9EC] dark:bg-slate-900/80">
                                  <td
                                    colSpan={30}
                                    className="border-b border-[#E8E2CC] dark:border-slate-800 px-11 py-2 text-left"
                                  >
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setExpandedStoreMechLimit((prev) => ({
                                          ...prev,
                                          [compositeKey]:
                                            visibleLimit + EXPANDED_ITEMS_PAGE_STEP,
                                        }))
                                      }
                                      className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#7A6A22] hover:text-[#5C4E0E] dark:text-indigo-400 dark:hover:text-indigo-300"
                                    >
                                      Tampilkan {Math.min(EXPANDED_ITEMS_PAGE_STEP, remainingItems)} item lagi ({remainingItems} tersisa pada {st.branchName} › {mech.mechanism})
                                    </button>
                                  </td>
                                </tr>
                              )}
                            </React.Fragment>
                          );
                        })}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>
            {table2Data.rows.length > 0 && (
              <tfoot>
                <tr className="bg-[#EFE8CE] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-white font-bold">
                  <td className="sticky bottom-0 left-0 z-20 w-[230px] min-w-[230px] max-w-[230px] bg-[#EFE8CE] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-3 py-2 text-left uppercase tracking-wide">
                    Total
                  </td>
                  <td className="sticky bottom-0 left-[230px] z-20 w-[78px] min-w-[78px] max-w-[78px] bg-[#EFE8CE] dark:bg-[#151C2C] border-t-2 border-r-2 border-[#C9BE98] dark:border-slate-600 px-2 py-2 text-right font-mono-num shadow-[2px_0_6px_-2px_rgba(0,0,0,0.12)]">
                    {formatContVal(table2Data.totalMetrics.contPct)}
                  </td>
                  {renderMetricCells(table2Data.totalMetrics, true)}
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>
    </div>
  );
};
