import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Calendar,
  Check,
  ChevronDown,
  Download,
  Search,
  Store,
} from 'lucide-react';
import type {
  Branch,
  DailySalesPerfRecord,
  ResolvedHierarchy,
  Transaction,
  TransactionItem,
} from '../../types/retail';
import {
  buildCanonicalDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
  resolveTransactionNetSalesDpp,
} from '../../utils/salesDedup';
import { computeWeightedGmPct, resolveLineNsAndGp } from '../../utils/gmMetrics';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { TableRefreshButton } from '../common/TableRefreshButton';

const MONTH_OPTIONS = [
  { value: '01', short: 'Jan', label: 'Januari' },
  { value: '02', short: 'Feb', label: 'Februari' },
  { value: '03', short: 'Mar', label: 'Maret' },
  { value: '04', short: 'Apr', label: 'April' },
  { value: '05', short: 'Mei', label: 'Mei' },
  { value: '06', short: 'Jun', label: 'Juni' },
  { value: '07', short: 'Jul', label: 'Juli' },
  { value: '08', short: 'Agu', label: 'Agustus' },
  { value: '09', short: 'Sep', label: 'September' },
  { value: '10', short: 'Okt', label: 'Oktober' },
  { value: '11', short: 'Nov', label: 'November' },
  { value: '12', short: 'Des', label: 'Desember' },
] as const;

export interface DailySalesMarginRow {
  day: number;
  dateISO: string;
  hpp: number;
  sales: number;
  qty: number;
  std: number;
  apc: number;
  gmRp: number;
  gmPct: number;
  sdHpp: number;
  sdSales: number;
  sdQty: number;
  sdStd: number;
  sdApc: number;
  sdGmRp: number;
  sdGmPct: number;
  hasActivity: boolean;
}

export interface DailySalesMarginSummary {
  activeDays: number;
  storeCount: number;
  isMultiStore: boolean;
  hpp: number;
  sales: number;
  qty: number;
  std: number;
  apc: number;
  gmRp: number;
  gmPct: number;
  sdHpp: number;
  sdSales: number;
  sdQty: number;
  sdStd: number;
  sdApc: number;
  sdGmRp: number;
  sdGmPct: number;
}

export interface DailySalesMarginResult {
  year: number;
  month: number;
  daysInMonth: number;
  periodRangeLabel: string;
  rows: DailySalesMarginRow[];
  averageRow: DailySalesMarginSummary;
}

export interface RawBranchDayMetrics {
  hpp: number;
  sales: number;
  qty: number;
  std: number;
  gmRp: number;
}

/**
 * Pure calculation engine for "LAPORAN PERKEMBANGAN PENJUALAN & GROSS MARGIN".
 * - Produces 1 row per calendar day (1..daysInMonth).
 * - When multiple stores (or All Store) are selected, every daily metric and S/D cumulative metric
 *   is averaged per store (sum / selectedStoreCount), NEVER summed as a raw multi-store total.
 * - Bottom row (`averageRow`) is always the daily average across active operating days (HK).
 */
export function computeDailySalesMarginReport(params: {
  year: number;
  month: number; // 1..12
  selectedBranchIds: string[];
  metricsByBranchDate: Map<string, RawBranchDayMetrics>;
}): DailySalesMarginResult {
  const { year, month, selectedBranchIds, metricsByBranchDate } = params;
  const safeYear = Number.isFinite(year) && year > 1999 ? year : 2026;
  const safeMonth = Math.min(12, Math.max(1, Math.round(month || 1)));
  const daysInMonth = new Date(Date.UTC(safeYear, safeMonth, 0)).getUTCDate() || 30;
  const monthStr = String(safeMonth).padStart(2, '0');
  const monthShort = MONTH_OPTIONS[safeMonth - 1]?.short ?? monthStr;

  const uniqueBranchIds = Array.from(new Set(selectedBranchIds.filter(Boolean)));
  const storeCount = uniqueBranchIds.length;
  const storeDivisor = Math.max(1, storeCount);
  const isMultiStore = storeCount > 1;

  const rows: DailySalesMarginRow[] = [];
  let cumHpp = 0;
  let cumSales = 0;
  let cumQty = 0;
  let cumStd = 0;

  let activeDays = 0;
  let sumHpp = 0;
  let sumSales = 0;
  let sumQty = 0;
  let sumStd = 0;
  let sumGmRp = 0;
  let sumSdHpp = 0;
  let sumSdSales = 0;
  let sumSdQty = 0;
  let sumSdStd = 0;
  let sumSdGmRp = 0;

  for (let day = 1; day <= daysInMonth; day++) {
    const dayStr = String(day).padStart(2, '0');
    const dateISO = `${safeYear}-${monthStr}-${dayStr}`;

    let rawHpp = 0;
    let rawSales = 0;
    let rawQty = 0;
    let rawStd = 0;

    for (let i = 0; i < uniqueBranchIds.length; i++) {
      const rec = metricsByBranchDate.get(`${uniqueBranchIds[i]}::${dateISO}`);
      if (!rec) continue;
      rawHpp += rec.hpp;
      rawSales += rec.sales;
      rawQty += rec.qty;
      rawStd += rec.std;
    }

    // If multiple stores or All Store are selected, display AVERAGE per store (not multi-store total)
    const hpp = rawHpp / storeDivisor;
    const sales = rawSales / storeDivisor;
    const qty = rawQty / storeDivisor;
    const std = rawStd / storeDivisor;
    // GM Hari Ini: Rp = Sales Net DPP - Total HPP; % = (GP / NS DPP) * 100
    const gmRp = sales - hpp;
    const apc = std > 0 ? sales / std : 0;
    const gmPct = computeWeightedGmPct(gmRp, sales);

    cumHpp += hpp;
    cumSales += sales;
    cumQty += qty;
    cumStd += std;

    // GM S/D Hari Ini: Rp = Sales Net DPP (s/d) - Total HPP (s/d); % = (GP s/d / NS DPP s/d) * 100
    const sdGmRp = cumSales - cumHpp;
    const sdApc = cumStd > 0 ? cumSales / cumStd : 0;
    const sdGmPct = computeWeightedGmPct(sdGmRp, cumSales);

    const hasActivity = rawSales > 0 || rawStd > 0 || rawQty > 0 || rawHpp > 0;
    if (hasActivity) {
      activeDays += 1;
      sumHpp += hpp;
      sumSales += sales;
      sumQty += qty;
      sumStd += std;
      sumGmRp += gmRp;
      sumSdHpp += cumHpp;
      sumSdSales += cumSales;
      sumSdQty += cumQty;
      sumSdStd += cumStd;
      sumSdGmRp += sdGmRp;
    }

    rows.push({
      day,
      dateISO,
      hpp,
      sales,
      qty,
      std,
      apc,
      gmRp,
      gmPct,
      sdHpp: cumHpp,
      sdSales: cumSales,
      sdQty: cumQty,
      sdStd: cumStd,
      sdApc,
      sdGmRp,
      sdGmPct,
      hasActivity,
    });
  }

  const dayDiv = Math.max(1, activeDays);
  const totalCumGmRp = cumSales - cumHpp;
  const averageRow: DailySalesMarginSummary = {
    activeDays,
    storeCount,
    isMultiStore,
    hpp: activeDays > 0 ? sumHpp / dayDiv : 0,
    sales: activeDays > 0 ? sumSales / dayDiv : 0,
    qty: activeDays > 0 ? sumQty / dayDiv : 0,
    std: activeDays > 0 ? sumStd / dayDiv : 0,
    apc: sumStd > 0 ? sumSales / sumStd : 0,
    gmRp: activeDays > 0 ? sumGmRp / dayDiv : 0,
    gmPct: computeWeightedGmPct(sumGmRp, sumSales),
    sdHpp: activeDays > 0 ? sumSdHpp / dayDiv : 0,
    sdSales: activeDays > 0 ? sumSdSales / dayDiv : 0,
    sdQty: activeDays > 0 ? sumSdQty / dayDiv : 0,
    sdStd: activeDays > 0 ? sumSdStd / dayDiv : 0,
    sdApc: cumStd > 0 ? cumSales / cumStd : 0,
    sdGmRp: activeDays > 0 ? sumSdGmRp / dayDiv : 0,
    sdGmPct: computeWeightedGmPct(totalCumGmRp, cumSales),
  };

  return {
    year: safeYear,
    month: safeMonth,
    daysInMonth,
    periodRangeLabel: `01-${monthShort}-${safeYear} s/d ${String(daysInMonth).padStart(2, '0')}-${monthShort}-${safeYear}`,
    rows,
    averageRow,
  };
}

/**
 * Format APC strictly as integer decimal without digits after decimal point (e.g., 322.878).
 */
export function formatApcDecimalNoFraction(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.5) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(val));
}

function formatRupiahCell(val: number, inThousands: boolean): string {
  if (!Number.isFinite(val)) return '0';
  const scaled = inThousands ? val / 1000 : val;
  if (Math.abs(scaled) < 0.5) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(scaled));
}

function formatCountCell(val: number, allowOneDecimal = false): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.05) return '0';
  if (!allowOneDecimal || Math.abs(val - Math.round(val)) < 0.05) {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.round(val));
  }
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  }).format(val);
}

function formatGmPctCell(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.005) return '0.00';
  return val.toFixed(2);
}

interface DailySalesMarginReportCardProps {
  accessibleBranches: Branch[];
  globalSelectedBranchId: string;
  dateBounds: { startISO: string; endISO: string };
  transactions: Transaction[];
  dailyPerfRecords: DailySalesPerfRecord[];
  isTransactionsPartial: boolean;
  loadedTxFromDateISO?: string;
  canExport: boolean;
  resolveProductHierarchy: (
    itemCode: string,
    fallbackName: string,
    fallbackPrice: number,
    itemHint?: Partial<TransactionItem>,
    dateISO?: string
  ) => ResolvedHierarchy;
  onNotify?: (title: string, type?: 'success' | 'info' | 'warning') => void;
}

export const DailySalesMarginReportCard: React.FC<DailySalesMarginReportCardProps> = ({
  accessibleBranches,
  globalSelectedBranchId,
  dateBounds,
  transactions,
  dailyPerfRecords,
  isTransactionsPartial,
  loadedTxFromDateISO,
  canExport,
  resolveProductHierarchy,
  onNotify,
}) => {
  // Deduplicate branches cleanly by canonical store name (e.g. avoid duplicate Outlet Ngagel vs NGAGEL)
  const storeOptions = useMemo(() => {
    const byCanon = new Map<string, { primary: Branch; memberIds: string[]; displayName: string }>();
    accessibleBranches.forEach((b) => {
      const cleanName = b.name.replace(/^Outlet\s+/i, '').replace(/^Cabang\s+/i, '').trim();
      const canonKey = cleanName.toLowerCase();
      const existing = byCanon.get(canonKey);
      if (existing) {
        existing.memberIds.push(b.id);
      } else {
        byCanon.set(canonKey, {
          primary: b,
          memberIds: [b.id],
          displayName: cleanName || b.name,
        });
      }
    });
    return Array.from(byCanon.values()).sort((a, b) =>
      a.displayName.localeCompare(b.displayName, 'id')
    );
  }, [accessibleBranches]);

  const allOptionKeys = useMemo(() => storeOptions.map((s) => s.primary.id), [storeOptions]);

  // Period state (defaults to active endISO month/year)
  const availableYears = useMemo(() => {
    const set = new Set<string>();
    const addYr = (iso?: string) => {
      if (iso && /^\d{4}/.test(iso)) set.add(iso.slice(0, 4));
    };
    addYr(dateBounds.endISO);
    addYr(dateBounds.startISO);
    dailyPerfRecords.forEach((r) => addYr(r.dateISO));
    transactions.forEach((t) => addYr(t.dateISO));
    if (set.size === 0) set.add(String(new Date().getFullYear()));
    return Array.from(set).sort((a, b) => Number(b) - Number(a));
  }, [dateBounds.endISO, dateBounds.startISO, dailyPerfRecords, transactions]);

  const [selectedYear, setSelectedYear] = useState<string>(
    () => dateBounds.endISO.slice(0, 4) || String(new Date().getFullYear())
  );
  const [selectedMonth, setSelectedMonth] = useState<string>(
    () => dateBounds.endISO.slice(5, 7) || String(new Date().getMonth() + 1).padStart(2, '0')
  );
  const [unitMode, setUnitMode] = useState<'full' | 'thousand'>('full');

  // Sync period when global dateBounds changes
  useEffect(() => {
    if (dateBounds.endISO && /^\d{4}-\d{2}/.test(dateBounds.endISO)) {
      setSelectedYear(dateBounds.endISO.slice(0, 4));
      setSelectedMonth(dateBounds.endISO.slice(5, 7));
    }
  }, [dateBounds.endISO]);

  // Store multi-select filter state (with draft state committed on OK, discarded on Batal)
  const [selectedOptionKeys, setSelectedOptionKeys] = useState<string[]>(() => allOptionKeys);
  const [storePopoverOpen, setStorePopoverOpen] = useState(false);
  const [draftOptionKeys, setDraftOptionKeys] = useState<string[]>(() => allOptionKeys);
  const [storeSearch, setStoreSearch] = useState('');
  const popoverRef = useRef<HTMLDivElement | null>(null);

  // Sync initial / global branch selection into table's store filter
  useEffect(() => {
    if (allOptionKeys.length === 0) return;
    if (
      !globalSelectedBranchId ||
      globalSelectedBranchId === 'all' ||
      globalSelectedBranchId === 'same-store' ||
      globalSelectedBranchId === 'new-store'
    ) {
      if (globalSelectedBranchId === 'same-store') {
        const sameKeys = storeOptions
          .filter((o) => o.primary.storeType === 'Same Store')
          .map((o) => o.primary.id);
        setSelectedOptionKeys(sameKeys.length > 0 ? sameKeys : allOptionKeys);
      } else if (globalSelectedBranchId === 'new-store') {
        const newKeys = storeOptions
          .filter((o) => o.primary.storeType === 'New Store')
          .map((o) => o.primary.id);
        setSelectedOptionKeys(newKeys.length > 0 ? newKeys : allOptionKeys);
      } else {
        setSelectedOptionKeys(allOptionKeys);
      }
      return;
    }
    const matchedOpt = storeOptions.find((o) => o.memberIds.includes(globalSelectedBranchId));
    if (matchedOpt) {
      setSelectedOptionKeys([matchedOpt.primary.id]);
    } else {
      setSelectedOptionKeys(allOptionKeys);
    }
  }, [globalSelectedBranchId, storeOptions, allOptionKeys]);

  // Close popover on outside click (acts as Batal)
  useEffect(() => {
    if (!storePopoverOpen) return;
    const handleOutside = (ev: MouseEvent) => {
      if ((ev.target as Element | null)?.closest?.('[data-col-filter-popover="true"]')) return;
      if (popoverRef.current && !popoverRef.current.contains(ev.target as Node)) {
        setStorePopoverOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [storePopoverOpen]);

  const effectiveYearStr = availableYears.includes(selectedYear)
    ? selectedYear
    : availableYears[0];
  const monthPrefix = `${effectiveYearStr}-${selectedMonth}-`;

  const effectiveOptionKeys = useMemo(() => {
    const validSet = new Set(allOptionKeys);
    const cleaned = selectedOptionKeys.filter((k) => validSet.has(k));
    return cleaned.length > 0 ? cleaned : allOptionKeys;
  }, [selectedOptionKeys, allOptionKeys]);

  const isAllSelected =
    allOptionKeys.length > 0 && effectiveOptionKeys.length === allOptionKeys.length;

  const selectedStoreObjects = useMemo(() => {
    const picked = new Set(effectiveOptionKeys);
    return storeOptions.filter((o) => picked.has(o.primary.id));
  }, [storeOptions, effectiveOptionKeys]);

  // Map every raw branchId -> its canonical primary option id
  const rawBranchToPrimaryId = useMemo(() => {
    const map = new Map<string, string>();
    storeOptions.forEach((opt) => {
      opt.memberIds.forEach((id) => map.set(id, opt.primary.id));
    });
    return map;
  }, [storeOptions]);

  // Aggregate daily HPP, Sales (Net DPP), Qty, STD, GM Rp per (canonicalBranchId, dateISO) for selected month
  const metricsByBranchDate = useMemo(() => {
    const map = new Map<string, RawBranchDayMetrics>();
    const txCoveredKeys = new Set<string>();

    const dedupedTxs = deduplicateTransactions(transactions);
    for (let i = 0; i < dedupedTxs.length; i++) {
      const tx = dedupedTxs[i];
      if (!tx || tx.status === 'Retur' || !tx.dateISO || !tx.dateISO.startsWith(monthPrefix)) {
        continue;
      }
      const primaryBranchId = rawBranchToPrimaryId.get(tx.branchId) ?? tx.branchId;
      const key = `${primaryBranchId}::${tx.dateISO}`;
      txCoveredKeys.add(key);

      let entry = map.get(key);
      if (!entry) {
        entry = { hpp: 0, sales: 0, qty: 0, std: 0, gmRp: 0 };
        map.set(key, entry);
      }

      let txNs = 0;
      let txHpp = 0;
      let txQty = 0;
      if (Array.isArray(tx.items) && tx.items.length > 0) {
        for (let j = 0; j < tx.items.length; j++) {
          const it = tx.items[j];
          const resolved = resolveProductHierarchy(
            it.itemCode,
            it.productName,
            it.unitPrice,
            it,
            tx.dateISO
          );
          const line = resolveLineNsAndGp(
            it,
            resolved.costPrice,
            Boolean(resolved.hasDailyCost),
            tx.dateISO
          );
          txNs += line.ns;
          txHpp += line.hpp;
          txQty += line.qty;
        }
      } else {
        txNs = resolveTransactionNetSalesDpp(tx);
      }

      entry.sales += txNs;
      entry.hpp += txHpp;
      entry.gmRp += txNs - txHpp;
      entry.qty += txQty;
      entry.std += 1;
    }

    // Fallback to canonical dailyPerfRecords for days/stores not covered by itemized transactions
    const canonicalPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
      loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
    });
    for (let i = 0; i < canonicalPerfs.length; i++) {
      const rec = canonicalPerfs[i];
      if (!rec.dateISO || !rec.dateISO.startsWith(monthPrefix)) continue;
      const primaryBranchId = rawBranchToPrimaryId.get(rec.branchId) ?? rec.branchId;
      const key = `${primaryBranchId}::${rec.dateISO}`;
      if (txCoveredKeys.has(key)) continue;

      const ns = resolvePerfNetSales(rec);
      if (ns <= 0 && rec.stdActual <= 0) continue;

      const gp =
        typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
          ? rec.grossProfitActual
          : 0;
      const hpp = gp !== 0 ? Math.max(0, ns - gp) : 0;

      const prev = map.get(key) ?? { hpp: 0, sales: 0, qty: 0, std: 0, gmRp: 0 };
      prev.sales += ns;
      prev.hpp += hpp;
      prev.gmRp += ns - hpp;
      prev.std += rec.stdActual;
      map.set(key, prev);
    }

    return map;
  }, [
    transactions,
    dailyPerfRecords,
    isTransactionsPartial,
    loadedTxFromDateISO,
    monthPrefix,
    rawBranchToPrimaryId,
    resolveProductHierarchy,
  ]);

  const report = useMemo(
    () =>
      computeDailySalesMarginReport({
        year: Number(effectiveYearStr) || 2026,
        month: Number(selectedMonth) || 1,
        selectedBranchIds: effectiveOptionKeys,
        metricsByBranchDate,
      }),
    [effectiveYearStr, selectedMonth, effectiveOptionKeys, metricsByBranchDate]
  );

  // Store filter popover helpers
  const openStorePopover = () => {
    setDraftOptionKeys(effectiveOptionKeys);
    setStoreSearch('');
    setStorePopoverOpen(true);
  };

  const isDraftAllSelected =
    allOptionKeys.length > 0 && draftOptionKeys.length === allOptionKeys.length;

  const toggleDraftAll = () => {
    if (isDraftAllSelected) {
      setDraftOptionKeys([]);
    } else {
      setDraftOptionKeys(allOptionKeys);
    }
  };

  const toggleDraftStore = (key: string) => {
    setDraftOptionKeys((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const handleConfirmStores = () => {
    if (draftOptionKeys.length === 0) {
      // Prevent empty selection; fallback to All Store
      setSelectedOptionKeys(allOptionKeys);
    } else {
      setSelectedOptionKeys(draftOptionKeys);
    }
    setStorePopoverOpen(false);
  };

  const handleCancelStores = () => {
    setDraftOptionKeys(effectiveOptionKeys);
    setStorePopoverOpen(false);
  };

  const filteredPopoverOptions = useMemo(() => {
    const q = storeSearch.trim().toLowerCase();
    if (!q) return storeOptions;
    return storeOptions.filter(
      (o) =>
        o.displayName.toLowerCase().includes(q) ||
        o.primary.code.toLowerCase().includes(q) ||
        o.primary.name.toLowerCase().includes(q)
    );
  }, [storeOptions, storeSearch]);

  const storeButtonLabel = useMemo(() => {
    if (isAllSelected) return `All Store (${allOptionKeys.length} Toko)`;
    if (selectedStoreObjects.length === 1) {
      const s = selectedStoreObjects[0];
      return `${s.primary.code ? `${s.primary.code} · ` : ''}${s.displayName}`;
    }
    return `${selectedStoreObjects.length} Toko Terpilih`;
  }, [isAllSelected, allOptionKeys.length, selectedStoreObjects]);

  const headerStoreMeta = useMemo(() => {
    if (selectedStoreObjects.length === 1) {
      const s = selectedStoreObjects[0];
      return {
        code: s.primary.code || '-',
        name: s.primary.name,
      };
    }
    if (isAllSelected) {
      return {
        code: 'ALL',
        name: `ALL STORE (${selectedStoreObjects.length} Toko)`,
      };
    }
    const previewNames = selectedStoreObjects
      .slice(0, 3)
      .map((s) => s.displayName)
      .join(', ');
    const extra = selectedStoreObjects.length > 3 ? ` +${selectedStoreObjects.length - 3}` : '';
    return {
      code: `${selectedStoreObjects.length} TOKO`,
      name: `${previewNames}${extra}`,
    };
  }, [selectedStoreObjects, isAllSelected]);

  const inThousands = unitMode === 'thousand';
  const isMultiStore = report.averageRow.isMultiStore;

  const handleExportXLSX = async () => {
    try {
      const XLSX = await import('xlsx');
      const aoa: (string | number)[][] = [
        ['LAPORAN PERKEMBANGAN PENJUALAN & GROSS MARGIN'],
        [report.periodRangeLabel],
        [`TOKO : ${headerStoreMeta.code} - ${headerStoreMeta.name}`],
        [
          inThousands
            ? '(Dalam Ribuan Rupiah · APC Format Desimal Tanpa Koma)'
            : '(Dalam Rupiah · APC Format Desimal Tanpa Koma)',
        ],
        [],
        [
          'TGL',
          'HARI INI (NET)',
          '',
          '',
          '',
          '',
          'GM HARI INI',
          '',
          'S/D HARI INI (NET)',
          '',
          '',
          '',
          'GM S/D HARI INI',
          '',
        ],
        [
          '',
          'HPP',
          'SALES',
          'QTY',
          'STD',
          'APC',
          'Rp.',
          '%',
          'SALES',
          'QTY',
          'STD',
          'APC',
          'Rp.',
          '%',
        ],
      ];

      const scaleRp = (v: number) => Math.round(inThousands ? v / 1000 : v);

      report.rows.forEach((r) => {
        aoa.push([
          r.day,
          scaleRp(r.hpp),
          scaleRp(r.sales),
          Math.round(r.qty),
          isMultiStore ? Number(r.std.toFixed(1)) : Math.round(r.std),
          Math.round(r.apc),
          scaleRp(r.gmRp),
          Number(r.gmPct.toFixed(2)),
          scaleRp(r.sdSales),
          Math.round(r.sdQty),
          isMultiStore ? Number(r.sdStd.toFixed(1)) : Math.round(r.sdStd),
          Math.round(r.sdApc),
          scaleRp(r.sdGmRp),
          Number(r.sdGmPct.toFixed(2)),
        ]);
      });

      const avg = report.averageRow;
      aoa.push([
        `RATA-RATA (${avg.activeDays} HK)`,
        scaleRp(avg.hpp),
        scaleRp(avg.sales),
        Math.round(avg.qty),
        Number(avg.std.toFixed(1)),
        Math.round(avg.apc),
        scaleRp(avg.gmRp),
        Number(avg.gmPct.toFixed(2)),
        scaleRp(avg.sdSales),
        Math.round(avg.sdQty),
        Number(avg.sdStd.toFixed(1)),
        Math.round(avg.sdApc),
        scaleRp(avg.sdGmRp),
        Number(avg.sdGmPct.toFixed(2)),
      ]);

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!merges'] = [
        { s: { r: 0, c: 0 }, e: { r: 0, c: 13 } },
        { s: { r: 1, c: 0 }, e: { r: 1, c: 13 } },
        { s: { r: 5, c: 0 }, e: { r: 6, c: 0 } },
        { s: { r: 5, c: 1 }, e: { r: 5, c: 5 } },
        { s: { r: 5, c: 6 }, e: { r: 5, c: 7 } },
        { s: { r: 5, c: 8 }, e: { r: 5, c: 11 } },
        { s: { r: 5, c: 12 }, e: { r: 5, c: 13 } },
      ];
      ws['!cols'] = [
        { wch: 16 },
        { wch: 14 },
        { wch: 14 },
        { wch: 10 },
        { wch: 10 },
        { wch: 12 },
        { wch: 14 },
        { wch: 9 },
        { wch: 15 },
        { wch: 11 },
        { wch: 11 },
        { wch: 12 },
        { wch: 15 },
        { wch: 9 },
      ];

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Perkembangan Penjualan');
      XLSX.writeFile(wb, `laporan-perkembangan-penjualan-gm-${effectiveYearStr}-${selectedMonth}.xlsx`);
      onNotify?.('Laporan Perkembangan Penjualan & GM berhasil diekspor (.xlsx).', 'success');
    } catch {
      onNotify?.('Gagal mengekspor laporan Excel.', 'warning');
    }
  };

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 print-break-avoid">
      {/* Compact Minimalist Header: Left Title/Info + Right Single-Row Controls */}
      <div className="flex flex-wrap items-end justify-between gap-3 mb-4">
        <div className="min-w-0">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Laporan Perkembangan Penjualan &amp; Gross Margin
          </h2>
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-slate-500 dark:text-slate-400 mt-0.5">
            <span className="font-medium text-slate-600 dark:text-slate-300">
              {report.periodRangeLabel}
            </span>
            <span>·</span>
            <span>
              <span className="font-semibold text-slate-700 dark:text-slate-200">TOKO:</span>{' '}
              <span className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                {headerStoreMeta.code}
              </span>{' '}
              {headerStoreMeta.name}
            </span>
            {isMultiStore && (
              <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-amber-100/90 dark:bg-indigo-950/80 text-[11px] text-amber-900 dark:text-indigo-300 font-semibold">
                Rata-rata {report.averageRow.storeCount} Toko
              </span>
            )}
          </div>
        </div>

        {/* Single-Row Compact Controls (replaces TYPE: SAME STORE) */}
        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton size="xs" />
          {/* Store Multi-Select Dropdown */}
          <div className="relative" ref={popoverRef}>
            <button
              type="button"
              onClick={() => (storePopoverOpen ? handleCancelStores() : openStorePopover())}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/90 hover:bg-slate-100 dark:hover:bg-slate-800 text-xs font-semibold text-slate-800 dark:text-slate-100 transition-colors"
            >
              <Store className="w-3.5 h-3.5 text-[#F9A602] shrink-0" />
              <span className="max-w-[180px] truncate">{storeButtonLabel}</span>
              <ChevronDown
                className={`w-3.5 h-3.5 text-slate-400 transition-transform ${
                  storePopoverOpen ? 'rotate-180' : ''
                }`}
              />
            </button>

            {storePopoverOpen && (
              <ExcelFilterPopover
                className="absolute right-0 top-full mt-1.5 z-40"
                widthClass="w-72"
                options={storeOptions.map((opt) => ({
                  value: opt.primary.id,
                  label: opt.displayName,
                  subLabel: opt.primary.code ? `(${opt.primary.code})` : undefined,
                  searchText: `${opt.primary.code} ${opt.primary.name}`,
                }))}
                selectedValues={effectiveOptionKeys}
                onApply={(nextValues) => {
                  setSelectedOptionKeys(nextValues.length > 0 ? nextValues : allOptionKeys);
                  setStorePopoverOpen(false);
                }}
                onCancel={handleCancelStores}
              />
            )}
          </div>

          {/* Month & Year Period Picker */}
          <div className="inline-flex items-center gap-1 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/90 px-2.5 py-1.5">
            <Calendar className="w-3.5 h-3.5 text-slate-400 shrink-0" />
            <select
              aria-label="Bulan Laporan Perkembangan Penjualan"
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
              className="bg-transparent text-xs font-semibold text-slate-700 dark:text-slate-200 focus:outline-none cursor-pointer pr-0.5"
            >
              {MONTH_OPTIONS.map((m) => (
                <option
                  key={m.value}
                  value={m.value}
                  className="bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100"
                >
                  {m.label}
                </option>
              ))}
            </select>
            <span className="text-slate-300 dark:text-slate-600">/</span>
            <select
              aria-label="Tahun Laporan Perkembangan Penjualan"
              value={effectiveYearStr}
              onChange={(e) => setSelectedYear(e.target.value)}
              className="bg-transparent text-xs font-semibold text-slate-700 dark:text-slate-200 focus:outline-none cursor-pointer pr-0.5"
            >
              {availableYears.map((yr) => (
                <option
                  key={yr}
                  value={yr}
                  className="bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100"
                >
                  {yr}
                </option>
              ))}
            </select>
          </div>

          {/* Unit Toggle: Full Rp | Ribuan */}
          <div
            role="group"
            aria-label="Satuan Nominal Laporan Harian"
            className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700 text-xs"
          >
            <button
              type="button"
              onClick={() => setUnitMode('full')}
              className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                unitMode === 'full'
                  ? 'bg-[#F9A602] text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              Full Rp
            </button>
            <button
              type="button"
              onClick={() => setUnitMode('thousand')}
              className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                unitMode === 'thousand'
                  ? 'bg-[#F9A602] text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              Ribuan
            </button>
          </div>

          {/* Export Excel */}
          {canExport && (
            <button
              type="button"
              onClick={handleExportXLSX}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5 text-[#F9A602]" />
              <span>Export Excel</span>
            </button>
          )}
        </div>
      </div>

      {/* Exact 14-Column Table Matching Reference Image */}
      <div className="overflow-x-auto max-h-[640px] rounded-xl border border-slate-200 dark:border-slate-700">
        <table className="w-full text-left border-collapse text-xs">
          <thead className="sticky top-0 z-20">
            <tr className="bg-amber-50 dark:bg-slate-800 text-slate-800 dark:text-slate-100 font-bold border-b border-slate-300 dark:border-slate-700">
              <th
                rowSpan={2}
                className="py-2.5 px-3 text-center align-middle sticky left-0 z-30 bg-amber-50 dark:bg-slate-800 border-r border-slate-300 dark:border-slate-700 whitespace-nowrap min-w-[60px]"
              >
                TGL
              </th>
              <th
                colSpan={5}
                className="py-2 px-3 text-center align-middle border-r border-slate-300 dark:border-slate-700 tracking-wide whitespace-nowrap"
              >
                HARI INI (NET)
              </th>
              <th
                colSpan={2}
                className="py-2 px-3 text-center align-middle border-r border-slate-300 dark:border-slate-700 tracking-wide whitespace-nowrap"
              >
                GM HARI INI
              </th>
              <th
                colSpan={4}
                className="py-2 px-3 text-center align-middle border-r border-slate-300 dark:border-slate-700 tracking-wide whitespace-nowrap"
              >
                S/D HARI INI (NET)
              </th>
              <th
                colSpan={2}
                className="py-2 px-3 text-center align-middle tracking-wide whitespace-nowrap"
              >
                GM S/D HARI INI
              </th>
            </tr>
            <tr className="bg-amber-50/90 dark:bg-slate-800/95 text-slate-700 dark:text-slate-200 font-semibold border-b-2 border-slate-300 dark:border-slate-600 whitespace-nowrap">
              {/* HARI INI (NET) */}
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                HPP
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                SALES
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                QTY
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                STD
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-300 dark:border-slate-700">
                APC
              </th>
              {/* GM HARI INI */}
              <th
                title="Otomatis: Sales Net DPP - Total HPP"
                className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70"
              >
                Rp.
              </th>
              <th
                title="Otomatis: (GP / NS DPP) × 100%"
                className="py-2 px-2.5 text-right border-r border-slate-300 dark:border-slate-700"
              >
                %
              </th>
              {/* S/D HARI INI (NET) */}
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                SALES
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                QTY
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70">
                STD
              </th>
              <th className="py-2 px-2.5 text-right border-r border-slate-300 dark:border-slate-700">
                APC
              </th>
              {/* GM S/D HARI INI */}
              <th
                title="Otomatis: Sales Net DPP (s/d) - Total HPP (s/d)"
                className="py-2 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70"
              >
                Rp.
              </th>
              <th
                title="Otomatis: (GP s/d / NS DPP s/d) × 100%"
                className="py-2 px-2.5 text-right"
              >
                %
              </th>
            </tr>
          </thead>

          <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
            {report.rows.map((row) => {
              const mutedZero = !row.hasActivity
                ? 'text-slate-400 dark:text-slate-500'
                : 'text-slate-800 dark:text-slate-200';
              return (
                <tr
                  key={row.dateISO}
                  className="group bg-white dark:bg-slate-900 hover:bg-amber-50/50 dark:hover:bg-slate-800/60 transition-colors"
                >
                  <td className="py-2 px-3 text-center font-mono-num font-bold text-slate-900 dark:text-white sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-amber-50/80 dark:group-hover:bg-slate-800 border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                    {row.day}
                  </td>

                  {/* HARI INI (NET) */}
                  <td className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap ${mutedZero}`}>
                    {formatRupiahCell(row.hpp, inThousands)}
                  </td>
                  <td
                    className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap ${
                      row.hasActivity
                        ? 'font-semibold text-slate-900 dark:text-white'
                        : 'text-slate-400 dark:text-slate-500'
                    }`}
                  >
                    {formatRupiahCell(row.sales, inThousands)}
                  </td>
                  <td className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap ${mutedZero}`}>
                    {formatCountCell(row.qty, false)}
                  </td>
                  <td className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap ${mutedZero}`}>
                    {formatCountCell(row.std, isMultiStore)}
                  </td>
                  <td
                    className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap border-r border-slate-300 dark:border-slate-700 ${
                      row.hasActivity
                        ? 'font-semibold text-slate-900 dark:text-white'
                        : 'text-slate-400 dark:text-slate-500'
                    }`}
                  >
                    {formatApcDecimalNoFraction(row.apc)}
                  </td>

                  {/* GM HARI INI */}
                  <td className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap ${mutedZero}`}>
                    {formatRupiahCell(row.gmRp, inThousands)}
                  </td>
                  <td
                    className={`py-2 px-2.5 text-right font-mono-num whitespace-nowrap border-r border-slate-300 dark:border-slate-700 ${
                      row.hasActivity
                        ? row.gmPct < 0
                          ? 'text-red-600 dark:text-rose-400 font-semibold'
                          : 'text-slate-900 dark:text-emerald-400 font-semibold'
                        : 'text-slate-400 dark:text-slate-500'
                    }`}
                  >
                    {formatGmPctCell(row.gmPct)}
                  </td>

                  {/* S/D HARI INI (NET) */}
                  <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white whitespace-nowrap">
                    {formatRupiahCell(row.sdSales, inThousands)}
                  </td>
                  <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                    {formatCountCell(row.sdQty, false)}
                  </td>
                  <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                    {formatCountCell(row.sdStd, isMultiStore)}
                  </td>
                  <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-slate-900 dark:text-white border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                    {formatApcDecimalNoFraction(row.sdApc)}
                  </td>

                  {/* GM S/D HARI INI */}
                  <td className="py-2 px-2.5 text-right font-mono-num text-slate-800 dark:text-slate-200 whitespace-nowrap">
                    {formatRupiahCell(row.sdGmRp, inThousands)}
                  </td>
                  <td
                    className={`py-2 px-2.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                      row.sdSales === 0
                        ? 'text-slate-400 dark:text-slate-500'
                        : row.sdGmPct < 0
                          ? 'text-red-600 dark:text-rose-400'
                          : 'text-slate-900 dark:text-emerald-400'
                    }`}
                  >
                    {formatGmPctCell(row.sdGmPct)}
                  </td>
                </tr>
              );
            })}
          </tbody>

          {/* Bottom Row: RATA-RATA (Always Average, Never Total) */}
          <tfoot className="sticky bottom-0 z-20">
            <tr
              title={`Rata-rata harian dari ${report.averageRow.activeDays} hari aktif${
                isMultiStore ? ` · Rata-rata per toko (${report.averageRow.storeCount} toko)` : ''
              }`}
              className="bg-amber-50 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 font-bold text-slate-900 dark:text-white"
            >
              <td className="py-2.5 px-3 text-center sticky left-0 z-30 bg-amber-50 dark:bg-slate-800 border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                <div className="leading-tight">RATA-RATA</div>
                <div className="text-[10px] font-medium text-slate-500 dark:text-slate-400 leading-tight">
                  {report.averageRow.activeDays} HK
                </div>
              </td>

              {/* HARI INI (NET) Average */}
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatRupiahCell(report.averageRow.hpp, inThousands)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatRupiahCell(report.averageRow.sales, inThousands)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatCountCell(report.averageRow.qty, false)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatCountCell(report.averageRow.std, true)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                {formatApcDecimalNoFraction(report.averageRow.apc)}
              </td>

              {/* GM HARI INI Average */}
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatRupiahCell(report.averageRow.gmRp, inThousands)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-900 dark:text-emerald-400 border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                {formatGmPctCell(report.averageRow.gmPct)}
              </td>

              {/* S/D HARI INI (NET) Average */}
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatRupiahCell(report.averageRow.sdSales, inThousands)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatCountCell(report.averageRow.sdQty, false)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatCountCell(report.averageRow.sdStd, true)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num border-r border-slate-300 dark:border-slate-700 whitespace-nowrap">
                {formatApcDecimalNoFraction(report.averageRow.sdApc)}
              </td>

              {/* GM S/D HARI INI Average */}
              <td className="py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap">
                {formatRupiahCell(report.averageRow.sdGmRp, inThousands)}
              </td>
              <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-900 dark:text-emerald-400 whitespace-nowrap">
                {formatGmPctCell(report.averageRow.sdGmPct)}
              </td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
};
