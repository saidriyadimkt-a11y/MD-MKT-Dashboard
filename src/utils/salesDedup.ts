import { DailySalesPerfRecord, Transaction, TransactionItem } from '../types/retail';

/**
 * Years designated as Data History Sales (2024 & 2025).
 * All other years (e.g. 2026+) are treated as Current / Master Sales periods
 * whose Net Sales MUST come strictly from Master > Sales (Net Sales DPP).
 */
export const HISTORY_SALES_YEARS = new Set<number>([2024, 2025]);

export function isHistorySalesYear(year: number): boolean {
  return HISTORY_SALES_YEARS.has(year);
}

/**
 * Canonical deduplication key for a Transaction record.
 * Normalized (trimmed & lowercased) across dateISO + branchId + receiptNo/id so
 * re-uploads, merges, and reloads can never accumulate duplicate invoices.
 */
export function buildTransactionDedupKey(tx: Transaction): string {
  const datePart = (tx.dateISO || '').trim();
  const branchPart = (tx.branchId || '').trim().toLowerCase();
  const receiptPart = (tx.receiptNo || tx.id || '').trim().toLowerCase();
  if (!receiptPart) return '';
  return `${datePart}::${branchPart}::${receiptPart}`;
}

/**
 * Deduplicate an array of transactions using canonical normalized keys.
 * When two entries share the exact same key, keeps the latest valid entry.
 */
export function deduplicateTransactions(list: Transaction[]): Transaction[] {
  if (!Array.isArray(list) || list.length <= 1) {
    return Array.isArray(list) ? list : [];
  }
  const map = new Map<string, Transaction>();
  for (let i = 0; i < list.length; i++) {
    const tx = list[i];
    if (!tx || !tx.dateISO || !tx.branchId) continue;
    const key = buildTransactionDedupKey(tx);
    if (!key) continue;
    map.set(key, tx);
  }
  return Array.from(map.values());
}

/**
 * Canonical deduplication key for a DailySalesPerfRecord.
 * Strictly keyed by (branchId, dateISO) so two records for the same store & day
 * can NEVER coexist (even if one came from an imported file with a legacy id).
 */
export function buildDailyPerfDedupKey(
  rec: Pick<DailySalesPerfRecord, 'branchId' | 'dateISO'>
): string {
  const branchPart = (rec.branchId || '').trim();
  const datePart = (rec.dateISO || '').trim();
  if (!branchPart || !datePart) return '';
  return `${branchPart}::${datePart}`;
}

/**
 * Resolve canonical Net Sales (DPP) for a single line item.
 * Always returns DPP (excluding 11% PPN), never gross total.
 */
export function resolveLineNetSalesDpp(
  it: Pick<TransactionItem, 'dpp' | 'total' | 'qty' | 'unitPrice'>
): number {
  if (typeof it.dpp === 'number' && Number.isFinite(it.dpp) && it.dpp !== 0) {
    return it.dpp;
  }
  if (typeof it.total === 'number' && Number.isFinite(it.total) && it.total !== 0) {
    return it.total / 1.11;
  }
  if (
    typeof it.qty === 'number' &&
    typeof it.unitPrice === 'number' &&
    Number.isFinite(it.qty * it.unitPrice)
  ) {
    return (it.qty * it.unitPrice) / 1.11;
  }
  return 0;
}

/**
 * Resolve canonical Net Sales (DPP) for a single Transaction record.
 * Always returns DPP (excluding 11% PPN), never gross totalAmount.
 */
export function resolveTransactionNetSalesDpp(tx: Transaction): number {
  if (Array.isArray(tx.items) && tx.items.length > 0) {
    let itemsDpp = 0;
    for (let i = 0; i < tx.items.length; i++) {
      itemsDpp += resolveLineNetSalesDpp(tx.items[i]);
    }
    if (itemsDpp !== 0) return itemsDpp;
  }
  if (typeof tx.totalDpp === 'number' && Number.isFinite(tx.totalDpp) && tx.totalDpp !== 0) {
    return tx.totalDpp;
  }
  if (typeof tx.totalAmount === 'number' && Number.isFinite(tx.totalAmount)) {
    return tx.totalAmount / 1.11;
  }
  return 0;
}

/**
 * Resolve canonical Net Sales (DPP) for a DailySalesPerfRecord.
 * Always prioritizes exact `netSalesDpp` whenever transaction-backed DPP exists so
 * ALL reports, tables, charts, and KPIs align 100% with Net Sales DPP & GM% reports.
 */
export function resolvePerfNetSales(rec: DailySalesPerfRecord): number {
  if (
    typeof rec.netSalesDpp === 'number' &&
    Number.isFinite(rec.netSalesDpp) &&
    rec.netSalesDpp > 0
  ) {
    return rec.netSalesDpp;
  }
  return Number.isFinite(rec.spdActual) ? rec.spdActual : 0;
}

/**
 * Deduplicate DailySalesPerfRecord entries strictly by canonical (branchId, dateISO).
 * - Always normalizes `id` to `${branchId}::${dateISO}`.
 * - Always preserves exact transaction `netSalesDpp` & `grossProfitActual` when present
 *   on either record so DPP Net Sales & GM% remain consistent across all views.
 */
export function deduplicateDailyPerfRecords(
  list: DailySalesPerfRecord[]
): DailySalesPerfRecord[] {
  if (!Array.isArray(list) || list.length === 0) return [];
  const map = new Map<string, DailySalesPerfRecord>();

  for (let i = 0; i < list.length; i++) {
    const rec = list[i];
    if (!rec || !rec.branchId || !rec.dateISO) continue;
    if (rec.spdActual <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0 && !(rec.netSalesDpp && rec.netSalesDpp > 0)) {
      continue;
    }

    const key = buildDailyPerfDedupKey(rec);
    if (!key) continue;

    const normalized: DailySalesPerfRecord = rec.id === key ? rec : { ...rec, id: key };
    const prev = map.get(key);
    if (!prev) {
      map.set(key, normalized);
      continue;
    }

    const prevIsImported = prev.source !== 'tx-aggregated';
    const currIsImported = normalized.source !== 'tx-aggregated';

    if (prevIsImported && !currIsImported) {
      const hasCurrDpp =
        typeof normalized.netSalesDpp === 'number' &&
        Number.isFinite(normalized.netSalesDpp) &&
        normalized.netSalesDpp > 0;
      const hasCurrGp =
        typeof normalized.grossProfitActual === 'number' &&
        Number.isFinite(normalized.grossProfitActual);
      if (hasCurrDpp || hasCurrGp) {
        map.set(key, {
          ...prev,
          ...(hasCurrDpp ? { netSalesDpp: normalized.netSalesDpp } : {}),
          ...(hasCurrGp && prev.grossProfitActual === undefined
            ? { grossProfitActual: normalized.grossProfitActual }
            : {}),
        });
      }
      continue;
    }

    if (!prevIsImported && currIsImported) {
      const hasPrevDpp =
        typeof prev.netSalesDpp === 'number' &&
        Number.isFinite(prev.netSalesDpp) &&
        prev.netSalesDpp > 0;
      const hasPrevGp =
        typeof prev.grossProfitActual === 'number' && Number.isFinite(prev.grossProfitActual);
      map.set(key, {
        ...normalized,
        ...(hasPrevDpp && !(normalized.netSalesDpp && normalized.netSalesDpp > 0)
          ? { netSalesDpp: prev.netSalesDpp }
          : {}),
        ...(normalized.grossProfitActual === undefined && hasPrevGp
          ? { grossProfitActual: prev.grossProfitActual }
          : {}),
      });
      continue;
    }

    map.set(key, normalized);
  }

  return Array.from(map.values());
}

/**
 * Build the SINGLE unified, canonical daily performance record list used across ALL
 * reports, charts, KPIs, and tables.
 *
 * Centralized Net Sales Rules:
 * 1. Years 2024 & 2025 (Data History Sales):
 *    - Reads Net Sales from uploaded History Sales transactions (`transactions` for 2024/2025
 *      in exact Net Sales DPP), supplemented only on non-overlapping dates by 2024/2025
 *      history perf records (never polluted by 2026 `spdLy` columns).
 * 2. Non-2024/2025 years (e.g., 2026+):
 *    - When `Master > Sales` (`transactions`) contains data for that year, Net Sales comes
 *      STRICTLY from `Master > Sales` (`Net Sales DPP`), never overwritten or inflated by
 *      separate non-DPP SPD imports or legacy records for dates not in Master > Sales.
 *    - If a year has zero `Master > Sales` transactions, cleanly falls back to deduplicated
 *      `dailyPerfRecords` (using `resolvePerfNetSales`).
 * 3. Guarantees AT MOST ONE record per `(branchId, dateISO)` with `spdActual === netSalesDpp`
 *    whenever backed by transactions so SPD, APC, Net Sales, and GM% are 100% consistent.
 */
export interface CanonicalPerfOptions {
  /**
   * When `transactions` in browser memory only holds a recent window starting from `loadedTxFromDateISO`
   * (while older transactions remain in PostgreSQL), keep pre-aggregated `dailyPerfRecords` for dates
   * earlier than `loadedTxFromDateISO` instead of discarding them.
   */
  loadedTxFromDateISO?: string;
}

export function buildCanonicalDailyPerfRecords(
  dailyPerfRecords: DailySalesPerfRecord[],
  transactions: Transaction[],
  options?: CanonicalPerfOptions
): DailySalesPerfRecord[] {
  const loadedTxFromDateISO = options?.loadedTxFromDateISO || '';
  const dedupedPerfs = deduplicateDailyPerfRecords(dailyPerfRecords);
  const dedupedTxs = deduplicateTransactions(transactions);

  // Index existing perf records by (branchId::dateISO) for metadata (GP, siteName, targets, etc.)
  const perfByKey = new Map<string, DailySalesPerfRecord>();
  for (let i = 0; i < dedupedPerfs.length; i++) {
    const rec = dedupedPerfs[i];
    const key = buildDailyPerfDedupKey(rec);
    if (key) perfByKey.set(key, rec);
  }

  // Aggregate deduplicated non-Retur Master Sales transactions per (branchId::dateISO)
  const txAggByKey = new Map<
    string,
    {
      branchId: string;
      dateISO: string;
      netSalesDpp: number;
      txCount: number;
    }
  >();
  const masterTxYears = new Set<number>();

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (tx.status === 'Retur' || !tx.dateISO || !tx.branchId) continue;
    const ns = resolveTransactionNetSalesDpp(tx);
    const yr = Number(tx.dateISO.slice(0, 4));
    if (yr > 2000 && ns > 0) {
      masterTxYears.add(yr);
    }
    const key = `${tx.branchId.trim()}::${tx.dateISO.trim()}`;
    const existing = txAggByKey.get(key);
    if (existing) {
      existing.netSalesDpp += ns;
      existing.txCount += 1;
    } else {
      txAggByKey.set(key, {
        branchId: tx.branchId.trim(),
        dateISO: tx.dateISO.trim(),
        netSalesDpp: ns,
        txCount: 1,
      });
    }
  }

  const canonicalByKey = new Map<string, DailySalesPerfRecord>();

  // Step A: Emit all Master > Sales (and uploaded History Sales) transaction-backed days first.
  // Net Sales is strictly DPP (`netSalesDpp`), ensuring 100% alignment across all reports.
  txAggByKey.forEach((agg, key) => {
    const existingPerf = perfByKey.get(key);
    const ns = Math.round(agg.netSalesDpp);
    const txCount = agg.txCount;
    const apc = txCount > 0 ? Math.round(ns / txCount) : 0;

    if (existingPerf) {
      const hasImportedStd =
        existingPerf.source !== 'tx-aggregated' && existingPerf.stdActual > 0;
      const resolvedStd = hasImportedStd ? existingPerf.stdActual : txCount;
      const resolvedApc =
        resolvedStd > 0 ? Math.round(ns / resolvedStd) : existingPerf.apcActual;
      canonicalByKey.set(key, {
        ...existingPerf,
        id: key,
        spdActual: ns,
        netSalesDpp: ns,
        stdActual: resolvedStd,
        apcActual: resolvedApc,
        // Clear stale imported spdLm/spdLy on Master Sales-backed years so comparisons
        // always compute cleanly from actual History Sales / Master Sales periods
        spdLm: 0,
        stdLm: 0,
        apcLm: 0,
        spdLy: 0,
        stdLy: 0,
        apcLy: 0,
        source: hasImportedStd ? existingPerf.source : 'tx-aggregated',
      });
    } else {
      canonicalByKey.set(key, {
        id: key,
        branchId: agg.branchId,
        siteName: agg.branchId,
        dateISO: agg.dateISO,
        dayLabel: agg.dateISO,
        spdActual: ns,
        netSalesDpp: ns,
        spdLm: 0,
        spdLy: 0,
        spdGrowthLmPct: null,
        spdGrowthLyPct: null,
        stdActual: txCount,
        stdLm: 0,
        stdLy: 0,
        stdGrowthLmPct: null,
        stdGrowthLyPct: null,
        apcActual: apc,
        apcLm: 0,
        apcLy: 0,
        apcGrowthLmPct: null,
        apcGrowthLyPct: null,
        source: 'tx-aggregated',
      });
    }
  });

  // Step B: Include non-overlapping dailyPerfRecords ONLY when allowed by year rule:
  // - For non-2024/2025 years (e.g. 2026+): if Master > Sales transactions exist for that year,
  //   DO NOT mix in unrelated/non-Master-Sales perf rows for that year!
  // - For 2024/2025 (History Sales): allow non-overlapping history perf rows if no tx exists on that date.
  for (let i = 0; i < dedupedPerfs.length; i++) {
    const rec = dedupedPerfs[i];
    const key = buildDailyPerfDedupKey(rec);
    if (!key || canonicalByKey.has(key)) continue;

    const yr = Number(rec.dateISO.slice(0, 4));
    const isBeforePartialTxWindow = Boolean(loadedTxFromDateISO && rec.dateISO < loadedTxFromDateISO);
    if (!isHistorySalesYear(yr) && masterTxYears.has(yr) && !isBeforePartialTxWindow) {
      // Strictly enforce Master > Sales as sole Net Sales source within the loaded transaction window
      continue;
    }

    const ns = resolvePerfNetSales(rec);
    if (ns <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) continue;

    canonicalByKey.set(key, {
      ...rec,
      id: key,
      spdActual: ns,
      netSalesDpp: ns,
      apcActual: rec.stdActual > 0 ? Math.round(ns / rec.stdActual) : rec.apcActual,
    });
  }

  return Array.from(canonicalByKey.values());
}

export interface AuthoritativeSalesLedger {
  /** Total Net Sales (DPP) per dateISO (YYYY-MM-DD) within active branch scope, deduplicated per (branchId, dateISO). */
  salesByDate: Map<string, number>;
  /** Total Net Sales (DPP) per monthKey (YYYY-MM) within active branch scope, deduplicated per (branchId, dateISO). */
  salesByMonth: Map<string, number>;
  /** Years that have at least one valid actual sales record in the active branch scope. */
  scopedLiveYears: Set<number>;
  /** Years that have at least one valid actual sales record across ANY branch in the workspace. */
  globalLiveYears: Set<number>;
  /** Imported SPD LY column summed per target dateISO (strictly separate from actual sales). */
  importedLyByDate: Map<string, number>;
  /** Imported SPD LY column summed per target monthKey (strictly separate from actual sales). */
  importedLyByMonth: Map<string, number>;
  /** Whether any explicit imported record has non-zero spdLy inside the scoped branches. */
  hasImportedLyInScope: boolean;
}

/**
 * Build a single, deduplicated daily & monthly Net Sales (DPP) ledger across active branch scope.
 * Powered directly by `buildCanonicalDailyPerfRecords` so Overall Sales, Monthly Charts,
 * Daily Sales, KPIs, and GM% Reports always produce identical Net Sales numbers.
 */
export function buildAuthoritativeSalesLedger(params: {
  dailyPerfRecords: DailySalesPerfRecord[];
  transactions: Transaction[];
  scopeBranchIds: Set<string>;
  currYear: number;
  currMonthKey: string;
  mtdStartISO: string;
  mtdEndISO: string;
  loadedTxFromDateISO?: string;
}): AuthoritativeSalesLedger {
  const {
    dailyPerfRecords,
    transactions,
    scopeBranchIds,
    currYear,
    currMonthKey,
    mtdStartISO,
    mtdEndISO,
    loadedTxFromDateISO,
  } = params;

  const canonicalPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
    loadedTxFromDateISO,
  });

  const globalLiveYears = new Set<number>();
  const scopedLiveYears = new Set<number>();

  const salesByDate = new Map<string, number>();
  const salesByMonth = new Map<string, number>();
  const importedLyByDate = new Map<string, number>();
  const importedLyByMonth = new Map<string, number>();
  let hasImportedLyInScope = false;

  const isAllowedDateForCurrYear = (dateISO: string): boolean => {
    const yearNum = Number(dateISO.slice(0, 4));
    if (yearNum !== currYear) return true;
    if (dateISO > mtdEndISO) return false;
    const mKey = dateISO.slice(0, 7);
    if (mKey === currMonthKey && dateISO < mtdStartISO) return false;
    return true;
  };

  for (let i = 0; i < canonicalPerfs.length; i++) {
    const rec = canonicalPerfs[i];
    const dateISO = rec.dateISO;
    const yearNum = Number(dateISO.slice(0, 4));
    const ns = resolvePerfNetSales(rec);
    if (ns > 0 && yearNum > 2000) {
      globalLiveYears.add(yearNum);
    }

    if (!scopeBranchIds.has(rec.branchId)) continue;
    if (!isAllowedDateForCurrYear(dateISO)) continue;

    const mKey = dateISO.slice(0, 7);
    if (ns > 0) {
      salesByDate.set(dateISO, (salesByDate.get(dateISO) ?? 0) + ns);
      salesByMonth.set(mKey, (salesByMonth.get(mKey) ?? 0) + ns);
      if (yearNum > 2000) scopedLiveYears.add(yearNum);
    }

    if (rec.source !== 'tx-aggregated' && rec.spdLy > 0) {
      hasImportedLyInScope = true;
      importedLyByDate.set(dateISO, (importedLyByDate.get(dateISO) ?? 0) + rec.spdLy);
      importedLyByMonth.set(mKey, (importedLyByMonth.get(mKey) ?? 0) + rec.spdLy);
    }
  }

  return {
    salesByDate,
    salesByMonth,
    scopedLiveYears,
    globalLiveYears,
    importedLyByDate,
    importedLyByMonth,
    hasImportedLyInScope,
  };
}

/**
 * Helper to match an ISO date string (`YYYY-MM-DD` or `YYYY-MM`) against a Year & Month filter.
 * `year`: `'ALL'` or 4-digit year string (e.g. `'2026'`).
 * `month`: `'ALL'` or 2-digit month string (`'01'`..`'12'`).
 */
export function matchesYearMonthPeriod(
  isoDate: string | undefined | null,
  year: string,
  month: string
): boolean {
  if (year === 'ALL' && month === 'ALL') return true;
  const clean = (isoDate || '').trim();
  if (!/^\d{4}-\d{2}/.test(clean)) return false;
  const yPart = clean.slice(0, 4);
  const mPart = clean.slice(5, 7);
  if (year !== 'ALL' && yPart !== year) return false;
  if (month !== 'ALL' && mPart !== month) return false;
  return true;
}
