import { Branch, DailySalesPerfRecord, Product, Transaction } from '../types/retail';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from './gmMetrics';
import { buildDailyPerfDedupKey, deduplicateTransactions } from './salesDedup';

const DAYS_EN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function round2(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Math.round((val + Number.EPSILON) * 100) / 100;
}

function buildDayLabel(dateISO: string): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return dateISO;
  const dt = new Date(Date.UTC(y, m - 1, d));
  return `${d} ${DAYS_EN[dt.getUTCDay()] ?? ''}`.trim();
}

function shiftMonthISO(baseISO: string, deltaMonths: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const targetMonthStart = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
  const lastDay = new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth() + 1, 0)
  ).getUTCDate();
  const clampedDay = Math.min(d, lastDay);
  return new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth(), clampedDay)
  )
    .toISOString()
    .slice(0, 10);
}

/**
 * Pre-aggregate raw transactions per (branchId, dateISO) into DailySalesPerfRecord summaries.
 * - Deduplicates raw transactions by canonical (dateISO, branchId, receiptNo) before summing.
 * - Preserves explicitly uploaded DAILY SALES PERFORMANCE records (`source !== 'tx-aggregated'`) keyed strictly by canonical `${branchId}::${dateISO}`.
 * - Attaches pre-computed `grossProfitActual` and exact `netSalesDpp` from transactions so GM% = GP / NS DPP is always exact.
 * - Replaces/refreshes `tx-aggregated` records so dashboard KPIs & charts never have to scan raw transactions on render.
 * - Auto-fills missing Last Month (`spdLm`, `stdLm`, `apcLm`) and Growth LM% from matching prior-month records.
 */
export function syncTxAggregatedDailyPerf(
  transactions: Transaction[],
  existingPerfRecords: DailySalesPerfRecord[],
  products: Product[],
  branches: Branch[],
  options?: { preserveTxAggregatedBeforeISO?: string; preserveExistingGpBeforeISO?: string }
): DailySalesPerfRecord[] {
  const preserveBeforeISO = options?.preserveTxAggregatedBeforeISO || '';
  const preserveGpBeforeISO = options?.preserveExistingGpBeforeISO || '';
  const dedupedTransactions = deduplicateTransactions(transactions);

  const prodByCode = new Map<string, Product>();
  const prodByLooseCode = new Map<string, Product>();
  const prodByName = new Map<string, Product>();
  products.forEach((p) => {
    if (p.itemCode) {
      const k = normalizeItemCodeExact(p.itemCode);
      prodByCode.set(k, p);
      prodByLooseCode.set(normalizeItemCodeLoose(k), p);
    }
    if (p.sku) {
      const k = normalizeItemCodeExact(p.sku);
      prodByCode.set(k, p);
      prodByLooseCode.set(normalizeItemCodeLoose(k), p);
    }
    if (p.name) prodByName.set(normalizeProductNameKey(p.name), p);
  });

  const branchNameMap = new Map<string, string>();
  branches.forEach((b) => branchNameMap.set(b.id, b.name));

  // Aggregate deduplicated transactions by canonical (branchId, dateISO) in O(T * items)
  const txBuckets = new Map<
    string,
    { branchId: string; dateISO: string; netSales: number; txCount: number; grossProfit: number }
  >();

  for (let i = 0; i < dedupedTransactions.length; i++) {
    const tx = dedupedTransactions[i];
    if (tx.status === 'Retur' || !tx.dateISO || !tx.branchId) continue;

    const branchId = tx.branchId.trim();
    const dateISO = tx.dateISO.trim();
    const key = `${branchId}::${dateISO}`;
    let bucket = txBuckets.get(key);
    if (!bucket) {
      bucket = { branchId, dateISO, netSales: 0, txCount: 0, grossProfit: 0 };
      txBuckets.set(key, bucket);
    }

    let txNsDpp = 0;
    let txGp = 0;
    const items = tx.items;
    for (let j = 0; j < items.length; j++) {
      const it = items[j];
      const codeKey = normalizeItemCodeExact(it.itemCode);
      const skuKey = normalizeItemCodeExact(it.sku);
      const prod =
        (codeKey ? prodByCode.get(codeKey) ?? prodByLooseCode.get(normalizeItemCodeLoose(codeKey)) : undefined) ??
        (skuKey ? prodByCode.get(skuKey) ?? prodByLooseCode.get(normalizeItemCodeLoose(skuKey)) : undefined) ??
        prodByName.get(normalizeProductNameKey(it.productName));
      const { costPrice: unitCost, hasDailyCost } = resolveProductDailyCost(prod, dateISO);
      const { ns, gp } = resolveLineNsAndGp(it, unitCost, hasDailyCost, dateISO, 0.33);
      txNsDpp += ns;
      txGp += gp;
    }

    bucket.netSales += txNsDpp !== 0 ? txNsDpp : tx.totalDpp > 0 ? tx.totalDpp : tx.totalAmount / 1.11;
    bucket.txCount += 1;
    bucket.grossProfit += txGp;
  }

  const mergedMap = new Map<string, DailySalesPerfRecord>();
  const preservedGpByKey = new Map<string, number>();

  // 1. Keep all explicitly imported SPD/STD/APC records intact using canonical branchId::dateISO key
  // Also preserve older tx-aggregated rows outside the partial loaded transaction window so historical summaries are never lost
  for (let i = 0; i < existingPerfRecords.length; i++) {
    const rec = existingPerfRecords[i];
    if (
      preserveGpBeforeISO &&
      rec.dateISO &&
      rec.dateISO < preserveGpBeforeISO &&
      typeof rec.grossProfitActual === 'number' &&
      Number.isFinite(rec.grossProfitActual)
    ) {
      const gpKey = buildDailyPerfDedupKey(rec);
      if (gpKey) preservedGpByKey.set(gpKey, rec.grossProfitActual);
    }
    if (rec.source === 'tx-aggregated') {
      if (preserveBeforeISO && rec.dateISO && rec.dateISO < preserveBeforeISO) {
        const canonicalId = buildDailyPerfDedupKey(rec);
        if (canonicalId && !txBuckets.has(canonicalId)) {
          mergedMap.set(canonicalId, rec.id === canonicalId ? rec : { ...rec, id: canonicalId });
        }
      }
      continue;
    }
    if (rec.spdActual <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) continue;

    const canonicalId = buildDailyPerfDedupKey(rec);
    if (!canonicalId) continue;

    const bucket = txBuckets.get(canonicalId);
    if (bucket && (bucket.netSales !== 0 || bucket.grossProfit !== 0)) {
      const bucketSpd = round2(bucket.netSales);
      const preservedStd = rec.stdActual > 0 ? rec.stdActual : bucket.txCount;
      const resolvedApc = preservedStd > 0 ? round2(bucketSpd / preservedStd) : rec.apcActual;
      const preservedGp = preservedGpByKey.get(canonicalId);
      mergedMap.set(canonicalId, {
        ...rec,
        id: canonicalId,
        spdActual: bucketSpd,
        stdActual: preservedStd,
        apcActual: resolvedApc,
        // Preserve imported source so explicit DAILY SALES PERFORMANCE STD/APC is never overwritten by txCount
        source: rec.source || ('imported' as const),
        netSalesDpp: bucketSpd,
        grossProfitActual: preservedGp !== undefined ? preservedGp : round2(bucket.grossProfit),
      });
    } else {
      mergedMap.set(canonicalId, rec.id === canonicalId ? rec : { ...rec, id: canonicalId });
    }
  }

  // 2. Fill remaining (branchId, dateISO) buckets from raw transactions
  txBuckets.forEach((bucket, id) => {
    if (mergedMap.has(id)) return;
    if (bucket.netSales === 0 && bucket.txCount <= 0 && bucket.grossProfit === 0) return;

    const spdActual = round2(bucket.netSales);
    const stdActual = bucket.txCount;
    const apcActual = stdActual > 0 ? round2(spdActual / stdActual) : 0;
    const preservedGp = preservedGpByKey.get(id);

    mergedMap.set(id, {
      id,
      dateISO: bucket.dateISO,
      dayLabel: buildDayLabel(bucket.dateISO),
      branchId: bucket.branchId,
      siteName: branchNameMap.get(bucket.branchId) ?? bucket.branchId,
      source: 'tx-aggregated',
      spdActual,
      spdLm: 0,
      spdLy: 0,
      spdGrowthLmPct: null,
      spdGrowthLyPct: null,
      stdActual,
      stdLm: 0,
      stdLy: 0,
      stdGrowthLmPct: null,
      stdGrowthLyPct: null,
      apcActual,
      apcLm: 0,
      apcLy: 0,
      apcGrowthLmPct: null,
      apcGrowthLyPct: null,
      netSalesDpp: spdActual,
      grossProfitActual: preservedGp !== undefined ? preservedGp : round2(bucket.grossProfit),
    });
  });

  // 3. Auto-fill Last Month (LM) values and Growth LM% whenever prior-month records exist
  const enriched: DailySalesPerfRecord[] = [];
  mergedMap.forEach((rec) => {
    const lmDateISO = shiftMonthISO(rec.dateISO, -1);
    const lmRec = mergedMap.get(`${rec.branchId}::${lmDateISO}`);

    const lmSpdSource = lmRec && lmRec.spdActual > 0 ? lmRec.spdActual : 0;
    const lmStdSource = lmRec && lmRec.stdActual > 0 ? lmRec.stdActual : 0;
    const lmApcSource =
      lmRec && lmRec.apcActual > 0
        ? lmRec.apcActual
        : lmStdSource > 0
          ? round2(lmSpdSource / lmStdSource)
          : 0;

    const isTxAgg = rec.source === 'tx-aggregated';
    const spdLm = isTxAgg ? lmSpdSource : rec.spdLm > 0 ? rec.spdLm : lmSpdSource;
    const stdLm = isTxAgg ? lmStdSource : rec.stdLm > 0 ? rec.stdLm : lmStdSource;
    const rawApcLm = isTxAgg ? lmApcSource : rec.apcLm > 0 ? rec.apcLm : lmApcSource;
    const apcLm = rawApcLm > 0 ? rawApcLm : stdLm > 0 && spdLm > 0 ? round2(spdLm / stdLm) : 0;

    const spdGrowthLmPct =
      !isTxAgg && rec.spdGrowthLmPct !== null
        ? rec.spdGrowthLmPct
        : spdLm > 0
          ? round2(((rec.spdActual - spdLm) / spdLm) * 100)
          : null;
    const stdGrowthLmPct =
      !isTxAgg && rec.stdGrowthLmPct !== null
        ? rec.stdGrowthLmPct
        : stdLm > 0
          ? round2(((rec.stdActual - stdLm) / stdLm) * 100)
          : null;
    const apcGrowthLmPct =
      !isTxAgg && rec.apcGrowthLmPct !== null
        ? rec.apcGrowthLmPct
        : apcLm > 0
          ? round2(((rec.apcActual - apcLm) / apcLm) * 100)
          : null;

    if (
      spdLm !== rec.spdLm ||
      stdLm !== rec.stdLm ||
      apcLm !== rec.apcLm ||
      spdGrowthLmPct !== rec.spdGrowthLmPct ||
      stdGrowthLmPct !== rec.stdGrowthLmPct ||
      apcGrowthLmPct !== rec.apcGrowthLmPct
    ) {
      enriched.push({
        ...rec,
        spdLm,
        stdLm,
        apcLm,
        spdGrowthLmPct,
        stdGrowthLmPct,
        apcGrowthLmPct,
      });
    } else {
      enriched.push(rec);
    }
  });

  return enriched.sort((a, b) => {
    if (a.dateISO !== b.dateISO) return a.dateISO.localeCompare(b.dateISO);
    return a.siteName.localeCompare(b.siteName);
  });
}
