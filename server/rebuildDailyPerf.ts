import { getPool, withTransaction } from './db.ts';
import type { DailySalesPerfRecord, Transaction } from '../src/types/retail.ts';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from '../src/utils/gmMetrics.ts';

const DAYS_EN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function round2(v: number): number {
  return Number.isFinite(v) ? Math.round((v + Number.EPSILON) * 100) / 100 : 0;
}

function makeDayLabel(dateISO: string): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return dateISO;
  const dt = new Date(Date.UTC(y, m - 1, d));
  return `${d} ${DAYS_EN[dt.getUTCDay()] ?? ''}`.trim();
}

function shiftMonthISO(baseISO: string, deltaMonths: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const target = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
  const lastDay = new Date(
    Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)
  ).getUTCDate();
  return new Date(
    Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), Math.min(d, lastDay))
  )
    .toISOString()
    .slice(0, 10);
}

function safeInt32(v: unknown, fallback = 0): number {
  const n = Math.round(Number(v) || fallback);
  if (n > 2147483647) return 2147483647;
  if (n < -2147483648) return -2147483648;
  return n;
}

export interface RecomputeDailyPerfResult {
  updatedCount: number;
  totalPerfRows: number;
  monthsProcessed: number;
  orphansRemoved: number;
  dailyPerfRecords: DailySalesPerfRecord[];
}

/**
 * Recompute `daily_perf_records` directly in PostgreSQL from `transactions` + `products`.
 * - When `months` is omitted/empty, performs a FULL authoritative rebuild across ALL months in
 *   `transactions` AND removes stale/orphan rows belonging to non-existent/seed branch IDs.
 * - When `months` is provided (e.g. ['2026-10']), recomputes only those months and upserts them
 *   without touching other historical months.
 */
export async function recomputeDailyPerfInPg(options?: {
  months?: string[];
  cleanOrphans?: boolean;
}): Promise<RecomputeDailyPerfResult> {
  const pool = getPool();
  const targetMonths = Array.isArray(options?.months)
    ? Array.from(
        new Set(
          options.months
            .filter((m): m is string => typeof m === 'string' && /^\d{4}-\d{2}$/.test(m.trim()))
            .map((m) => m.trim())
        )
      ).sort()
    : [];

  const isFullRebuild = targetMonths.length === 0;
  const cleanOrphans = options?.cleanOrphans ?? isFullRebuild;

  const [brRes, prodRes, monthsAllRes] = await Promise.all([
    pool.query<{ id: string; name: string }>('SELECT id, name FROM branches'),
    pool.query<{
      item_code: string;
      sku: string;
      name: string;
      cost_price: string | number;
      daily_cost_by_date: Record<string, number> | null;
    }>('SELECT item_code, sku, name, cost_price, daily_cost_by_date FROM products'),
    isFullRebuild
      ? pool.query<{ ym: string }>(
          `SELECT DISTINCT left(date_iso, 7) AS ym FROM transactions WHERE date_iso ~ '^[0-9]{4}-[0-9]{2}' ORDER BY 1`
        )
      : Promise.resolve({ rows: targetMonths.map((ym) => ({ ym })) }),
  ]);

  const branchNameMap = new Map(brRes.rows.map((b) => [b.id.trim(), b.name]));
  const prodByCode = new Map<string, { costPrice: number; dailyCostByDate?: Record<string, number> }>();
  const prodByLoose = new Map<string, { costPrice: number; dailyCostByDate?: Record<string, number> }>();
  const prodByName = new Map<string, { costPrice: number; dailyCostByDate?: Record<string, number> }>();

  for (const r of prodRes.rows) {
    const prod = {
      costPrice: Number(r.cost_price) || 0,
      dailyCostByDate:
        r.daily_cost_by_date && typeof r.daily_cost_by_date === 'object'
          ? r.daily_cost_by_date
          : undefined,
    };
    if (r.item_code) {
      const k = normalizeItemCodeExact(r.item_code);
      prodByCode.set(k, prod);
      prodByLoose.set(normalizeItemCodeLoose(k), prod);
    }
    if (r.sku) {
      const k = normalizeItemCodeExact(r.sku);
      prodByCode.set(k, prod);
      prodByLoose.set(normalizeItemCodeLoose(k), prod);
    }
    if (r.name) {
      prodByName.set(normalizeProductNameKey(r.name), prod);
    }
  }

  const txBuckets = new Map<
    string,
    { branchId: string; dateISO: string; netSales: number; txCount: number; grossProfit: number }
  >();

  for (const { ym } of monthsAllRes.rows) {
    const txRes = await pool.query<{
      id: string;
      receipt_no: string;
      date_iso: string;
      branch_id: string;
      status: string;
      items: Transaction['items'];
      total_amount: string | number;
      total_dpp: string | number;
    }>(
      `SELECT id, receipt_no, date_iso, branch_id, status, items, total_amount, total_dpp
       FROM transactions WHERE date_iso LIKE $1`,
      [`${ym}%`]
    );

    const dedup = new Map<string, (typeof txRes.rows)[number]>();
    for (const tx of txRes.rows) {
      const rp = String(tx.receipt_no || tx.id || '').trim().toLowerCase();
      if (!rp || !tx.date_iso || !tx.branch_id) continue;
      dedup.set(`${tx.date_iso.trim()}::${tx.branch_id.trim().toLowerCase()}::${rp}`, tx);
    }

    for (const tx of dedup.values()) {
      if (tx.status === 'Retur') continue;
      const branchId = tx.branch_id.trim();
      if (cleanOrphans && !branchNameMap.has(branchId)) continue;
      const dateISO = tx.date_iso.trim();
      const key = `${branchId}::${dateISO}`;
      let bucket = txBuckets.get(key);
      if (!bucket) {
        bucket = { branchId, dateISO, netSales: 0, txCount: 0, grossProfit: 0 };
        txBuckets.set(key, bucket);
      }

      const items = Array.isArray(tx.items) ? tx.items : [];
      let txNs = 0;
      let txGp = 0;
      for (let j = 0; j < items.length; j++) {
        const it = items[j];
        const ck = normalizeItemCodeExact(it.itemCode);
        const sk = normalizeItemCodeExact(it.sku);
        const prod =
          (ck ? prodByCode.get(ck) ?? prodByLoose.get(normalizeItemCodeLoose(ck)) : undefined) ??
          (sk ? prodByCode.get(sk) ?? prodByLoose.get(normalizeItemCodeLoose(sk)) : undefined) ??
          prodByName.get(normalizeProductNameKey(it.productName));
        const { costPrice, hasDailyCost } = resolveProductDailyCost(prod, dateISO);
        const { ns, gp } = resolveLineNsAndGp(it, costPrice, hasDailyCost, dateISO);
        txNs += ns;
        txGp += gp;
      }
      const totalDpp = Number(tx.total_dpp) || 0;
      const totalAmount = Number(tx.total_amount) || 0;
      bucket.netSales += txNs !== 0 ? txNs : totalDpp > 0 ? totalDpp : totalAmount / 1.11;
      bucket.txCount += 1;
      bucket.grossProfit += txGp;
    }
  }

  const existingPerfRes = await pool.query('SELECT * FROM daily_perf_records');
  const perfMap = new Map<string, DailySalesPerfRecord>();
  let orphansRemoved = 0;

  for (const r of existingPerfRes.rows) {
    const bid = String(r.branch_id || '').trim();
    const dateISO = String(r.date_iso || '').trim();
    const canonicalId = `${bid}::${dateISO}`;
    const src = r.source ? String(r.source) : undefined;

    if (cleanOrphans && !branchNameMap.has(bid)) {
      orphansRemoved += 1;
      continue;
    }
    // During full rebuild, drop stale tx-aggregated rows that no longer have transactions
    if (isFullRebuild && src === 'tx-aggregated') {
      continue;
    }
    // During partial rebuild, drop tx-aggregated rows only inside targetMonths so deleted dates vanish
    if (!isFullRebuild && src === 'tx-aggregated' && targetMonths.includes(dateISO.slice(0, 7))) {
      continue;
    }

    perfMap.set(canonicalId, {
      id: canonicalId,
      dateISO,
      dayLabel: String(r.day_label || makeDayLabel(dateISO)),
      branchId: bid,
      siteName: branchNameMap.get(bid) || String(r.site_name || bid),
      spdActual: Number(r.spd_actual) || 0,
      spdLm: Number(r.spd_lm) || 0,
      spdLy: Number(r.spd_ly) || 0,
      spdGrowthLmPct: r.spd_growth_lm_pct === null ? null : Number(r.spd_growth_lm_pct),
      spdGrowthLyPct: r.spd_growth_ly_pct === null ? null : Number(r.spd_growth_ly_pct),
      stdActual: Number(r.std_actual) || 0,
      stdLm: Number(r.std_lm) || 0,
      stdLy: Number(r.std_ly) || 0,
      stdGrowthLmPct: r.std_growth_lm_pct === null ? null : Number(r.std_growth_lm_pct),
      stdGrowthLyPct: r.std_growth_ly_pct === null ? null : Number(r.std_growth_ly_pct),
      apcActual: Number(r.apc_actual) || 0,
      apcLm: Number(r.apc_lm) || 0,
      apcLy: Number(r.apc_ly) || 0,
      apcGrowthLmPct: r.apc_growth_lm_pct === null ? null : Number(r.apc_growth_lm_pct),
      apcGrowthLyPct: r.apc_growth_ly_pct === null ? null : Number(r.apc_growth_ly_pct),
      ...(src ? { source: src as 'imported' | 'tx-aggregated' } : {}),
      ...(r.gross_profit_actual !== null && r.gross_profit_actual !== undefined
        ? { grossProfitActual: Number(r.gross_profit_actual) }
        : {}),
    });
  }

  // Merge freshly computed txBuckets
  txBuckets.forEach((b, key) => {
    if (b.netSales === 0 && b.txCount <= 0 && b.grossProfit === 0) return;
    const spdActual = round2(b.netSales);
    const stdActual = b.txCount;
    const apcActual = stdActual > 0 ? round2(spdActual / stdActual) : 0;
    perfMap.set(key, {
      id: key,
      dateISO: b.dateISO,
      dayLabel: makeDayLabel(b.dateISO),
      branchId: b.branchId,
      siteName: branchNameMap.get(b.branchId) || b.branchId,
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
      grossProfitActual: round2(b.grossProfit),
    });
  });

  // Enrich LM & LY comparisons across all records
  const finalRows: DailySalesPerfRecord[] = [];
  perfMap.forEach((rec) => {
    const lmRec = perfMap.get(`${rec.branchId}::${shiftMonthISO(rec.dateISO, -1)}`);
    const lyRec = perfMap.get(`${rec.branchId}::${shiftMonthISO(rec.dateISO, -12)}`);

    const spdLm = lmRec && lmRec.spdActual > 0 ? lmRec.spdActual : 0;
    const stdLm = lmRec && lmRec.stdActual > 0 ? lmRec.stdActual : 0;
    const apcLm =
      lmRec && lmRec.apcActual > 0
        ? lmRec.apcActual
        : stdLm > 0 && spdLm > 0
          ? round2(spdLm / stdLm)
          : 0;

    const spdLy = lyRec && lyRec.spdActual > 0 ? lyRec.spdActual : 0;
    const stdLy = lyRec && lyRec.stdActual > 0 ? lyRec.stdActual : 0;
    const apcLy =
      lyRec && lyRec.apcActual > 0
        ? lyRec.apcActual
        : stdLy > 0 && spdLy > 0
          ? round2(spdLy / stdLy)
          : 0;

    finalRows.push({
      ...rec,
      spdLm,
      stdLm,
      apcLm,
      spdGrowthLmPct: spdLm > 0 ? round2(((rec.spdActual - spdLm) / spdLm) * 100) : null,
      stdGrowthLmPct: stdLm > 0 ? round2(((rec.stdActual - stdLm) / stdLm) * 100) : null,
      apcGrowthLmPct: apcLm > 0 ? round2(((rec.apcActual - apcLm) / apcLm) * 100) : null,
      spdLy,
      stdLy,
      apcLy,
      spdGrowthLyPct: spdLy > 0 ? round2(((rec.spdActual - spdLy) / spdLy) * 100) : null,
      stdGrowthLyPct: stdLy > 0 ? round2(((rec.stdActual - stdLy) / stdLy) * 100) : null,
      apcGrowthLyPct: apcLy > 0 ? round2(((rec.apcActual - apcLy) / apcLy) * 100) : null,
    });
  });

  finalRows.sort((a, b) =>
    a.dateISO !== b.dateISO ? a.dateISO.localeCompare(b.dateISO) : a.branchId.localeCompare(b.branchId)
  );

  // Persist atomically to PostgreSQL
  await withTransaction(async (client) => {
    if (isFullRebuild) {
      await client.query('TRUNCATE TABLE daily_perf_records');
    } else if (targetMonths.length > 0) {
      await client.query(
        `DELETE FROM daily_perf_records WHERE source = 'tx-aggregated' AND left(date_iso, 7) = ANY($1::text[])`,
        [targetMonths]
      );
    }

    const rowsToWrite = isFullRebuild
      ? finalRows
      : finalRows.filter((r) => targetMonths.includes(r.dateISO.slice(0, 7)));

    for (let i = 0; i < rowsToWrite.length; i += 250) {
      const chunk = rowsToWrite.slice(i, i + 250);
      const vals: unknown[] = [];
      const placeholders = chunk
        .map((r, idx) => {
          const base = idx * 22;
          vals.push(
            r.id,
            r.dateISO,
            r.dayLabel,
            r.branchId,
            r.siteName,
            r.spdActual,
            r.spdLm,
            r.spdLy,
            r.spdGrowthLmPct,
            r.spdGrowthLyPct,
            safeInt32(r.stdActual, 0),
            safeInt32(r.stdLm, 0),
            safeInt32(r.stdLy, 0),
            r.stdGrowthLmPct,
            r.stdGrowthLyPct,
            r.apcActual,
            r.apcLm,
            r.apcLy,
            r.apcGrowthLmPct,
            r.apcGrowthLyPct,
            r.source || null,
            r.grossProfitActual ?? null
          );
          return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11}, $${base + 12}, $${base + 13}, $${base + 14}, $${base + 15}, $${base + 16}, $${base + 17}, $${base + 18}, $${base + 19}, $${base + 20}, $${base + 21}, $${base + 22})`;
        })
        .join(', ');

      await client.query(
        `INSERT INTO daily_perf_records (
          id, date_iso, day_label, branch_id, site_name,
          spd_actual, spd_lm, spd_ly, spd_growth_lm_pct, spd_growth_ly_pct,
          std_actual, std_lm, std_ly, std_growth_lm_pct, std_growth_ly_pct,
          apc_actual, apc_lm, apc_ly, apc_growth_lm_pct, apc_growth_ly_pct,
          source, gross_profit_actual
        ) VALUES ${placeholders}
        ON CONFLICT (id) DO UPDATE SET
          date_iso = EXCLUDED.date_iso,
          day_label = EXCLUDED.day_label,
          branch_id = EXCLUDED.branch_id,
          site_name = EXCLUDED.site_name,
          spd_actual = EXCLUDED.spd_actual,
          spd_lm = EXCLUDED.spd_lm,
          spd_ly = EXCLUDED.spd_ly,
          spd_growth_lm_pct = EXCLUDED.spd_growth_lm_pct,
          spd_growth_ly_pct = EXCLUDED.spd_growth_ly_pct,
          std_actual = EXCLUDED.std_actual,
          std_lm = EXCLUDED.std_lm,
          std_ly = EXCLUDED.std_ly,
          std_growth_lm_pct = EXCLUDED.std_growth_lm_pct,
          std_growth_ly_pct = EXCLUDED.std_growth_ly_pct,
          apc_actual = EXCLUDED.apc_actual,
          apc_lm = EXCLUDED.apc_lm,
          apc_ly = EXCLUDED.apc_ly,
          apc_growth_lm_pct = EXCLUDED.apc_growth_lm_pct,
          apc_growth_ly_pct = EXCLUDED.apc_growth_ly_pct,
          source = EXCLUDED.source,
          gross_profit_actual = EXCLUDED.gross_profit_actual`,
        vals
      );
    }
  });

  return {
    updatedCount: txBuckets.size,
    totalPerfRows: finalRows.length,
    monthsProcessed: monthsAllRes.rows.length,
    orphansRemoved,
    dailyPerfRecords: finalRows,
  };
}
