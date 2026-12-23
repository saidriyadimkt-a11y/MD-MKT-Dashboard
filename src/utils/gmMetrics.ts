import { TransactionItem } from '../types/retail';

/**
 * Normalize Item Code / SKU keys so Excel numeric strings ("1704127.0", "01704127")
 * reliably match Master Produk records.
 */
export function normalizeItemCodeExact(raw: unknown): string {
  let s = String(raw ?? '').trim().toLowerCase();
  if (!s) return '';
  // Strip trailing ".0" / ".00" produced when numeric codes are exported as floats
  if (/^\d+\.0+$/.test(s)) {
    s = s.replace(/\.0+$/, '');
  }
  return s;
}

export function normalizeItemCodeLoose(raw: unknown): string {
  const exact = normalizeItemCodeExact(raw);
  if (!exact) return '';
  if (/^0+\d+$/.test(exact)) {
    return exact.replace(/^0+/, '');
  }
  return exact;
}

export function normalizeProductNameKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

interface DailyCostIndex {
  byMonth: Map<string, Array<{ day: number; val: number }>>;
  sorted: Array<{ dayEpoch: number; val: number }>;
}

const dailyCostIndexCache = new WeakMap<Record<string, number>, DailyCostIndex>();

function parseIsoDayEpoch(dateKey: string): number {
  const y = Number(dateKey.slice(0, 4));
  const m = Number(dateKey.slice(5, 7));
  const d = Number(dateKey.slice(8, 10));
  if (!y || !m || !d) return Number.NaN;
  return Math.floor(Date.UTC(y, m - 1, d) / 86_400_000);
}

function getDailyCostIndex(map: Record<string, number>): DailyCostIndex {
  const cached = dailyCostIndexCache.get(map);
  if (cached) return cached;

  const byMonth = new Map<string, Array<{ day: number; val: number }>>();
  const sorted: Array<{ dayEpoch: number; val: number }> = [];

  const keys = Object.keys(map);
  for (let i = 0; i < keys.length; i++) {
    const rawKey = keys[i];
    const val = map[rawKey];
    if (typeof val !== 'number' || !Number.isFinite(val) || val <= 0) continue;
    const dateKey = rawKey.slice(0, 10);
    if (dateKey.length < 10) continue;
    const dayEpoch = parseIsoDayEpoch(dateKey);
    if (Number.isNaN(dayEpoch)) continue;

    const ym = dateKey.slice(0, 7);
    const day = Number(dateKey.slice(8, 10)) || 1;
    let monthArr = byMonth.get(ym);
    if (!monthArr) {
      monthArr = [];
      byMonth.set(ym, monthArr);
    }
    monthArr.push({ day, val });
    sorted.push({ dayEpoch, val });
  }

  sorted.sort((a, b) => a.dayEpoch - b.dayEpoch);
  byMonth.forEach((arr) => arr.sort((a, b) => a.day - b.day));

  const idx: DailyCostIndex = { byMonth, sorted };
  dailyCostIndexCache.set(map, idx);
  return idx;
}

/**
 * Resolve a product's unit HPP (Avg Cost) for a specific transaction date (YYYY-MM-DD).
 * Lookup priority:
 * 1. Exact date match in `dailyCostByDate`
 * 2. Nearest available date in the SAME month (`YYYY-MM`) in `dailyCostByDate` (prefers earlier date on tie)
 * 3. Nearest available date overall in `dailyCostByDate` (prefers earlier date on tie)
 * 4. Fallback to product's static `costPrice`
 */
export function resolveProductDailyCost(
  product: { costPrice: number; dailyCostByDate?: Record<string, number> } | undefined,
  dateISO?: string
): { costPrice: number; hasDailyCost: boolean } {
  if (!product) return { costPrice: 0, hasDailyCost: false };
  if (dateISO && product.dailyCostByDate) {
    const dateKey = dateISO.slice(0, 10);
    const exactVal = product.dailyCostByDate[dateKey];
    if (typeof exactVal === 'number' && Number.isFinite(exactVal) && exactVal > 0) {
      return { costPrice: exactVal, hasDailyCost: true };
    }

    const index = getDailyCostIndex(product.dailyCostByDate);

    // Priority 2: Nearest date in the SAME month (YYYY-MM)
    const ym = dateKey.slice(0, 7);
    const sameMonthArr = index.byMonth.get(ym);
    if (sameMonthArr && sameMonthArr.length > 0) {
      const targetDay = Number(dateKey.slice(8, 10)) || 1;
      let bestVal = sameMonthArr[0].val;
      let bestDiff = Math.abs(sameMonthArr[0].day - targetDay);
      for (let i = 1; i < sameMonthArr.length; i++) {
        const diff = Math.abs(sameMonthArr[i].day - targetDay);
        if (diff < bestDiff) {
          bestDiff = diff;
          bestVal = sameMonthArr[i].val;
        }
      }
      if (bestVal > 0) {
        return { costPrice: bestVal, hasDailyCost: true };
      }
    }

    // Priority 3: Nearest date overall via binary search (prefers earlier date on equal distance)
    const sorted = index.sorted;
    if (sorted.length > 0) {
      const targetEpoch = parseIsoDayEpoch(dateKey);
      if (!Number.isNaN(targetEpoch)) {
        let lo = 0;
        let hi = sorted.length - 1;
        while (lo < hi) {
          const mid = (lo + hi) >>> 1;
          if (sorted[mid].dayEpoch < targetEpoch) lo = mid + 1;
          else hi = mid;
        }
        let best = sorted[lo];
        if (lo > 0) {
          const prev = sorted[lo - 1];
          const prevDiff = Math.abs(targetEpoch - prev.dayEpoch);
          const currDiff = Math.abs(best.dayEpoch - targetEpoch);
          if (prevDiff <= currDiff) {
            best = prev;
          }
        }
        if (best && best.val > 0) {
          // Cross-month nearest cost is only a fallback; do not override explicit Sales Excel Profit/HPP
          return { costPrice: best.val, hasDailyCost: false };
        }
      }
    }
  }
  return {
    costPrice: Number.isFinite(product.costPrice) ? product.costPrice : 0,
    hasDailyCost: false,
  };
}

/**
 * Canonical Net Sales DPP, Total HPP, and Gross Profit (Exc PPN) calculation for a transaction line.
 *
 * Rules matching manual financial calculation:
 * 1. Net Sales MUST use DPP (exc PPN), preserving negative values (retur/credit note) and 0 (bonus/free item).
 * 2. Daily Master Avg Cost (HPP per tanggal):
 *    - When `hasExactDailyCost` is true (Master Harga has an uploaded Avg Cost for the exact sales date),
 *      ALWAYS compute HPP = dailyAvgCost * qty and GP = NS DPP - HPP.
 * 3. Sales 2024–2025 (History Sales without daily Avg Cost override):
 *    - If explicit PROFIT EXC PPN (`grossProfit`) is provided, use it directly.
 *    - Else if explicit Total HPP (`costAmount`) is provided, GP = NS DPP - Total HPP.
 * 4. Fallback (Sales 2026 without daily Avg Cost for that date):
 *    - Pulls static Unit HPP from Master Produk (`resolvedUnitCost * qty`), GP = NS DPP - (Unit HPP * qty).
 * 5. Strict `typeof === 'number' && Number.isFinite(...)` guards prevent JSON `null` from ever
 *    being treated as valid 0 GP or 0 HPP.
 */
export function resolveLineNsAndGp(
  it: Pick<TransactionItem, 'dpp' | 'total' | 'vat' | 'qty' | 'costAmount' | 'grossProfit'>,
  resolvedUnitCost: number,
  hasExactDailyCost = false,
  dateISO?: string,
  fallbackGmRatio?: number
): { ns: number; hpp: number; gp: number; qty: number } {
  const qty = typeof it.qty === 'number' && Number.isFinite(it.qty) ? it.qty : Number(it.qty) || 0;
  const total = typeof it.total === 'number' && Number.isFinite(it.total) ? it.total : 0;
  const vat = typeof it.vat === 'number' && Number.isFinite(it.vat) ? it.vat : 0;

  let ns: number;
  if (typeof it.dpp === 'number' && Number.isFinite(it.dpp) && (it.dpp !== 0 || total === 0)) {
    ns = it.dpp;
  } else if (total !== 0) {
    ns = vat !== 0 && Math.abs(total) >= Math.abs(vat) ? total - vat : total / 1.11;
  } else {
    ns = 0;
  }

  const hasExplicitProfit =
    typeof it.grossProfit === 'number' && Number.isFinite(it.grossProfit);
  const hasExplicitCost =
    typeof it.costAmount === 'number' && Number.isFinite(it.costAmount);

  // Specifically for History Sales 2024 & 2025: ALWAYS use uploaded Sales DPP & GP (or Cost) directly
  // so GM% across all reports (including Report > GM%) strictly matches uploaded History Sales data.
  const isHistorySalesDate = Boolean(
    dateISO && (dateISO.startsWith('2024-') || dateISO.startsWith('2025-'))
  );
  if (isHistorySalesDate) {
    if (hasExplicitProfit) {
      const gp = it.grossProfit as number;
      const hpp = hasExplicitCost ? (it.costAmount as number) : ns - gp;
      return { ns, hpp, gp, qty };
    }
    if (hasExplicitCost) {
      const hpp = it.costAmount as number;
      return { ns, hpp, gp: ns - hpp, qty };
    }
  }

  const unitCost = Number.isFinite(resolvedUnitCost) ? resolvedUnitCost : 0;
  if (hasExactDailyCost && unitCost > 0) {
    const hpp = unitCost * qty;
    return { ns, hpp, gp: ns - hpp, qty };
  }

  if (hasExplicitProfit) {
    const gp = it.grossProfit as number;
    const hpp = hasExplicitCost ? (it.costAmount as number) : ns - gp;
    return { ns, hpp, gp, qty };
  }

  if (hasExplicitCost) {
    const hpp = it.costAmount as number;
    return { ns, hpp, gp: ns - hpp, qty };
  }

  if (
    unitCost <= 0 &&
    ns > 0 &&
    typeof fallbackGmRatio === 'number' &&
    Number.isFinite(fallbackGmRatio) &&
    fallbackGmRatio > 0 &&
    fallbackGmRatio < 1
  ) {
    const gp = ns * fallbackGmRatio;
    return { ns, hpp: ns - gp, gp, qty };
  }

  const hpp = unitCost * qty;
  return { ns, hpp, gp: ns - hpp, qty };
}

/**
 * Weighted Gross Margin % = (Total Gross Profit / Total Net Sales DPP) * 100.
 * Preserves negative GM% (e.g. -4.38%) when GP < 0.
 */
export function computeWeightedGmPct(totalGp: number, totalNsDpp: number): number {
  if (!Number.isFinite(totalNsDpp) || Math.abs(totalNsDpp) < 1e-6) return 0;
  if (!Number.isFinite(totalGp)) return 0;
  return (totalGp / totalNsDpp) * 100;
}
