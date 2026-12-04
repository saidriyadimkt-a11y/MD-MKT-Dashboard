import { Branch, DailyStockSnapshot, Product, Transaction } from '../types/retail';

export type DsiGroupByLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

export type DsiKeterangan = 'Overstok' | 'Stok Aman' | 'Stok Kurang' | '-';

export const DSI_GROUP_BY_LABELS: Record<DsiGroupByLevel, string> = {
  dept: 'Dept',
  subdept: 'Subdept',
  category: 'Category',
  subcategory: 'Subcategory',
  item: 'Item',
};

export const DSI_MONTH_NAMES_ID = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agt',
  'Sep',
  'Okt',
  'Nov',
  'Des',
] as const;

export interface DsiMonthCell {
  monthIndex: number; // 0..11
  hasStockData: boolean;
  hasSalesData: boolean;
  stockQty: number;
  stockRp: number;
  soldQty: number;
  workingDays: number;
  avgSalesPerDay: number;
  /** null = no data; Infinity = stock > 0 with 0 sales */
  dsiDays: number | null;
  targetDsi: number;
  keterangan: DsiKeterangan;
}

export interface DsiMonthlyGroupRow {
  key: string;
  label: string;
  subLabel?: string;
  skuCount: number;
  months: DsiMonthCell[]; // always length 12 (Jan..Dec)
}

export interface DsiMonthlyMatrixResult {
  year: number;
  availableYears: number[];
  latestActiveMonthIndex: number;
  rows: DsiMonthlyGroupRow[];
  grandTotal: DsiMonthlyGroupRow;
  summaryCounts: {
    overstok: number;
    stokAman: number;
    stokKurang: number;
    totalSku: number;
  };
}

const LS_DSI_TARGET_KEY = 'mdmkt_report_dsi_target_days_v1';
const LS_DSI_MIN_SAFE_KEY = 'mdmkt_report_dsi_min_safe_days_v1';

export function readDsiTargetDays(): number {
  try {
    const raw = localStorage.getItem(LS_DSI_TARGET_KEY);
    if (raw !== null) {
      const parsed = Number(raw);
      if (Number.isFinite(parsed) && parsed > 0 && parsed <= 365) return Math.round(parsed);
    }
  } catch {
    // ignore storage errors
  }
  return 30;
}

export function writeDsiTargetDays(days: number): void {
  try {
    localStorage.setItem(LS_DSI_TARGET_KEY, String(Math.max(1, Math.min(365, Math.round(days)))));
  } catch {
    // ignore storage errors
  }
}

export function readDsiMinSafeDays(): number {
  try {
    const raw = localStorage.getItem(LS_DSI_MIN_SAFE_KEY);
    if (raw !== null) {
      const parsed = Number(raw);
      if (Number.isFinite(parsed) && parsed >= 0 && parsed <= 180) return Math.round(parsed);
    }
  } catch {
    // ignore storage errors
  }
  return 7;
}

export function writeDsiMinSafeDays(days: number): void {
  try {
    localStorage.setItem(LS_DSI_MIN_SAFE_KEY, String(Math.max(0, Math.min(180, Math.round(days)))));
  } catch {
    // ignore storage errors
  }
}

function classifyDsiKeterangan(params: {
  hasStockData: boolean;
  stockQty: number;
  avgSalesPerDay: number;
  dsiDays: number | null;
  targetDsi: number;
  minSafeDsi: number;
}): DsiKeterangan {
  const { hasStockData, stockQty, avgSalesPerDay, dsiDays, targetDsi, minSafeDsi } = params;
  if (!hasStockData) return '-';
  if (stockQty <= 0 && avgSalesPerDay <= 0) return '-';
  if (stockQty <= 0 && avgSalesPerDay > 0) return 'Stok Kurang';
  if (dsiDays === null) return '-';
  if (dsiDays === Infinity || dsiDays > targetDsi) return 'Overstok';
  if (dsiDays < Math.min(minSafeDsi, targetDsi)) return 'Stok Kurang';
  return 'Stok Aman';
}

function extractYearAndMonth(dateISO: string): { year: number; monthIndex: number } | null {
  if (!dateISO || dateISO.length < 7) return null;
  const year = Number(dateISO.slice(0, 4));
  const month = Number(dateISO.slice(5, 7));
  if (!Number.isFinite(year) || !Number.isFinite(month) || month < 1 || month > 12) {
    return null;
  }
  return { year, monthIndex: month - 1 };
}

function getGroupKeyAndLabels(
  prod: Product,
  groupBy: DsiGroupByLevel
): { key: string; label: string; subLabel?: string } {
  const sku = prod.sku || prod.itemCode;
  if (groupBy === 'dept') {
    const v = (prod.dept || 'TANPA DEPT').trim().toUpperCase();
    return { key: v, label: v };
  }
  if (groupBy === 'subdept') {
    const d = (prod.dept || '-').trim().toUpperCase();
    const s = (prod.subdept || 'TANPA SUBDEPT').trim().toUpperCase();
    return { key: `${d}||${s}`, label: s, subLabel: d };
  }
  if (groupBy === 'category') {
    const s = (prod.subdept || '-').trim().toUpperCase();
    const c = (prod.category || 'TANPA CATEGORY').trim().toUpperCase();
    return { key: `${s}||${c}`, label: c, subLabel: s };
  }
  if (groupBy === 'subcategory') {
    const c = (prod.category || '-').trim().toUpperCase();
    const sc = (prod.subcategory || 'TANPA SUBCATEGORY').trim().toUpperCase();
    return { key: `${c}||${sc}`, label: sc, subLabel: c };
  }
  return {
    key: prod.id,
    label: prod.name,
    subLabel: `SKU: ${sku}${prod.tag ? ` · Tag ${prod.tag}` : ''}`,
  };
}

export function buildMonthlyDsiMatrix(params: {
  products: Product[];
  activeBranches: Branch[];
  transactions: Transaction[];
  dailyStockSnapshots: DailyStockSnapshot[];
  year: number;
  groupBy: DsiGroupByLevel;
  targetDsi: number;
  minSafeDsi: number;
  searchQuery?: string;
}): DsiMonthlyMatrixResult {
  const {
    products,
    activeBranches,
    transactions,
    dailyStockSnapshots,
    year,
    groupBy,
    targetDsi,
    minSafeDsi,
    searchQuery = '',
  } = params;

  const branchIdSet = new Set(activeBranches.map((b) => b.id));
  const yearSet = new Set<number>([year]);

  // 1. Single-pass scan of transactions for available years & monthly sold qty by SKU
  const soldByMonthAndCode: Array<Map<string, number>> = Array.from(
    { length: 12 },
    () => new Map<string, number>()
  );
  const distinctTxDatesByMonth: Array<Set<string>> = Array.from(
    { length: 12 },
    () => new Set<string>()
  );

  let latestTxMonthInYear = -1;
  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    if (tx.status === 'Retur') continue;
    const ym = extractYearAndMonth(tx.dateISO);
    if (!ym) continue;
    yearSet.add(ym.year);
    if (ym.year !== year) continue;
    if (!branchIdSet.has(tx.branchId)) continue;

    const m = ym.monthIndex;
    if (m > latestTxMonthInYear) latestTxMonthInYear = m;
    distinctTxDatesByMonth[m].add(tx.dateISO);

    const monthMap = soldByMonthAndCode[m];
    const items = tx.items;
    for (let j = 0; j < items.length; j++) {
      const it = items[j];
      const codeKey = it.itemCode.trim().toLowerCase();
      if (!codeKey) continue;
      monthMap.set(codeKey, (monthMap.get(codeKey) ?? 0) + it.qty);
    }
  }

  // 2. Single-pass scan of dailyStockSnapshots for ending stock per (month, branch, sku)
  // Store latest dateISO and qty for each (month, branchId|codeKey)
  const latestSnapByMonth: Array<Map<string, { dateISO: string; qty: number }>> = Array.from(
    { length: 12 },
    () => new Map<string, { dateISO: string; qty: number }>()
  );
  const monthsWithSnapshots = new Set<number>();
  let latestSnapMonthInYear = -1;

  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const snap = dailyStockSnapshots[i];
    const ym = extractYearAndMonth(snap.dateISO);
    if (!ym) continue;
    yearSet.add(ym.year);
    if (ym.year !== year) continue;
    if (!branchIdSet.has(snap.branchId)) continue;

    const m = ym.monthIndex;
    monthsWithSnapshots.add(m);
    if (m > latestSnapMonthInYear) latestSnapMonthInYear = m;

    const compositeKey = `${snap.branchId}::${snap.itemCode.trim().toLowerCase()}`;
    const mMap = latestSnapByMonth[m];
    const prev = mMap.get(compositeKey);
    if (!prev || snap.dateISO >= prev.dateISO) {
      mMap.set(compositeKey, { dateISO: snap.dateISO, qty: snap.qty });
    }
  }

  const availableYears = Array.from(yearSet).sort((a, b) => b - a);
  const latestYearAvailable = availableYears[0] ?? year;

  // Determine the fallback "current stock" month (only applies to the latest active year)
  const currentSystemMonth = new Date().getMonth();
  const fallbackStockMonthIndex =
    latestSnapMonthInYear >= 0
      ? latestSnapMonthInYear
      : latestTxMonthInYear >= 0
        ? latestTxMonthInYear
        : year === latestYearAvailable
          ? currentSystemMonth
          : -1;

  const latestActiveMonthIndex =
    fallbackStockMonthIndex >= 0 ? fallbackStockMonthIndex : currentSystemMonth;

  // 3. Aggregate products into chosen groupBy level across all 12 months
  interface GroupAccum {
    key: string;
    label: string;
    subLabel?: string;
    skuCount: number;
    stockQty: Float64Array;
    stockRp: Float64Array;
    soldQty: Float64Array;
  }

  const groupMap = new Map<string, GroupAccum>();
  const grandStockQty = new Float64Array(12);
  const grandStockRp = new Float64Array(12);
  const grandSoldQty = new Float64Array(12);

  const q = searchQuery.trim().toLowerCase();

  for (let i = 0; i < products.length; i++) {
    const prod = products[i];
    const info = getGroupKeyAndLabels(prod, groupBy);

    if (q) {
      const sku = (prod.sku || prod.itemCode).toLowerCase();
      const hit =
        info.label.toLowerCase().includes(q) ||
        (info.subLabel && info.subLabel.toLowerCase().includes(q)) ||
        prod.name.toLowerCase().includes(q) ||
        sku.includes(q);
      if (!hit) continue;
    }

    let acc = groupMap.get(info.key);
    if (!acc) {
      acc = {
        key: info.key,
        label: info.label,
        subLabel: info.subLabel,
        skuCount: 0,
        stockQty: new Float64Array(12),
        stockRp: new Float64Array(12),
        soldQty: new Float64Array(12),
      };
      groupMap.set(info.key, acc);
    }
    acc.skuCount += 1;

    const skuLower = (prod.sku || prod.itemCode).trim().toLowerCase();
    const itemCodeLower = prod.itemCode.trim().toLowerCase();
    const sameCode = skuLower === itemCodeLower;

    // Precompute current live stock across activeBranches once per product
    let currentLiveStock = 0;
    for (let b = 0; b < activeBranches.length; b++) {
      currentLiveStock += prod.stockByBranch[activeBranches[b].id] ?? 0;
    }

    for (let m = 0; m < 12; m++) {
      // Monthly sold qty
      const soldMap = soldByMonthAndCode[m];
      const sold = sameCode
        ? (soldMap.get(skuLower) ?? 0)
        : (soldMap.get(skuLower) ?? 0) + (soldMap.get(itemCodeLower) ?? 0);
      if (sold > 0) {
        acc.soldQty[m] += sold;
        grandSoldQty[m] += sold;
      }

      // Monthly ending stock qty
      const hasSnapInMonth = monthsWithSnapshots.has(m);
      const useFallback = m === fallbackStockMonthIndex && year === latestYearAvailable;
      if (!hasSnapInMonth && !useFallback) continue;

      let monthStock = 0;
      if (hasSnapInMonth) {
        const snapMap = latestSnapByMonth[m];
        for (let b = 0; b < activeBranches.length; b++) {
          const bid = activeBranches[b].id;
          const snapEntry =
            snapMap.get(`${bid}::${skuLower}`) ??
            (!sameCode ? snapMap.get(`${bid}::${itemCodeLower}`) : undefined);
          if (snapEntry) {
            monthStock += snapEntry.qty;
          } else if (useFallback) {
            monthStock += prod.stockByBranch[bid] ?? 0;
          }
        }
      } else if (useFallback) {
        monthStock = currentLiveStock;
      }

      if (monthStock > 0) {
        const valRp = monthStock * prod.costPrice;
        acc.stockQty[m] += monthStock;
        acc.stockRp[m] += valRp;
        grandStockQty[m] += monthStock;
        grandStockRp[m] += valRp;
      }
    }
  }

  const buildMonthCells = (
    stockQtyArr: Float64Array,
    stockRpArr: Float64Array,
    soldQtyArr: Float64Array
  ): DsiMonthCell[] => {
    const cells: DsiMonthCell[] = [];
    for (let m = 0; m < 12; m++) {
      const hasStockData =
        monthsWithSnapshots.has(m) ||
        (m === fallbackStockMonthIndex && year === latestYearAvailable);
      const workingDays = distinctTxDatesByMonth[m].size;
      const soldQty = soldQtyArr[m];
      const hasSalesData = workingDays > 0 && soldQty > 0;
      const avgSalesPerDay = workingDays > 0 ? soldQty / workingDays : 0;
      const stockQty = stockQtyArr[m];
      const stockRp = stockRpArr[m];

      let dsiDays: number | null = null;
      if (hasStockData) {
        if (avgSalesPerDay > 0) {
          dsiDays = stockQty / avgSalesPerDay;
        } else if (stockQty > 0) {
          dsiDays = Infinity;
        } else {
          dsiDays = null;
        }
      }

      const keterangan = classifyDsiKeterangan({
        hasStockData,
        stockQty,
        avgSalesPerDay,
        dsiDays,
        targetDsi,
        minSafeDsi,
      });

      cells.push({
        monthIndex: m,
        hasStockData,
        hasSalesData,
        stockQty,
        stockRp,
        soldQty,
        workingDays,
        avgSalesPerDay,
        dsiDays,
        targetDsi,
        keterangan,
      });
    }
    return cells;
  };

  let totalSkuCount = 0;
  let overstok = 0;
  let stokAman = 0;
  let stokKurang = 0;

  const rows: DsiMonthlyGroupRow[] = Array.from(groupMap.values())
    .map((acc) => {
      totalSkuCount += acc.skuCount;
      const months = buildMonthCells(acc.stockQty, acc.stockRp, acc.soldQty);
      const activeCell = months[latestActiveMonthIndex];
      if (activeCell) {
        if (activeCell.keterangan === 'Overstok') overstok += 1;
        else if (activeCell.keterangan === 'Stok Aman') stokAman += 1;
        else if (activeCell.keterangan === 'Stok Kurang') stokKurang += 1;
      }
      return {
        key: acc.key,
        label: acc.label,
        subLabel: acc.subLabel,
        skuCount: acc.skuCount,
        months,
      };
    })
    .sort((a, b) => {
      // Sort by active month Stock Rp desc, then label asc
      const rpA = a.months[latestActiveMonthIndex]?.stockRp ?? 0;
      const rpB = b.months[latestActiveMonthIndex]?.stockRp ?? 0;
      if (rpB !== rpA) return rpB - rpA;
      return a.label.localeCompare(b.label);
    });

  const grandTotal: DsiMonthlyGroupRow = {
    key: '__GRAND_TOTAL__',
    label: 'GRAND TOTAL',
    skuCount: totalSkuCount,
    months: buildMonthCells(grandStockQty, grandStockRp, grandSoldQty),
  };

  return {
    year,
    availableYears,
    latestActiveMonthIndex,
    rows,
    grandTotal,
    summaryCounts: {
      overstok,
      stokAman,
      stokKurang,
      totalSku: totalSkuCount,
    },
  };
}
