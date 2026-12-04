import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  Download,
  HelpCircle,
  Search,
  Store,
} from 'lucide-react';
import type {
  Branch,
  DailyStockSnapshot,
  Product,
  Transaction,
} from '../../types/retail';
import {
  MasterTagItemIndex,
  TagProductRule,
  isEligibleForOosByTag,
  isProductActiveStatus,
  normalizeTagCode,
} from '../../utils/tagProductRules';
import { filterBranchesBySelection } from '../../utils/branchFilter';
import { deduplicateTransactions } from '../../utils/salesDedup';
import { resolveLineNsAndGp, resolveProductDailyCost } from '../../utils/gmMetrics';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { TableRefreshButton } from '../common/TableRefreshButton';

const MONTH_SHORT_EN = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export type OosTagBucket = 'O' | 'F' | 'M' | 'B' | 'K' | 'OTH';

export function classifyOosTagBucket(tagCode: string): OosTagBucket {
  const t = (tagCode || '').trim().toUpperCase();
  if (t === 'O' || t === '1' || t === '2') return 'O';
  if (t === 'F' || t === '3' || t === '4') return 'F';
  if (t === 'M') return 'M';
  if (t === 'B') return 'B';
  if (t === 'K') return 'K';
  return 'OTH';
}

export function isOfmbBucket(bucket: OosTagBucket): boolean {
  return bucket === 'O' || bucket === 'F' || bucket === 'M' || bucket === 'B';
}

export interface DailyInventoryProgressRow {
  day: number;
  dateISO: string;
  hasData: boolean;
  pluTdf: number;
  pluOhGt0: number;
  pluSoldQty: number;
  pluSoldPct: number;
  oosO: number;
  oosF: number;
  oosM: number;
  oosB: number;
  oosK: number;
  oosOth: number;
  oosTotal: number;
  oosOfmbPct: number;
  // DSI (On Hand) in Days: QTY = Stok Qty / Sales Qty
  dsiOnHandQtyOfmb: number;
  dsiOnHandQtyAll: number;
  // DSI (On Hand) in Days: Rp. = Stok Rp (Qty * H.Jual) / Net Sales
  dsiOnHandRpDaysOfmb: number;
  dsiOnHandRpDaysAll: number;
  // Raw reference values for tooltips & Penjualan (Net Sales) column
  onHandQtyOfmb: number;
  onHandQtyAll: number;
  salesQtyOfmb: number;
  salesQtyAll: number;
  onHandSellRpOfmb: number;
  onHandSellRpAll: number;
  netSalesOfmb: number;
  netSalesAll: number;
  // DSI (Hari) — intentionally null until Master PKM is linked
  dsiMpkmDays: number | null;
  dsiPkmDays: number | null;
  dsiPkmExistDays: number | null;
}

export interface DailyInventoryProgressAvg {
  activeDays: number;
  storeCount: number;
  isMultiStore: boolean;
  pluTdf: number;
  pluOhGt0: number;
  pluSoldQty: number;
  pluSoldPct: number;
  oosO: number;
  oosF: number;
  oosM: number;
  oosB: number;
  oosK: number;
  oosOth: number;
  oosTotal: number;
  oosOfmbPct: number;
  dsiOnHandQtyOfmb: number;
  dsiOnHandQtyAll: number;
  dsiOnHandRpDaysOfmb: number;
  dsiOnHandRpDaysAll: number;
  netSalesAll: number;
  dsiMpkmDays: number | null;
  dsiPkmDays: number | null;
  dsiPkmExistDays: number | null;
}

export interface DailyInventoryProgressResult {
  year: number;
  month: number;
  daysInMonth: number;
  periodRangeLabel: string;
  printDateLabel: string;
  rows: DailyInventoryProgressRow[];
  avgRow: DailyInventoryProgressAvg;
}

function normCode(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/\.0+$/, '');
}

function resolveProductSellPrice(p: Product, dateISO: string): number {
  const daily = p.dailySellPriceByDate?.[dateISO];
  if (typeof daily === 'number' && Number.isFinite(daily) && daily > 0) return daily;
  return p.sellPrice > 0 ? p.sellPrice : 0;
}

/**
 * Pure automatic calculation engine for "Laporan Perkembangan Persediaan Harian Toko".
 * Pulls directly from:
 * - Master Product (`products` — active PLU, minStock, costPrice/dailyCostByDate, stockByBranch, tag)
 * - Master Tag Product (`masterTagItemIndex` & `tagRules` — O, F, M, B, K, OTH & OFMB classification)
 * - Master Stok / OOS (`dailyStockSnapshots` — both full daily stock & OOS-only reports)
 * - Master Sales (`transactions` — unique PLU terjual & daily HPP/COGS for OFMB & All)
 * - DSI Settings (`dsiMinSafeDays`, `dsiTargetDays` — MPKM & PKM days ratio)
 */
export function computeDailyInventoryProgress(params: {
  year: number;
  month: number; // 1..12
  selectedStoreGroups: Array<{
    primaryId: string;
    memberIds: string[];
    category?: 'Toko' | 'Warehouse';
  }>;
  products: Product[];
  dailyStockSnapshots: DailyStockSnapshot[];
  transactions: Transaction[];
  tagRules: TagProductRule[];
  masterTagItemIndex: MasterTagItemIndex;
  categoryFilter?: string;
  oosTagScopeMode?: 'pb-default' | 'all' | 'custom';
  selectedOosTags?: string[];
  dsiMinSafeDays: number;
  dsiTargetDays: number;
}): DailyInventoryProgressResult {
  const {
    year,
    month,
    selectedStoreGroups,
    products,
    dailyStockSnapshots,
    transactions,
    tagRules,
    masterTagItemIndex,
    categoryFilter = 'all',
    oosTagScopeMode = 'all',
    selectedOosTags = [],
    dsiMinSafeDays,
    dsiTargetDays,
  } = params;

  const selectedTagSet = new Set(selectedOosTags.map((t) => t.trim().toUpperCase()).filter(Boolean));

  const safeYear = Number.isFinite(year) && year > 1999 ? year : new Date().getFullYear();
  const safeMonth = Math.min(12, Math.max(1, Math.round(month || 1)));
  const monthStr = String(safeMonth).padStart(2, '0');
  const monthPrefix = `${safeYear}-${monthStr}-`;
  const daysInMonth = new Date(Date.UTC(safeYear, safeMonth, 0)).getUTCDate() || 30;
  const monthShort = MONTH_SHORT_EN[safeMonth - 1] ?? monthStr;

  const storeCount = selectedStoreGroups.length;
  const storeDivisor = Math.max(1, storeCount);
  const isMultiStore = storeCount > 1;

  // Map raw branchId -> canonical store index (0..storeCount-1)
  const rawBranchToStoreIdx = new Map<string, number>();
  selectedStoreGroups.forEach((grp, idx) => {
    grp.memberIds.forEach((id) => rawBranchToStoreIdx.set(id, idx));
  });

  // 1. Index active Master Products + tag buckets + lookup by code/sku
  interface IndexedProduct {
    key: string; // canonical lowercase code
    product: Product;
    bucket: OosTagBucket;
    isOfmb: boolean;
    baseCost: number;
    minStock: number;
    stockByStoreIdx: number[];
  }

  const indexedProducts: IndexedProduct[] = [];
  const productByKey = new Map<string, IndexedProduct>();

  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    if (!isProductActiveStatus(p.status)) continue;
    if (categoryFilter !== 'all' && p.category !== categoryFilter) continue;

    const mt = masterTagItemIndex.lookup(p.itemCode, p.sku, p.name);
    const resolvedTag = normalizeTagCode(p.tag || mt?.tag, tagRules);
    const bucket = classifyOosTagBucket(resolvedTag);
    const key = normCode(p.itemCode || p.sku || p.id);
    if (!key) continue;

    const stockByStoreIdx = new Array<number>(storeCount).fill(0);
    if (p.stockByBranch) {
      for (const [bId, qty] of Object.entries(p.stockByBranch)) {
        const sIdx = rawBranchToStoreIdx.get(bId);
        if (sIdx !== undefined && Number.isFinite(qty)) {
          stockByStoreIdx[sIdx] += Math.max(0, qty);
        }
      }
    }

    const baseCost =
      p.costPrice > 0 ? p.costPrice : p.sellPrice > 0 ? Math.round(p.sellPrice * 0.7) : 0;

    const entry: IndexedProduct = {
      key,
      product: p,
      bucket,
      isOfmb: isOfmbBucket(bucket),
      baseCost,
      minStock: p.minStock > 0 ? p.minStock : 0,
      stockByStoreIdx,
    };
    indexedProducts.push(entry);
    productByKey.set(key, entry);
    const skuKey = normCode(p.sku);
    if (skuKey && !productByKey.has(skuKey)) productByKey.set(skuKey, entry);
  }

  const basePluTdfPerStore = indexedProducts.length;
  let baseOfmbTdfPerStore = 0;
  for (let i = 0; i < indexedProducts.length; i++) {
    if (indexedProducts[i].isOfmb) baseOfmbTdfPerStore += 1;
  }

  // 2. Index Daily Stock & OOS Snapshots for selected stores in the month (plus latest prior positive stock)
  // Key: `${storeIdx}::${dateISO}`
  interface DayStoreStockBucket {
    hasSnapshot: boolean;
    hasNonOosSnapshot: boolean;
    // latest qty per canonical item key on that day
    itemQty: Map<string, { qty: number; bucket: OosTagBucket; isOfmb: boolean; isOosReport: boolean }>;
  }
  const stockByStoreDay = new Map<string, DayStoreStockBucket>();
  // Track latest known positive stock from non-OOS daily snapshots on or before month end (fallback for OOS-only days)
  const latestPosStockByStoreItem = new Map<string, { dateISO: string; qty: number }>();

  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const snap = dailyStockSnapshots[i];
    if (!snap || !snap.dateISO) continue;
    const sIdx = rawBranchToStoreIdx.get(snap.branchId);
    if (sIdx === undefined) continue;

    const itemKey = normCode(snap.itemCode);
    if (!itemKey) continue;
    const indexed = productByKey.get(itemKey);

    if (categoryFilter !== 'all' && indexed && indexed.product.category !== categoryFilter) {
      continue;
    }

    if (!snap.isOosReport && snap.qty > 0 && snap.dateISO <= `${safeYear}-${monthStr}-31`) {
      const lpKey = `${sIdx}::${indexed?.key ?? itemKey}`;
      const prevLp = latestPosStockByStoreItem.get(lpKey);
      if (!prevLp || snap.dateISO >= prevLp.dateISO) {
        latestPosStockByStoreItem.set(lpKey, { dateISO: snap.dateISO, qty: snap.qty });
      }
    }

    if (!snap.dateISO.startsWith(monthPrefix)) continue;

    // Exclude Not Active / Inactive items from OOS & stock calculations
    const resolvedStatus = snap.status || indexed?.product.status || 'Active';
    if (!isProductActiveStatus(resolvedStatus)) continue;

    const mt = masterTagItemIndex.lookup(snap.itemCode, snap.itemCode, snap.itemName);
    const resolvedTag = normalizeTagCode(
      snap.tag || indexed?.product.tag || mt?.tag,
      tagRules
    );

    // Apply active Tag Product filter for OOS (qty === 0) records so this table matches Matriks OOS
    if (snap.qty === 0) {
      if (oosTagScopeMode === 'custom' && selectedTagSet.size > 0) {
        if (!resolvedTag || !selectedTagSet.has(resolvedTag)) continue;
      } else if (oosTagScopeMode === 'pb-default') {
        if (
          !isEligibleForOosByTag({
            status: resolvedStatus,
            tag: resolvedTag,
            branchCategory: selectedStoreGroups[sIdx]?.category,
            rules: tagRules,
          })
        ) {
          continue;
        }
      }
    }

    const bucket = snap.tag
      ? classifyOosTagBucket(resolvedTag)
      : indexed
        ? indexed.bucket
        : classifyOosTagBucket(resolvedTag);

    const sdKey = `${sIdx}::${snap.dateISO}`;
    let dayBucket = stockByStoreDay.get(sdKey);
    if (!dayBucket) {
      dayBucket = { hasSnapshot: false, hasNonOosSnapshot: false, itemQty: new Map() };
      stockByStoreDay.set(sdKey, dayBucket);
    }
    dayBucket.hasSnapshot = true;
    if (!snap.isOosReport) dayBucket.hasNonOosSnapshot = true;

    const canonItemKey = indexed?.key ?? itemKey;
    const prevRec = dayBucket.itemQty.get(canonItemKey);
    // If OOS report explicitly says 0, keep 0; if positive stock exists on non-OOS upload, use exact qty
    if (!prevRec || snap.qty === 0 || !prevRec.isOosReport) {
      dayBucket.itemQty.set(canonItemKey, {
        qty: Math.max(0, snap.qty),
        bucket,
        isOfmb: isOfmbBucket(bucket),
        isOosReport: Boolean(snap.isOosReport),
      });
    }
  }

  // 3. Index Daily Sales Transactions (PLU Terjual Jml, Sales Qty & Net Sales DPP for All & OFMB)
  interface DayStoreSalesBucket {
    soldSkuSet: Set<string>;
    salesQtyAll: number;
    salesQtyOfmb: number;
    netSalesAll: number;
    netSalesOfmb: number;
  }
  const salesByStoreDay = new Map<string, DayStoreSalesBucket>();
  const dedupedTxs = deduplicateTransactions(transactions);

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (!tx || tx.status === 'Retur' || !tx.dateISO || !tx.dateISO.startsWith(monthPrefix)) {
      continue;
    }
    const sIdx = rawBranchToStoreIdx.get(tx.branchId);
    if (sIdx === undefined) continue;

    const sdKey = `${sIdx}::${tx.dateISO}`;
    let sBucket = salesByStoreDay.get(sdKey);
    if (!sBucket) {
      sBucket = {
        soldSkuSet: new Set(),
        salesQtyAll: 0,
        salesQtyOfmb: 0,
        netSalesAll: 0,
        netSalesOfmb: 0,
      };
      salesByStoreDay.set(sdKey, sBucket);
    }

    if (Array.isArray(tx.items) && tx.items.length > 0) {
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const codeKey = normCode(it.itemCode || it.sku || it.productId);
        const indexed = productByKey.get(codeKey) ?? productByKey.get(normCode(it.sku));

        if (categoryFilter !== 'all' && indexed && indexed.product.category !== categoryFilter) {
          continue;
        }

        const resolvedCost = indexed
          ? resolveProductDailyCost(indexed.product, tx.dateISO)
          : { costPrice: 0, hasDailyCost: false };
        const line = resolveLineNsAndGp(
          it,
          resolvedCost.costPrice,
          resolvedCost.hasDailyCost,
          tx.dateISO
        );

        const posQty = Math.max(0, line.qty);
        const posNs = Math.max(0, line.ns);

        if (posQty > 0 || posNs > 0) {
          sBucket.soldSkuSet.add(indexed?.key ?? codeKey ?? `${j}`);
        }
        sBucket.salesQtyAll += posQty;
        sBucket.netSalesAll += posNs;

        const mt = !indexed ? masterTagItemIndex.lookup(it.itemCode, it.sku, it.productName) : undefined;
        const itemIsOfmb = indexed
          ? indexed.isOfmb
          : isOfmbBucket(classifyOosTagBucket(normalizeTagCode(mt?.tag || it.tag, tagRules)));
        if (itemIsOfmb) {
          sBucket.salesQtyOfmb += posQty;
          sBucket.netSalesOfmb += posNs;
        }
      }
    }
  }

  // Keep dsiMinSafeDays / dsiTargetDays referenced without unused warnings until Master PKM is wired
  void dsiMinSafeDays;
  void dsiTargetDays;

  // 3b. Precompute per-store baseline stock ONCE in O(products × stores)
  // Avoids O(days × stores × products) = 3.4M+ iterations on every render!
  const baseOhGt0ByStore = new Float64Array(storeCount);
  const baseOnHandQtyAllByStore = new Float64Array(storeCount);
  const baseOnHandQtyOfmbByStore = new Float64Array(storeCount);
  const baseOnHandSellRpAllByStore = new Float64Array(storeCount);
  const baseOnHandSellRpOfmbByStore = new Float64Array(storeCount);

  // Store resolved fallback qty per (sIdx, pIdx) and track ONLY products with month dailySellPrice overrides
  const fallbackQtyMatrix = new Map<string, number>();
  const hasLatestPosSnaps = latestPosStockByStoreItem.size > 0;
  const dailyPriceDeltaByStoreDay = new Map<string, { allDelta: number; ofmbDelta: number }>();

  for (let pIdx = 0; pIdx < indexedProducts.length; pIdx++) {
    const ip = indexedProducts[pIdx];
    const baseSellPrice = ip.product.sellPrice > 0 ? ip.product.sellPrice : 0;
    const dailySellMap = ip.product.dailySellPriceByDate;
    let monthDailyDates: string[] | null = null;
    if (dailySellMap) {
      const keys = Object.keys(dailySellMap);
      for (let k = 0; k < keys.length; k++) {
        if (keys[k].startsWith(monthPrefix)) {
          if (!monthDailyDates) monthDailyDates = [];
          monthDailyDates.push(keys[k]);
        }
      }
    }

    for (let sIdx = 0; sIdx < storeCount; sIdx++) {
      let fallbackQty = ip.stockByStoreIdx[sIdx] ?? 0;
      if (hasLatestPosSnaps) {
        const latestSnap = latestPosStockByStoreItem.get(`${sIdx}::${ip.key}`);
        if (latestSnap !== undefined) {
          fallbackQty = latestSnap.qty;
          fallbackQtyMatrix.set(`${sIdx}::${ip.key}`, fallbackQty);
        }
      }
      if (fallbackQty <= 0) continue;

      baseOhGt0ByStore[sIdx] += 1;
      baseOnHandQtyAllByStore[sIdx] += fallbackQty;
      const baseVal = fallbackQty * baseSellPrice;
      baseOnHandSellRpAllByStore[sIdx] += baseVal;
      if (ip.isOfmb) {
        baseOnHandQtyOfmbByStore[sIdx] += fallbackQty;
        baseOnHandSellRpOfmbByStore[sIdx] += baseVal;
      }

      if (monthDailyDates && dailySellMap) {
        for (let dIdx = 0; dIdx < monthDailyDates.length; dIdx++) {
          const dISO = monthDailyDates[dIdx];
          const dayPrice = dailySellMap[dISO];
          if (typeof dayPrice === 'number' && Number.isFinite(dayPrice) && dayPrice > 0 && dayPrice !== baseSellPrice) {
            const deltaVal = fallbackQty * (dayPrice - baseSellPrice);
            const keySD = `${sIdx}::${dISO}`;
            const cur = dailyPriceDeltaByStoreDay.get(keySD);
            if (cur) {
              cur.allDelta += deltaVal;
              if (ip.isOfmb) cur.ofmbDelta += deltaVal;
            } else {
              dailyPriceDeltaByStoreDay.set(keySD, {
                allDelta: deltaVal,
                ofmbDelta: ip.isOfmb ? deltaVal : 0,
              });
            }
          }
        }
      }
    }
  }

  // 4. Compute daily rows for 1..daysInMonth
  const rows: DailyInventoryProgressRow[] = [];
  let activeDays = 0;
  let lastActiveDateISO = '';
  let firstActiveDateISO = '';

  // Accumulators for AVG row (over active days)
  let sumPluTdf = 0;
  let sumPluOhGt0 = 0;
  let sumPluSoldQty = 0;
  let sumOosO = 0;
  let sumOosF = 0;
  let sumOosM = 0;
  let sumOosB = 0;
  let sumOosK = 0;
  let sumOosOth = 0;
  let sumOosTotal = 0;
  let sumOosOfmbCount = 0;
  let sumOfmbTdf = 0;
  let sumDsiQtyOfmb = 0;
  let sumDsiQtyAll = 0;
  let sumDsiRpDaysOfmb = 0;
  let sumDsiRpDaysAll = 0;
  let sumNetSalesAll = 0;

  for (let day = 1; day <= daysInMonth; day++) {
    const dayStr = String(day).padStart(2, '0');
    const dateISO = `${safeYear}-${monthStr}-${dayStr}`;

    let totalPluTdfAllStores = 0;
    let totalOfmbTdfAllStores = 0;
    let totalPluOhGt0AllStores = 0;
    let totalPluSoldAllStores = 0;
    let totalOosO = 0;
    let totalOosF = 0;
    let totalOosM = 0;
    let totalOosB = 0;
    let totalOosK = 0;
    let totalOosOth = 0;
    let totalOnHandQtyOfmb = 0;
    let totalOnHandQtyAll = 0;
    let totalOnHandSellRpOfmb = 0;
    let totalOnHandSellRpAll = 0;
    let totalSalesQtyOfmb = 0;
    let totalSalesQtyAll = 0;
    let totalNetSalesOfmb = 0;
    let totalNetSalesAll = 0;
    let dayHasAnyData = false;

    for (let sIdx = 0; sIdx < storeCount; sIdx++) {
      const sdKey = `${sIdx}::${dateISO}`;
      const stockBucket = stockByStoreDay.get(sdKey);
      const salesBucket = salesByStoreDay.get(sdKey);

      const storeHasData = Boolean(stockBucket?.hasSnapshot || (salesBucket && salesBucket.soldSkuSet.size > 0));
      if (storeHasData) dayHasAnyData = true;

      // PLU Tdf strictly comes from active registered Master Items
      const storePluTdf = basePluTdfPerStore;
      const storeOfmbTdf = baseOfmbTdfPerStore;
      totalPluTdfAllStores += storePluTdf;
      totalOfmbTdfAllStores += storeOfmbTdf;

      // OOS & On-Hand calculation per store-day (O(snapshot items) using precomputed store baselines)
      const useFallbackStock = !stockBucket?.hasNonOosSnapshot;
      let storePluOhGt0 = useFallbackStock ? baseOhGt0ByStore[sIdx] : 0;
      let storeOnHandQtyAll = useFallbackStock ? baseOnHandQtyAllByStore[sIdx] : 0;
      let storeOnHandQtyOfmb = useFallbackStock ? baseOnHandQtyOfmbByStore[sIdx] : 0;
      let storeOnHandSellRpAll = useFallbackStock ? baseOnHandSellRpAllByStore[sIdx] : 0;
      let storeOnHandSellRpOfmb = useFallbackStock ? baseOnHandSellRpOfmbByStore[sIdx] : 0;
      let storeOosTotal = 0;

      if (useFallbackStock && dailyPriceDeltaByStoreDay.size > 0) {
        const dp = dailyPriceDeltaByStoreDay.get(sdKey);
        if (dp) {
          storeOnHandSellRpAll += dp.allDelta;
          storeOnHandSellRpOfmb += dp.ofmbDelta;
        }
      }

      if (stockBucket) {
        stockBucket.itemQty.forEach((rec, itemKey) => {
          const indexed = productByKey.get(itemKey);

          // If using fallback baseline, subtract this item's baseline stock since snapshot overrides it
          if (useFallbackStock && indexed) {
            const overrideFb = hasLatestPosSnaps ? fallbackQtyMatrix.get(`${sIdx}::${indexed.key}`) : undefined;
            const fbQty = overrideFb !== undefined ? overrideFb : (indexed.stockByStoreIdx[sIdx] ?? 0);
            if (fbQty > 0) {
              const fbPrice = resolveProductSellPrice(indexed.product, dateISO);
              const fbVal = fbQty * fbPrice;
              storePluOhGt0 -= 1;
              storeOnHandQtyAll -= fbQty;
              storeOnHandSellRpAll -= fbVal;
              if (indexed.isOfmb) {
                storeOnHandQtyOfmb -= fbQty;
                storeOnHandSellRpOfmb -= fbVal;
              }
            }
          }

          if (rec.qty === 0) {
            storeOosTotal += 1;
            if (rec.bucket === 'O') totalOosO += 1;
            else if (rec.bucket === 'F') totalOosF += 1;
            else if (rec.bucket === 'M') totalOosM += 1;
            else if (rec.bucket === 'B') totalOosB += 1;
            else if (rec.bucket === 'K') totalOosK += 1;
            else totalOosOth += 1;
          } else {
            storePluOhGt0 += 1;
            const sellPrice = indexed ? resolveProductSellPrice(indexed.product, dateISO) : 0;
            const sellVal = rec.qty * sellPrice;
            storeOnHandQtyAll += rec.qty;
            storeOnHandSellRpAll += sellVal;
            if (rec.isOfmb) {
              storeOnHandQtyOfmb += rec.qty;
              storeOnHandSellRpOfmb += sellVal;
            }
          }
        });
      }

      // If OOS-only upload exists and Master Product has stockByBranch all 0, derive PLU OH>0 = max(0, PLU Tdf - OOS)
      if (stockBucket && !stockBucket.hasNonOosSnapshot && storePluOhGt0 <= 0 && storePluTdf > 0) {
        storePluOhGt0 = Math.max(0, storePluTdf - storeOosTotal);
      }

      totalPluOhGt0AllStores += Math.max(0, storePluOhGt0);
      totalOnHandQtyAll += Math.max(0, storeOnHandQtyAll);
      totalOnHandQtyOfmb += Math.max(0, storeOnHandQtyOfmb);
      totalOnHandSellRpAll += Math.max(0, storeOnHandSellRpAll);
      totalOnHandSellRpOfmb += Math.max(0, storeOnHandSellRpOfmb);

      if (salesBucket) {
        totalPluSoldAllStores += salesBucket.soldSkuSet.size;
        totalSalesQtyAll += salesBucket.salesQtyAll;
        totalSalesQtyOfmb += salesBucket.salesQtyOfmb;
        totalNetSalesAll += salesBucket.netSalesAll;
        totalNetSalesOfmb += salesBucket.netSalesOfmb;
      }
    }

    const totalOosAll = totalOosO + totalOosF + totalOosM + totalOosB + totalOosK + totalOosOth;
    const totalOosOfmb = totalOosO + totalOosF + totalOosM + totalOosB;

    // Average per store when multiple stores / All Store are selected
    const pluTdf = totalPluTdfAllStores / storeDivisor;
    const pluOhGt0 = totalPluOhGt0AllStores / storeDivisor;
    const pluSoldQty = totalPluSoldAllStores / storeDivisor;
    const pluSoldPct = pluOhGt0 > 0 ? (pluSoldQty / pluOhGt0) * 100 : 0;

    const oosO = totalOosO / storeDivisor;
    const oosF = totalOosF / storeDivisor;
    const oosM = totalOosM / storeDivisor;
    const oosB = totalOosB / storeDivisor;
    const oosK = totalOosK / storeDivisor;
    const oosOth = totalOosOth / storeDivisor;
    const oosTotal = totalOosAll / storeDivisor;

    const ofmbDenom = totalOfmbTdfAllStores > 0 ? totalOfmbTdfAllStores : totalPluTdfAllStores;
    const oosOfmbPct = ofmbDenom > 0 ? (totalOosOfmb / ofmbDenom) * 100 : 0;

    const onHandQtyOfmb = totalOnHandQtyOfmb / storeDivisor;
    const onHandQtyAll = totalOnHandQtyAll / storeDivisor;
    const salesQtyOfmb = totalSalesQtyOfmb / storeDivisor;
    const salesQtyAll = totalSalesQtyAll / storeDivisor;

    const onHandSellRpOfmb = totalOnHandSellRpOfmb / storeDivisor;
    const onHandSellRpAll = totalOnHandSellRpAll / storeDivisor;
    const netSalesOfmb = totalNetSalesOfmb / storeDivisor;
    const netSalesAll = totalNetSalesAll / storeDivisor;

    // DSI (On Hand) QTY (Hari) = Stok Qty / Sales Qty
    const dsiOnHandQtyOfmb = salesQtyOfmb > 0 ? onHandQtyOfmb / salesQtyOfmb : 0;
    const dsiOnHandQtyAll = salesQtyAll > 0 ? onHandQtyAll / salesQtyAll : 0;

    // DSI (On Hand) Rp. (Hari) = Stok Rp (Qty * Harga Jual) / Net Sales
    const dsiOnHandRpDaysOfmb = netSalesOfmb > 0 ? onHandSellRpOfmb / netSalesOfmb : 0;
    const dsiOnHandRpDaysAll = netSalesAll > 0 ? onHandSellRpAll / netSalesAll : 0;

    if (dayHasAnyData) {
      activeDays += 1;
      if (!firstActiveDateISO) firstActiveDateISO = dateISO;
      lastActiveDateISO = dateISO;

      sumPluTdf += pluTdf;
      sumPluOhGt0 += pluOhGt0;
      sumPluSoldQty += pluSoldQty;
      sumOosO += oosO;
      sumOosF += oosF;
      sumOosM += oosM;
      sumOosB += oosB;
      sumOosK += oosK;
      sumOosOth += oosOth;
      sumOosTotal += oosTotal;
      sumOosOfmbCount += totalOosOfmb;
      sumOfmbTdf += ofmbDenom;
      sumDsiQtyOfmb += dsiOnHandQtyOfmb;
      sumDsiQtyAll += dsiOnHandQtyAll;
      sumDsiRpDaysOfmb += dsiOnHandRpDaysOfmb;
      sumDsiRpDaysAll += dsiOnHandRpDaysAll;
      sumNetSalesAll += netSalesAll;
    }

    rows.push({
      day,
      dateISO,
      hasData: dayHasAnyData,
      pluTdf: basePluTdfPerStore,
      pluOhGt0: dayHasAnyData ? pluOhGt0 : 0,
      pluSoldQty,
      pluSoldPct,
      oosO,
      oosF,
      oosM,
      oosB,
      oosK,
      oosOth,
      oosTotal,
      oosOfmbPct,
      dsiOnHandQtyOfmb,
      dsiOnHandQtyAll,
      dsiOnHandRpDaysOfmb,
      dsiOnHandRpDaysAll,
      onHandQtyOfmb: dayHasAnyData ? onHandQtyOfmb : 0,
      onHandQtyAll: dayHasAnyData ? onHandQtyAll : 0,
      salesQtyOfmb,
      salesQtyAll,
      onHandSellRpOfmb: dayHasAnyData ? onHandSellRpOfmb : 0,
      onHandSellRpAll: dayHasAnyData ? onHandSellRpAll : 0,
      netSalesOfmb,
      netSalesAll,
      // Intentionally null until Master PKM is linked
      dsiMpkmDays: null,
      dsiPkmDays: null,
      dsiPkmExistDays: null,
    });
  }

  const dayDiv = Math.max(1, activeDays);
  const avgPluOhGt0 = activeDays > 0 ? sumPluOhGt0 / dayDiv : 0;
  const avgPluSoldQty = activeDays > 0 ? sumPluSoldQty / dayDiv : 0;

  const avgRow: DailyInventoryProgressAvg = {
    activeDays,
    storeCount,
    isMultiStore,
    pluTdf: activeDays > 0 ? sumPluTdf / dayDiv : basePluTdfPerStore,
    pluOhGt0: avgPluOhGt0,
    pluSoldQty: avgPluSoldQty,
    pluSoldPct: avgPluOhGt0 > 0 ? (avgPluSoldQty / avgPluOhGt0) * 100 : 0,
    oosO: activeDays > 0 ? sumOosO / dayDiv : 0,
    oosF: activeDays > 0 ? sumOosF / dayDiv : 0,
    oosM: activeDays > 0 ? sumOosM / dayDiv : 0,
    oosB: activeDays > 0 ? sumOosB / dayDiv : 0,
    oosK: activeDays > 0 ? sumOosK / dayDiv : 0,
    oosOth: activeDays > 0 ? sumOosOth / dayDiv : 0,
    oosTotal: activeDays > 0 ? sumOosTotal / dayDiv : 0,
    oosOfmbPct: sumOfmbTdf > 0 ? (sumOosOfmbCount / sumOfmbTdf) * 100 : 0,
    dsiOnHandQtyOfmb: activeDays > 0 ? sumDsiQtyOfmb / dayDiv : 0,
    dsiOnHandQtyAll: activeDays > 0 ? sumDsiQtyAll / dayDiv : 0,
    dsiOnHandRpDaysOfmb: activeDays > 0 ? sumDsiRpDaysOfmb / dayDiv : 0,
    dsiOnHandRpDaysAll: activeDays > 0 ? sumDsiRpDaysAll / dayDiv : 0,
    netSalesAll: activeDays > 0 ? sumNetSalesAll / dayDiv : 0,
    dsiMpkmDays: null,
    dsiPkmDays: null,
    dsiPkmExistDays: null,
  };

  const startDayNum = firstActiveDateISO ? Number(firstActiveDateISO.slice(8, 10)) : 1;
  const endDayNum = lastActiveDateISO ? Number(lastActiveDateISO.slice(8, 10)) : daysInMonth;
  const periodRangeLabel = `${String(startDayNum).padStart(2, '0')}-${monthShort}-${safeYear} s/d ${String(
    endDayNum
  ).padStart(2, '0')}-${monthShort}-${safeYear}`;

  const now = new Date();
  const printDateLabel = `${String(now.getDate()).padStart(2, '0')}-${String(
    now.getMonth() + 1
  ).padStart(2, '0')}-${now.getFullYear()}`;

  return {
    year: safeYear,
    month: safeMonth,
    daysInMonth,
    periodRangeLabel,
    printDateLabel,
    rows,
    avgRow,
  };
}

function fmtInt(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.5) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(val));
}

function fmtRpCell(val: number, inThousands: boolean): string {
  if (!Number.isFinite(val)) return '0';
  const scaled = inThousands ? val / 1000 : val;
  if (Math.abs(scaled) < 0.5) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(scaled));
}

function fmtPctRow(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.5) return '0 %';
  return `${Math.round(val)} %`;
}

function fmtPctAvg(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.005) return '0.00 %';
  return `${val.toFixed(2)} %`;
}

interface DailyInventoryProgressCardProps {
  year: number;
  month: number;
  accessibleBranches: Branch[];
  globalSelectedBranchId: string;
  products: Product[];
  dailyStockSnapshots: DailyStockSnapshot[];
  transactions: Transaction[];
  tagRules: TagProductRule[];
  masterTagItemIndex: MasterTagItemIndex;
  categoryFilter: string;
  oosTagScopeMode?: 'pb-default' | 'all' | 'custom';
  selectedOosTags?: string[];
  dsiMinSafeDays: number;
  dsiTargetDays: number;
  selectedDateISO: string;
  onSelectDateISO?: (dateISO: string) => void;
  canExport: boolean;
  onNotify?: (title: string, type?: 'success' | 'info' | 'warning') => void;
}

export const DailyInventoryProgressCard: React.FC<DailyInventoryProgressCardProps> = ({
  year,
  month,
  accessibleBranches,
  globalSelectedBranchId,
  products,
  dailyStockSnapshots,
  transactions,
  tagRules,
  masterTagItemIndex,
  categoryFilter,
  oosTagScopeMode = 'all',
  selectedOosTags = [],
  dsiMinSafeDays,
  dsiTargetDays,
  selectedDateISO,
  onSelectDateISO,
  canExport,
  onNotify,
}) => {
  // Deduplicate branches cleanly (e.g. Outlet Ngagel vs NGAGEL)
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
  const [selectedOptionKeys, setSelectedOptionKeys] = useState<string[]>(() => allOptionKeys);
  const [draftOptionKeys, setDraftOptionKeys] = useState<string[]>(() => allOptionKeys);
  const [storePopoverOpen, setStorePopoverOpen] = useState(false);
  const [storeSearch, setStoreSearch] = useState('');
  const [unitMode, setUnitMode] = useState<'thousand' | 'full'>('thousand');
  const [showFormulaHelp, setShowFormulaHelp] = useState(false);
  const popoverRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (allOptionKeys.length === 0) return;
    if (!globalSelectedBranchId || globalSelectedBranchId === 'all') {
      setSelectedOptionKeys(allOptionKeys);
      return;
    }
    const matchedBranches = filterBranchesBySelection(accessibleBranches, globalSelectedBranchId);
    const matchedIds = new Set(matchedBranches.map((b) => b.id));
    const matchedKeys = storeOptions
      .filter((o) => o.memberIds.some((id) => matchedIds.has(id)))
      .map((o) => o.primary.id);
    setSelectedOptionKeys(matchedKeys.length > 0 ? matchedKeys : allOptionKeys);
  }, [globalSelectedBranchId, accessibleBranches, storeOptions, allOptionKeys]);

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

  const effectiveOptionKeys = useMemo(() => {
    const valid = new Set(allOptionKeys);
    const filtered = selectedOptionKeys.filter((k) => valid.has(k));
    return filtered.length > 0 ? filtered : allOptionKeys;
  }, [selectedOptionKeys, allOptionKeys]);

  const isAllSelected =
    allOptionKeys.length > 0 && effectiveOptionKeys.length === allOptionKeys.length;

  const selectedStoreObjects = useMemo(() => {
    const set = new Set(effectiveOptionKeys);
    return storeOptions.filter((o) => set.has(o.primary.id));
  }, [storeOptions, effectiveOptionKeys]);

  const report = useMemo(
    () =>
      computeDailyInventoryProgress({
        year,
        month,
        selectedStoreGroups: selectedStoreObjects.map((o) => ({
          primaryId: o.primary.id,
          memberIds: o.memberIds,
          category: o.primary.category,
        })),
        products,
        dailyStockSnapshots,
        transactions,
        tagRules,
        masterTagItemIndex,
        categoryFilter,
        oosTagScopeMode,
        selectedOosTags,
        dsiMinSafeDays,
        dsiTargetDays,
      }),
    [
      year,
      month,
      selectedStoreObjects,
      products,
      dailyStockSnapshots,
      transactions,
      tagRules,
      masterTagItemIndex,
      categoryFilter,
      oosTagScopeMode,
      selectedOosTags,
      dsiMinSafeDays,
      dsiTargetDays,
    ]
  );

  const openStorePopover = () => {
    setDraftOptionKeys(effectiveOptionKeys);
    setStoreSearch('');
    setStorePopoverOpen(true);
  };

  const isDraftAllSelected =
    allOptionKeys.length > 0 && draftOptionKeys.length === allOptionKeys.length;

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

  const storeHeaderLabel = useMemo(() => {
    if (selectedStoreObjects.length === 1) {
      const s = selectedStoreObjects[0];
      return `${s.primary.code ? `${s.primary.code} - ` : ''}${s.primary.name}`;
    }
    if (isAllSelected) return `ALL STORE (${selectedStoreObjects.length} Toko)`;
    const names = selectedStoreObjects.slice(0, 3).map((s) => s.displayName).join(', ');
    const extra = selectedStoreObjects.length > 3 ? ` +${selectedStoreObjects.length - 3}` : '';
    return `${selectedStoreObjects.length} Toko (${names}${extra})`;
  }, [selectedStoreObjects, isAllSelected]);

  const inThousands = unitMode === 'thousand';
  const isMultiStore = report.avgRow.isMultiStore;

  const handleExportXLSX = async () => {
    try {
      const XLSX = await import('xlsx');
      const rpHeader = inThousands ? 'Rp.(Ribuan)' : 'Rp.(Full)';
      const scaleRp = (v: number) => Math.round(inThousands ? v / 1000 : v);

      const aoa: (string | number)[][] = [
        ['Report : Laporan Perkembangan Persediaan Harian Toko'],
        [`Toko : ${storeHeaderLabel}`],
        [`Periode : ${report.periodRangeLabel}`, '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', `Tgl Cetak : ${report.printDateLabel}`],
        [],
        [
          'TGL',
          'PLU Tdf',
          'PLU OH>0',
          'PLU Terjual',
          '',
          'Stock Out',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          'DSI (On Hand)',
          '',
          '',
          '',
          '',
          'DSI (Hari)',
          '',
          '',
        ],
        [
          '',
          '',
          '',
          'Jml',
          '(%)',
          'O',
          'F',
          'M',
          'B',
          'K',
          'OTH',
          'Total',
          'OFMB (%)',
          'QTY (Hari)',
          '',
          `Rp. (Hari) / ${inThousands ? 'Ribuan' : 'Full'}`,
          '',
          '',
          'MPKM',
          'PKM',
          'PKM Exist',
        ],
        [
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          'OFMB',
          'All',
          'OFMB',
          'All',
          'Penjualan',
          '',
          '',
          '',
        ],
      ];

      report.rows.forEach((r) => {
        aoa.push([
          r.day,
          Math.round(r.pluTdf),
          Math.round(r.pluOhGt0),
          Math.round(r.pluSoldQty),
          `${Math.round(r.pluSoldPct)} %`,
          Math.round(r.oosO),
          Math.round(r.oosF),
          Math.round(r.oosM),
          Math.round(r.oosB),
          Math.round(r.oosK),
          Math.round(r.oosOth),
          Math.round(r.oosTotal),
          `${Math.round(r.oosOfmbPct)} %`,
          Math.round(r.dsiOnHandQtyOfmb),
          Math.round(r.dsiOnHandQtyAll),
          Math.round(r.dsiOnHandRpDaysOfmb),
          Math.round(r.dsiOnHandRpDaysAll),
          scaleRp(r.netSalesAll),
          '',
          '',
          '',
        ]);
      });

      const avg = report.avgRow;
      aoa.push([
        'AVG',
        Math.round(avg.pluTdf),
        Math.round(avg.pluOhGt0),
        Math.round(avg.pluSoldQty),
        `${avg.pluSoldPct.toFixed(2)} %`,
        Math.round(avg.oosO),
        Math.round(avg.oosF),
        Math.round(avg.oosM),
        Math.round(avg.oosB),
        Math.round(avg.oosK),
        Math.round(avg.oosOth),
        Math.round(avg.oosTotal),
        `${avg.oosOfmbPct.toFixed(2)} %`,
        Math.round(avg.dsiOnHandQtyOfmb),
        Math.round(avg.dsiOnHandQtyAll),
        Math.round(avg.dsiOnHandRpDaysOfmb),
        Math.round(avg.dsiOnHandRpDaysAll),
        scaleRp(avg.netSalesAll),
        '',
        '',
        '',
      ]);

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!merges'] = [
        { s: { r: 4, c: 0 }, e: { r: 6, c: 0 } },
        { s: { r: 4, c: 1 }, e: { r: 6, c: 1 } },
        { s: { r: 4, c: 2 }, e: { r: 6, c: 2 } },
        { s: { r: 4, c: 3 }, e: { r: 4, c: 4 } },
        { s: { r: 5, c: 3 }, e: { r: 6, c: 3 } },
        { s: { r: 5, c: 4 }, e: { r: 6, c: 4 } },
        { s: { r: 4, c: 5 }, e: { r: 4, c: 12 } },
        { s: { r: 5, c: 5 }, e: { r: 6, c: 5 } },
        { s: { r: 5, c: 6 }, e: { r: 6, c: 6 } },
        { s: { r: 5, c: 7 }, e: { r: 6, c: 7 } },
        { s: { r: 5, c: 8 }, e: { r: 6, c: 8 } },
        { s: { r: 5, c: 9 }, e: { r: 6, c: 9 } },
        { s: { r: 5, c: 10 }, e: { r: 6, c: 10 } },
        { s: { r: 5, c: 11 }, e: { r: 6, c: 11 } },
        { s: { r: 5, c: 12 }, e: { r: 6, c: 12 } },
        { s: { r: 4, c: 13 }, e: { r: 4, c: 17 } },
        { s: { r: 5, c: 13 }, e: { r: 5, c: 14 } },
        { s: { r: 5, c: 15 }, e: { r: 5, c: 17 } },
        { s: { r: 4, c: 18 }, e: { r: 4, c: 20 } },
        { s: { r: 5, c: 18 }, e: { r: 6, c: 18 } },
        { s: { r: 5, c: 19 }, e: { r: 6, c: 19 } },
        { s: { r: 5, c: 20 }, e: { r: 6, c: 20 } },
      ];
      ws['!cols'] = [
        { wch: 7 },
        { wch: 9 },
        { wch: 9 },
        { wch: 8 },
        { wch: 9 },
        { wch: 6 },
        { wch: 6 },
        { wch: 6 },
        { wch: 6 },
        { wch: 6 },
        { wch: 7 },
        { wch: 8 },
        { wch: 10 },
        { wch: 7 },
        { wch: 7 },
        { wch: 12 },
        { wch: 12 },
        { wch: 12 },
        { wch: 8 },
        { wch: 8 },
        { wch: 10 },
      ];

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Persediaan Harian');
      XLSX.writeFile(
        wb,
        `laporan-perkembangan-persediaan-harian-${year}-${String(month).padStart(2, '0')}.xlsx`
      );
      onNotify?.('Laporan Perkembangan Persediaan Harian berhasil diekspor (.xlsx).', 'success');
    } catch {
      onNotify?.('Gagal mengekspor laporan Excel.', 'warning');
    }
  };

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6">
      {/* Minimalist Top Header: Left Title & Metadata + Right Single-Row Controls */}
      <div className="flex flex-wrap items-end justify-between gap-3 mb-4">
        <div className="min-w-0">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Laporan Perkembangan Persediaan Harian Toko
          </h2>
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-slate-500 dark:text-slate-400 mt-0.5">
            <span>
              <span className="font-semibold text-slate-700 dark:text-slate-200">Toko:</span>{' '}
              <span className="font-medium text-slate-800 dark:text-slate-100">
                {storeHeaderLabel}
              </span>
            </span>
            <span>·</span>
            <span>
              <span className="font-semibold text-slate-700 dark:text-slate-200">Periode:</span>{' '}
              <span className="font-mono-num font-medium text-slate-700 dark:text-slate-200">
                {report.periodRangeLabel}
              </span>
            </span>
            <span>·</span>
            <span className="font-mono-num">Tgl Cetak: {report.printDateLabel}</span>
            {isMultiStore && (
              <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-amber-100/90 dark:bg-indigo-950/80 text-[11px] text-amber-900 dark:text-indigo-300 font-semibold">
                Rata-rata {report.avgRow.storeCount} Toko
              </span>
            )}
          </div>
        </div>

        {/* Right Controls (Single Row) */}
        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton size="xs" />
          {/* Multi-Select Store Popover */}
          <div className="relative" ref={popoverRef}>
            <button
              type="button"
              onClick={() => (storePopoverOpen ? setStorePopoverOpen(false) : openStorePopover())}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/90 hover:bg-slate-100 dark:hover:bg-slate-800 text-xs font-semibold text-slate-800 dark:text-slate-100 transition-colors"
            >
              <Store className="w-3.5 h-3.5 text-[#F9A602] shrink-0" />
              <span className="max-w-[175px] truncate">{storeButtonLabel}</span>
              <ChevronDown
                className={`w-3.5 h-3.5 text-slate-400 transition-transform ${
                  storePopoverOpen ? 'rotate-180' : ''
                }`}
              />
            </button>

            {storePopoverOpen && (
              <ExcelFilterPopover
                className="absolute right-0 top-full mt-1.5 z-50"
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
                onCancel={() => setStorePopoverOpen(false)}
              />
            )}
          </div>

          {/* Unit Toggle: Ribuan / Full Rp */}
          <div
            role="group"
            aria-label="Satuan Nilai Persediaan"
            className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700 text-xs"
          >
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
          </div>

          {/* Formula Reference Toggle */}
          <button
            type="button"
            onClick={() => setShowFormulaHelp((v) => !v)}
            className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border text-xs font-semibold transition-colors whitespace-nowrap ${
              showFormulaHelp
                ? 'border-[#F9A602] bg-indigo-50 text-[#F9A602] dark:bg-indigo-950/60 dark:text-indigo-300'
                : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-700'
            }`}
          >
            <HelpCircle className="w-3.5 h-3.5" />
            <span>Rumus</span>
          </button>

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

      {/* Optional Formula Reference Panel */}
      {showFormulaHelp && (
        <div className="mb-3 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-800/70 p-3 text-[11px] text-[#5C4E0E] dark:text-slate-300 grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-x-4 gap-y-1">
          <div><strong>PLU Tdf:</strong> Jumlah item/SKU terdaftar aktif (Master Item)</div>
          <div><strong>PLU OH&gt;0:</strong> Jumlah SKU yang memiliki stok &gt; 0 pada periode tampil</div>
          <div><strong>PLU Terjual (Jml / %):</strong> Jumlah SKU terjual &amp; (Jml ÷ PLU OH&gt;0) × 100%</div>
          <div><strong>Stock Out (O/F/M/B/K/OTH):</strong> Jumlah item OOS harian (OTH = tag selain O, F, M, B, K)</div>
          <div><strong>Stock Out OFMB (%):</strong> (OOS O+F+M+B ÷ Total PLU OFMB Terdaftar) × 100%</div>
          <div><strong>DSI On Hand — QTY (Hari):</strong> Stok Qty ÷ Sales Qty (OFMB &amp; All)</div>
          <div><strong>DSI On Hand — Rp. (Hari):</strong> Stok Rp (Qty × Harga Jual) ÷ Net Sales (OFMB &amp; All)</div>
          <div><strong>Penjualan:</strong> Net Sales harian ({inThousands ? 'dalam Ribuan Rp' : 'Full Rp'})</div>
          <div><strong>DSI (Hari) — MPKM / PKM / PKM Exist:</strong> Dikosongkan sementara (menunggu Master PKM)</div>
        </div>
      )}

      {/* Exact 21-Column Table Matching File 1 */}
      <div className="overflow-auto max-h-[520px] rounded-xl border border-slate-200 dark:border-slate-700">
        <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
          <thead>
            {/* Header Tier 1 */}
            <tr className="bg-amber-50 dark:bg-slate-800 text-slate-800 dark:text-slate-100 font-bold">
              <th
                rowSpan={3}
                className="sticky top-0 left-0 z-30 min-w-[54px] bg-amber-50 dark:bg-slate-800 border-b-2 border-r border-slate-300 dark:border-slate-600 py-2 px-2.5 text-center align-middle whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
              >
                TGL
              </th>
              <th
                rowSpan={3}
                className="sticky top-0 z-20 min-w-[74px] bg-amber-50 dark:bg-slate-800 border-b-2 border-r border-slate-200 dark:border-slate-700 py-2 px-2 text-center align-middle whitespace-nowrap"
              >
                PLU<br />Tdf
              </th>
              <th
                rowSpan={3}
                className="sticky top-0 z-20 min-w-[78px] bg-amber-50 dark:bg-slate-800 border-b-2 border-r border-slate-300 dark:border-slate-600 py-2 px-2 text-center align-middle whitespace-nowrap"
              >
                PLU<br />OH&gt;0
              </th>
              <th
                colSpan={2}
                className="sticky top-0 z-20 bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                PLU Terjual
              </th>
              <th
                colSpan={8}
                className="sticky top-0 z-20 bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                Stock Out
              </th>
              <th
                colSpan={5}
                className="sticky top-0 z-20 bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                DSI (On Hand)
              </th>
              <th
                colSpan={3}
                className="sticky top-0 z-20 bg-amber-50 dark:bg-slate-800 border-b border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                DSI (Hari)
              </th>
            </tr>

            {/* Header Tier 2 */}
            <tr className="bg-amber-50/95 dark:bg-slate-800/95 text-slate-700 dark:text-slate-200 font-semibold">
              {/* PLU Terjual */}
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[60px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                Jml
              </th>
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[66px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                (%)
              </th>

              {/* Stock Out */}
              {(['O', 'F', 'M', 'B', 'K', 'OTH', 'Total'] as const).map((col) => (
                <th
                  key={col}
                  rowSpan={2}
                  className="sticky top-[30px] z-20 min-w-[46px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1.5 px-2 text-center align-middle whitespace-nowrap"
                >
                  {col}
                </th>
              ))}
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[74px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                OFMB<br />(%)
              </th>

              {/* DSI (On Hand) Sub-groups */}
              <th
                colSpan={2}
                className="sticky top-[30px] z-20 bg-amber-50/95 dark:bg-slate-800/95 border-b border-r border-slate-200 dark:border-slate-700 py-1 px-2 text-center align-middle whitespace-nowrap"
              >
                QTY (Hari)
              </th>
              <th
                colSpan={3}
                className="sticky top-[30px] z-20 bg-amber-50/95 dark:bg-slate-800/95 border-b border-r border-slate-300 dark:border-slate-600 py-1 px-2 text-center align-middle whitespace-nowrap"
              >
                Rp. (Hari) / {inThousands ? 'Ribuan' : 'Full'}
              </th>

              {/* DSI (Hari) */}
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[60px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                MPKM
              </th>
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[56px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                PKM
              </th>
              <th
                rowSpan={2}
                className="sticky top-[30px] z-20 min-w-[68px] bg-amber-50/95 dark:bg-slate-800/95 border-b-2 border-slate-300 dark:border-slate-600 py-1.5 px-2 text-center align-middle whitespace-nowrap"
              >
                PKM<br />Exist
              </th>
            </tr>

            {/* Header Tier 3 (DSI On Hand leaf columns) */}
            <tr className="bg-amber-50/90 dark:bg-slate-800/90 text-slate-600 dark:text-slate-300 font-semibold">
              <th className="sticky top-[56px] z-20 min-w-[58px] bg-amber-50/90 dark:bg-slate-800/90 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1 px-2 text-center whitespace-nowrap">
                OFMB
              </th>
              <th className="sticky top-[56px] z-20 min-w-[52px] bg-amber-50/90 dark:bg-slate-800/90 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1 px-2 text-center whitespace-nowrap">
                All
              </th>
              <th className="sticky top-[56px] z-20 min-w-[88px] bg-amber-50/90 dark:bg-slate-800/90 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1 px-2 text-center whitespace-nowrap">
                OFMB
              </th>
              <th className="sticky top-[56px] z-20 min-w-[88px] bg-amber-50/90 dark:bg-slate-800/90 border-b-2 border-r border-slate-200 dark:border-slate-700 py-1 px-2 text-center whitespace-nowrap">
                All
              </th>
              <th className="sticky top-[56px] z-20 min-w-[88px] bg-amber-50/90 dark:bg-slate-800/90 border-b-2 border-r border-slate-300 dark:border-slate-600 py-1 px-2 text-center whitespace-nowrap">
                Penjualan
              </th>
            </tr>
          </thead>

          <tbody>
            {report.rows.map((row) => {
              const isSelected = selectedDateISO === row.dateISO;
              const rowBg = isSelected
                ? 'bg-indigo-50/80 dark:bg-indigo-950/60'
                : 'bg-white dark:bg-slate-900 hover:bg-amber-50/40 dark:hover:bg-slate-800/50';
              const stickyBg = isSelected
                ? 'bg-indigo-50 dark:bg-indigo-950'
                : 'bg-white dark:bg-slate-900 group-hover:bg-amber-50/70 dark:group-hover:bg-slate-800';
              const muted = !row.hasData
                ? 'text-slate-400 dark:text-slate-500'
                : 'text-slate-800 dark:text-slate-200';

              return (
                <tr
                  key={row.dateISO}
                  onClick={() =>
                    onSelectDateISO?.(selectedDateISO === row.dateISO ? 'all' : row.dateISO)
                  }
                  className={`group cursor-pointer transition-colors ${rowBg}`}
                >
                  <td
                    className={`sticky left-0 z-10 py-2 px-2.5 text-center font-mono-num font-bold text-slate-900 dark:text-white border-b border-r border-slate-200 dark:border-slate-700 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.06)] ${stickyBg}`}
                  >
                    {row.day}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}>
                    {fmtInt(row.pluTdf)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${muted}`}>
                    {fmtInt(row.pluOhGt0)}
                  </td>

                  {/* PLU Terjual */}
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}>
                    {fmtInt(row.pluSoldQty)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${muted}`}>
                    {fmtPctRow(row.pluSoldPct)}
                  </td>

                  {/* Stock Out */}
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${row.oosO > 0 ? 'text-red-600 dark:text-rose-400 font-semibold' : muted}`}>
                    {fmtInt(row.oosO)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${row.oosF > 0 ? 'text-red-600 dark:text-rose-400 font-semibold' : muted}`}>
                    {fmtInt(row.oosF)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${row.oosM > 0 ? 'text-red-600 dark:text-rose-400 font-semibold' : muted}`}>
                    {fmtInt(row.oosM)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${row.oosB > 0 ? 'text-amber-600 dark:text-amber-400 font-semibold' : muted}`}>
                    {fmtInt(row.oosB)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}>
                    {fmtInt(row.oosK)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}>
                    {fmtInt(row.oosOth)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num font-bold border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${row.oosTotal > 0 ? 'text-slate-900 dark:text-white' : muted}`}>
                    {fmtInt(row.oosTotal)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num font-semibold border-b border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${row.oosOfmbPct >= 3 ? 'text-red-600 dark:text-rose-400' : row.hasData ? 'text-slate-900 dark:text-emerald-400' : muted}`}>
                    {fmtPctRow(row.oosOfmbPct)}
                  </td>

                  {/* DSI (On Hand) — QTY (Hari = Stok Qty / Sales Qty) & Rp. (Hari = Stok Rp / Net Sales) */}
                  <td
                    title={`DSI QTY OFMB: ${fmtInt(row.onHandQtyOfmb)} qty ÷ ${fmtInt(row.salesQtyOfmb)} qty = ${Math.round(row.dsiOnHandQtyOfmb)} hari`}
                    className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}
                  >
                    {fmtInt(row.dsiOnHandQtyOfmb)}
                  </td>
                  <td
                    title={`DSI QTY All: ${fmtInt(row.onHandQtyAll)} qty ÷ ${fmtInt(row.salesQtyAll)} qty = ${Math.round(row.dsiOnHandQtyAll)} hari`}
                    className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}
                  >
                    {fmtInt(row.dsiOnHandQtyAll)}
                  </td>
                  <td
                    title={`DSI Rp. OFMB: Rp ${fmtInt(row.onHandSellRpOfmb)} ÷ Net Sales Rp ${fmtInt(row.netSalesOfmb)} = ${Math.round(row.dsiOnHandRpDaysOfmb)} hari`}
                    className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}
                  >
                    {fmtInt(row.dsiOnHandRpDaysOfmb)}
                  </td>
                  <td
                    title={`DSI Rp. All: Rp ${fmtInt(row.onHandSellRpAll)} ÷ Net Sales Rp ${fmtInt(row.netSalesAll)} = ${Math.round(row.dsiOnHandRpDaysAll)} hari`}
                    className={`py-2 px-2 text-right font-mono-num border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap ${muted}`}
                  >
                    {fmtInt(row.dsiOnHandRpDaysAll)}
                  </td>
                  <td className={`py-2 px-2 text-right font-mono-num font-semibold border-b border-r border-slate-200 dark:border-slate-700 whitespace-nowrap ${row.netSalesAll > 0 ? 'text-slate-900 dark:text-white' : muted}`}>
                    {fmtRpCell(row.netSalesAll, inThousands)}
                  </td>

                  {/* DSI (Hari) — Dikosongkan sementara sampai Master PKM terintegrasi */}
                  <td
                    title="Menunggu integrasi Master PKM"
                    className="py-2 px-2 text-center font-mono-num text-slate-300 dark:text-slate-600 border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap"
                  >
                    -
                  </td>
                  <td
                    title="Menunggu integrasi Master PKM"
                    className="py-2 px-2 text-center font-mono-num text-slate-300 dark:text-slate-600 border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap"
                  >
                    -
                  </td>
                  <td
                    title="Menunggu integrasi Master PKM"
                    className="py-2 px-2 text-center font-mono-num text-slate-300 dark:text-slate-600 border-b border-slate-100 dark:border-slate-800 whitespace-nowrap"
                  >
                    -
                  </td>
                </tr>
              );
            })}
          </tbody>

          {/* Bottom AVG Row */}
          <tfoot>
            <tr
              title={`Rata-rata harian dari ${report.avgRow.activeDays} hari berdata${
                isMultiStore ? ` · Rata-rata per toko (${report.avgRow.storeCount} toko)` : ''
              }`}
              className="font-bold text-slate-900 dark:text-white"
            >
              <td className="sticky bottom-0 left-0 z-30 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 py-2.5 px-2.5 text-center whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                AVG
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.pluTdf)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.pluOhGt0)}
              </td>

              {/* PLU Terjual AVG */}
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.pluSoldQty)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtPctAvg(report.avgRow.pluSoldPct)}
              </td>

              {/* Stock Out AVG */}
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosO)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosF)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosM)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosB)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosK)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosOth)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.oosTotal)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 py-2.5 px-2 text-right font-mono-num text-red-600 dark:text-rose-400 whitespace-nowrap">
                {fmtPctAvg(report.avgRow.oosOfmbPct)}
              </td>

              {/* DSI (On Hand) AVG */}
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.dsiOnHandQtyOfmb)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.dsiOnHandQtyAll)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.dsiOnHandRpDaysOfmb)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtInt(report.avgRow.dsiOnHandRpDaysAll)}
              </td>
              <td className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 py-2.5 px-2 text-right font-mono-num whitespace-nowrap">
                {fmtRpCell(report.avgRow.netSalesAll, inThousands)}
              </td>

              {/* DSI (Hari) AVG — kosong sementara menunggu Master PKM */}
              <td
                title="Menunggu integrasi Master PKM"
                className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-center font-mono-num text-slate-400 dark:text-slate-500 whitespace-nowrap"
              >
                -
              </td>
              <td
                title="Menunggu integrasi Master PKM"
                className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-2 text-center font-mono-num text-slate-400 dark:text-slate-500 whitespace-nowrap"
              >
                -
              </td>
              <td
                title="Menunggu integrasi Master PKM"
                className="sticky bottom-0 z-20 bg-amber-50 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600 py-2.5 px-2 text-center font-mono-num text-slate-400 dark:text-slate-500 whitespace-nowrap"
              >
                -
              </td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
};
