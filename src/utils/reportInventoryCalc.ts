import * as XLSX from 'xlsx';
import {
  Branch,
  DailyStockSnapshot,
  Product,
  ResolvedHierarchy,
  Transaction,
} from '../types/retail';
import { canonicalizeSiteName } from './branchFilter';
import { getTodayISO } from './currentDate';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from './gmMetrics';
import { deduplicateTransactions } from './salesDedup';

export type InventoryKurmaGroupFilter = 'all' | 'KURMA' | 'NON KURMA';

export interface DeadStockSkuItem {
  branchId: string;
  branchName: string;
  itemCode: string;
  sku: string;
  itemName: string;
  dept: string;
  subdept: string;
  category: string;
  qtyStok: number;
  hpp: number;
  rpStok: number;
  lastSoldDateISO: string | null;
  daysSinceLastSale: number | null; // null = belum pernah terjual pada data sales
}

export interface StoreInventoryReportRow {
  storeKey: string;
  branchId: string;
  branchName: string;
  branchCategory: 'Toko' | 'Warehouse';
  effectiveSnapshotDateISO: string | null;
  usedMasterStockFallback: boolean;
  activeItemCount: number;
  qtyStok: number;
  rpStok: number;
  avgSalesPerDay: number;
  totalPeriodSalesNs: number;
  totalPeriodSalesHpp: number;
  salesActiveDays: number;
  salesWindowLabel: string;
  dsiDays: number | null; // null when avgSalesPerDay <= 0
  noSales30Count: number;
  noSales90Count: number;
  deadStock30Rp: number;
  deadStock90Rp: number;
  deadStock30Items: DeadStockSkuItem[];
  deadStock90Items: DeadStockSkuItem[];
}

export interface ReportInventoryGrandTotal {
  storeCount: number;
  activeItemCount: number; // SUM of per-store active SKU count
  uniqueActiveSkuCount: number; // Distinct SKUs with qty > 0 across all stores
  qtyStok: number;
  rpStok: number;
  avgSalesPerDay: number;
  dsiDays: number | null; // Weighted: total rpStok / total avgSalesPerDay
  noSales30Count: number; // SUM of per-store >30d counts
  noSales90Count: number; // SUM of per-store >90d counts
  uniqueNoSales30SkuCount: number;
  uniqueNoSales90SkuCount: number;
  deadStock30Rp: number;
  deadStock90Rp: number;
  deadStock30Items: DeadStockSkuItem[];
  deadStock90Items: DeadStockSkuItem[];
}

export interface ReportInventoryResult {
  refDateISO: string;
  latestSnapshotDateISO: string | null;
  availableSnapshotDates: string[];
  rows: StoreInventoryReportRow[];
  grandTotal: ReportInventoryGrandTotal;
  availableDepts: string[];
  availableSubdepts: string[];
  availableCategories: string[];
}

interface CanonicalStoreGroup {
  storeKey: string;
  primaryBranch: Branch;
  displayName: string;
  memberIds: string[];
}

function parseIsoDayEpoch(dateISO: string): number {
  if (!dateISO || dateISO.length < 10) return Number.NaN;
  const y = Number(dateISO.slice(0, 4));
  const m = Number(dateISO.slice(5, 7));
  const d = Number(dateISO.slice(8, 10));
  if (!y || !m || !d) return Number.NaN;
  return Math.floor(Date.UTC(y, m - 1, d) / 86_400_000);
}

function addDaysToIso(dateISO: string, deltaDays: number): string {
  const epoch = parseIsoDayEpoch(dateISO);
  if (Number.isNaN(epoch)) return dateISO;
  const dt = new Date((epoch + deltaDays) * 86_400_000);
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function classifyInventoryKurmaGroup(fields: {
  dept?: string;
  subdept?: string;
  category?: string;
  subcategory?: string;
}): 'KURMA' | 'NON KURMA' {
  const combined = `${fields.dept ?? ''} ${fields.subdept ?? ''} ${fields.category ?? ''} ${fields.subcategory ?? ''}`.toLowerCase();
  return combined.includes('kurma') ? 'KURMA' : 'NON KURMA';
}

export function buildCanonicalStoreGroups(branches: Branch[]): {
  groups: CanonicalStoreGroup[];
  branchIdToStoreKey: Map<string, string>;
} {
  const byKey = new Map<string, CanonicalStoreGroup>();
  const branchIdToStoreKey = new Map<string, string>();

  for (let i = 0; i < branches.length; i++) {
    const b = branches[i];
    const canonicalName = canonicalizeSiteName(b.name) || b.name || b.id;
    const storeKey = canonicalName.trim().toLowerCase();
    let grp = byKey.get(storeKey);
    if (!grp) {
      grp = {
        storeKey,
        primaryBranch: b,
        displayName: canonicalName,
        memberIds: [b.id],
      };
      byKey.set(storeKey, grp);
    } else {
      if (!grp.memberIds.includes(b.id)) {
        grp.memberIds.push(b.id);
      }
      // Prefer explicit UUB or non-alias active branch as primary display
      if (b.status === 'aktif' && grp.primaryBranch.status !== 'aktif') {
        grp.primaryBranch = b;
      }
    }
    branchIdToStoreKey.set(b.id, storeKey);
  }

  return {
    groups: Array.from(byKey.values()),
    branchIdToStoreKey,
  };
}

/**
 * Extract all distinct stock snapshot dates (descending, newest first) that contain
 * real inventory stock data (excluding OOS-only zero-qty reports).
 */
export function extractAvailableSnapshotDates(
  dailyStockSnapshots: DailyStockSnapshot[]
): string[] {
  const dateSet = new Set<string>();
  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const s = dailyStockSnapshots[i];
    if (!s.dateISO || s.dateISO.length < 10) continue;
    if (s.isOosReport && s.qty <= 0) continue;
    dateSet.add(s.dateISO.slice(0, 10));
  }
  return Array.from(dateSet).sort((a, b) => b.localeCompare(a));
}

export interface ComputeReportInventoryParams {
  products: Product[];
  branches: Branch[];
  dailyStockSnapshots: DailyStockSnapshot[];
  transactions: Transaction[];
  resolveItemHierarchy: (
    itemCode: string,
    fallbackName?: string,
    fallbackPrice?: number
  ) => ResolvedHierarchy;
  /** Selected snapshot date (YYYY-MM-DD) or 'latest' */
  selectedSnapshotDate: string;
  kurmaGroupFilter: InventoryKurmaGroupFilter;
  selectedDepts: string[];
  selectedSubdepts: string[];
  selectedCategories: string[];
  selectedStoreKeys: string[];
  fallbackEndDateISO?: string;
}

export function computeReportInventory(
  params: ComputeReportInventoryParams
): ReportInventoryResult {
  const {
    products,
    branches,
    dailyStockSnapshots,
    transactions,
    resolveItemHierarchy,
    selectedSnapshotDate,
    kurmaGroupFilter,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedStoreKeys,
    fallbackEndDateISO,
  } = params;

  const availableSnapshotDates = extractAvailableSnapshotDates(dailyStockSnapshots);
  const latestSnapshotDateISO = availableSnapshotDates[0] ?? null;

  const refDateISO =
    selectedSnapshotDate &&
    selectedSnapshotDate !== 'latest' &&
    selectedSnapshotDate.length >= 10
      ? selectedSnapshotDate.slice(0, 10)
      : latestSnapshotDateISO || fallbackEndDateISO || getTodayISO();

  const refEpoch = parseIsoDayEpoch(refDateISO);
  const monthPrefix = refDateISO.slice(0, 7); // YYYY-MM
  const rolling30StartISO = addDaysToIso(refDateISO, -29);
  const isLatestOrCurrent = !latestSnapshotDateISO || refDateISO >= latestSnapshotDateISO;

  // 1. Canonical store grouping (merges Usaha Utama Bersaudara -> UUB automatically)
  const { groups: allStoreGroups, branchIdToStoreKey } = buildCanonicalStoreGroups(branches);
  const selectedStoreKeySet =
    selectedStoreKeys.length > 0 ? new Set(selectedStoreKeys) : null;
  const targetStoreGroups = selectedStoreKeySet
    ? allStoreGroups.filter((g) => selectedStoreKeySet.has(g.storeKey))
    : allStoreGroups;
  const activeStoreKeySet = new Set(targetStoreGroups.map((g) => g.storeKey));

  // 2. Product lookup index (exact & loose normalized Item Code / SKU) + Filter option lists
  const productByExact = new Map<string, Product>();
  const productByLoose = new Map<string, Product>();
  const deptSet = new Set<string>();
  const subdeptSet = new Set<string>();
  const categorySet = new Set<string>();

  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const exCode = normalizeItemCodeExact(p.itemCode);
    const lsCode = normalizeItemCodeLoose(p.itemCode);
    const exSku = normalizeItemCodeExact(p.sku);
    const lsSku = normalizeItemCodeLoose(p.sku);
    if (exCode) productByExact.set(exCode, p);
    if (lsCode && !productByLoose.has(lsCode)) productByLoose.set(lsCode, p);
    if (exSku && !productByExact.has(exSku)) productByExact.set(exSku, p);
    if (lsSku && !productByLoose.has(lsSku)) productByLoose.set(lsSku, p);

    if (p.dept) deptSet.add(p.dept.trim());
    if (p.subdept) subdeptSet.add(p.subdept.trim());
    if (p.category) categorySet.add(p.category.trim());
  }

  const lookupProduct = (rawCode: string): Product | undefined => {
    const ex = normalizeItemCodeExact(rawCode);
    if (!ex) return undefined;
    const hit = productByExact.get(ex);
    if (hit) return hit;
    const ls = normalizeItemCodeLoose(rawCode);
    return ls ? productByLoose.get(ls) : undefined;
  };

  const deptFilterSet = selectedDepts.length > 0 ? new Set(selectedDepts) : null;
  const subdeptFilterSet = selectedSubdepts.length > 0 ? new Set(selectedSubdepts) : null;
  const catFilterSet = selectedCategories.length > 0 ? new Set(selectedCategories) : null;

  const matchesCategoryFilters = (fields: {
    dept: string;
    subdept: string;
    category: string;
    subcategory?: string;
  }): boolean => {
    if (kurmaGroupFilter !== 'all') {
      if (classifyInventoryKurmaGroup(fields) !== kurmaGroupFilter) return false;
    }
    if (deptFilterSet && !deptFilterSet.has(fields.dept)) return false;
    if (subdeptFilterSet && !subdeptFilterSet.has(fields.subdept)) return false;
    if (catFilterSet && !catFilterSet.has(fields.category)) return false;
    return true;
  };

  // Cache HPP per product for refDateISO (Master Harga -> fallback Master Produk)
  const hppCacheByProductId = new Map<string, number>();
  const getProductHpp = (prod: Product | undefined): number => {
    if (!prod) return 0;
    const cached = hppCacheByProductId.get(prod.id);
    if (cached !== undefined) return cached;
    const resolved = resolveProductDailyCost(prod, refDateISO);
    const val = resolved.costPrice > 0 ? resolved.costPrice : prod.costPrice > 0 ? prod.costPrice : 0;
    hppCacheByProductId.set(prod.id, val);
    return val;
  };

  // 3. Determine each canonical store's effective stock snapshot date <= refDateISO
  const storeEffectiveSnapDate = new Map<string, string>();
  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const s = dailyStockSnapshots[i];
    if (s.isOosReport && s.qty <= 0) continue;
    const d = s.dateISO?.slice(0, 10) ?? '';
    if (!d || d > refDateISO) continue;
    const storeKey = branchIdToStoreKey.get(s.branchId);
    if (!storeKey || !activeStoreKeySet.has(storeKey)) continue;
    const prev = storeEffectiveSnapDate.get(storeKey);
    if (!prev || d > prev) {
      storeEffectiveSnapDate.set(storeKey, d);
    }
  }

  // 4. Collect per-(store, skuKey) stock quantity on each store's effective snapshot date
  interface StoreSkuStockEntry {
    skuKey: string;
    itemCode: string;
    sku: string;
    itemName: string;
    dept: string;
    subdept: string;
    category: string;
    qty: number;
    hpp: number;
    rpStok: number;
  }

  const stockByStore = new Map<string, Map<string, StoreSkuStockEntry>>();
  const usedMasterFallbackByStore = new Set<string>();

  for (let i = 0; i < targetStoreGroups.length; i++) {
    stockByStore.set(targetStoreGroups[i].storeKey, new Map());
  }

  // Pass A: Read snapshots for stores that have dated stock snapshots <= refDateISO
  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const s = dailyStockSnapshots[i];
    if (s.isOosReport && s.qty <= 0) continue;
    const d = s.dateISO?.slice(0, 10) ?? '';
    if (!d) continue;
    const storeKey = branchIdToStoreKey.get(s.branchId);
    if (!storeKey || !activeStoreKeySet.has(storeKey)) continue;
    const targetDate = storeEffectiveSnapDate.get(storeKey);
    if (!targetDate || d !== targetDate) continue;

    const qty = Number(s.qty) || 0;
    if (qty <= 0) continue;

    const prod = lookupProduct(s.itemCode);
    const h = prod
      ? {
          dept: prod.dept || '-',
          subdept: prod.subdept || '-',
          category: prod.category || '-',
          subcategory: prod.subcategory || '-',
          name: prod.name,
          itemCode: prod.itemCode || s.itemCode,
          sku: prod.sku || prod.itemCode || s.itemCode,
        }
      : (() => {
          const rh = resolveItemHierarchy(s.itemCode, s.itemName);
          return {
            dept: rh.dept || '-',
            subdept: rh.subdept || '-',
            category: rh.category || '-',
            subcategory: rh.subcategory || '-',
            name: rh.name || s.itemName || s.itemCode,
            itemCode: rh.itemCode || s.itemCode,
            sku: rh.sku || s.itemCode,
          };
        })();

    if (!matchesCategoryFilters(h)) continue;

    const skuKey = normalizeItemCodeLoose(h.itemCode) || normalizeItemCodeExact(s.itemCode);
    if (!skuKey) continue;

    const hpp = getProductHpp(prod);
    const storeMap = stockByStore.get(storeKey)!;
    const existing = storeMap.get(skuKey);
    if (existing) {
      // If multiple alias branchIds mapped to the same canonical store on the same date, sum qty
      existing.qty += qty;
      existing.rpStok = existing.qty * existing.hpp;
    } else {
      storeMap.set(skuKey, {
        skuKey,
        itemCode: h.itemCode,
        sku: h.sku,
        itemName: h.name,
        dept: h.dept,
        subdept: h.subdept,
        category: h.category,
        qty,
        hpp,
        rpStok: qty * hpp,
      });
    }
  }

  // Pass B: Fallback to product.stockByBranch for stores with NO dated snapshots <= refDateISO
  // when viewing latest snapshot (or when dailyStockSnapshots is empty).
  if (isLatestOrCurrent) {
    for (let gIdx = 0; gIdx < targetStoreGroups.length; gIdx++) {
      const grp = targetStoreGroups[gIdx];
      if (storeEffectiveSnapDate.has(grp.storeKey)) continue;
      usedMasterFallbackByStore.add(grp.storeKey);
      const storeMap = stockByStore.get(grp.storeKey)!;

      for (let pIdx = 0; pIdx < products.length; pIdx++) {
        const prod = products[pIdx];
        let qty = 0;
        for (let mIdx = 0; mIdx < grp.memberIds.length; mIdx++) {
          qty += Number(prod.stockByBranch[grp.memberIds[mIdx]] ?? 0);
        }
        if (qty <= 0) continue;

        const fields = {
          dept: prod.dept || '-',
          subdept: prod.subdept || '-',
          category: prod.category || '-',
          subcategory: prod.subcategory || '-',
        };
        if (!matchesCategoryFilters(fields)) continue;

        const skuKey =
          normalizeItemCodeLoose(prod.itemCode) || normalizeItemCodeLoose(prod.sku);
        if (!skuKey) continue;

        const hpp = getProductHpp(prod);
        const existing = storeMap.get(skuKey);
        if (existing) {
          existing.qty += qty;
          existing.rpStok = existing.qty * existing.hpp;
        } else {
          storeMap.set(skuKey, {
            skuKey,
            itemCode: prod.itemCode || prod.sku,
            sku: prod.sku || prod.itemCode,
            itemName: prod.name,
            dept: fields.dept,
            subdept: fields.subdept,
            category: fields.category,
            qty,
            hpp,
            rpStok: qty * hpp,
          });
        }
      }
    }
  }

  // 5. Single-pass scan over deduplicated Master Sales (transactions) for:
  //    (a) MTD active-period Net Sales DPP & HPP per store (and rolling 30d fallback)
  //    (b) Latest transaction date per (store, skuKey) with tx.dateISO <= refDateISO
  const dedupedTx = deduplicateTransactions(transactions);

  interface StoreSalesAccum {
    mtdNs: number;
    mtdHpp: number;
    mtdDates: Set<string>;
    r30Ns: number;
    r30Hpp: number;
    r30Dates: Set<string>;
  }

  const salesByStore = new Map<string, StoreSalesAccum>();
  for (let i = 0; i < targetStoreGroups.length; i++) {
    salesByStore.set(targetStoreGroups[i].storeKey, {
      mtdNs: 0,
      mtdHpp: 0,
      mtdDates: new Set(),
      r30Ns: 0,
      r30Hpp: 0,
      r30Dates: new Set(),
    });
  }

  // Key: `${storeKey}::${skuKey}` -> latest sold YYYY-MM-DD (<= refDateISO)
  const lastSoldByStoreSku = new Map<string, string>();

  for (let i = 0; i < dedupedTx.length; i++) {
    const tx = dedupedTx[i];
    if (tx.status === 'Retur') continue;
    const txDate = tx.dateISO?.slice(0, 10) ?? '';
    if (!txDate || txDate > refDateISO) continue;

    const storeKey = branchIdToStoreKey.get(tx.branchId);
    if (!storeKey || !activeStoreKeySet.has(storeKey)) continue;

    const inMtd = txDate.startsWith(monthPrefix);
    const inRolling30 = txDate >= rolling30StartISO;
    const storeSales = salesByStore.get(storeKey)!;
    const items = tx.items;

    for (let j = 0; j < items.length; j++) {
      const it = items[j];
      const qty = Number(it.qty) || 0;
      if (qty <= 0) continue;

      const prod = lookupProduct(it.itemCode || it.sku);
      const skuKey =
        normalizeItemCodeLoose(prod?.itemCode || it.itemCode || it.sku) ||
        normalizeItemCodeExact(it.itemCode || it.sku);

      // Track last sold date per (store, skuKey) across all history up to refDateISO
      if (skuKey) {
        const compositeKey = `${storeKey}::${skuKey}`;
        const prevDate = lastSoldByStoreSku.get(compositeKey);
        if (!prevDate || txDate > prevDate) {
          lastSoldByStoreSku.set(compositeKey, txDate);
        }
      }

      // Accumulate MTD / Rolling-30d sales matching active Category/Dept/Subdept filters
      if (inMtd || inRolling30) {
        const fields = prod
          ? {
              dept: prod.dept || '-',
              subdept: prod.subdept || '-',
              category: prod.category || '-',
              subcategory: prod.subcategory || '-',
            }
          : {
              dept: it.dept || '-',
              subdept: it.subdept || '-',
              category: it.category || '-',
              subcategory: it.subcategory || '-',
            };
        if (!matchesCategoryFilters(fields)) continue;

        const resolvedTxCost = resolveProductDailyCost(prod, txDate);
        const { ns, hpp } = resolveLineNsAndGp(
          it,
          resolvedTxCost.costPrice,
          resolvedTxCost.hasDailyCost,
          txDate
        );
        const lineNs = Math.max(0, ns);
        const lineHpp = Math.max(0, hpp);

        if (inMtd) {
          storeSales.mtdNs += lineNs;
          storeSales.mtdHpp += lineHpp;
          storeSales.mtdDates.add(txDate);
        }
        if (inRolling30) {
          storeSales.r30Ns += lineNs;
          storeSales.r30Hpp += lineHpp;
          storeSales.r30Dates.add(txDate);
        }
      }
    }
  }

  // 6. Assemble per-store rows & grand total
  const rows: StoreInventoryReportRow[] = [];
  const allUniqueActiveSkus = new Set<string>();
  const allUniqueNoSales30Skus = new Set<string>();
  const allUniqueNoSales90Skus = new Set<string>();
  const allDead30: DeadStockSkuItem[] = [];
  const allDead90: DeadStockSkuItem[] = [];

  let gtActiveItemCount = 0;
  let gtQtyStok = 0;
  let gtRpStok = 0;
  let gtAvgSalesPerDay = 0;
  let gtNoSales30Count = 0;
  let gtNoSales90Count = 0;
  let gtDead30Rp = 0;
  let gtDead90Rp = 0;

  for (let i = 0; i < targetStoreGroups.length; i++) {
    const grp = targetStoreGroups[i];
    const storeMap = stockByStore.get(grp.storeKey)!;
    const storeSales = salesByStore.get(grp.storeKey)!;

    let activeItemCount = 0;
    let qtyStok = 0;
    let rpStok = 0;
    let dead30Rp = 0;
    let dead90Rp = 0;
    const dead30Items: DeadStockSkuItem[] = [];
    const dead90Items: DeadStockSkuItem[] = [];

    storeMap.forEach((entry) => {
      if (entry.qty <= 0) return;
      activeItemCount += 1;
      qtyStok += entry.qty;
      rpStok += entry.rpStok;
      allUniqueActiveSkus.add(entry.skuKey);

      const lastSoldDateISO =
        lastSoldByStoreSku.get(`${grp.storeKey}::${entry.skuKey}`) ?? null;
      const daysSinceLastSale =
        lastSoldDateISO && !Number.isNaN(refEpoch)
          ? Math.max(0, refEpoch - parseIsoDayEpoch(lastSoldDateISO))
          : null;

      const isNoSales30 = daysSinceLastSale === null || daysSinceLastSale > 30;
      const isNoSales90 = daysSinceLastSale === null || daysSinceLastSale > 90;

      if (isNoSales30) {
        const deadItem: DeadStockSkuItem = {
          branchId: grp.primaryBranch.id,
          branchName: grp.displayName,
          itemCode: entry.itemCode,
          sku: entry.sku,
          itemName: entry.itemName,
          dept: entry.dept,
          subdept: entry.subdept,
          category: entry.category,
          qtyStok: entry.qty,
          hpp: entry.hpp,
          rpStok: entry.rpStok,
          lastSoldDateISO,
          daysSinceLastSale,
        };
        dead30Items.push(deadItem);
        dead30Rp += entry.rpStok;
        allUniqueNoSales30Skus.add(entry.skuKey);
        allDead30.push(deadItem);

        if (isNoSales90) {
          dead90Items.push(deadItem);
          dead90Rp += entry.rpStok;
          allUniqueNoSales90Skus.add(entry.skuKey);
          allDead90.push(deadItem);
        }
      }
    });

    // Sort dead stock items by Rp Stok descending (highest trapped capital first)
    dead30Items.sort((a, b) => b.rpStok - a.rpStok || b.qtyStok - a.qtyStok);
    dead90Items.sort((a, b) => b.rpStok - a.rpStok || b.qtyStok - a.qtyStok);

    // Avg Sales (per Hari): prefer MTD active period; fallback to rolling 30d if MTD has 0 days
    let totalPeriodSalesNs = 0;
    let totalPeriodSalesHpp = 0;
    let salesActiveDays = 0;
    let salesWindowLabel = `MTD ${monthPrefix}`;

    if (storeSales.mtdDates.size > 0 && storeSales.mtdNs > 0) {
      totalPeriodSalesNs = storeSales.mtdNs;
      totalPeriodSalesHpp = storeSales.mtdHpp;
      salesActiveDays = storeSales.mtdDates.size;
      salesWindowLabel = `MTD (${salesActiveDays} hr aktif)`;
    } else if (storeSales.r30Dates.size > 0 && storeSales.r30Ns > 0) {
      totalPeriodSalesNs = storeSales.r30Ns;
      totalPeriodSalesHpp = storeSales.r30Hpp;
      salesActiveDays = storeSales.r30Dates.size;
      salesWindowLabel = `30 Hr Terakhir (${salesActiveDays} hr aktif)`;
    }

    const avgSalesPerDay = salesActiveDays > 0 ? totalPeriodSalesNs / salesActiveDays : 0;
    const dsiDays = avgSalesPerDay > 0 ? rpStok / avgSalesPerDay : null;

    rows.push({
      storeKey: grp.storeKey,
      branchId: grp.primaryBranch.id,
      branchName: grp.displayName,
      branchCategory: grp.primaryBranch.category === 'Warehouse' ? 'Warehouse' : 'Toko',
      effectiveSnapshotDateISO: storeEffectiveSnapDate.get(grp.storeKey) ?? null,
      usedMasterStockFallback: usedMasterFallbackByStore.has(grp.storeKey),
      activeItemCount,
      qtyStok,
      rpStok,
      avgSalesPerDay,
      totalPeriodSalesNs,
      totalPeriodSalesHpp,
      salesActiveDays,
      salesWindowLabel,
      dsiDays,
      noSales30Count: dead30Items.length,
      noSales90Count: dead90Items.length,
      deadStock30Rp: dead30Rp,
      deadStock90Rp: dead90Rp,
      deadStock30Items: dead30Items,
      deadStock90Items: dead90Items,
    });

    gtActiveItemCount += activeItemCount;
    gtQtyStok += qtyStok;
    gtRpStok += rpStok;
    gtAvgSalesPerDay += avgSalesPerDay;
    gtNoSales30Count += dead30Items.length;
    gtNoSales90Count += dead90Items.length;
    gtDead30Rp += dead30Rp;
    gtDead90Rp += dead90Rp;
  }

  allDead30.sort((a, b) => b.rpStok - a.rpStok || b.qtyStok - a.qtyStok);
  allDead90.sort((a, b) => b.rpStok - a.rpStok || b.qtyStok - a.qtyStok);

  const grandTotal: ReportInventoryGrandTotal = {
    storeCount: rows.length,
    activeItemCount: gtActiveItemCount,
    uniqueActiveSkuCount: allUniqueActiveSkus.size,
    qtyStok: gtQtyStok,
    rpStok: gtRpStok,
    avgSalesPerDay: gtAvgSalesPerDay,
    dsiDays: gtAvgSalesPerDay > 0 ? gtRpStok / gtAvgSalesPerDay : null,
    noSales30Count: gtNoSales30Count,
    noSales90Count: gtNoSales90Count,
    uniqueNoSales30SkuCount: allUniqueNoSales30Skus.size,
    uniqueNoSales90SkuCount: allUniqueNoSales90Skus.size,
    deadStock30Rp: gtDead30Rp,
    deadStock90Rp: gtDead90Rp,
    deadStock30Items: allDead30,
    deadStock90Items: allDead90,
  };

  return {
    refDateISO,
    latestSnapshotDateISO,
    availableSnapshotDates,
    rows,
    grandTotal,
    availableDepts: Array.from(deptSet).sort((a, b) => a.localeCompare(b, 'id')),
    availableSubdepts: Array.from(subdeptSet).sort((a, b) => a.localeCompare(b, 'id')),
    availableCategories: Array.from(categorySet).sort((a, b) => a.localeCompare(b, 'id')),
  };
}

export function exportReportInventoryXlsx(params: {
  rows: StoreInventoryReportRow[];
  grandTotal: ReportInventoryGrandTotal;
  refDateISO: string;
  filterLabel: string;
}): void {
  const { rows, grandTotal, refDateISO, filterLabel } = params;

  const summarySheetRows = [
    ...rows.map((r) => ({
      'Nama Toko': r.branchName,
      'Jumlah Item': r.activeItemCount,
      'Qty Stok': Math.round(r.qtyStok),
      'Rp Stok (HPP)': Math.round(r.rpStok),
      'Avg Sales (per Hari)': Math.round(r.avgSalesPerDay),
      'DSI (Hari)': r.dsiDays === null ? '-' : Number(r.dsiDays.toFixed(1)),
      'Item No Sales > 30 Hari': r.noSales30Count,
      'Item No Sales > 90 Hari': r.noSales90Count,
      'Snapshot Efektif': r.effectiveSnapshotDateISO ?? 'Master Stok Terkini',
    })),
    {
      'Nama Toko': 'GRAND TOTAL',
      'Jumlah Item': grandTotal.activeItemCount,
      'Qty Stok': Math.round(grandTotal.qtyStok),
      'Rp Stok (HPP)': Math.round(grandTotal.rpStok),
      'Avg Sales (per Hari)': Math.round(grandTotal.avgSalesPerDay),
      'DSI (Hari)':
        grandTotal.dsiDays === null ? '-' : Number(grandTotal.dsiDays.toFixed(1)),
      'Item No Sales > 30 Hari': grandTotal.noSales30Count,
      'Item No Sales > 90 Hari': grandTotal.noSales90Count,
      'Snapshot Efektif': `${refDateISO} (${filterLabel})`,
    },
  ];

  const deadStockSheetRows = grandTotal.deadStock30Items.map((it) => ({
    'Nama Toko': it.branchName,
    'Item Code': it.itemCode,
    'Item Name': it.itemName,
    Dept: it.dept,
    Subdept: it.subdept,
    'Qty Stok': Math.round(it.qtyStok),
    HPP: Math.round(it.hpp),
    'Rp Stok': Math.round(it.rpStok),
    'Tanggal Terjual Terakhir': it.lastSoldDateISO ?? 'Belum Pernah Terjual',
    'Lama Hari Tidak Terjual':
      it.daysSinceLastSale === null ? '> 90 (Belum Terjual)' : it.daysSinceLastSale,
    Kategori:
      it.daysSinceLastSale === null || it.daysSinceLastSale > 90
        ? 'No Sales > 90 Hari'
        : 'No Sales > 30 Hari',
  }));

  const wb = XLSX.utils.book_new();
  const wsSummary = XLSX.utils.json_to_sheet(summarySheetRows);
  wsSummary['!cols'] = [
    { wch: 24 },
    { wch: 14 },
    { wch: 14 },
    { wch: 18 },
    { wch: 20 },
    { wch: 13 },
    { wch: 22 },
    { wch: 22 },
    { wch: 24 },
  ];
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Report Inventory per Toko');

  if (deadStockSheetRows.length > 0) {
    const wsDead = XLSX.utils.json_to_sheet(deadStockSheetRows);
    wsDead['!cols'] = [
      { wch: 22 },
      { wch: 15 },
      { wch: 36 },
      { wch: 16 },
      { wch: 18 },
      { wch: 12 },
      { wch: 14 },
      { wch: 16 },
      { wch: 22 },
      { wch: 22 },
      { wch: 20 },
    ];
    XLSX.utils.book_append_sheet(wb, wsDead, 'Detail Dead Stock');
  }

  XLSX.writeFile(wb, `Report_Inventory_Per_Toko_${refDateISO}.xlsx`);
}

export function exportDeadStockListXlsx(params: {
  items: DeadStockSkuItem[];
  storeLabel: string;
  thresholdDays: 30 | 90;
  refDateISO: string;
  includeStoreCol: boolean;
}): void {
  const { items, storeLabel, thresholdDays, refDateISO, includeStoreCol } = params;
  const rows = items.map((it) => {
    const base: Record<string, string | number> = {};
    if (includeStoreCol) {
      base['Nama Toko'] = it.branchName;
    }
    base['Item Code'] = it.itemCode;
    base['Item Name'] = it.itemName;
    base['Qty Stok'] = Math.round(it.qtyStok);
    base['HPP'] = Math.round(it.hpp);
    base['Rp Stok'] = Math.round(it.rpStok);
    base['Tanggal Terjual Terakhir'] = it.lastSoldDateISO ?? 'Belum Pernah Terjual';
    base['Lama Hari Tidak Terjual'] =
      it.daysSinceLastSale === null ? 'Belum Pernah Terjual' : it.daysSinceLastSale;
    return base;
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = includeStoreCol
    ? [
        { wch: 22 },
        { wch: 15 },
        { wch: 38 },
        { wch: 12 },
        { wch: 15 },
        { wch: 18 },
        { wch: 22 },
        { wch: 22 },
      ]
    : [
        { wch: 15 },
        { wch: 38 },
        { wch: 12 },
        { wch: 15 },
        { wch: 18 },
        { wch: 22 },
        { wch: 22 },
      ];
  XLSX.utils.book_append_sheet(wb, ws, `No Sales gt ${thresholdDays} Hr`);
  const safeStore = storeLabel.replace(/[^a-zA-Z0-9_-]+/g, '_');
  XLSX.writeFile(wb, `Dead_Stock_${safeStore}_gt${thresholdDays}hr_${refDateISO}.xlsx`);
}
