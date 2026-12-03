import type { Pool } from 'pg';
import type {
  Branch,
  CalendarComparisonMode,
  HijriCalendarEntry,
  Product,
  ResolvedHierarchy,
  Transaction,
  TransactionItem,
} from '../src/types/retail.ts';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveProductDailyCost,
} from '../src/utils/gmMetrics.ts';
import { buildHijriCalendarMap } from '../src/utils/hijriCalendar.ts';
import {
  type ReportGmDetailPeriodResult,
  type ReportGmFilters,
  type ReportGmModel,
  createReportGmDetailBuilder,
  createReportGmModelBuilder,
  normalizeDetailMonths,
} from '../src/utils/reportGmCalc.ts';
import {
  type QtyBracketId,
  type QtyGroupId,
  type QtyRangeChildrenQuery,
  type QtyRangeHierarchyIndex,
  type QtyRangeHierarchyRow,
  type QtyRangePivotResult,
  createQtyRangePivotBuilder,
  queryQtyRangeHierarchyChildren,
} from '../src/utils/qtyRangeAnalysis.ts';
import {
  DEFAULT_GROUP_GM_BUDGETS,
  DEFAULT_TAG_PRODUCT_RULES,
  type GroupGmBudgetMap,
  type TagProductRule,
  buildMasterTagItemIndex,
  normalizeTagCode,
  resolveRoleCategoryGroup,
} from '../src/utils/tagProductRules.ts';

interface CachedEntry<T> {
  data: T;
  createdAt: number;
}

const gmModelCache = new Map<string, CachedEntry<ReportGmModel>>();
const gmDetailCache = new Map<string, CachedEntry<ReportGmDetailPeriodResult>>();
const qtyRangeCache = new Map<string, CachedEntry<QtyRangePivotResult>>();
const qtyRangeIndexCache = new Map<string, CachedEntry<QtyRangeHierarchyIndex>>();
const inFlightModels = new Map<string, Promise<ReportGmModel>>();
const inFlightDetails = new Map<string, Promise<ReportGmDetailPeriodResult>>();
const inFlightQtyRange = new Map<string, Promise<QtyRangePivotResult>>();
let cachedSharedMeta: {
  branches: Branch[];
  products: Product[];
  hijriCalendarMap: Map<string, HijriCalendarEntry>;
  defaultTagRules: TagProductRule[];
  defaultGroupBudgets: GroupGmBudgetMap;
  masterTagRows: Array<Record<string, string>>;
} | null = null;
const MAX_CACHE_ENTRIES = 24;
const MAX_QTY_INDEX_ENTRIES = 3;

export function invalidateGmReportCache(): void {
  gmModelCache.clear();
  gmDetailCache.clear();
  qtyRangeCache.clear();
  qtyRangeIndexCache.clear();
  cachedSharedMeta = null;
}

function setBoundedCache<T>(
  map: Map<string, CachedEntry<T>>,
  key: string,
  data: T,
  maxEntries = MAX_CACHE_ENTRIES
): void {
  if (map.size >= maxEntries) {
    const oldestKey = map.keys().next().value;
    if (oldestKey !== undefined) map.delete(oldestKey);
  }
  map.set(key, { data, createdAt: Date.now() });
}

function normSubcatKey(raw: string): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function toLooseCodeKey(raw?: string): string {
  let s = normalizeItemCodeExact(raw || '');
  if (s.startsWith('sku-') || s.startsWith('prd-')) s = s.slice(4);
  return normalizeItemCodeLoose(s);
}

function toCompactCodeKey(raw?: string): string {
  const s = toLooseCodeKey(raw).replace(/[^a-z0-9]/g, '');
  return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
}

function toCleanNameKey(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function buildServerItemHierarchyResolver(
  products: Product[],
  tagRules: TagProductRule[],
  masterTagRows: Array<Record<string, string>>
) {
  const exactMap = new Map<string, Product>();
  const looseMap = new Map<string, Product>();
  const compactMap = new Map<string, Product>();
  const nameMap = new Map<string, Product>();
  const cleanNameMap = new Map<string, Product>();
  const subcatMap = new Map<
    string,
    { dept: string; subdept: string; category: string; subcategory: string }
  >();

  const setPreferred = (map: Map<string, Product>, key: string, candidate: Product) => {
    if (!key) return;
    const existing = map.get(key);
    if (!existing) {
      map.set(key, candidate);
      return;
    }
    const existingHasTag = Boolean(existing.tag && existing.tag.trim());
    const candidateHasTag = Boolean(candidate.tag && candidate.tag.trim());
    if (candidateHasTag || !existingHasTag) {
      map.set(key, candidate);
    }
  };

  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    if (p.itemCode) {
      const k = normalizeItemCodeExact(p.itemCode);
      setPreferred(exactMap, k, p);
      setPreferred(looseMap, toLooseCodeKey(k), p);
      setPreferred(compactMap, toCompactCodeKey(k), p);
    }
    if (p.sku) {
      const k = normalizeItemCodeExact(p.sku);
      setPreferred(exactMap, k, p);
      setPreferred(looseMap, toLooseCodeKey(k), p);
      setPreferred(compactMap, toCompactCodeKey(k), p);
    }
    if (p.name) {
      setPreferred(nameMap, normalizeProductNameKey(p.name), p);
      setPreferred(cleanNameMap, toCleanNameKey(p.name), p);
    }
    if (p.subcategory) {
      const sk = normSubcatKey(p.subcategory);
      if (sk && !subcatMap.has(sk)) {
        subcatMap.set(sk, {
          dept: p.dept || 'LAINNYA',
          subdept: p.subdept || 'LAINNYA',
          category: p.category || 'LAINNYA',
          subcategory: p.subcategory,
        });
      }
    }
  }

  const masterTagItemIndex = buildMasterTagItemIndex(tagRules, masterTagRows);

  return (
    itemCode: string,
    fallbackName = '',
    fallbackPrice = 0,
    itemHint?: Partial<TransactionItem>,
    dateISO?: string
  ): ResolvedHierarchy => {
    const key = normalizeItemCodeExact(itemCode);
    const looseKey = toLooseCodeKey(itemCode);
    const compactKey = toCompactCodeKey(itemCode);
    const skuKey = itemHint?.sku ? normalizeItemCodeExact(itemHint.sku) : '';
    const skuLooseKey = itemHint?.sku ? toLooseCodeKey(itemHint.sku) : '';
    const skuCompactKey = itemHint?.sku ? toCompactCodeKey(itemHint.sku) : '';
    const nameKey = normalizeProductNameKey(fallbackName);
    const cleanNameKey = toCleanNameKey(fallbackName);

    const found =
      (key ? exactMap.get(key) : undefined) ??
      (skuKey ? exactMap.get(skuKey) : undefined) ??
      (looseKey ? looseMap.get(looseKey) : undefined) ??
      (skuLooseKey ? looseMap.get(skuLooseKey) : undefined) ??
      (compactKey ? compactMap.get(compactKey) : undefined) ??
      (skuCompactKey ? compactMap.get(skuCompactKey) : undefined) ??
      (nameKey ? nameMap.get(nameKey) : undefined) ??
      (cleanNameKey ? cleanNameMap.get(cleanNameKey) : undefined);

    const masterTagEntry = masterTagItemIndex.lookup(
      found?.sku || itemCode,
      found?.itemCode || itemHint?.sku,
      found?.name || fallbackName
    );
    const effectiveTag = normalizeTagCode(
      masterTagEntry?.tag || found?.tag || itemHint?.tag || '',
      tagRules
    );
    const effectiveRoleGroup =
      resolveRoleCategoryGroup(effectiveTag, tagRules) ||
      resolveRoleCategoryGroup(masterTagEntry?.roleGroup || '', tagRules) ||
      resolveRoleCategoryGroup(itemHint?.roleGroup || '', tagRules) ||
      '';

    if (found) {
      const { costPrice: resolvedCost, hasDailyCost } = resolveProductDailyCost(found, dateISO);
      let resolvedSellPrice = found.sellPrice;
      if (dateISO && found.dailySellPriceByDate) {
        const dailySell = found.dailySellPriceByDate[dateISO.slice(0, 10)];
        if (typeof dailySell === 'number' && Number.isFinite(dailySell) && dailySell > 0) {
          resolvedSellPrice = dailySell;
        }
      }
      return {
        itemCode: found.itemCode,
        sku: found.sku,
        name: found.name,
        dept: found.dept,
        subdept: found.subdept,
        category: found.category,
        subcategory: found.subcategory,
        costPrice: resolvedCost,
        sellPrice: resolvedSellPrice,
        hasDailyCost,
        tag: effectiveTag,
        status: found.status ?? 'Active',
        roleGroup: effectiveRoleGroup,
        mapped: true,
        imageUrl: found.imageUrl,
      };
    }

    if (itemHint?.subcategory) {
      const subMatch = subcatMap.get(normSubcatKey(itemHint.subcategory));
      if (subMatch) {
        return {
          itemCode: itemCode || '-',
          sku: itemHint?.sku || itemCode || '-',
          name: fallbackName || itemCode || 'Item',
          dept: subMatch.dept,
          subdept: subMatch.subdept,
          category: subMatch.category,
          subcategory: subMatch.subcategory,
          costPrice: 0,
          sellPrice: fallbackPrice,
          tag: effectiveTag,
          status: 'Active',
          roleGroup: effectiveRoleGroup,
          mapped: true,
        };
      }
    }

    if (itemHint?.dept && itemHint?.subdept && itemHint?.category) {
      return {
        itemCode: itemCode || '-',
        sku: itemHint?.sku || itemCode || '-',
        name: fallbackName || itemCode || 'Item',
        dept: itemHint.dept,
        subdept: itemHint.subdept,
        category: itemHint.category,
        subcategory: itemHint.subcategory || 'BELUM TERPETAKAN',
        costPrice: 0,
        sellPrice: fallbackPrice,
        tag: effectiveTag,
        status: 'Active',
        roleGroup: effectiveRoleGroup,
        mapped: true,
      };
    }

    return {
      itemCode: itemCode || '-',
      sku: itemHint?.sku || itemCode || '-',
      name: fallbackName || itemCode || 'Item Belum Terpetakan',
      dept: 'UNMAPPED',
      subdept: 'BELUM TERPETAKAN',
      category: 'BELUM TERPETAKAN',
      subcategory: 'BELUM TERPETAKAN',
      costPrice: 0,
      sellPrice: fallbackPrice,
      tag: effectiveTag,
      status: 'Active',
      roleGroup: effectiveRoleGroup,
      mapped: false,
    };
  };
}

async function loadSharedMetadata(
  pool: Pool,
  accessibleBranchIds?: string[],
  tagRulesOverride?: TagProductRule[],
  groupBudgetsOverride?: GroupGmBudgetMap
) {
  if (!cachedSharedMeta) {
    const [branchesRes, productsRes, hijriRes, cfgRes, tagMasterRes] = await Promise.all([
      pool.query('SELECT * FROM branches ORDER BY code ASC, name ASC'),
      pool.query(
        'SELECT id, item_code, sku, name, dept, subdept, category, subcategory, brand, base_uom, cost_price, sell_price, min_stock, tag, status, image_url, daily_cost_by_date, daily_sell_price_by_date FROM products'
      ),
      pool.query<{ data: HijriCalendarEntry }>('SELECT data FROM hijri_calendar ORDER BY masehi_iso ASC'),
      pool.query<{ key: string; data: unknown }>(
        `SELECT key, data FROM report_configs WHERE key IN ('tag_product_rules', 'group_gm_budgets')`
      ),
      pool
        .query<{ rows: Array<Record<string, string>> }>(
          `SELECT rows FROM master_submenu_datasets WHERE kind = 'mst-tag-product' LIMIT 1`
        )
        .catch(() => ({ rows: [] as Array<{ rows: Array<Record<string, string>> }> })),
    ]);

    const allBranches: Branch[] = branchesRes.rows.map((r) => ({
      id: String(r.id),
      code: String(r.code || ''),
      name: String(r.name || ''),
      city: String(r.city || ''),
      manager: String(r.manager || ''),
      category: (r.category === 'Warehouse' ? 'Warehouse' : 'Toko') as Branch['category'],
      storeType: (r.store_type === 'New Store' ? 'New Store' : 'Same Store') as Branch['storeType'],
      status: (r.status === 'nonaktif' ? 'nonaktif' : 'aktif') as Branch['status'],
    }));

    const products: Product[] = productsRes.rows.map((r) => ({
      id: String(r.id),
      itemCode: String(r.item_code || ''),
      sku: String(r.sku || ''),
      name: String(r.name || ''),
      dept: String(r.dept || ''),
      subdept: String(r.subdept || ''),
      category: String(r.category || ''),
      subcategory: String(r.subcategory || ''),
      ...(r.brand ? { brand: String(r.brand) } : {}),
      baseUom: String(r.base_uom || 'PC'),
      costPrice: Number(r.cost_price) || 0,
      sellPrice: Number(r.sell_price) || 0,
      ...(r.daily_cost_by_date && typeof r.daily_cost_by_date === 'object'
        ? { dailyCostByDate: r.daily_cost_by_date }
        : {}),
      ...(r.daily_sell_price_by_date && typeof r.daily_sell_price_by_date === 'object'
        ? { dailySellPriceByDate: r.daily_sell_price_by_date }
        : {}),
      minStock: Number(r.min_stock) || 0,
      tag: typeof r.tag === 'string' ? r.tag : '',
      status: r.status === 'Inactive' ? 'Inactive' : 'Active',
      ...(r.image_url ? { imageUrl: String(r.image_url) } : {}),
      stockByBranch: {},
    }));

    const cfgMap = new Map(cfgRes.rows.map((r) => [r.key, r.data]));
    const defaultTagRules: TagProductRule[] = Array.isArray(cfgMap.get('tag_product_rules'))
      ? (cfgMap.get('tag_product_rules') as TagProductRule[])
      : DEFAULT_TAG_PRODUCT_RULES;
    const defaultGroupBudgets: GroupGmBudgetMap =
      cfgMap.get('group_gm_budgets') && typeof cfgMap.get('group_gm_budgets') === 'object'
        ? { ...DEFAULT_GROUP_GM_BUDGETS, ...(cfgMap.get('group_gm_budgets') as Partial<GroupGmBudgetMap>) }
        : DEFAULT_GROUP_GM_BUDGETS;

    const masterTagRows: Array<Record<string, string>> = Array.isArray(tagMasterRes.rows[0]?.rows)
      ? tagMasterRes.rows[0].rows
      : [];

    cachedSharedMeta = {
      branches: allBranches,
      products,
      hijriCalendarMap: buildHijriCalendarMap(hijriRes.rows.map((r) => r.data)),
      defaultTagRules,
      defaultGroupBudgets,
      masterTagRows,
    };
  }

  const allowedSet =
    Array.isArray(accessibleBranchIds) && accessibleBranchIds.length > 0
      ? new Set(accessibleBranchIds)
      : null;
  const branches = cachedSharedMeta.branches.filter((b) =>
    !allowedSet ? true : allowedSet.has(b.id)
  );
  const tagRules: TagProductRule[] =
    Array.isArray(tagRulesOverride) && tagRulesOverride.length > 0
      ? tagRulesOverride
      : cachedSharedMeta.defaultTagRules;
  const groupBudgets: GroupGmBudgetMap =
    groupBudgetsOverride && typeof groupBudgetsOverride === 'object'
      ? { ...DEFAULT_GROUP_GM_BUDGETS, ...groupBudgetsOverride }
      : cachedSharedMeta.defaultGroupBudgets;

  const resolveItemHierarchy = buildServerItemHierarchyResolver(
    cachedSharedMeta.products,
    tagRules,
    cachedSharedMeta.masterTagRows
  );

  return {
    branches,
    tagRules,
    groupBudgets,
    hijriCalendarMap: cachedSharedMeta.hijriCalendarMap,
    resolveItemHierarchy,
  };
}

function mapPgTxRow(r: Record<string, unknown>): Transaction {
  return {
    id: String(r.id || ''),
    receiptNo: String(r.receipt_no || ''),
    dateISO: String(r.date_iso || ''),
    timeStr: String(r.time_str || ''),
    hour: Number(r.hour || 0),
    branchId: String(r.branch_id || ''),
    customerId: String(r.customer_id || ''),
    customerName: String(r.customer_name || ''),
    cashierName: String(r.cashier_name || ''),
    paymentMethod: String(r.payment_method || 'Tunai') as Transaction['paymentMethod'],
    status: String(r.status || 'Selesai') as Transaction['status'],
    items: Array.isArray(r.items) ? (r.items as Transaction['items']) : [],
    totalAmount: Number(r.total_amount || 0),
    totalDpp: Number(r.total_dpp || 0),
  };
}

async function streamMonthsToFeed(
  pool: Pool,
  months: string[],
  feedFn: (batch: Transaction[]) => void
): Promise<void> {
  const uniqueMonths = Array.from(new Set(months)).sort();
  const batchConcurrency = 2;
  for (let i = 0; i < uniqueMonths.length; i += batchConcurrency) {
    const slice = uniqueMonths.slice(i, i + batchConcurrency);
    const results = await Promise.all(
      slice.map((ym) =>
        pool.query(
          `SELECT id, receipt_no, date_iso, time_str, hour, branch_id, customer_id, customer_name, cashier_name, payment_method, status, items, total_amount, total_dpp
           FROM transactions
           WHERE date_iso LIKE $1`,
          [`${ym}%`]
        )
      )
    );
    for (const res of results) {
      if (res.rows.length > 0) {
        feedFn(res.rows.map((r) => mapPgTxRow(r as Record<string, unknown>)));
      }
    }
  }
}

export async function computeServerReportGmModel(
  pool: Pool,
  req: {
    filters: ReportGmFilters;
    calendarComparisonMode: CalendarComparisonMode;
    accessibleBranchIds?: string[];
    tagRules?: TagProductRule[];
    groupBudgets?: GroupGmBudgetMap;
  }
): Promise<ReportGmModel> {
  const cacheKey = JSON.stringify({
    f: req.filters,
    m: req.calendarComparisonMode,
    b: req.accessibleBranchIds ?? [],
    gb: req.groupBudgets ?? null,
    trLen: req.tagRules?.length ?? 0,
  });
  const cached = gmModelCache.get(cacheKey);
  if (cached) return cached.data;

  const existingPromise = inFlightModels.get(cacheKey);
  if (existingPromise) return existingPromise;

  const promise = (async () => {
    const { branches, tagRules, groupBudgets, hijriCalendarMap, resolveItemHierarchy } =
      await loadSharedMetadata(pool, req.accessibleBranchIds, req.tagRules, req.groupBudgets);

    const tyYear = Number(req.filters.dateEnd.slice(0, 4)) || 2026;
    const lyYear = tyYear - 1;
    const months: string[] = [];
    for (let m = 1; m <= 12; m++) {
      const mm = String(m).padStart(2, '0');
      months.push(`${tyYear}-${mm}`);
      months.push(`${lyYear}-${mm}`);
    }
    // Include boundary months for LM (if Jan) and Hijriyah cross-year shifts
    months.push(`${lyYear - 1}-12`, `${tyYear + 1}-01`);

    const builder = createReportGmModelBuilder({
      branches,
      resolveItemHierarchy,
      tagRules,
      groupBudgets,
      filters: req.filters,
      calendarComparisonMode: req.calendarComparisonMode,
      hijriCalendarMap,
      skipDetailItems: true,
    });

    await streamMonthsToFeed(pool, months, builder.feedTransactions);
    const model = builder.finalize();
    setBoundedCache(gmModelCache, cacheKey, model);
    return model;
  })().finally(() => {
    inFlightModels.delete(cacheKey);
  });

  inFlightModels.set(cacheKey, promise);
  return promise;
}

export async function computeServerReportGmDetail(
  pool: Pool,
  req: {
    branchId: string;
    year: number;
    month?: string;
    months?: string[];
    activeStartISO?: string;
    activeEndISO?: string;
    calendarComparisonMode: CalendarComparisonMode;
    accessibleBranchIds?: string[];
    tagRules?: TagProductRule[];
    groupBudgets?: GroupGmBudgetMap;
  }
): Promise<ReportGmDetailPeriodResult> {
  const selectedMonths = normalizeDetailMonths(req.months, req.month);
  const cacheKey = JSON.stringify({
    br: req.branchId,
    yr: req.year,
    ms: selectedMonths,
    as: req.activeStartISO ?? '',
    ae: req.activeEndISO ?? '',
    m: req.calendarComparisonMode,
    b: req.accessibleBranchIds ?? [],
    gb: req.groupBudgets ?? null,
    trLen: req.tagRules?.length ?? 0,
  });
  const cached = gmDetailCache.get(cacheKey);
  if (cached) return cached.data;

  const existingPromise = inFlightDetails.get(cacheKey);
  if (existingPromise) return existingPromise;

  const promise = (async () => {
    const { branches, tagRules, groupBudgets, hijriCalendarMap, resolveItemHierarchy } =
      await loadSharedMetadata(pool, req.accessibleBranchIds, req.tagRules, req.groupBudgets);

    const tyYear = Number(req.year) || 2026;
    const lyYear = tyYear - 1;
    const monthsToQuery: string[] = [];
    for (const mc of selectedMonths) {
      const mmNum = Number(mc) || 1;
      monthsToQuery.push(`${tyYear}-${mc}`, `${lyYear}-${mc}`);
      if (req.calendarComparisonMode === 'hijriyah') {
        const prevDt = new Date(Date.UTC(lyYear, mmNum - 2, 1));
        const nextDt = new Date(Date.UTC(lyYear, mmNum, 1));
        monthsToQuery.push(
          `${prevDt.getUTCFullYear()}-${String(prevDt.getUTCMonth() + 1).padStart(2, '0')}`,
          `${nextDt.getUTCFullYear()}-${String(nextDt.getUTCMonth() + 1).padStart(2, '0')}`
        );
      }
    }

    const builder = createReportGmDetailBuilder({
      branches,
      resolveItemHierarchy,
      tagRules,
      groupBudgets,
      branchId: req.branchId,
      year: tyYear,
      months: selectedMonths,
      activeStartISO: req.activeStartISO,
      activeEndISO: req.activeEndISO,
      calendarComparisonMode: req.calendarComparisonMode,
      hijriCalendarMap,
    });

    await streamMonthsToFeed(pool, monthsToQuery, builder.feedTransactions);
    const result = builder.finalize();
    setBoundedCache(gmDetailCache, cacheKey, result);
    return result;
  })().finally(() => {
    inFlightDetails.delete(cacheKey);
  });

  inFlightDetails.set(cacheKey, promise);
  return promise;
}

function buildQtyRangeCacheKey(req: {
  selectedYear: number;
  selectedBranchId: string;
  activeMonthKey?: string;
  mtdStartISO?: string;
  mtdEndISO?: string;
  accessibleBranchIds?: string[];
}): string {
  return JSON.stringify({
    yr: Number(req.selectedYear) || 2026,
    br: req.selectedBranchId || 'all',
    am: req.activeMonthKey ?? '',
    ms: req.mtdStartISO ?? '',
    me: req.mtdEndISO ?? '',
    ab: req.accessibleBranchIds ?? [],
  });
}

export async function computeServerQtyRangePivot(
  pool: Pool,
  req: {
    selectedYear: number;
    selectedBranchId: string;
    activeMonthKey?: string;
    mtdStartISO?: string;
    mtdEndISO?: string;
    accessibleBranchIds?: string[];
  }
): Promise<QtyRangePivotResult> {
  const yr = Number(req.selectedYear) || 2026;
  const cacheKey = buildQtyRangeCacheKey(req);
  const cached = qtyRangeCache.get(cacheKey);
  if (cached && qtyRangeIndexCache.has(cacheKey)) return cached.data;

  const existingPromise = inFlightQtyRange.get(cacheKey);
  if (existingPromise) return existingPromise;

  const promise = (async () => {
    const { branches, resolveItemHierarchy } = await loadSharedMetadata(
      pool,
      req.accessibleBranchIds
    );

    const minYear = Math.max(2000, yr - 2);
    const yearsToInclude: number[] = [];
    for (let y = minYear; y <= yr; y++) {
      yearsToInclude.push(y);
    }

    const ymRes = await pool.query<{ ym: string }>(
      `SELECT DISTINCT SUBSTRING(date_iso, 1, 7) AS ym
       FROM transactions
       WHERE date_iso >= $1 AND date_iso <= $2
       ORDER BY ym ASC`,
      [`${minYear}-01-01`, `${yr}-12-31`]
    );
    const months = ymRes.rows
      .map((r) => String(r.ym || '').trim())
      .filter((ym) => /^\d{4}-\d{2}$/.test(ym));

    const builder = createQtyRangePivotBuilder({
      branches,
      selectedYear: yr,
      yearsToInclude,
      selectedBranchId: req.selectedBranchId || 'all',
      activeMonthKey: req.activeMonthKey,
      mtdStartISO: req.mtdStartISO,
      mtdEndISO: req.mtdEndISO,
      resolveItemHierarchy,
    });

    if (months.length > 0) {
      await streamMonthsToFeed(pool, months, builder.feedTransactions);
    }
    const { pivot, index } = builder.finalizeWithIndex();
    setBoundedCache(qtyRangeCache, cacheKey, pivot);
    setBoundedCache(qtyRangeIndexCache, cacheKey, index, MAX_QTY_INDEX_ENTRIES);
    return pivot;
  })().finally(() => {
    inFlightQtyRange.delete(cacheKey);
  });

  inFlightQtyRange.set(cacheKey, promise);
  return promise;
}

export async function computeServerQtyRangeChildren(
  pool: Pool,
  req: {
    selectedYear: number;
    selectedBranchId: string;
    activeMonthKey?: string;
    mtdStartISO?: string;
    mtdEndISO?: string;
    accessibleBranchIds?: string[];
    group: QtyGroupId;
    bracket: QtyBracketId;
    dept?: string;
    subdept?: string;
    category?: string;
    subcategory?: string;
  }
): Promise<QtyRangeHierarchyRow[]> {
  const cacheKey = buildQtyRangeCacheKey(req);
  let cachedIndex = qtyRangeIndexCache.get(cacheKey)?.data;
  if (!cachedIndex) {
    await computeServerQtyRangePivot(pool, req);
    cachedIndex = qtyRangeIndexCache.get(cacheKey)?.data;
  }
  if (!cachedIndex) return [];

  const query: QtyRangeChildrenQuery = {
    group: req.group,
    bracket: req.bracket,
    ...(req.dept !== undefined ? { dept: req.dept } : {}),
    ...(req.subdept !== undefined ? { subdept: req.subdept } : {}),
    ...(req.category !== undefined ? { category: req.category } : {}),
    ...(req.subcategory !== undefined ? { subcategory: req.subcategory } : {}),
  };
  return queryQtyRangeHierarchyChildren(cachedIndex, query);
}
