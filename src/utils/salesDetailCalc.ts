import { Branch, ItemTarget, Product, ResolvedHierarchy, Transaction } from '../types/retail';
import { computeWeightedGmPct, resolveLineNsAndGp } from './gmMetrics';
import {
  isAllBranchesSelected,
  matchesBranchFilter,
  parseSelectedBranchIds,
} from './branchFilter';
import { deduplicateTransactions } from './salesDedup';

export type HierarchyLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';
export type DetailSortColumn = 'label' | 'contNs';

export const HIERARCHY_ORDER: readonly HierarchyLevel[] = [
  'dept',
  'subdept',
  'category',
  'subcategory',
  'item',
];

export function getNextHierarchyLevel(level: HierarchyLevel): HierarchyLevel | null {
  const idx = HIERARCHY_ORDER.indexOf(level);
  if (idx < 0 || idx >= HIERARCHY_ORDER.length - 1) return null;
  return HIERARCHY_ORDER[idx + 1];
}

export interface SalesDetailLeafRecord {
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  item: string;
  nsLy2: number;
  gpLy2: number;
  nsLy1: number;
  gpLy1: number;
  nsLm: number;
  gpLm: number;
  nsCm: number;
  gpCm: number;
  qtyLy2: number;
  qtyLy1: number;
  qtyLm: number;
  qtyCm: number;
  rawTrgtNs: number;
  rawTrgtGp: number;
}

export interface SalesDetailQtyMetrics {
  qtyLy2: number;
  qtyLy1: number;
  qtyLm: number;
  qtyCm: number;
  qtyTrgt: number;
  qtyGrtLm: number | null;
  qtyGrtLy: number | null;
  qtyAchv: number;
}

/**
 * Sales Qty metrics (Des-24, Des-25, Nov, Des, Trgt, Grt LM, Grt LY, ACHV) mengikuti format NS.
 * Target Qty diturunkan dari Target NS dibagi rata-rata harga per unit (Qty ÷ NS) periode berjalan,
 * fallback ke LM lalu LY1 bila periode berjalan belum ada penjualan.
 */
export function buildQtyMetrics(
  q: { qtyLy2: number; qtyLy1: number; qtyLm: number; qtyCm: number },
  rawNs: { nsLy1: number; nsLm: number; nsCm: number },
  nsTrgt: number
): SalesDetailQtyMetrics {
  const ratio =
    rawNs.nsCm > 0 && q.qtyCm > 0
      ? q.qtyCm / rawNs.nsCm
      : rawNs.nsLm > 0 && q.qtyLm > 0
        ? q.qtyLm / rawNs.nsLm
        : rawNs.nsLy1 > 0 && q.qtyLy1 > 0
          ? q.qtyLy1 / rawNs.nsLy1
          : 0;
  const qtyTrgt = nsTrgt > 0 ? nsTrgt * ratio : 0;
  return {
    qtyLy2: q.qtyLy2,
    qtyLy1: q.qtyLy1,
    qtyLm: q.qtyLm,
    qtyCm: q.qtyCm,
    qtyTrgt,
    qtyGrtLm: q.qtyLm > 0 ? ((q.qtyCm - q.qtyLm) / q.qtyLm) * 100 : null,
    qtyGrtLy: q.qtyLy1 > 0 ? ((q.qtyCm - q.qtyLy1) / q.qtyLy1) * 100 : null,
    qtyAchv: qtyTrgt > 0 ? (q.qtyCm / qtyTrgt) * 100 : 0,
  };
}

export interface SalesDetailRow extends SalesDetailQtyMetrics {
  key: string;
  label: string;
  contNs: number;
  nsLy2: number;
  nsLy1: number;
  nsLm: number;
  nsCm: number;
  nsTrgt: number;
  nsGrtLm: number | null;
  nsGrtLy: number | null;
  nsAchv: number;
  gpLy2: number;
  gpLy1: number;
  gpLm: number;
  gpCm: number;
  gpTrgt: number;
  gpGrtLm: number | null;
  gpGrtLy: number | null;
  gpAchv: number;
  gmLy2: number;
  gmLy1: number;
  gmLm: number;
  gmCm: number;
  gmTrgt: number;
  gmGrtLm: number | null;
  gmGrtLy: number | null;
  gmAchv: number;
}

export interface HierarchyFilters {
  dept: string[];
  subdept: string[];
  category: string[];
  subcategory: string[];
  item: string[];
}

export interface HierarchyFilterOptions {
  dept: string[];
  subdept: string[];
  category: string[];
  subcategory: string[];
  item: string[];
}

export interface ComputeDetailSalesParams {
  products: Product[];
  transactions: Transaction[];
  itemTargets: ItemTarget[];
  postedTargetHints?: Record<
    string,
    {
      itemName?: string;
      dept?: string;
      subdept?: string;
      category?: string;
      subcategory?: string;
    }
  >;
  hasAuthoritativeItemTargets?: boolean;
  branches: Branch[];
  totalBranchCount?: number;
  selectedBranchId: string;
  groupBy: HierarchyLevel;
  ly2MonthKey?: string;
  ly1MonthKey?: string;
  lmMonthKey: string;
  currMonthKey: string;
  cmStartISO?: string;
  cmEndISO?: string;
  lmStartISO?: string;
  lmEndISO?: string;
  ly1StartISO?: string;
  ly1EndISO?: string;
  ly2StartISO?: string;
  ly2EndISO?: string;
  ly1DateSet?: Set<string>;
  ly2DateSet?: Set<string>;
  calendarComparisonMode?: 'masehi' | 'hijriyah';
  targetDayScale?: number;
  authoritativeTotals?: {
    nsLy2: number;
    gpLy2: number;
    nsLy1: number;
    gpLy1: number;
    nsCm: number;
    gpCm: number;
    nsLm: number;
    gpLm: number;
    nsTrgt: number;
    gpTrgt: number;
  };
  hierarchyFilters?: HierarchyFilters;
  resolveItemHierarchy: (
    itemCode: string,
    fallbackName?: string,
    fallbackPrice?: number,
    itemHint?: { subcategory?: string; dept?: string; subdept?: string; category?: string },
    dateISO?: string
  ) => ResolvedHierarchy;
  selectedLabels: string[] | null;
  sortCol: DetailSortColumn;
  sortDir: 'asc' | 'desc';
}

export interface ComputedDetailSalesResult {
  allLabels: string[];
  rows: SalesDetailRow[];
  grandTotal: SalesDetailRow;
  hierarchyOptions: HierarchyFilterOptions;
  leafRecords: SalesDetailLeafRecord[];
}

const DIVISION_LABELS = new Set([
  'FOOD',
  'NON FOOD',
  'NON-FOOD',
  'NONFOOD',
  'FRESH FOOD',
  'FRESHFOOD',
]);

function isDivisionLabel(value?: string): boolean {
  if (!value) return false;
  const norm = value.trim().toUpperCase().replace(/\s+/g, ' ');
  return DIVISION_LABELS.has(norm);
}

function resolveDetailItemLabel(
  node: { name?: string; itemCode?: string; sku?: string }
): string {
  const cleanName = (node.name || '').trim();
  if (cleanName) return cleanName;
  const cleanCode = (node.itemCode || node.sku || '').trim();
  return cleanCode || 'UNKNOWN';
}

function resolveGroupKey(
  node: {
    dept: string;
    subdept: string;
    category: string;
    subcategory: string;
    name?: string;
    itemCode?: string;
    sku?: string;
  },
  groupBy: HierarchyLevel
): string {
  if (groupBy === 'item') return resolveDetailItemLabel(node);
  return node[groupBy];
}

function matchesHierarchyFilter(
  h: Pick<ResolvedHierarchy, 'dept' | 'subdept' | 'category' | 'subcategory'> & {
    name?: string;
    itemCode?: string;
    sku?: string;
  },
  hf?: HierarchyFilters
): boolean {
  if (!hf) return true;
  if (hf.dept.length > 0 && !hf.dept.includes(h.dept)) return false;
  if (hf.subdept.length > 0 && !hf.subdept.includes(h.subdept)) return false;
  if (hf.category.length > 0 && !hf.category.includes(h.category)) return false;
  if (hf.subcategory.length > 0 && !hf.subcategory.includes(h.subcategory)) return false;
  if (hf.item && hf.item.length > 0 && !hf.item.includes(resolveDetailItemLabel(h))) return false;
  return true;
}

function reconcilePeriodNsGp(
  rawNs: number,
  rawGp: number,
  unfilteredRawNs: number,
  unfilteredRawGp: number,
  authNs: number | undefined,
  authGp: number | undefined,
  fallbackWeight: number
): { ns: number; gp: number } {
  if (authNs === undefined || authNs <= 0) {
    return { ns: rawNs, gp: rawGp };
  }
  const targetGp = authGp ?? 0;
  if (unfilteredRawNs > 0) {
    if (Math.abs(unfilteredRawNs - authNs) < 1 && Math.abs(unfilteredRawGp - targetGp) < 1) {
      return { ns: rawNs, gp: rawGp };
    }
    const scaledNs = rawNs * (authNs / unfilteredRawNs);
    const scaledGp =
      Math.abs(unfilteredRawGp) > 1e-6 && Math.abs(targetGp) > 1e-6
        ? rawGp * (targetGp / unfilteredRawGp)
        : targetGp * (scaledNs / authNs);
    return { ns: scaledNs, gp: scaledGp };
  }
  return {
    ns: authNs * fallbackWeight,
    gp: targetGp * fallbackWeight,
  };
}

export function computeDetailSalesData(
  params: ComputeDetailSalesParams
): ComputedDetailSalesResult {
  const {
    products,
    transactions,
    itemTargets,
    postedTargetHints,
    hasAuthoritativeItemTargets = false,
    branches,
    totalBranchCount,
    selectedBranchId,
    groupBy,
    ly2MonthKey,
    ly1MonthKey,
    lmMonthKey,
    currMonthKey,
    cmStartISO,
    cmEndISO,
    lmStartISO,
    lmEndISO,
    ly1StartISO,
    ly1EndISO,
    ly2StartISO,
    ly2EndISO,
    ly1DateSet,
    ly2DateSet,
    calendarComparisonMode = 'masehi',
    targetDayScale = 1,
    authoritativeTotals,
    hierarchyFilters,
    resolveItemHierarchy,
    selectedLabels,
    sortCol,
    sortDir,
  } = params;

  const branchIdSet = new Set(branches.map((b) => b.id));
  const selectedBranchIds = parseSelectedBranchIds(selectedBranchId).filter((id) =>
    branchIdSet.has(id)
  );
  const allBranchesActive = isAllBranchesSelected(selectedBranchId);
  const branchScale = allBranchesActive
    ? 1
    : Math.max(1, selectedBranchIds.length) / Math.max(1, totalBranchCount ?? branches.length);
  const clampedDayScale = Math.max(0.01, targetDayScale);

  // Collect full universe of hierarchy nodes from Master Products + in-scope transactions for cascading dropdown options
  const hierarchyUniverse = new Map<
    string,
    { dept: string; subdept: string; category: string; subcategory: string }
  >();
  const itemUniverse = new Map<
    string,
    { dept: string; subdept: string; category: string; subcategory: string; item: string }
  >();
  const activeItemUniverse = new Map<
    string,
    { dept: string; subdept: string; category: string; subcategory: string; item: string }
  >();
  products.forEach((p) => {
    if (isDivisionLabel(p.dept)) return;
    const key = `${p.dept}::${p.subdept}::${p.category}::${p.subcategory}`;
    if (!hierarchyUniverse.has(key)) {
      hierarchyUniverse.set(key, {
        dept: p.dept,
        subdept: p.subdept,
        category: p.category,
        subcategory: p.subcategory,
      });
    }
    const itemLabel = resolveDetailItemLabel(p);
    const itemKey = `${key}::${itemLabel}`;
    if (!itemUniverse.has(itemKey)) {
      itemUniverse.set(itemKey, {
        dept: p.dept,
        subdept: p.subdept,
        category: p.category,
        subcategory: p.subcategory,
        item: itemLabel,
      });
    }
  });

  const isHijri = calendarComparisonMode === 'hijriyah';

  const isInCmRange = (dateISO: string) =>
    cmStartISO && cmEndISO
      ? dateISO >= cmStartISO && dateISO <= cmEndISO
      : dateISO.slice(0, 7) === currMonthKey;

  const isInLmRange = (dateISO: string) =>
    lmStartISO && lmEndISO
      ? dateISO >= lmStartISO && dateISO <= lmEndISO
      : dateISO.slice(0, 7) === lmMonthKey;

  const isInLy1Range = (dateISO: string) => {
    if (isHijri && ly1DateSet && ly1DateSet.size > 0) {
      return ly1DateSet.has(dateISO);
    }
    if (ly1StartISO && ly1EndISO) {
      return dateISO >= ly1StartISO && dateISO <= ly1EndISO;
    }
    return ly1MonthKey ? dateISO.slice(0, 7) === ly1MonthKey : false;
  };

  const isInLy2Range = (dateISO: string) => {
    if (isHijri && ly2DateSet && ly2DateSet.size > 0) {
      return ly2DateSet.has(dateISO);
    }
    if (ly2StartISO && ly2EndISO) {
      return dateISO >= ly2StartISO && dateISO <= ly2EndISO;
    }
    return ly2MonthKey ? dateISO.slice(0, 7) === ly2MonthKey : false;
  };

  const dedupedTransactions = deduplicateTransactions(transactions);
  const inScopeTx: Transaction[] = [];
  dedupedTransactions.forEach((tx) => {
    if (tx.status === 'Retur') return;
    if (!branchIdSet.has(tx.branchId)) return;
    if (!matchesBranchFilter(tx.branchId, selectedBranchId)) return;
    if (
      !isInCmRange(tx.dateISO) &&
      !isInLmRange(tx.dateISO) &&
      !isInLy1Range(tx.dateISO) &&
      !isInLy2Range(tx.dateISO)
    ) {
      return;
    }
    inScopeTx.push(tx);
    tx.items.forEach((it) => {
      const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it);
      const key = `${h.dept}::${h.subdept}::${h.category}::${h.subcategory}`;
      if (!hierarchyUniverse.has(key)) {
        hierarchyUniverse.set(key, {
          dept: h.dept,
          subdept: h.subdept,
          category: h.category,
          subcategory: h.subcategory,
        });
      }
      const itemLabel = resolveDetailItemLabel(h);
      const itemKey = `${key}::${itemLabel}`;
      if (!activeItemUniverse.has(itemKey)) {
        activeItemUniverse.set(itemKey, {
          dept: h.dept,
          subdept: h.subdept,
          category: h.category,
          subcategory: h.subcategory,
          item: itemLabel,
        });
      }
    });
  });

  const deptSet = new Set<string>();
  const subdeptSet = new Set<string>();
  const categorySet = new Set<string>();
  const subcategorySet = new Set<string>();
  const itemSet = new Set<string>();
  const hfDept = hierarchyFilters?.dept ?? [];
  const hfSubdept = hierarchyFilters?.subdept ?? [];
  const hfCat = hierarchyFilters?.category ?? [];
  const hfSubcat = hierarchyFilters?.subcategory ?? [];

  hierarchyUniverse.forEach((node) => {
    deptSet.add(node.dept);
    const okDept = hfDept.length === 0 || hfDept.includes(node.dept);
    if (okDept) {
      subdeptSet.add(node.subdept);
      const okSubdept = hfSubdept.length === 0 || hfSubdept.includes(node.subdept);
      if (okSubdept) {
        categorySet.add(node.category);
        const okCat = hfCat.length === 0 || hfCat.includes(node.category);
        if (okCat) {
          subcategorySet.add(node.subcategory);
        }
      }
    }
  });

  const itemOptionSource = activeItemUniverse.size > 0 ? activeItemUniverse : itemUniverse;
  itemOptionSource.forEach((node) => {
    if (hfDept.length > 0 && !hfDept.includes(node.dept)) return;
    if (hfSubdept.length > 0 && !hfSubdept.includes(node.subdept)) return;
    if (hfCat.length > 0 && !hfCat.includes(node.category)) return;
    if (hfSubcat.length > 0 && !hfSubcat.includes(node.subcategory)) return;
    itemSet.add(node.item);
  });
  // Ensure currently selected items remain visible in options
  (hierarchyFilters?.item ?? []).forEach((it) => itemSet.add(it));

  const hierarchyOptions: HierarchyFilterOptions = {
    dept: Array.from(deptSet).sort((a, b) => a.localeCompare(b)),
    subdept: Array.from(subdeptSet).sort((a, b) => a.localeCompare(b)),
    category: Array.from(categorySet).sort((a, b) => a.localeCompare(b)),
    subcategory: Array.from(subcategorySet).sort((a, b) => a.localeCompare(b)),
    item: Array.from(itemSet).sort((a, b) => a.localeCompare(b)),
  };

  // Aggregate unfiltered universe across groupBy keys so reconciliation stays anchored to ALL STORE totals
  const rawTargetAcc = new Map<string, { ns: number; gp: number }>();
  const leafMap = new Map<string, SalesDetailLeafRecord>();
  const getOrCreateLeaf = (h: {
    dept: string;
    subdept: string;
    category: string;
    subcategory: string;
    name?: string;
    itemCode?: string;
    sku?: string;
  }): SalesDetailLeafRecord => {
    const itemLabel = resolveDetailItemLabel(h);
    const leafKey = `${h.dept}\u0000${h.subdept}\u0000${h.category}\u0000${h.subcategory}\u0000${itemLabel}`;
    let leaf = leafMap.get(leafKey);
    if (!leaf) {
      leaf = {
        dept: h.dept,
        subdept: h.subdept,
        category: h.category,
        subcategory: h.subcategory,
        item: itemLabel,
        nsLy2: 0,
        gpLy2: 0,
        nsLy1: 0,
        gpLy1: 0,
        nsLm: 0,
        gpLm: 0,
        nsCm: 0,
        gpCm: 0,
        qtyLy2: 0,
        qtyLy1: 0,
        qtyLm: 0,
        qtyCm: 0,
        rawTrgtNs: 0,
        rawTrgtGp: 0,
      };
      leafMap.set(leafKey, leaf);
    }
    return leaf;
  };

  itemTargets.forEach((tgt) => {
    if (!allBranchesActive) {
      if (tgt.branchId !== 'all' && !matchesBranchFilter(tgt.branchId, selectedBranchId)) return;
    } else if (tgt.branchId !== 'all' && !branchIdSet.has(tgt.branchId)) {
      return;
    }
    const hint = postedTargetHints?.[tgt.itemCode];
    const resolvedH = resolveItemHierarchy(
      tgt.itemCode,
      hint?.itemName,
      undefined,
      hint
        ? {
            dept: hint.dept,
            subdept: hint.subdept,
            category: hint.category,
            subcategory: hint.subcategory,
          }
        : undefined
    );
    const h = {
      ...resolvedH,
      name:
        resolvedH.name && resolvedH.name !== tgt.itemCode
          ? resolvedH.name
          : hint?.itemName || resolvedH.name || tgt.itemCode,
      dept:
        resolvedH.dept && resolvedH.dept !== 'LAINNYA'
          ? resolvedH.dept
          : hint?.dept || resolvedH.dept || 'LAINNYA',
      subdept:
        resolvedH.subdept && resolvedH.subdept !== 'LAINNYA'
          ? resolvedH.subdept
          : hint?.subdept || resolvedH.subdept || 'LAINNYA',
      category:
        resolvedH.category && resolvedH.category !== 'LAINNYA'
          ? resolvedH.category
          : hint?.category || resolvedH.category || 'LAINNYA',
      subcategory:
        resolvedH.subcategory && resolvedH.subcategory !== 'LAINNYA'
          ? resolvedH.subcategory
          : hint?.subcategory || resolvedH.subcategory || 'LAINNYA',
    };

    const hKey = `${h.dept}::${h.subdept}::${h.category}::${h.subcategory}`;
    if (!hierarchyUniverse.has(hKey)) {
      hierarchyUniverse.set(hKey, {
        dept: h.dept,
        subdept: h.subdept,
        category: h.category,
        subcategory: h.subcategory,
      });
    }
    const itemLabel = resolveDetailItemLabel(h);
    const itemUKey = `${hKey}::${itemLabel}`;
    if (!activeItemUniverse.has(itemUKey)) {
      activeItemUniverse.set(itemUKey, {
        dept: h.dept,
        subdept: h.subdept,
        category: h.category,
        subcategory: h.subcategory,
        item: itemLabel,
      });
    }

    const groupKey = resolveGroupKey(h, groupBy);
    const curr = rawTargetAcc.get(groupKey) ?? { ns: 0, gp: 0 };
    const factor = (tgt.branchId === 'all' ? branchScale : 1) * clampedDayScale;
    curr.ns += tgt.targetNs * factor;
    curr.gp += tgt.targetGp * factor;
    rawTargetAcc.set(groupKey, curr);

    if (matchesHierarchyFilter(h, hierarchyFilters)) {
      const leaf = getOrCreateLeaf(h);
      leaf.rawTrgtNs += tgt.targetNs * factor;
      leaf.rawTrgtGp += tgt.targetGp * factor;
    }
  });

  interface RawGroupEntry {
    nsLy2: number;
    gpLy2: number;
    nsLy1: number;
    gpLy1: number;
    nsLm: number;
    gpLm: number;
    nsCm: number;
    gpCm: number;
    qtyLy2: number;
    qtyLy1: number;
    qtyLm: number;
    qtyCm: number;
  }

  const emptyRawEntry = (): RawGroupEntry => ({
    nsLy2: 0,
    gpLy2: 0,
    nsLy1: 0,
    gpLy1: 0,
    nsLm: 0,
    gpLm: 0,
    nsCm: 0,
    gpCm: 0,
    qtyLy2: 0,
    qtyLy1: 0,
    qtyLm: 0,
    qtyCm: 0,
  });

  const rawAggMap = new Map<string, RawGroupEntry>();
  const filteredGroupKeys = new Set<string>();

  if (groupBy !== 'item') {
    products.forEach((p) => {
      if (isDivisionLabel(p.dept)) return;
      const gKey = resolveGroupKey(p, groupBy);
      if (!rawAggMap.has(gKey)) {
        rawAggMap.set(gKey, emptyRawEntry());
      }
      if (matchesHierarchyFilter(p, hierarchyFilters)) {
        filteredGroupKeys.add(gKey);
      }
    });
  } else {
    // For Item level, include items that have targets or explicit item filters (transactions added below)
    const explicitItemFilter = new Set(hierarchyFilters?.item ?? []);
    products.forEach((p) => {
      const gKey = resolveGroupKey(p, 'item');
      if (rawTargetAcc.has(gKey) || explicitItemFilter.has(gKey)) {
        if (!rawAggMap.has(gKey)) {
          rawAggMap.set(gKey, emptyRawEntry());
        }
        if (matchesHierarchyFilter(p, hierarchyFilters)) {
          filteredGroupKeys.add(gKey);
        }
      }
    });
  }

  // Ensure every group/item present in posted itemTargets is included in rawAggMap & filteredGroupKeys
  // even when it has zero transactions in the current period or was matched via postedTargetHints
  rawTargetAcc.forEach((tgtVal, gKey) => {
    if (tgtVal.ns <= 0 && tgtVal.gp === 0) return;
    if (!rawAggMap.has(gKey)) {
      rawAggMap.set(gKey, emptyRawEntry());
    }
  });
  leafMap.forEach((leaf) => {
    if (leaf.rawTrgtNs <= 0 && leaf.rawTrgtGp === 0) return;
    const gKey = resolveGroupKey(
      {
        dept: leaf.dept,
        subdept: leaf.subdept,
        category: leaf.category,
        subcategory: leaf.subcategory,
        name: leaf.item,
      },
      groupBy
    );
    if (!rawAggMap.has(gKey)) {
      rawAggMap.set(gKey, emptyRawEntry());
    }
    filteredGroupKeys.add(gKey);
  });

  inScopeTx.forEach((tx) => {
    const inCm = isInCmRange(tx.dateISO);
    const inLm = isInLmRange(tx.dateISO);
    const inLy1 = isInLy1Range(tx.dateISO);
    const inLy2 = isInLy2Range(tx.dateISO);

    tx.items.forEach((it) => {
      const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, tx.dateISO);
      const gKey = resolveGroupKey(h, groupBy);
      const entry = rawAggMap.get(gKey) ?? emptyRawEntry();

      const inFilteredHierarchy = matchesHierarchyFilter(h, hierarchyFilters);
      if (inFilteredHierarchy) {
        filteredGroupKeys.add(gKey);
      }

      const { ns, gp } = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), tx.dateISO);
      const leaf = inFilteredHierarchy ? getOrCreateLeaf(h) : null;
      const lineQty = Number(it.qty) || 0;
      if (inLy2) {
        entry.qtyLy2 += lineQty;
        if (leaf) leaf.qtyLy2 += lineQty;
      }
      if (inLy1) {
        entry.qtyLy1 += lineQty;
        if (leaf) leaf.qtyLy1 += lineQty;
      }
      if (inLm) {
        entry.qtyLm += lineQty;
        if (leaf) leaf.qtyLm += lineQty;
      }
      if (inCm) {
        entry.qtyCm += lineQty;
        if (leaf) leaf.qtyCm += lineQty;
      }

      if (inLy2) {
        entry.nsLy2 += ns;
        entry.gpLy2 += gp;
        if (leaf) {
          leaf.nsLy2 += ns;
          leaf.gpLy2 += gp;
        }
      }
      if (inLy1) {
        entry.nsLy1 += ns;
        entry.gpLy1 += gp;
        if (leaf) {
          leaf.nsLy1 += ns;
          leaf.gpLy1 += gp;
        }
      }
      if (inLm) {
        entry.nsLm += ns;
        entry.gpLm += gp;
        if (leaf) {
          leaf.nsLm += ns;
          leaf.gpLm += gp;
        }
      }
      if (inCm) {
        entry.nsCm += ns;
        entry.gpCm += gp;
        if (leaf) {
          leaf.nsCm += ns;
          leaf.gpCm += gp;
        }
      }
      rawAggMap.set(gKey, entry);
    });
  });

  if (
    rawAggMap.size === 0 &&
    authoritativeTotals &&
    (authoritativeTotals.nsCm > 0 ||
      authoritativeTotals.nsLm > 0 ||
      authoritativeTotals.nsLy1 > 0 ||
      authoritativeTotals.nsLy2 > 0)
  ) {
    const fallbackLabel = 'SEMUA ITEM';
    rawAggMap.set(fallbackLabel, emptyRawEntry());
    filteredGroupKeys.add(fallbackLabel);
  }

  // Compute raw unfiltered sums across all groups
  let unfilteredRawNsLy2 = 0;
  let unfilteredRawGpLy2 = 0;
  let unfilteredRawNsLy1 = 0;
  let unfilteredRawGpLy1 = 0;
  let unfilteredRawNsCm = 0;
  let unfilteredRawGpCm = 0;
  let unfilteredRawNsLm = 0;
  let unfilteredRawGpLm = 0;
  let unfilteredRawTrgtNs = 0;
  rawAggMap.forEach((val, key) => {
    unfilteredRawNsLy2 += val.nsLy2;
    unfilteredRawGpLy2 += val.gpLy2;
    unfilteredRawNsLy1 += val.nsLy1;
    unfilteredRawGpLy1 += val.gpLy1;
    unfilteredRawNsCm += val.nsCm;
    unfilteredRawGpCm += val.gpCm;
    unfilteredRawNsLm += val.nsLm;
    unfilteredRawGpLm += val.gpLm;
    unfilteredRawTrgtNs += rawTargetAcc.get(key)?.ns ?? 0;
  });

  const groupCount = Math.max(1, rawAggMap.size);

  // Reconcile each group against authoritative Sales Perform totals (same rules as ALL STORE)
  const reconciledMap = new Map<
    string,
    {
      nsLy2: number;
      gpLy2: number;
      nsLy1: number;
      gpLy1: number;
      nsLm: number;
      gpLm: number;
      nsCm: number;
      gpCm: number;
      nsTrgt: number;
      gpTrgt: number;
    }
  >();

  // First pass: reconcile CM per group
  let totalRecNsCm = 0;
  rawAggMap.forEach((val, key) => {
    const rawTgtNs = rawTargetAcc.get(key)?.ns ?? 0;
    const cmFallbackWeight =
      unfilteredRawNsLm > 0
        ? val.nsLm / unfilteredRawNsLm
        : unfilteredRawNsLy1 > 0
          ? val.nsLy1 / unfilteredRawNsLy1
          : unfilteredRawTrgtNs > 0
            ? rawTgtNs / unfilteredRawTrgtNs
            : 1 / groupCount;

    const cm = reconcilePeriodNsGp(
      val.nsCm,
      val.gpCm,
      unfilteredRawNsCm,
      unfilteredRawGpCm,
      authoritativeTotals?.nsCm,
      authoritativeTotals?.gpCm,
      cmFallbackWeight
    );

    totalRecNsCm += cm.ns;
    reconciledMap.set(key, {
      nsLy2: val.nsLy2,
      gpLy2: val.gpLy2,
      nsLy1: val.nsLy1,
      gpLy1: val.gpLy1,
      nsLm: val.nsLm,
      gpLm: val.gpLm,
      nsCm: cm.ns,
      gpCm: cm.gp,
      nsTrgt: 0,
      gpTrgt: 0,
    });
  });

  // Second pass: reconcile LM, LY1 (2025), LY2 (2024) & Base Target
  // When authoritative posted item targets exist for this period, never fabricate 1.15x actual targets for untargeted rows
  const useStrictPostedItemTargets = hasAuthoritativeItemTargets && unfilteredRawTrgtNs > 0;
  let totalRecNsLm = 0;
  let unfilteredBaseTrgtNs = 0;
  let unfilteredBaseTrgtGp = 0;
  rawAggMap.forEach((val, key) => {
    const rec = reconciledMap.get(key)!;
    const rawTgtNs = rawTargetAcc.get(key)?.ns ?? 0;
    const periodFallbackWeight =
      totalRecNsCm > 0
        ? rec.nsCm / totalRecNsCm
        : unfilteredRawTrgtNs > 0
          ? rawTgtNs / unfilteredRawTrgtNs
          : 1 / groupCount;

    const lm = reconcilePeriodNsGp(
      val.nsLm,
      val.gpLm,
      unfilteredRawNsLm,
      unfilteredRawGpLm,
      authoritativeTotals?.nsLm,
      authoritativeTotals?.gpLm,
      periodFallbackWeight
    );
    rec.nsLm = lm.ns;
    rec.gpLm = lm.gp;

    const ly1 = reconcilePeriodNsGp(
      val.nsLy1,
      val.gpLy1,
      unfilteredRawNsLy1,
      unfilteredRawGpLy1,
      authoritativeTotals?.nsLy1,
      authoritativeTotals?.gpLy1,
      periodFallbackWeight
    );
    rec.nsLy1 = ly1.ns;
    rec.gpLy1 = ly1.gp;

    const ly2 = reconcilePeriodNsGp(
      val.nsLy2,
      val.gpLy2,
      unfilteredRawNsLy2,
      unfilteredRawGpLy2,
      authoritativeTotals?.nsLy2,
      authoritativeTotals?.gpLy2,
      periodFallbackWeight
    );
    rec.nsLy2 = ly2.ns;
    rec.gpLy2 = ly2.gp;

    const rawEntry = rawTargetAcc.get(key);
    const baseTgt = rawEntry
      ? rawEntry
      : useStrictPostedItemTargets
        ? { ns: 0, gp: 0 }
        : { ns: rec.nsCm * 1.15, gp: rec.gpCm * 1.15 };
    rec.nsTrgt = baseTgt.ns;
    rec.gpTrgt = baseTgt.gp;
    totalRecNsLm += rec.nsLm;
    unfilteredBaseTrgtNs += baseTgt.ns;
    unfilteredBaseTrgtGp += baseTgt.gp;
  });

  // Third pass: reconcile Target against authoritative Sales Perform MTD Target
  if (authoritativeTotals && authoritativeTotals.nsTrgt > 0) {
    reconciledMap.forEach((rec) => {
      const origNsTrgt = rec.nsTrgt;
      const origGpTrgt = rec.gpTrgt;
      if (unfilteredBaseTrgtNs > 0) {
        rec.nsTrgt = rec.nsTrgt * (authoritativeTotals.nsTrgt / unfilteredBaseTrgtNs);
      } else {
        const trgtWeight =
          totalRecNsCm > 0
            ? rec.nsCm / totalRecNsCm
            : totalRecNsLm > 0
              ? rec.nsLm / totalRecNsLm
              : 1 / groupCount;
        rec.nsTrgt = authoritativeTotals.nsTrgt * trgtWeight;
      }

      if (useStrictPostedItemTargets) {
        // Lock posted GM% per item/group so Trgt %GM is not distorted by Master Target GP differences
        rec.gpTrgt = origNsTrgt > 0 && rec.nsTrgt > 0 ? rec.nsTrgt * (origGpTrgt / origNsTrgt) : 0;
      } else if (unfilteredBaseTrgtGp > 0 && authoritativeTotals.gpTrgt > 0) {
        rec.gpTrgt = rec.gpTrgt * (authoritativeTotals.gpTrgt / unfilteredBaseTrgtGp);
      } else if (rec.nsTrgt > 0) {
        rec.gpTrgt = authoritativeTotals.gpTrgt * (rec.nsTrgt / authoritativeTotals.nsTrgt);
      } else {
        rec.gpTrgt = 0;
      }
    });
  }

  const allLabels = Array.from(filteredGroupKeys).sort((a, b) => a.localeCompare(b));
  const activeSet = selectedLabels ? new Set(selectedLabels) : null;

  let totalNsLy2 = 0;
  let totalNsLy1 = 0;
  let totalNsCm = 0;
  let totalNsLm = 0;
  let totalNsTrgt = 0;
  let totalGpLy2 = 0;
  let totalGpLy1 = 0;
  let totalGpCm = 0;
  let totalGpLm = 0;
  let totalGpTrgt = 0;

  const filteredEntries = allLabels
    .filter((key) => !activeSet || activeSet.has(key))
    .map((key) => [key, reconciledMap.get(key)!] as const)
    .filter(([key, val]) => {
      if (groupBy === 'dept' && isDivisionLabel(key)) {
        const rawQty = rawAggMap.get(key);
        const hasAnyValue =
          Math.abs(val.nsLy2) > 1e-6 ||
          Math.abs(val.nsLy1) > 1e-6 ||
          Math.abs(val.nsLm) > 1e-6 ||
          Math.abs(val.nsCm) > 1e-6 ||
          Math.abs(val.nsTrgt) > 1e-6 ||
          Math.abs(val.gpLy2) > 1e-6 ||
          Math.abs(val.gpLy1) > 1e-6 ||
          Math.abs(val.gpLm) > 1e-6 ||
          Math.abs(val.gpCm) > 1e-6 ||
          Math.abs(val.gpTrgt) > 1e-6 ||
          (rawQty &&
            (rawQty.qtyLy2 !== 0 ||
              rawQty.qtyLy1 !== 0 ||
              rawQty.qtyLm !== 0 ||
              rawQty.qtyCm !== 0));
        return Boolean(hasAnyValue);
      }
      return true;
    });

  filteredEntries.forEach(([, val]) => {
    totalNsLy2 += val.nsLy2;
    totalNsLy1 += val.nsLy1;
    totalNsCm += val.nsCm;
    totalNsLm += val.nsLm;
    totalNsTrgt += val.nsTrgt;
    totalGpLy2 += val.gpLy2;
    totalGpLy1 += val.gpLy1;
    totalGpCm += val.gpCm;
    totalGpLm += val.gpLm;
    totalGpTrgt += val.gpTrgt;
  });

  const rows: SalesDetailRow[] = filteredEntries.map(([key, val]) => {
    const nsTrgt = val.nsTrgt;
    const gpTrgt = val.gpTrgt;
    const gmLy2 = computeWeightedGmPct(val.gpLy2, val.nsLy2);
    const gmLy1 = computeWeightedGmPct(val.gpLy1, val.nsLy1);
    const gmLm = computeWeightedGmPct(val.gpLm, val.nsLm);
    const gmCm = computeWeightedGmPct(val.gpCm, val.nsCm);
    const gmTrgt = computeWeightedGmPct(gpTrgt, nsTrgt);

    const rawQtyEntry = rawAggMap.get(key) ?? emptyRawEntry();
    return {
      key,
      label: key,
      ...buildQtyMetrics(rawQtyEntry, rawQtyEntry, nsTrgt),
      contNs: totalNsCm > 0 ? (val.nsCm / totalNsCm) * 100 : 0,
      nsLy2: val.nsLy2,
      nsLy1: val.nsLy1,
      nsLm: val.nsLm,
      nsCm: val.nsCm,
      nsTrgt,
      nsGrtLm: val.nsLm > 0 ? ((val.nsCm - val.nsLm) / val.nsLm) * 100 : null,
      nsGrtLy: val.nsLy1 > 0 ? ((val.nsCm - val.nsLy1) / val.nsLy1) * 100 : null,
      nsAchv: nsTrgt > 0 ? (val.nsCm / nsTrgt) * 100 : 0,
      gpLy2: val.gpLy2,
      gpLy1: val.gpLy1,
      gpLm: val.gpLm,
      gpCm: val.gpCm,
      gpTrgt,
      gpGrtLm: val.gpLm > 0 ? ((val.gpCm - val.gpLm) / Math.abs(val.gpLm)) * 100 : null,
      gpGrtLy: val.gpLy1 > 0 ? ((val.gpCm - val.gpLy1) / Math.abs(val.gpLy1)) * 100 : null,
      gpAchv: gpTrgt > 0 ? (val.gpCm / gpTrgt) * 100 : 0,
      gmLy2,
      gmLy1,
      gmLm,
      gmCm,
      gmTrgt,
      gmGrtLm: Math.abs(val.nsLm) > 1e-6 ? gmCm - gmLm : null,
      gmGrtLy: Math.abs(val.nsLy1) > 1e-6 ? gmCm - gmLy1 : null,
      gmAchv: gmTrgt > 0 ? (gmCm / gmTrgt) * 100 : 0,
    };
  });

  rows.sort((a, b) => {
    if (sortCol === 'label') {
      return sortDir === 'asc'
        ? a.label.localeCompare(b.label)
        : b.label.localeCompare(a.label);
    }
    return sortDir === 'asc' ? a.contNs - b.contNs : b.contNs - a.contNs;
  });

  const gtGmLy2 = computeWeightedGmPct(totalGpLy2, totalNsLy2);
  const gtGmLy1 = computeWeightedGmPct(totalGpLy1, totalNsLy1);
  const gtGmLm = computeWeightedGmPct(totalGpLm, totalNsLm);
  const gtGmCm = computeWeightedGmPct(totalGpCm, totalNsCm);
  const gtGmTrgt = computeWeightedGmPct(totalGpTrgt, totalNsTrgt);

  const gtQty = rows.reduce(
    (acc, r) => {
      acc.qtyLy2 += r.qtyLy2;
      acc.qtyLy1 += r.qtyLy1;
      acc.qtyLm += r.qtyLm;
      acc.qtyCm += r.qtyCm;
      acc.qtyTrgt += r.qtyTrgt;
      return acc;
    },
    { qtyLy2: 0, qtyLy1: 0, qtyLm: 0, qtyCm: 0, qtyTrgt: 0 }
  );

  const grandTotal: SalesDetailRow = {
    key: 'GRAND_TOTAL',
    label: 'Grand Total',
    ...gtQty,
    qtyGrtLm: gtQty.qtyLm > 0 ? ((gtQty.qtyCm - gtQty.qtyLm) / gtQty.qtyLm) * 100 : null,
    qtyGrtLy: gtQty.qtyLy1 > 0 ? ((gtQty.qtyCm - gtQty.qtyLy1) / gtQty.qtyLy1) * 100 : null,
    qtyAchv: gtQty.qtyTrgt > 0 ? (gtQty.qtyCm / gtQty.qtyTrgt) * 100 : 0,
    contNs: rows.length > 0 ? 100 : 0,
    nsLy2: totalNsLy2,
    nsLy1: totalNsLy1,
    nsLm: totalNsLm,
    nsCm: totalNsCm,
    nsTrgt: totalNsTrgt,
    nsGrtLm: totalNsLm > 0 ? ((totalNsCm - totalNsLm) / totalNsLm) * 100 : null,
    nsGrtLy: totalNsLy1 > 0 ? ((totalNsCm - totalNsLy1) / totalNsLy1) * 100 : null,
    nsAchv: totalNsTrgt > 0 ? (totalNsCm / totalNsTrgt) * 100 : 0,
    gpLy2: totalGpLy2,
    gpLy1: totalGpLy1,
    gpLm: totalGpLm,
    gpCm: totalGpCm,
    gpTrgt: totalGpTrgt,
    gpGrtLm: totalGpLm > 0 ? ((totalGpCm - totalGpLm) / Math.abs(totalGpLm)) * 100 : null,
    gpGrtLy: totalGpLy1 > 0 ? ((totalGpCm - totalGpLy1) / Math.abs(totalGpLy1)) * 100 : null,
    gpAchv: totalGpTrgt > 0 ? (totalGpCm / totalGpTrgt) * 100 : 0,
    gmLy2: gtGmLy2,
    gmLy1: gtGmLy1,
    gmLm: gtGmLm,
    gmCm: gtGmCm,
    gmTrgt: gtGmTrgt,
    gmGrtLm: Math.abs(totalNsLm) > 1e-6 ? gtGmCm - gtGmLm : null,
    gmGrtLy: Math.abs(totalNsLy1) > 1e-6 ? gtGmCm - gtGmLy1 : null,
    gmAchv: gtGmTrgt > 0 ? (gtGmCm / gtGmTrgt) * 100 : 0,
  };

  return {
    allLabels,
    rows,
    grandTotal,
    hierarchyOptions,
    leafRecords: Array.from(leafMap.values()),
  };
}

/**
 * Lazy tree drilldown helper for Detail Sales Column 1 Expand / Collapse:
 * Computes child rows at the next hierarchy level under `parentRow` and reconciles them
 * proportionally so child totals always sum cleanly to `parentRow`.
 */
export function computeSalesDetailChildren(params: {
  parentRow: SalesDetailRow;
  parentLevel: HierarchyLevel;
  parentPath: Partial<Record<HierarchyLevel, string>>;
  leafRecords: SalesDetailLeafRecord[];
  grandTotalNsCm: number;
  sortCol: DetailSortColumn;
  sortDir: 'asc' | 'desc';
}): SalesDetailRow[] {
  const {
    parentRow,
    parentLevel,
    parentPath,
    leafRecords,
    grandTotalNsCm,
    sortCol,
    sortDir,
  } = params;

  const nextLevel = getNextHierarchyLevel(parentLevel);
  if (!nextLevel) return [];

  const pathEntries = Object.entries(parentPath).filter(
    ([, v]) => typeof v === 'string' && v.length > 0
  ) as Array<[HierarchyLevel, string]>;

  interface ChildRawAcc {
    nsLy2: number;
    gpLy2: number;
    nsLy1: number;
    gpLy1: number;
    nsLm: number;
    gpLm: number;
    nsCm: number;
    gpCm: number;
    qtyLy2: number;
    qtyLy1: number;
    qtyLm: number;
    qtyCm: number;
    rawTrgtNs: number;
    rawTrgtGp: number;
  }

  const accMap = new Map<string, ChildRawAcc>();
  for (let i = 0; i < leafRecords.length; i++) {
    const leaf = leafRecords[i];
    let matched = true;
    for (let p = 0; p < pathEntries.length; p++) {
      const [lvl, val] = pathEntries[p];
      if (leaf[lvl] !== val) {
        matched = false;
        break;
      }
    }
    if (!matched) continue;

    const childLabel = leaf[nextLevel];
    if (!childLabel) continue;
    let entry = accMap.get(childLabel);
    if (!entry) {
      entry = {
        nsLy2: 0,
        gpLy2: 0,
        nsLy1: 0,
        gpLy1: 0,
        nsLm: 0,
        gpLm: 0,
        nsCm: 0,
        gpCm: 0,
        qtyLy2: 0,
        qtyLy1: 0,
        qtyLm: 0,
        qtyCm: 0,
        rawTrgtNs: 0,
        rawTrgtGp: 0,
      };
      accMap.set(childLabel, entry);
    }
    entry.nsLy2 += leaf.nsLy2;
    entry.gpLy2 += leaf.gpLy2;
    entry.nsLy1 += leaf.nsLy1;
    entry.gpLy1 += leaf.gpLy1;
    entry.nsLm += leaf.nsLm;
    entry.gpLm += leaf.gpLm;
    entry.nsCm += leaf.nsCm;
    entry.gpCm += leaf.gpCm;
    entry.qtyLy2 += leaf.qtyLy2;
    entry.qtyLy1 += leaf.qtyLy1;
    entry.qtyLm += leaf.qtyLm;
    entry.qtyCm += leaf.qtyCm;
    entry.rawTrgtNs += leaf.rawTrgtNs;
    entry.rawTrgtGp += leaf.rawTrgtGp;
  }

  if (accMap.size === 0) return [];

  let sumRawNsLy2 = 0;
  let sumRawGpLy2 = 0;
  let sumRawNsLy1 = 0;
  let sumRawGpLy1 = 0;
  let sumRawNsLm = 0;
  let sumRawGpLm = 0;
  let sumRawNsCm = 0;
  let sumRawGpCm = 0;
  let sumRawTrgtNs = 0;
  accMap.forEach((v) => {
    sumRawNsLy2 += v.nsLy2;
    sumRawGpLy2 += v.gpLy2;
    sumRawNsLy1 += v.nsLy1;
    sumRawGpLy1 += v.gpLy1;
    sumRawNsLm += v.nsLm;
    sumRawGpLm += v.gpLm;
    sumRawNsCm += v.nsCm;
    sumRawGpCm += v.gpCm;
    sumRawTrgtNs += v.rawTrgtNs;
  });

  const childCount = Math.max(1, accMap.size);
  const recChildren = new Map<
    string,
    {
      nsLy2: number;
      gpLy2: number;
      nsLy1: number;
      gpLy1: number;
      nsLm: number;
      gpLm: number;
      nsCm: number;
      gpCm: number;
      nsTrgt: number;
      gpTrgt: number;
    }
  >();

  let totalRecCm = 0;
  accMap.forEach((val, key) => {
    const cmFallbackWeight =
      sumRawNsLm > 0
        ? val.nsLm / sumRawNsLm
        : sumRawNsLy1 > 0
          ? val.nsLy1 / sumRawNsLy1
          : sumRawTrgtNs > 0
            ? val.rawTrgtNs / sumRawTrgtNs
            : 1 / childCount;

    const cm = reconcilePeriodNsGp(
      val.nsCm,
      val.gpCm,
      sumRawNsCm,
      sumRawGpCm,
      parentRow.nsCm,
      parentRow.gpCm,
      cmFallbackWeight
    );
    totalRecCm += cm.ns;
    recChildren.set(key, {
      nsLy2: val.nsLy2,
      gpLy2: val.gpLy2,
      nsLy1: val.nsLy1,
      gpLy1: val.gpLy1,
      nsLm: val.nsLm,
      gpLm: val.gpLm,
      nsCm: cm.ns,
      gpCm: cm.gp,
      nsTrgt: 0,
      gpTrgt: 0,
    });
  });

  let totalRecLm = 0;
  let sumBaseTrgtNs = 0;
  let sumBaseTrgtGp = 0;
  accMap.forEach((val, key) => {
    const rec = recChildren.get(key)!;
    const periodFallbackWeight =
      totalRecCm > 0
        ? rec.nsCm / totalRecCm
        : sumRawTrgtNs > 0
          ? val.rawTrgtNs / sumRawTrgtNs
          : 1 / childCount;

    const lm = reconcilePeriodNsGp(
      val.nsLm,
      val.gpLm,
      sumRawNsLm,
      sumRawGpLm,
      parentRow.nsLm,
      parentRow.gpLm,
      periodFallbackWeight
    );
    rec.nsLm = lm.ns;
    rec.gpLm = lm.gp;

    const ly1 = reconcilePeriodNsGp(
      val.nsLy1,
      val.gpLy1,
      sumRawNsLy1,
      sumRawGpLy1,
      parentRow.nsLy1,
      parentRow.gpLy1,
      periodFallbackWeight
    );
    rec.nsLy1 = ly1.ns;
    rec.gpLy1 = ly1.gp;

    const ly2 = reconcilePeriodNsGp(
      val.nsLy2,
      val.gpLy2,
      sumRawNsLy2,
      sumRawGpLy2,
      parentRow.nsLy2,
      parentRow.gpLy2,
      periodFallbackWeight
    );
    rec.nsLy2 = ly2.ns;
    rec.gpLy2 = ly2.gp;

    // If any sibling child has an explicit raw target from posted targets, keep untargeted siblings at 0
    const baseTgtNs = sumRawTrgtNs > 0 ? val.rawTrgtNs : rec.nsCm * 1.15;
    const baseTgtGp = sumRawTrgtNs > 0 ? val.rawTrgtGp : rec.gpCm * 1.15;
    rec.nsTrgt = baseTgtNs;
    rec.gpTrgt = baseTgtGp;
    totalRecLm += rec.nsLm;
    sumBaseTrgtNs += baseTgtNs;
    sumBaseTrgtGp += baseTgtGp;
  });

  if (parentRow.nsTrgt > 0) {
    recChildren.forEach((rec) => {
      const origNsTrgt = rec.nsTrgt;
      const origGpTrgt = rec.gpTrgt;
      if (sumBaseTrgtNs > 0) {
        rec.nsTrgt = rec.nsTrgt * (parentRow.nsTrgt / sumBaseTrgtNs);
      } else {
        const w =
          totalRecCm > 0
            ? rec.nsCm / totalRecCm
            : totalRecLm > 0
              ? rec.nsLm / totalRecLm
              : 1 / childCount;
        rec.nsTrgt = parentRow.nsTrgt * w;
      }

      if (sumRawTrgtNs > 0) {
        // Lock posted GM% per child row so Trgt %GM matches Target Simulation / Target GM%
        rec.gpTrgt = origNsTrgt > 0 && rec.nsTrgt > 0 ? rec.nsTrgt * (origGpTrgt / origNsTrgt) : 0;
      } else if (sumBaseTrgtGp > 0 && parentRow.gpTrgt > 0) {
        rec.gpTrgt = rec.gpTrgt * (parentRow.gpTrgt / sumBaseTrgtGp);
      } else if (rec.nsTrgt > 0) {
        rec.gpTrgt = parentRow.gpTrgt * (rec.nsTrgt / parentRow.nsTrgt);
      } else {
        rec.gpTrgt = 0;
      }
    });
  } else {
    recChildren.forEach((rec) => {
      rec.nsTrgt = 0;
      rec.gpTrgt = 0;
    });
  }

  const childRows: SalesDetailRow[] = [];
  recChildren.forEach((val, key) => {
    const nsTrgt = val.nsTrgt;
    const gpTrgt = val.gpTrgt;
    const gmLy2 = computeWeightedGmPct(val.gpLy2, val.nsLy2);
    const gmLy1 = computeWeightedGmPct(val.gpLy1, val.nsLy1);
    const gmLm = computeWeightedGmPct(val.gpLm, val.nsLm);
    const gmCm = computeWeightedGmPct(val.gpCm, val.nsCm);
    const gmTrgt = computeWeightedGmPct(gpTrgt, nsTrgt);

    const rawChild = accMap.get(key)!;
    childRows.push({
      key: `${parentRow.key}::${nextLevel}::${key}`,
      label: key,
      ...buildQtyMetrics(rawChild, rawChild, nsTrgt),
      contNs: grandTotalNsCm > 0 ? (val.nsCm / grandTotalNsCm) * 100 : 0,
      nsLy2: val.nsLy2,
      nsLy1: val.nsLy1,
      nsLm: val.nsLm,
      nsCm: val.nsCm,
      nsTrgt,
      nsGrtLm: val.nsLm > 0 ? ((val.nsCm - val.nsLm) / val.nsLm) * 100 : null,
      nsGrtLy: val.nsLy1 > 0 ? ((val.nsCm - val.nsLy1) / val.nsLy1) * 100 : null,
      nsAchv: nsTrgt > 0 ? (val.nsCm / nsTrgt) * 100 : 0,
      gpLy2: val.gpLy2,
      gpLy1: val.gpLy1,
      gpLm: val.gpLm,
      gpCm: val.gpCm,
      gpTrgt,
      gpGrtLm: val.gpLm > 0 ? ((val.gpCm - val.gpLm) / Math.abs(val.gpLm)) * 100 : null,
      gpGrtLy: val.gpLy1 > 0 ? ((val.gpCm - val.gpLy1) / Math.abs(val.gpLy1)) * 100 : null,
      gpAchv: gpTrgt > 0 ? (val.gpCm / gpTrgt) * 100 : 0,
      gmLy2,
      gmLy1,
      gmLm,
      gmCm,
      gmTrgt,
      gmGrtLm: Math.abs(val.nsLm) > 1e-6 ? gmCm - gmLm : null,
      gmGrtLy: Math.abs(val.nsLy1) > 1e-6 ? gmCm - gmLy1 : null,
      gmAchv: gmTrgt > 0 ? (gmCm / gmTrgt) * 100 : 0,
    });
  });

  childRows.sort((a, b) => {
    if (sortCol === 'label') {
      return sortDir === 'asc'
        ? a.label.localeCompare(b.label)
        : b.label.localeCompare(a.label);
    }
    return sortDir === 'asc' ? a.contNs - b.contNs : b.contNs - a.contNs;
  });

  return childRows;
}
