import * as XLSX from 'xlsx';
import {
  Branch,
  CalendarComparisonMode,
  DisplayUnit,
  HijriCalendarEntry,
  ResolvedHierarchy,
  Transaction,
  TransactionItem,
} from '../types/retail';
import {
  GroupGmBudgetMap,
  ROLE_CATEGORY_GROUPS,
  TagProductRule,
  getBudgetForRoleGroup,
  normalizeTagCode,
  resolveRoleCategoryGroup,
} from './tagProductRules';
import { exportToCSV } from './formatters';
import { computeWeightedGmPct, resolveLineNsAndGp } from './gmMetrics';
import { addDaysUTCISO, resolveMappedLyDate } from './hijriCalendar';
import { matchesBranchFilter } from './branchFilter';
import { buildTransactionDedupKey, deduplicateTransactions } from './salesDedup';

export type GmTreeLevel =
  | 'store'
  | 'group'
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'item';

export const GM_LEVEL_LABELS: Record<GmTreeLevel, string> = {
  store: 'Toko',
  group: 'Group',
  dept: 'Dept',
  subdept: 'Subdept',
  category: 'Category',
  subcategory: 'Subcategory',
  item: 'Itemname',
};

export const GM_MONTH_OPTIONS: Array<{ code: string; short: string; full: string; qtr: string }> = [
  { code: '01', short: 'Jan', full: 'Januari', qtr: 'Q1' },
  { code: '02', short: 'Feb', full: 'Februari', qtr: 'Q1' },
  { code: '03', short: 'Mar', full: 'Maret', qtr: 'Q1' },
  { code: '04', short: 'Apr', full: 'April', qtr: 'Q2' },
  { code: '05', short: 'Mei', full: 'Mei', qtr: 'Q2' },
  { code: '06', short: 'Jun', full: 'Juni', qtr: 'Q2' },
  { code: '07', short: 'Jul', full: 'Juli', qtr: 'Q3' },
  { code: '08', short: 'Agu', full: 'Agustus', qtr: 'Q3' },
  { code: '09', short: 'Sep', full: 'September', qtr: 'Q3' },
  { code: '10', short: 'Okt', full: 'Oktober', qtr: 'Q4' },
  { code: '11', short: 'Nov', full: 'November', qtr: 'Q4' },
  { code: '12', short: 'Des', full: 'Desember', qtr: 'Q4' },
];

export const MONTH_SHORT_MAP: Record<string, string> = Object.fromEntries(
  GM_MONTH_OPTIONS.map((m) => [m.code, m.short])
);

export type GmStatusFilter = 'ALL' | 'OK' | 'UNDER TARGET';
export type GmKeterangan = 'OK' | 'UNDER TARGET' | '-';
export type GmDisplayMetric = 'qty' | 'ns' | 'gp' | 'gm';
export type GmDetailLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

export interface GmDetailMonthColumn {
  code: string; // '01'..'12'
  short: string; // 'Jan'..'Des'
  full: string; // 'Januari'..'Desember'
  lyLabel: string; // e.g. 'Jan 25'
  tyLabel: string; // e.g. 'Jan 26'
}

export interface GmDetailItemRecord {
  id: string;
  itemCode: string;
  itemName: string;
  sku: string;
  tag: string;
  groupName: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  total: DualPeriodMetric;
  byMonth?: Record<string, DualPeriodMetric>;
  budgetPct: number;
}

export interface GmDetailItemFilterOption {
  value: string;
  label: string;
  subLabel?: string;
  searchText?: string;
}

export interface GmDetailFilters {
  group: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  itemSearch: string;
  groups?: string[];
  depts?: string[];
  subdepts?: string[];
  categories?: string[];
  subcategories?: string[];
  items?: string[];
}

export interface GmDetailAggregatedRow {
  key: string;
  label: string;
  itemCode?: string;
  tag?: string;
  groupName: string;
  dept?: string;
  subdept?: string;
  category?: string;
  subcategory?: string;
  total: DualPeriodMetric;
  byMonth?: Record<string, DualPeriodMetric>;
  budgetPct: number;
  keterangan: GmKeterangan;
  itemCount: number;
}

export interface GmDetailTableResult {
  rows: GmDetailAggregatedRow[];
  grandTotal: GmDetailAggregatedRow;
  filterOptions: ReportGmFilterOptions;
}

export interface PeriodMetric {
  qty: number;
  ns: number;
  gp: number;
  gmPct: number;
}

export interface DualPeriodMetric {
  ty: PeriodMetric;
  ly: PeriodMetric;
}

export interface ReportGmFilters {
  dateStart: string; // 'YYYY-MM-DD'
  dateEnd: string; // 'YYYY-MM-DD'
  branchId: string; // 'all' or branchId
  group: string; // 'ALL' or group name
  dept: string; // 'ALL' or dept name
  subdept: string; // 'ALL' or subdept name
  category: string; // 'ALL' or category name
  subcategory: string; // 'ALL' or subcategory name
  itemSearch: string;
  statusFilter: GmStatusFilter;
}

export interface GmTreeNode {
  id: string;
  level: GmTreeLevel;
  depth: number; // 0..6
  label: string;
  subLabel?: string; // e.g., itemCode / branchCode
  groupName: string;
  tag?: string;
  total: DualPeriodMetric;
  byPeriod: Record<string, DualPeriodMetric>; // keys: 'Y', 'Q1'..'Q4', 'M01'..'M12', 'DMM-DD'
  budgetPct: number;
  keterangan: GmKeterangan;
  itemCount: number;
  children: GmTreeNode[];
}

export interface GmGroupConclusionItem {
  groupName: string;
  tyQty: number;
  tyNs: number;
  tyGp: number;
  tyGmPct: number;
  lyNs: number;
  lyGmPct: number;
  contribPct: number;
  budgetPct: number;
  gapPp: number;
  keterangan: GmKeterangan;
  itemCount: number;
}

export interface PeriodCalendarStructure {
  quarters: Array<{
    key: string; // 'Q1'..'Q4'
    label: string;
    months: Array<{
      key: string; // 'M01'..'M12'
      monthCode: string; // '01'..'12'
      label: string; // 'Okt', 'Nov', ...
      dates: Array<{
        key: string; // 'D10-01'
        mmdd: string; // '10-01'
        dayLabel: string; // '01 Okt'
      }>;
    }>;
  }>;
}

export interface ReportGmFilterOptions {
  groups: string[];
  depts: string[];
  subdepts: string[];
  categories: string[];
  subcategories: string[];
  items?: GmDetailItemFilterOption[];
}

export interface ReportGmModel {
  tyYear: number;
  lyYear: number;
  tyStartISO: string;
  tyEndISO: string;
  lmStartISO: string;
  lmEndISO: string;
  lyStartISO: string;
  lyEndISO: string;
  lmTotal: PeriodMetric;
  selectedPeriodTotal: DualPeriodMetric;
  selectedPeriodItemCount: number;
  selectedPeriodBudgetPct: number;
  nodes: GmTreeNode[];
  grandTotal: GmTreeNode;
  storeNodes: GmTreeNode[];
  storeGrandTotal: GmTreeNode;
  groupConclusions: GmGroupConclusionItem[];
  detailItems: GmDetailItemRecord[];
  calendar: PeriodCalendarStructure;
  filterOptions: ReportGmFilterOptions;
  matchedTxLines: number;
}

function emptyMetric(): PeriodMetric {
  return { qty: 0, ns: 0, gp: 0, gmPct: 0 };
}

function emptyDual(): DualPeriodMetric {
  return { ty: emptyMetric(), ly: emptyMetric() };
}

function computeGmPct(gp: number, ns: number): number {
  return computeWeightedGmPct(gp, ns);
}

export function computeContribPct(partNs: number, totalNs: number): number {
  if (!Number.isFinite(totalNs) || Math.abs(totalNs) < 1e-6) return 0;
  if (!Number.isFinite(partNs)) return 0;
  return (partNs / totalNs) * 100;
}

export function computeMetricContribPct(
  part: PeriodMetric,
  total: PeriodMetric,
  metric: GmDisplayMetric
): number {
  if (metric === 'qty') return computeContribPct(part.qty, total.qty);
  if (metric === 'gp') return computeContribPct(part.gp, total.gp);
  return computeContribPct(part.ns, total.ns);
}

function finalizeDual(d: DualPeriodMetric): DualPeriodMetric {
  return {
    ty: {
      ...d.ty,
      gmPct: computeGmPct(d.ty.gp, d.ty.ns),
    },
    ly: {
      ...d.ly,
      gmPct: computeGmPct(d.ly.gp, d.ly.ns),
    },
  };
}

function getQuarterKey(monthCode: string): string {
  const m = Number(monthCode);
  if (m >= 1 && m <= 3) return 'Q1';
  if (m >= 4 && m <= 6) return 'Q2';
  if (m >= 7 && m <= 9) return 'Q3';
  return 'Q4';
}

function evaluateKeterangan(ty: PeriodMetric, budgetPct: number): GmKeterangan {
  if (Math.abs(ty.ns) < 1e-6 && Math.abs(ty.qty) < 1e-6) return '-';
  return ty.gmPct + 1e-6 >= budgetPct ? 'OK' : 'UNDER TARGET';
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

function shiftYearISO(baseISO: string, deltaYears: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const targetYear = y + deltaYears;
  const lastDay = new Date(Date.UTC(targetYear, m, 0)).getUTCDate();
  const clampedDay = Math.min(d, lastDay);
  return `${targetYear}-${String(m).padStart(2, '0')}-${String(clampedDay).padStart(2, '0')}`;
}

interface MutableNode {
  id: string;
  level: GmTreeLevel;
  depth: number;
  label: string;
  subLabel?: string;
  groupName: string;
  tag?: string;
  total: DualPeriodMetric;
  byPeriod: Map<string, DualPeriodMetric>;
  childrenMap: Map<string, MutableNode>;
  itemCodes: Set<string>;
}

function createMutableNode(
  id: string,
  level: GmTreeLevel,
  depth: number,
  label: string,
  groupName: string,
  subLabel?: string,
  tag?: string
): MutableNode {
  return {
    id,
    level,
    depth,
    label,
    subLabel,
    groupName,
    tag,
    total: emptyDual(),
    byPeriod: new Map(),
    childrenMap: new Map(),
    itemCodes: new Set(),
  };
}

function addToMutableNode(
  node: MutableNode,
  side: 'ty' | 'ly',
  periodKeys: string[],
  qty: number,
  ns: number,
  gp: number,
  itemIdentity: string
): void {
  const t = node.total[side];
  t.qty += qty;
  t.ns += ns;
  t.gp += gp;
  node.itemCodes.add(itemIdentity);

  for (let i = 0; i < periodKeys.length; i++) {
    const pk = periodKeys[i];
    let slot = node.byPeriod.get(pk);
    if (!slot) {
      slot = emptyDual();
      node.byPeriod.set(pk, slot);
    }
    const bucket = slot[side];
    bucket.qty += qty;
    bucket.ns += ns;
    bucket.gp += gp;
  }
}

const GROUP_ORDER: Record<string, number> = {
  'IMAGE BUILDER': 1,
  'CASH PROFIT': 2,
  DESTINATION: 3,
  COMPLEMENTARY: 4,
  LAINNYA: 5,
};

function sortTreeNodes(nodes: GmTreeNode[], level: GmTreeLevel): GmTreeNode[] {
  return nodes.sort((a, b) => {
    if (level === 'group') {
      const oa = GROUP_ORDER[a.label] ?? 99;
      const ob = GROUP_ORDER[b.label] ?? 99;
      if (oa !== ob) return oa - ob;
    }
    const nsDiff = b.total.ty.ns - a.total.ty.ns;
    if (Math.abs(nsDiff) > 0.01) return nsDiff;
    const lyDiff = b.total.ly.ns - a.total.ly.ns;
    if (Math.abs(lyDiff) > 0.01) return lyDiff;
    return a.label.localeCompare(b.label, 'id');
  });
}

function freezeMutableNode(
  mNode: MutableNode,
  budgets: GroupGmBudgetMap
): GmTreeNode {
  const total = finalizeDual(mNode.total);
  const byPeriod: Record<string, DualPeriodMetric> = {};
  mNode.byPeriod.forEach((v, k) => {
    byPeriod[k] = finalizeDual(v);
  });

  const children: GmTreeNode[] = [];
  mNode.childrenMap.forEach((child) => {
    children.push(freezeMutableNode(child, budgets));
  });

  const nextLevel: GmTreeLevel =
    mNode.level === 'store'
      ? 'group'
      : mNode.level === 'group'
        ? 'dept'
        : mNode.level === 'dept'
          ? 'subdept'
          : mNode.level === 'subdept'
            ? 'category'
            : mNode.level === 'category'
              ? 'subcategory'
              : 'item';

  sortTreeNodes(children, nextLevel);

  // For 'store' root node, compute weighted Budget GM% from its child Role Groups
  let budgetPct: number;
  if (mNode.level === 'store') {
    let wNum = 0;
    let wDen = 0;
    let fSum = 0;
    let fCnt = 0;
    for (const c of children) {
      if (c.total.ty.ns > 0) {
        wNum += c.total.ty.ns * c.budgetPct;
        wDen += c.total.ty.ns;
      }
      fSum += c.budgetPct;
      fCnt++;
    }
    budgetPct = wDen > 0 ? wNum / wDen : fCnt > 0 ? fSum / fCnt : budgets.LAINNYA;
  } else {
    budgetPct = getBudgetForRoleGroup(mNode.groupName, budgets);
  }

  const keterangan = evaluateKeterangan(total.ty, budgetPct);

  return {
    id: mNode.id,
    level: mNode.level,
    depth: mNode.depth,
    label: mNode.label,
    subLabel: mNode.subLabel,
    groupName: mNode.groupName,
    tag: mNode.tag,
    total,
    byPeriod,
    budgetPct,
    keterangan,
    itemCount: mNode.itemCodes.size,
    children,
  };
}

function filterTreeByStatus(
  nodes: GmTreeNode[],
  statusFilter: GmStatusFilter
): GmTreeNode[] {
  if (statusFilter === 'ALL') return nodes;
  const out: GmTreeNode[] = [];
  for (const node of nodes) {
    const filteredChildren = filterTreeByStatus(node.children, statusFilter);
    const selfMatches = node.keterangan === statusFilter;
    if (selfMatches || filteredChildren.length > 0) {
      out.push({
        ...node,
        children: filteredChildren.length > 0 ? filteredChildren : node.children,
      });
    }
  }
  return out;
}

function buildGrandTotalNode(
  id: string,
  rootNodes: GmTreeNode[],
  fallbackBudget: number
): GmTreeNode {
  const gtTotal = emptyDual();
  const gtPeriodMap = new Map<string, DualPeriodMetric>();
  let weightedBudgetNum = 0;
  let weightedBudgetDen = 0;
  let fallbackBudgetSum = 0;
  let fallbackBudgetCount = 0;
  let totalItemCount = 0;

  for (const node of rootNodes) {
    gtTotal.ty.qty += node.total.ty.qty;
    gtTotal.ty.ns += node.total.ty.ns;
    gtTotal.ty.gp += node.total.ty.gp;
    gtTotal.ly.qty += node.total.ly.qty;
    gtTotal.ly.ns += node.total.ly.ns;
    gtTotal.ly.gp += node.total.ly.gp;
    totalItemCount += node.itemCount;

    if (node.total.ty.ns > 0) {
      weightedBudgetNum += node.total.ty.ns * node.budgetPct;
      weightedBudgetDen += node.total.ty.ns;
    }
    fallbackBudgetSum += node.budgetPct;
    fallbackBudgetCount++;

    Object.entries(node.byPeriod).forEach(([pk, dual]) => {
      let slot = gtPeriodMap.get(pk);
      if (!slot) {
        slot = emptyDual();
        gtPeriodMap.set(pk, slot);
      }
      slot.ty.qty += dual.ty.qty;
      slot.ty.ns += dual.ty.ns;
      slot.ty.gp += dual.ty.gp;
      slot.ly.qty += dual.ly.qty;
      slot.ly.ns += dual.ly.ns;
      slot.ly.gp += dual.ly.gp;
    });
  }

  const finalGtTotal = finalizeDual(gtTotal);
  const finalGtPeriods: Record<string, DualPeriodMetric> = {};
  gtPeriodMap.forEach((v, k) => {
    finalGtPeriods[k] = finalizeDual(v);
  });

  const combinedBudgetPct =
    weightedBudgetDen > 0
      ? weightedBudgetNum / weightedBudgetDen
      : fallbackBudgetCount > 0
        ? fallbackBudgetSum / fallbackBudgetCount
        : fallbackBudget;

  return {
    id,
    level: 'group',
    depth: 0,
    label: 'Grand Total',
    groupName: 'ALL',
    total: finalGtTotal,
    byPeriod: finalGtPeriods,
    budgetPct: combinedBudgetPct,
    keterangan: evaluateKeterangan(finalGtTotal.ty, combinedBudgetPct),
    itemCount: totalItemCount,
    children: [],
  };
}

export interface ReportGmModelBuilderParams {
  branches: Branch[];
  resolveItemHierarchy: (
    itemCode: string,
    productName?: string,
    fallbackSellPrice?: number,
    txItemHint?: Partial<TransactionItem>,
    dateISO?: string
  ) => ResolvedHierarchy;
  tagRules: TagProductRule[];
  groupBudgets: GroupGmBudgetMap;
  filters: ReportGmFilters;
  calendarComparisonMode?: CalendarComparisonMode;
  hijriCalendarMap?: Map<string, HijriCalendarEntry>;
  skipDetailItems?: boolean;
}

export function createReportGmModelBuilder(params: ReportGmModelBuilderParams): {
  feedTransactions: (batch: Transaction[]) => void;
  finalize: () => ReportGmModel;
} {
  const {
    branches,
    resolveItemHierarchy,
    tagRules,
    groupBudgets,
    filters,
    calendarComparisonMode = 'masehi',
    hijriCalendarMap,
    skipDetailItems = false,
  } = params;

  const tyStartISO = filters.dateStart;
  const tyEndISO = filters.dateEnd;
  const tyYear = Number(tyEndISO.slice(0, 4)) || 2026;
  const lyYear = tyYear - 1;
  const tyYearStr = String(tyYear);
  const lyYearStr = String(lyYear);
  const isTyLeapYear = (tyYear % 4 === 0 && tyYear % 100 !== 0) || tyYear % 400 === 0;

  // Matrix date inclusion rule:
  // - Non-selected months in tyYear always display FULL data from Master Sales (never blanked out).
  // - The selected period only constrains dates within the active period's month.
  const activeStartYM = tyStartISO.slice(0, 7);
  const activeEndYM = tyEndISO.slice(0, 7);
  const isDateInMatrixTy = (isoDate: string): boolean => {
    if (isoDate.slice(0, 4) !== tyYearStr) return false;
    const ym = isoDate.slice(0, 7);
    if (activeStartYM === activeEndYM) {
      if (ym === activeEndYM) {
        return isoDate >= tyStartISO && isoDate <= tyEndISO;
      }
      return true;
    }
    // Multi-month preset (e.g. 30 Hari spanning Okt–Nov): keep earlier/other months full, apply end cutoff on active end month
    if (ym === activeEndYM) {
      return isoDate <= tyEndISO;
    }
    return true;
  };

  // Last Month (LM) comparison window: exact active date window shifted -1 calendar month
  const lmStartISO = shiftMonthISO(tyStartISO, -1);
  const lmEndISO = shiftMonthISO(tyEndISO, -1);

  // Last Year (LY) comparison window (Masehi or Hijriyah aligned day-by-day to TY mm-dd)
  const isHijri = calendarComparisonMode === 'hijriyah' && Boolean(hijriCalendarMap);
  const lyMasehiStartISO = shiftYearISO(tyStartISO, -1);
  const lyMasehiEndISO = shiftYearISO(tyEndISO, -1);

  const selectedLyDateToAlignedMmDd = new Map<string, string>();
  const matrixLyDateToAlignedMmDd = new Map<string, string>();
  let lyStartISO = lyMasehiStartISO;
  let lyEndISO = lyMasehiEndISO;

  if (isHijri && hijriCalendarMap) {
    // 1. Selected-period Hijriyah mapping (for KPI cards, LY header dates, and Detail Table)
    let cur = tyStartISO;
    let guard = 0;
    const mappedLyDates: string[] = [];
    while (cur <= tyEndISO && guard < 400) {
      const mappedLy = resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah');
      if (mappedLy) {
        selectedLyDateToAlignedMmDd.set(mappedLy, cur.slice(5, 10));
        mappedLyDates.push(mappedLy);
      }
      cur = addDaysUTCISO(cur, 1);
      guard++;
    }
    if (mappedLyDates.length > 0) {
      mappedLyDates.sort();
      lyStartISO = mappedLyDates[0];
      lyEndISO = mappedLyDates[mappedLyDates.length - 1];
    }

    // 2. Full-year Matrix Hijriyah mapping (so all non-selected months also show full LY data)
    let yearCur = `${tyYearStr}-01-01`;
    const yearEnd = `${tyYearStr}-12-31`;
    let yearGuard = 0;
    while (yearCur <= yearEnd && yearGuard < 370) {
      if (isDateInMatrixTy(yearCur)) {
        const mappedLy = resolveMappedLyDate(yearCur, hijriCalendarMap, 'hijriyah');
        if (mappedLy) {
          matrixLyDateToAlignedMmDd.set(mappedLy, yearCur.slice(5, 10));
        }
      }
      yearCur = addDaysUTCISO(yearCur, 1);
      yearGuard++;
    }
  }

  const branchMap = new Map<string, Branch>();
  branches.forEach((b) => branchMap.set(b.id, b));
  const accessibleBranchIdSet = new Set(branches.map((b) => b.id));

  const groupsSet = new Set<string>([...ROLE_CATEGORY_GROUPS, 'LAINNYA']);
  const deptsSet = new Set<string>();
  const subdeptsSet = new Set<string>();
  const categoriesSet = new Set<string>();
  const subcategoriesSet = new Set<string>();

  const itemQuery = filters.itemSearch.trim().toLowerCase();

  const rootGroups = new Map<string, MutableNode>();
  const rootStores = new Map<string, MutableNode>();
  const detailItemsMap = new Map<
    string,
    {
      id: string;
      itemCode: string;
      itemName: string;
      sku: string;
      tag: string;
      groupName: string;
      dept: string;
      subdept: string;
      category: string;
      subcategory: string;
      total: DualPeriodMetric;
    }
  >();
  const activeDatesByMonth = new Map<string, Set<string>>();
  const lmAcc = emptyMetric();
  const selectedPeriodAcc = emptyDual();
  const selectedPeriodGroupNs = new Map<string, number>();
  const selectedPeriodItemCodes = new Set<string>();
  let matchedTxLines = 0;

  const seenTxKeys = new Set<string>();

  const feedTransactions = (batch: Transaction[]) => {
    const dedupedTxList = deduplicateTransactions(batch);
    for (let i = 0; i < dedupedTxList.length; i++) {
      const tx = dedupedTxList[i];
      if (tx.status === 'Retur') continue;
      if (!tx.dateISO || tx.dateISO.length < 10) continue;
      const dedupKey = buildTransactionDedupKey(tx) || tx.id;
      if (dedupKey) {
        if (seenTxKeys.has(dedupKey)) continue;
        seenTxKeys.add(dedupKey);
      }
      if (accessibleBranchIdSet.size > 0 && !accessibleBranchIdSet.has(tx.branchId)) continue;
      if (!matchesBranchFilter(tx.branchId, filters.branchId)) continue;

    const d = tx.dateISO;
    const inSelectedTy = d >= tyStartISO && d <= tyEndISO;
    const inLm = d >= lmStartISO && d <= lmEndISO;
    let inSelectedLy = false;
    if (isHijri) {
      inSelectedLy = selectedLyDateToAlignedMmDd.has(d);
    } else if (d >= lyMasehiStartISO && d <= lyMasehiEndISO) {
      inSelectedLy = true;
    }

    const inMatrixTy = isDateInMatrixTy(d);
    let inMatrixLy = false;
    let matrixLyAlignedMmDd = '';
    if (isHijri) {
      const mapped = matrixLyDateToAlignedMmDd.get(d);
      if (mapped) {
        inMatrixLy = true;
        matrixLyAlignedMmDd = mapped;
      }
    } else if (d.slice(0, 4) === lyYearStr) {
      const rawMmDd = d.slice(5, 10);
      const safeMmDd = rawMmDd === '02-29' && !isTyLeapYear ? '02-28' : rawMmDd;
      if (isDateInMatrixTy(`${tyYearStr}-${safeMmDd}`)) {
        inMatrixLy = true;
        matrixLyAlignedMmDd = safeMmDd;
      }
    }

    if (!inSelectedTy && !inSelectedLy && !inLm && !inMatrixTy && !inMatrixLy) continue;

    const branchObj = branchMap.get(tx.branchId);
    const storeName = branchObj?.name || tx.branchId || 'Toko Lainnya';
    const storeCode = branchObj?.code;

    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, d);

      // Always resolve Role of Category directly from Master Tag Product per item
      const itemTag = normalizeTagCode(h.tag || it.tag || '', tagRules);
      const resolvedGroup =
        resolveRoleCategoryGroup(itemTag, tagRules) ||
        resolveRoleCategoryGroup(h.roleGroup || it.roleGroup || '', tagRules) ||
        'LAINNYA';
      const groupName = resolvedGroup || 'LAINNYA';
      const dept = (h.dept || 'LAINNYA').trim() || 'LAINNYA';
      const subdept = (h.subdept || 'LAINNYA').trim() || 'LAINNYA';
      const category = (h.category || 'LAINNYA').trim() || 'LAINNYA';
      const subcategory = (h.subcategory || 'LAINNYA').trim() || 'LAINNYA';
      const itemName = (it.productName || h.name || it.itemCode || 'UNKNOWN ITEM').trim();
      const itemCode = (it.itemCode || h.itemCode || itemName).trim();

      if (inMatrixTy || inMatrixLy || inSelectedTy || inSelectedLy) {
        groupsSet.add(groupName);
        if (filters.group === 'ALL' || filters.group === groupName) {
          deptsSet.add(dept);
        }
        if (
          (filters.group === 'ALL' || filters.group === groupName) &&
          (filters.dept === 'ALL' || filters.dept === dept)
        ) {
          subdeptsSet.add(subdept);
        }
        if (
          (filters.group === 'ALL' || filters.group === groupName) &&
          (filters.dept === 'ALL' || filters.dept === dept) &&
          (filters.subdept === 'ALL' || filters.subdept === subdept)
        ) {
          categoriesSet.add(category);
        }
        if (
          (filters.group === 'ALL' || filters.group === groupName) &&
          (filters.dept === 'ALL' || filters.dept === dept) &&
          (filters.subdept === 'ALL' || filters.subdept === subdept) &&
          (filters.category === 'ALL' || filters.category === category)
        ) {
          subcategoriesSet.add(subcategory);
        }
      }

      // Canonical NS DPP & Gross Profit calculation (explicit DPP & GP for 2024/2025 history, daily Avg Cost for 2026+)
      const { ns, gp, qty } = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), d);

      // Collect complete Detail Item records for Table 3 (scoped to active branch & selected period window)
      if (!skipDetailItems && (inSelectedTy || inSelectedLy)) {
        const detailKey = `${groupName}|${dept}|${subdept}|${category}|${subcategory}|${itemCode}|${itemName}`;
        let det = detailItemsMap.get(detailKey);
        if (!det) {
          det = {
            id: detailKey,
            itemCode: itemCode && itemCode !== '#N/A' ? itemCode : '',
            itemName,
            sku: (h.sku || '').trim(),
            tag: itemTag,
            groupName,
            dept,
            subdept,
            category,
            subcategory,
            total: emptyDual(),
          };
          detailItemsMap.set(detailKey, det);
        }
        if (inSelectedTy) {
          det.total.ty.qty += qty;
          det.total.ty.ns += ns;
          det.total.ty.gp += gp;
        }
        if (inSelectedLy) {
          det.total.ly.qty += qty;
          det.total.ly.ns += ns;
          det.total.ly.gp += gp;
        }
      }

      if (filters.group !== 'ALL' && groupName !== filters.group) continue;
      if (filters.dept !== 'ALL' && dept !== filters.dept) continue;
      if (filters.subdept !== 'ALL' && subdept !== filters.subdept) continue;
      if (filters.category !== 'ALL' && category !== filters.category) continue;
      if (filters.subcategory !== 'ALL' && subcategory !== filters.subcategory) continue;
      if (
        itemQuery &&
        !itemName.toLowerCase().includes(itemQuery) &&
        !itemCode.toLowerCase().includes(itemQuery) &&
        !(h.sku || '').toLowerCase().includes(itemQuery)
      ) {
        continue;
      }

      const itemIdentity = `${itemCode}|${itemName}`;

      if (inLm) {
        lmAcc.qty += qty;
        lmAcc.ns += ns;
        lmAcc.gp += gp;
      }

      if (inSelectedTy) {
        selectedPeriodAcc.ty.qty += qty;
        selectedPeriodAcc.ty.ns += ns;
        selectedPeriodAcc.ty.gp += gp;
        selectedPeriodGroupNs.set(groupName, (selectedPeriodGroupNs.get(groupName) ?? 0) + ns);
        selectedPeriodItemCodes.add(itemIdentity);
      }
      if (inSelectedLy) {
        selectedPeriodAcc.ly.qty += qty;
        selectedPeriodAcc.ly.ns += ns;
        selectedPeriodAcc.ly.gp += gp;
      }

      if (!inMatrixTy && !inMatrixLy) continue;

      const sidesToApply: Array<{ side: 'ty' | 'ly'; mmdd: string }> = [];
      if (inMatrixTy) sidesToApply.push({ side: 'ty', mmdd: d.slice(5, 10) });
      if (inMatrixLy) sidesToApply.push({ side: 'ly', mmdd: matrixLyAlignedMmDd });

      for (let sIdx = 0; sIdx < sidesToApply.length; sIdx++) {
        const { side, mmdd } = sidesToApply[sIdx];
        const monthCode = mmdd.slice(0, 2);
        const qtrKey = getQuarterKey(monthCode);
        const monthKey = `M${monthCode}`;
        const dateKey = `D${mmdd}`;
        const periodKeys = ['Y', qtrKey, monthKey, dateKey];

        matchedTxLines++;

        let monthDateSet = activeDatesByMonth.get(monthCode);
        if (!monthDateSet) {
          monthDateSet = new Set<string>();
          activeDatesByMonth.set(monthCode, monthDateSet);
        }
        monthDateSet.add(mmdd);

        /* ---- Tree 1: Group -> Dept -> Subdept -> Category -> Subcategory -> Item ---- */
        const gId = `g:${groupName}`;
        let gNode = rootGroups.get(gId);
        if (!gNode) {
          gNode = createMutableNode(gId, 'group', 0, groupName, groupName);
          rootGroups.set(gId, gNode);
        }
        addToMutableNode(gNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const dId = `${gId}>d:${dept}`;
        let dNode = gNode.childrenMap.get(dId);
        if (!dNode) {
          dNode = createMutableNode(dId, 'dept', 1, dept, groupName);
          gNode.childrenMap.set(dId, dNode);
        }
        addToMutableNode(dNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sdId = `${dId}>sd:${subdept}`;
        let sdNode = dNode.childrenMap.get(sdId);
        if (!sdNode) {
          sdNode = createMutableNode(sdId, 'subdept', 2, subdept, groupName);
          dNode.childrenMap.set(sdId, sdNode);
        }
        addToMutableNode(sdNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const cId = `${sdId}>c:${category}`;
        let cNode = sdNode.childrenMap.get(cId);
        if (!cNode) {
          cNode = createMutableNode(cId, 'category', 3, category, groupName);
          sdNode.childrenMap.set(cId, cNode);
        }
        addToMutableNode(cNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const scId = `${cId}>sc:${subcategory}`;
        let scNode = cNode.childrenMap.get(scId);
        if (!scNode) {
          scNode = createMutableNode(scId, 'subcategory', 4, subcategory, groupName);
          cNode.childrenMap.set(scId, scNode);
        }
        addToMutableNode(scNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const iId = `${scId}>i:${itemIdentity}`;
        let iNode = scNode.childrenMap.get(iId);
        if (!iNode) {
          iNode = createMutableNode(
            iId,
            'item',
            5,
            itemName,
            groupName,
            itemCode && itemCode !== '#N/A' ? itemCode : undefined,
            itemTag || undefined
          );
          scNode.childrenMap.set(iId, iNode);
        }
        addToMutableNode(iNode, side, periodKeys, qty, ns, gp, itemIdentity);

        /* ---- Tree 2: Store -> Group -> Dept -> Subdept -> Category -> Subcategory -> Item ---- */
        const sId = `s:${tx.branchId}`;
        let sNode = rootStores.get(sId);
        if (!sNode) {
          sNode = createMutableNode(sId, 'store', 0, storeName, 'ALL', storeCode);
          rootStores.set(sId, sNode);
        }
        addToMutableNode(sNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sgId = `${sId}>g:${groupName}`;
        let sgNode = sNode.childrenMap.get(sgId);
        if (!sgNode) {
          sgNode = createMutableNode(sgId, 'group', 1, groupName, groupName);
          sNode.childrenMap.set(sgId, sgNode);
        }
        addToMutableNode(sgNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sDepId = `${sgId}>d:${dept}`;
        let sDepNode = sgNode.childrenMap.get(sDepId);
        if (!sDepNode) {
          sDepNode = createMutableNode(sDepId, 'dept', 2, dept, groupName);
          sgNode.childrenMap.set(sDepId, sDepNode);
        }
        addToMutableNode(sDepNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sSdId = `${sDepId}>sd:${subdept}`;
        let sSdNode = sDepNode.childrenMap.get(sSdId);
        if (!sSdNode) {
          sSdNode = createMutableNode(sSdId, 'subdept', 3, subdept, groupName);
          sDepNode.childrenMap.set(sSdId, sSdNode);
        }
        addToMutableNode(sSdNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sCatId = `${sSdId}>c:${category}`;
        let sCatNode = sSdNode.childrenMap.get(sCatId);
        if (!sCatNode) {
          sCatNode = createMutableNode(sCatId, 'category', 4, category, groupName);
          sSdNode.childrenMap.set(sCatId, sCatNode);
        }
        addToMutableNode(sCatNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sSubId = `${sCatId}>sc:${subcategory}`;
        let sSubNode = sCatNode.childrenMap.get(sSubId);
        if (!sSubNode) {
          sSubNode = createMutableNode(sSubId, 'subcategory', 5, subcategory, groupName);
          sCatNode.childrenMap.set(sSubId, sSubNode);
        }
        addToMutableNode(sSubNode, side, periodKeys, qty, ns, gp, itemIdentity);

        const sItId = `${sSubId}>i:${itemIdentity}`;
        let sItNode = sSubNode.childrenMap.get(sItId);
        if (!sItNode) {
          sItNode = createMutableNode(
            sItId,
            'item',
            6,
            itemName,
            groupName,
            itemCode && itemCode !== '#N/A' ? itemCode : undefined,
            itemTag || undefined
          );
          sSubNode.childrenMap.set(sItId, sItNode);
        }
        addToMutableNode(sItNode, side, periodKeys, qty, ns, gp, itemIdentity);
      }
    }
  }
  };

  const finalize = (): ReportGmModel => {
  // Finalize LM metric
  const lmTotal: PeriodMetric = {
    qty: lmAcc.qty,
    ns: lmAcc.ns,
    gp: lmAcc.gp,
    gmPct: computeGmPct(lmAcc.gp, lmAcc.ns),
  };

  // Freeze Group tree
  const allGroupNodes: GmTreeNode[] = [];
  rootGroups.forEach((mNode) => {
    allGroupNodes.push(freezeMutableNode(mNode, groupBudgets));
  });
  sortTreeNodes(allGroupNodes, 'group');
  const visibleNodes = filterTreeByStatus(allGroupNodes, filters.statusFilter);
  const grandTotal = buildGrandTotalNode('grand-total', visibleNodes, groupBudgets.LAINNYA);

  // Freeze Store tree
  const allStoreNodes: GmTreeNode[] = [];
  rootStores.forEach((mNode) => {
    allStoreNodes.push(freezeMutableNode(mNode, groupBudgets));
  });
  sortTreeNodes(allStoreNodes, 'store');
  const visibleStoreNodes = filterTreeByStatus(allStoreNodes, filters.statusFilter);
  const storeGrandTotal = buildGrandTotalNode(
    'store-grand-total',
    visibleStoreNodes,
    groupBudgets.LAINNYA
  );

  // Build Group Conclusion summary (always from all top-level groups in current filter scope)
  const totalGroupTyNs = allGroupNodes.reduce((s, g) => s + g.total.ty.ns, 0);
  const groupConclusions: GmGroupConclusionItem[] = allGroupNodes.map((g) => ({
    groupName: g.label,
    tyQty: g.total.ty.qty,
    tyNs: g.total.ty.ns,
    tyGp: g.total.ty.gp,
    tyGmPct: g.total.ty.gmPct,
    lyNs: g.total.ly.ns,
    lyGmPct: g.total.ly.gmPct,
    contribPct: computeContribPct(g.total.ty.ns, totalGroupTyNs),
    budgetPct: g.budgetPct,
    gapPp: g.total.ty.gmPct - g.budgetPct,
    keterangan: g.keterangan,
    itemCount: g.itemCount,
  }));

  // Build COMPLETE Period Calendar Structure (all 4 Quarters Q1-Q4, all 12 Months Jan-Des, and all calendar days per month even when empty)
  const quartersDef: Array<{ key: string; label: string; monthCodes: string[] }> = [
    { key: 'Q1', label: 'Q1 (Jan–Mar)', monthCodes: ['01', '02', '03'] },
    { key: 'Q2', label: 'Q2 (Apr–Jun)', monthCodes: ['04', '05', '06'] },
    { key: 'Q3', label: 'Q3 (Jul–Sep)', monthCodes: ['07', '08', '09'] },
    { key: 'Q4', label: 'Q4 (Okt–Des)', monthCodes: ['10', '11', '12'] },
  ];

  const calendar: PeriodCalendarStructure = {
    quarters: quartersDef.map((q) => {
      const months = q.monthCodes.map((mc) => {
        const monthNum = Number(mc);
        const daysInMonth = new Date(Date.UTC(tyYear, monthNum, 0)).getUTCDate();
        const dateSet = new Set<string>(activeDatesByMonth.get(mc) ?? []);
        for (let day = 1; day <= daysInMonth; day++) {
          dateSet.add(`${mc}-${String(day).padStart(2, '0')}`);
        }
        const dates = Array.from(dateSet)
          .sort()
          .map((mmdd) => ({
            key: `D${mmdd}`,
            mmdd,
            dayLabel: `${mmdd.slice(3, 5)} ${MONTH_SHORT_MAP[mc] ?? mc}`,
          }));
        return {
          key: `M${mc}`,
          monthCode: mc,
          label: MONTH_SHORT_MAP[mc] ?? mc,
          dates,
        };
      });
      return {
        key: q.key,
        label: q.label,
        months,
      };
    }),
  };

  const sortAlpha = (set: Set<string>) => Array.from(set).sort((a, b) => a.localeCompare(b, 'id'));
  const groupsOrdered = Array.from(groupsSet).sort((a, b) => {
    const oa = GROUP_ORDER[a] ?? 99;
    const ob = GROUP_ORDER[b] ?? 99;
    if (oa !== ob) return oa - ob;
    return a.localeCompare(b, 'id');
  });

  const detailItems: GmDetailItemRecord[] = [];
  detailItemsMap.forEach((rec) => {
    detailItems.push({
      ...rec,
      total: finalizeDual(rec.total),
      budgetPct: getBudgetForRoleGroup(rec.groupName, groupBudgets),
    });
  });

  // Finalize selected-period summary for apple-to-apple KPI cards (TY vs LM vs LY)
  const selectedPeriodTotal = finalizeDual(selectedPeriodAcc);
  let selBudgetNum = 0;
  let selBudgetDen = 0;
  selectedPeriodGroupNs.forEach((gNs, gName) => {
    if (gNs > 0) {
      selBudgetNum += gNs * getBudgetForRoleGroup(gName, groupBudgets);
      selBudgetDen += gNs;
    }
  });
  const selectedPeriodBudgetPct =
    selBudgetDen > 0 ? selBudgetNum / selBudgetDen : grandTotal.budgetPct;

  return {
    tyYear,
    lyYear,
    tyStartISO,
    tyEndISO,
    lmStartISO,
    lmEndISO,
    lyStartISO,
    lyEndISO,
    lmTotal,
    selectedPeriodTotal,
    selectedPeriodItemCount: selectedPeriodItemCodes.size,
    selectedPeriodBudgetPct,
    nodes: visibleNodes,
    grandTotal,
    storeNodes: visibleStoreNodes,
    storeGrandTotal,
    groupConclusions,
    detailItems,
    calendar,
    filterOptions: {
      groups: groupsOrdered,
      depts: sortAlpha(deptsSet),
      subdepts: sortAlpha(subdeptsSet),
      categories: sortAlpha(categoriesSet),
      subcategories: sortAlpha(subcategoriesSet),
    },
    matchedTxLines,
  };
  };

  return { feedTransactions, finalize };
}

export function buildReportGmModel(
  params: ReportGmModelBuilderParams & { transactions: Transaction[] }
): ReportGmModel {
  const builder = createReportGmModelBuilder(params);
  builder.feedTransactions(params.transactions);
  return builder.finalize();
}

export interface ReportGmDetailBuilderParams {
  branches: Branch[];
  resolveItemHierarchy: (
    itemCode: string,
    productName?: string,
    fallbackSellPrice?: number,
    txItemHint?: Partial<TransactionItem>,
    dateISO?: string
  ) => ResolvedHierarchy;
  tagRules: TagProductRule[];
  groupBudgets: GroupGmBudgetMap;
  branchId: string;
  year: number;
  month?: string; // 'ALL' or '01'..'12' (legacy single-select)
  months?: string[]; // multi-select month codes ['01'..'12']
  activeStartISO?: string;
  activeEndISO?: string;
  calendarComparisonMode?: CalendarComparisonMode;
  hijriCalendarMap?: Map<string, HijriCalendarEntry>;
}

export interface ReportGmDetailPeriodResult {
  items: GmDetailItemRecord[];
  lyLabel: string;
  tyLabel: string;
  selectedMonths: string[];
  monthColumns: GmDetailMonthColumn[];
}

const ALL_MONTH_CODES = GM_MONTH_OPTIONS.map((m) => m.code);

export function normalizeDetailMonths(months?: string[], fallbackMonth?: string): string[] {
  if (Array.isArray(months) && months.length > 0) {
    const valid = new Set(ALL_MONTH_CODES);
    const cleaned = Array.from(
      new Set(months.map((m) => String(m).trim().padStart(2, '0')).filter((m) => valid.has(m)))
    ).sort();
    if (cleaned.length > 0) return cleaned;
  }
  if (!fallbackMonth || fallbackMonth === 'ALL') {
    return [...ALL_MONTH_CODES];
  }
  const padded = String(fallbackMonth).trim().padStart(2, '0');
  return ALL_MONTH_CODES.includes(padded) ? [padded] : [...ALL_MONTH_CODES];
}

export function createReportGmDetailBuilder(params: ReportGmDetailBuilderParams): {
  feedTransactions: (batch: Transaction[]) => void;
  finalize: () => ReportGmDetailPeriodResult;
} {
  const {
    branches,
    resolveItemHierarchy,
    tagRules,
    groupBudgets,
    branchId,
    year,
    month,
    months,
    activeStartISO,
    activeEndISO,
    calendarComparisonMode = 'masehi',
    hijriCalendarMap,
  } = params;

  const tyYear = year;
  const lyYear = year - 1;
  const tyYearShort = String(tyYear).slice(-2);
  const lyYearShort = String(lyYear).slice(-2);
  const selectedMonths = normalizeDetailMonths(months, month);
  const isAllMonths = selectedMonths.length === 12;

  const monthColumns: GmDetailMonthColumn[] = selectedMonths.map((code) => {
    const opt = GM_MONTH_OPTIONS.find((m) => m.code === code);
    const short = opt?.short ?? code;
    const full = opt?.full ?? short;
    return {
      code,
      short,
      full,
      lyLabel: `${short} ${lyYearShort}`,
      tyLabel: `${short} ${tyYearShort}`,
    };
  });

  const tyLabel = isAllMonths
    ? `Jan–Des ${tyYear}`
    : selectedMonths.length === 1
      ? `${monthColumns[0].short} ${tyYearShort}`
      : selectedMonths.length <= 3
        ? `${monthColumns.map((m) => m.short).join(', ')} ${tyYearShort}`
        : `${selectedMonths.length} Bln ${tyYear}`;
  const lyLabel = isAllMonths
    ? `Jan–Des ${lyYear}`
    : selectedMonths.length === 1
      ? `${monthColumns[0].short} ${lyYearShort}`
      : selectedMonths.length <= 3
        ? `${monthColumns.map((m) => m.short).join(', ')} ${lyYearShort}`
        : `${selectedMonths.length} Bln ${lyYear}`;

  const isHijri = calendarComparisonMode === 'hijriyah' && Boolean(hijriCalendarMap);

  // Per-month TY range & LY matching map so multi-month selection tracks exact per-month TY & LY values
  const tyMonthRanges = new Map<string, { start: string; end: string }>();
  const lyMasehiRanges = new Map<string, { start: string; end: string }>();
  const lyHijriDateToMonths = new Map<string, string[]>();

  for (let i = 0; i < selectedMonths.length; i++) {
    const mc = selectedMonths[i];
    const mNum = Number(mc) || 1;
    const lastDay = new Date(Date.UTC(tyYear, mNum, 0)).getUTCDate();
    const defaultStart = `${tyYear}-${mc}-01`;
    const defaultEnd = `${tyYear}-${mc}-${String(lastDay).padStart(2, '0')}`;
    let mStart = defaultStart;
    let mEnd = defaultEnd;

    // Respect active header cutoff on the active month when matching single/multi-month view
    if (activeEndISO && activeEndISO.slice(0, 7) === `${tyYear}-${mc}`) {
      if (selectedMonths.length === 1 && activeStartISO && activeStartISO.slice(0, 7) === `${tyYear}-${mc}`) {
        mStart = activeStartISO;
        mEnd = activeEndISO;
      } else {
        mStart = defaultStart;
        mEnd = activeEndISO;
      }
    }
    tyMonthRanges.set(mc, { start: mStart, end: mEnd });

    if (isHijri && hijriCalendarMap) {
      let cur = mStart;
      let guard = 0;
      while (cur <= mEnd && guard < 35) {
        const mappedLy = resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah');
        if (mappedLy) {
          const list = lyHijriDateToMonths.get(mappedLy);
          if (list) {
            if (!list.includes(mc)) list.push(mc);
          } else {
            lyHijriDateToMonths.set(mappedLy, [mc]);
          }
        }
        cur = addDaysUTCISO(cur, 1);
        guard++;
      }
    } else {
      lyMasehiRanges.set(mc, {
        start: shiftYearISO(mStart, -1),
        end: shiftYearISO(mEnd, -1),
      });
    }
  }

  const accessibleBranchIdSet = new Set(branches.map((b) => b.id));
  const detailItemsMap = new Map<
    string,
    {
      id: string;
      itemCode: string;
      itemName: string;
      sku: string;
      tag: string;
      groupName: string;
      dept: string;
      subdept: string;
      category: string;
      subcategory: string;
      total: DualPeriodMetric;
      byMonth: Map<string, DualPeriodMetric>;
    }
  >();

  const seenDetailKeys = new Set<string>();

  const feedTransactions = (batch: Transaction[]) => {
    const dedupedDetailTx = deduplicateTransactions(batch);
    for (let i = 0; i < dedupedDetailTx.length; i++) {
      const tx = dedupedDetailTx[i];
      if (tx.status === 'Retur') continue;
      if (!tx.dateISO || tx.dateISO.length < 10) continue;
      const dedupKey = buildTransactionDedupKey(tx) || tx.id;
      if (dedupKey) {
        if (seenDetailKeys.has(dedupKey)) continue;
        seenDetailKeys.add(dedupKey);
      }
      if (accessibleBranchIdSet.size > 0 && !accessibleBranchIdSet.has(tx.branchId)) continue;
      if (!matchesBranchFilter(tx.branchId, branchId)) continue;

      const d = tx.dateISO;
      const dYear = Number(d.slice(0, 4));
      const dMonth = d.slice(5, 7);

      let tyMatchedMonth: string | null = null;
      if (dYear === tyYear) {
        const rng = tyMonthRanges.get(dMonth);
        if (rng && d >= rng.start && d <= rng.end) {
          tyMatchedMonth = dMonth;
        }
      }

      let lyMatchedMonths: string[] | null = null;
      if (isHijri) {
        const hit = lyHijriDateToMonths.get(d);
        if (hit && hit.length > 0) lyMatchedMonths = hit;
      } else if (dYear === lyYear) {
        const rng = lyMasehiRanges.get(dMonth);
        if (rng && d >= rng.start && d <= rng.end) {
          lyMatchedMonths = [dMonth];
        }
      }

      if (!tyMatchedMonth && !lyMatchedMonths) continue;

      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, d);
        const itemTag = normalizeTagCode(h.tag || it.tag || '', tagRules);
        const resolvedGroup =
          resolveRoleCategoryGroup(itemTag, tagRules) ||
          resolveRoleCategoryGroup(h.roleGroup || it.roleGroup || '', tagRules) ||
          'LAINNYA';
        const groupName = resolvedGroup || 'LAINNYA';
        const dept = (h.dept || 'LAINNYA').trim() || 'LAINNYA';
        const subdept = (h.subdept || 'LAINNYA').trim() || 'LAINNYA';
        const category = (h.category || 'LAINNYA').trim() || 'LAINNYA';
        const subcategory = (h.subcategory || 'LAINNYA').trim() || 'LAINNYA';
        const itemName = (it.productName || h.name || it.itemCode || 'UNKNOWN ITEM').trim();
        const itemCode = (it.itemCode || h.itemCode || itemName).trim();

        const { ns, gp, qty } = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), d);

        const detailKey = `${groupName}|${dept}|${subdept}|${category}|${subcategory}|${itemCode}|${itemName}`;
        let det = detailItemsMap.get(detailKey);
        if (!det) {
          det = {
            id: detailKey,
            itemCode: itemCode && itemCode !== '#N/A' ? itemCode : '',
            itemName,
            sku: (h.sku || '').trim(),
            tag: itemTag,
            groupName,
            dept,
            subdept,
            category,
            subcategory,
            total: emptyDual(),
            byMonth: new Map(),
          };
          detailItemsMap.set(detailKey, det);
        }
        if (tyMatchedMonth) {
          det.total.ty.qty += qty;
          det.total.ty.ns += ns;
          det.total.ty.gp += gp;
          let mDual = det.byMonth.get(tyMatchedMonth);
          if (!mDual) {
            mDual = emptyDual();
            det.byMonth.set(tyMatchedMonth, mDual);
          }
          mDual.ty.qty += qty;
          mDual.ty.ns += ns;
          mDual.ty.gp += gp;
        }
        if (lyMatchedMonths) {
          det.total.ly.qty += qty;
          det.total.ly.ns += ns;
          det.total.ly.gp += gp;
          for (let mIdx = 0; mIdx < lyMatchedMonths.length; mIdx++) {
            const mc = lyMatchedMonths[mIdx];
            let mDual = det.byMonth.get(mc);
            if (!mDual) {
              mDual = emptyDual();
              det.byMonth.set(mc, mDual);
            }
            mDual.ly.qty += qty;
            mDual.ly.ns += ns;
            mDual.ly.gp += gp;
          }
        }
      }
    }
  };

  const finalize = (): ReportGmDetailPeriodResult => {
    const items: GmDetailItemRecord[] = [];
    detailItemsMap.forEach((rec) => {
      const byMonthObj: Record<string, DualPeriodMetric> = {};
      rec.byMonth.forEach((dual, mc) => {
        byMonthObj[mc] = finalizeDual(dual);
      });
      items.push({
        id: rec.id,
        itemCode: rec.itemCode,
        itemName: rec.itemName,
        sku: rec.sku,
        tag: rec.tag,
        groupName: rec.groupName,
        dept: rec.dept,
        subdept: rec.subdept,
        category: rec.category,
        subcategory: rec.subcategory,
        total: finalizeDual(rec.total),
        byMonth: byMonthObj,
        budgetPct: getBudgetForRoleGroup(rec.groupName, groupBudgets),
      });
    });

    return { items, lyLabel, tyLabel, selectedMonths, monthColumns };
  };

  return { feedTransactions, finalize };
}

export function buildReportGmDetailItemsForPeriod(
  params: ReportGmDetailBuilderParams & { transactions: Transaction[] }
): ReportGmDetailPeriodResult {
  const builder = createReportGmDetailBuilder(params);
  builder.feedTransactions(params.transactions);
  return builder.finalize();
}

export function buildReportGmDetailTable(params: {
  items: GmDetailItemRecord[];
  level: GmDetailLevel;
  detailFilters: GmDetailFilters;
  fallbackBudget: number;
}): GmDetailTableResult {
  const { items, level, detailFilters, fallbackBudget } = params;

  const groupsSet = new Set<string>([...ROLE_CATEGORY_GROUPS, 'LAINNYA']);
  const deptsSet = new Set<string>();
  const subdeptsSet = new Set<string>();
  const categoriesSet = new Set<string>();
  const subcategoriesSet = new Set<string>();
  const itemsOptionMap = new Map<string, GmDetailItemFilterOption>();

  const selectedGroups =
    Array.isArray(detailFilters.groups) && detailFilters.groups.length > 0
      ? new Set(detailFilters.groups)
      : detailFilters.group && detailFilters.group !== 'ALL'
        ? new Set([detailFilters.group])
        : null;
  const selectedDepts =
    Array.isArray(detailFilters.depts) && detailFilters.depts.length > 0
      ? new Set(detailFilters.depts)
      : detailFilters.dept && detailFilters.dept !== 'ALL'
        ? new Set([detailFilters.dept])
        : null;
  const selectedSubdepts =
    Array.isArray(detailFilters.subdepts) && detailFilters.subdepts.length > 0
      ? new Set(detailFilters.subdepts)
      : detailFilters.subdept && detailFilters.subdept !== 'ALL'
        ? new Set([detailFilters.subdept])
        : null;
  const selectedCategories =
    Array.isArray(detailFilters.categories) && detailFilters.categories.length > 0
      ? new Set(detailFilters.categories)
      : detailFilters.category && detailFilters.category !== 'ALL'
        ? new Set([detailFilters.category])
        : null;
  const selectedSubcategories =
    Array.isArray(detailFilters.subcategories) && detailFilters.subcategories.length > 0
      ? new Set(detailFilters.subcategories)
      : detailFilters.subcategory && detailFilters.subcategory !== 'ALL'
        ? new Set([detailFilters.subcategory])
        : null;
  const selectedItems =
    Array.isArray(detailFilters.items) && detailFilters.items.length > 0
      ? new Set(detailFilters.items)
      : null;

  const q = detailFilters.itemSearch.trim().toLowerCase();

  interface Bucket {
    key: string;
    label: string;
    itemCode?: string;
    tag?: string;
    dept?: string;
    subdept?: string;
    category?: string;
    subcategory?: string;
    total: DualPeriodMetric;
    byMonth: Map<string, DualPeriodMetric>;
    groupNsMap: Map<string, number>;
    weightedBudgetNum: number;
    weightedBudgetDen: number;
    fallbackBudgetSum: number;
    fallbackBudgetCnt: number;
    itemKeys: Set<string>;
  }

  const buckets = new Map<string, Bucket>();

  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    groupsSet.add(it.groupName);

    const matchGroup = !selectedGroups || selectedGroups.has(it.groupName);
    if (matchGroup) deptsSet.add(it.dept);

    const matchDept = matchGroup && (!selectedDepts || selectedDepts.has(it.dept));
    if (matchDept) subdeptsSet.add(it.subdept);

    const matchSubdept = matchDept && (!selectedSubdepts || selectedSubdepts.has(it.subdept));
    if (matchSubdept) categoriesSet.add(it.category);

    const matchCategory =
      matchSubdept && (!selectedCategories || selectedCategories.has(it.category));
    if (matchCategory) subcategoriesSet.add(it.subcategory);

    const matchSubcategory =
      matchCategory && (!selectedSubcategories || selectedSubcategories.has(it.subcategory));
    if (!matchSubcategory) continue;

    const itemFilterKey = `${it.itemCode}|${it.itemName}`;
    if (!itemsOptionMap.has(itemFilterKey)) {
      itemsOptionMap.set(itemFilterKey, {
        value: itemFilterKey,
        label: it.itemName,
        subLabel: it.itemCode || undefined,
        searchText: `${it.itemName} ${it.itemCode} ${it.sku} ${it.tag}`,
      });
    }

    if (selectedItems && !selectedItems.has(itemFilterKey)) continue;
    if (
      q &&
      !it.itemName.toLowerCase().includes(q) &&
      !it.itemCode.toLowerCase().includes(q) &&
      !it.sku.toLowerCase().includes(q) &&
      !it.tag.toLowerCase().includes(q)
    ) {
      continue;
    }

    let key = '';
    let label = '';
    if (level === 'dept') {
      key = it.dept;
      label = it.dept;
    } else if (level === 'subdept') {
      key = it.subdept;
      label = it.subdept;
    } else if (level === 'category') {
      key = it.category;
      label = it.category;
    } else if (level === 'subcategory') {
      key = it.subcategory;
      label = it.subcategory;
    } else {
      key = `${it.itemCode}|${it.itemName}`;
      label = it.itemName;
    }

    let b = buckets.get(key);
    if (!b) {
      b = {
        key,
        label,
        itemCode: level === 'item' ? it.itemCode : undefined,
        tag: level === 'item' ? it.tag : undefined,
        dept: it.dept,
        subdept: it.subdept,
        category: it.category,
        subcategory: it.subcategory,
        total: emptyDual(),
        byMonth: new Map(),
        groupNsMap: new Map(),
        weightedBudgetNum: 0,
        weightedBudgetDen: 0,
        fallbackBudgetSum: 0,
        fallbackBudgetCnt: 0,
        itemKeys: new Set(),
      };
      buckets.set(key, b);
    }

    b.total.ty.qty += it.total.ty.qty;
    b.total.ty.ns += it.total.ty.ns;
    b.total.ty.gp += it.total.ty.gp;
    b.total.ly.qty += it.total.ly.qty;
    b.total.ly.ns += it.total.ly.ns;
    b.total.ly.gp += it.total.ly.gp;

    if (it.byMonth) {
      const monthKeys = Object.keys(it.byMonth);
      for (let mIdx = 0; mIdx < monthKeys.length; mIdx++) {
        const mc = monthKeys[mIdx];
        const src = it.byMonth[mc];
        let dest = b.byMonth.get(mc);
        if (!dest) {
          dest = emptyDual();
          b.byMonth.set(mc, dest);
        }
        dest.ty.qty += src.ty.qty;
        dest.ty.ns += src.ty.ns;
        dest.ty.gp += src.ty.gp;
        dest.ly.qty += src.ly.qty;
        dest.ly.ns += src.ly.ns;
        dest.ly.gp += src.ly.gp;
      }
    }

    if (it.total.ty.ns > 0) {
      b.weightedBudgetNum += it.total.ty.ns * it.budgetPct;
      b.weightedBudgetDen += it.total.ty.ns;
    }
    b.fallbackBudgetSum += it.budgetPct;
    b.fallbackBudgetCnt += 1;

    const prevG = b.groupNsMap.get(it.groupName) ?? 0;
    b.groupNsMap.set(it.groupName, prevG + Math.max(0, it.total.ty.ns) + Math.max(0, it.total.ly.ns) * 0.001);
    b.itemKeys.add(`${it.itemCode}|${it.itemName}`);
  }

  const rows: GmDetailAggregatedRow[] = [];
  const gtDual = emptyDual();
  const gtByMonth = new Map<string, DualPeriodMetric>();
  let gtWNum = 0;
  let gtWDen = 0;
  let gtFSum = 0;
  let gtFCnt = 0;
  let gtItems = 0;

  buckets.forEach((b) => {
    const finalized = finalizeDual(b.total);
    const byMonthFinal: Record<string, DualPeriodMetric> = {};
    b.byMonth.forEach((mDual, mc) => {
      const mFinal = finalizeDual(mDual);
      byMonthFinal[mc] = mFinal;
      let gtM = gtByMonth.get(mc);
      if (!gtM) {
        gtM = emptyDual();
        gtByMonth.set(mc, gtM);
      }
      gtM.ty.qty += mFinal.ty.qty;
      gtM.ty.ns += mFinal.ty.ns;
      gtM.ty.gp += mFinal.ty.gp;
      gtM.ly.qty += mFinal.ly.qty;
      gtM.ly.ns += mFinal.ly.ns;
      gtM.ly.gp += mFinal.ly.gp;
    });
    const budgetPct =
      b.weightedBudgetDen > 0
        ? b.weightedBudgetNum / b.weightedBudgetDen
        : b.fallbackBudgetCnt > 0
          ? b.fallbackBudgetSum / b.fallbackBudgetCnt
          : fallbackBudget;

    let dominantGroup = 'LAINNYA';
    if (b.groupNsMap.size === 1) {
      dominantGroup = Array.from(b.groupNsMap.keys())[0];
    } else if (b.groupNsMap.size > 1) {
      let bestScore = -1;
      b.groupNsMap.forEach((score, gName) => {
        if (score > bestScore) {
          bestScore = score;
          dominantGroup = gName;
        }
      });
      if (level !== 'item') {
        dominantGroup = `${dominantGroup} (+${b.groupNsMap.size - 1})`;
      }
    }

    const row: GmDetailAggregatedRow = {
      key: b.key,
      label: b.label,
      itemCode: b.itemCode,
      tag: b.tag,
      groupName: dominantGroup,
      dept: b.dept,
      subdept: b.subdept,
      category: b.category,
      subcategory: b.subcategory,
      total: finalized,
      byMonth: byMonthFinal,
      budgetPct,
      keterangan: evaluateKeterangan(finalized.ty, budgetPct),
      itemCount: b.itemKeys.size,
    };
    rows.push(row);

    gtDual.ty.qty += finalized.ty.qty;
    gtDual.ty.ns += finalized.ty.ns;
    gtDual.ty.gp += finalized.ty.gp;
    gtDual.ly.qty += finalized.ly.qty;
    gtDual.ly.ns += finalized.ly.ns;
    gtDual.ly.gp += finalized.ly.gp;
    gtItems += b.itemKeys.size;
    if (finalized.ty.ns > 0) {
      gtWNum += finalized.ty.ns * budgetPct;
      gtWDen += finalized.ty.ns;
    }
    gtFSum += budgetPct;
    gtFCnt += 1;
  });

  rows.sort((a, b) => {
    const nsDiff = b.total.ty.ns - a.total.ty.ns;
    if (Math.abs(nsDiff) > 0.01) return nsDiff;
    const lyDiff = b.total.ly.ns - a.total.ly.ns;
    if (Math.abs(lyDiff) > 0.01) return lyDiff;
    return a.label.localeCompare(b.label, 'id');
  });

  const gtFinal = finalizeDual(gtDual);
  const gtByMonthFinal: Record<string, DualPeriodMetric> = {};
  gtByMonth.forEach((mDual, mc) => {
    gtByMonthFinal[mc] = finalizeDual(mDual);
  });
  const gtBudget =
    gtWDen > 0 ? gtWNum / gtWDen : gtFCnt > 0 ? gtFSum / gtFCnt : fallbackBudget;

  const grandTotal: GmDetailAggregatedRow = {
    key: 'detail-grand-total',
    label: 'Grand Total',
    groupName: 'ALL',
    total: gtFinal,
    byMonth: gtByMonthFinal,
    budgetPct: gtBudget,
    keterangan: evaluateKeterangan(gtFinal.ty, gtBudget),
    itemCount: gtItems,
  };

  const sortAlpha = (set: Set<string>) => Array.from(set).sort((a, b) => a.localeCompare(b, 'id'));
  const groupsOrdered = Array.from(groupsSet).sort((a, b) => {
    const oa = GROUP_ORDER[a] ?? 99;
    const ob = GROUP_ORDER[b] ?? 99;
    if (oa !== ob) return oa - ob;
    return a.localeCompare(b, 'id');
  });

  const itemsOrdered = Array.from(itemsOptionMap.values()).sort((a, b) =>
    a.label.localeCompare(b.label, 'id')
  );

  return {
    rows,
    grandTotal,
    filterOptions: {
      groups: groupsOrdered,
      depts: sortAlpha(deptsSet),
      subdepts: sortAlpha(subdeptsSet),
      categories: sortAlpha(categoriesSet),
      subcategories: sortAlpha(subcategoriesSet),
      items: itemsOrdered,
    },
  };
}

export interface VisiblePeriodColumn {
  key: string; // 'Y', 'Q1'..'Q4', 'M01'..'M12', 'DMM-DD'
  level: 'year' | 'qtr' | 'month' | 'date';
  label: string;
  parentQtr?: string;
  parentMonth?: string;
  hasChildren: boolean;
  isExpanded: boolean;
}

/**
 * Additive left-to-right hierarchical period columns:
 * Tahun -> QTR -> Bulan -> Tanggal
 * Clicking [+] on a header reveals its child period columns immediately to its right.
 */
export function buildVisiblePeriodColumns(
  calendar: PeriodCalendarStructure,
  _tyYear: number,
  _lyYear: number,
  yearExpanded: boolean,
  expandedQtrs: Set<string>,
  expandedMonths: Set<string>
): VisiblePeriodColumn[] {
  const hasQuarters = calendar.quarters.length > 0;
  const cols: VisiblePeriodColumn[] = [
    {
      key: 'Y',
      level: 'year',
      label: 'Tahun',
      hasChildren: hasQuarters,
      isExpanded: yearExpanded && hasQuarters,
    },
  ];

  if (!yearExpanded || !hasQuarters) {
    return cols;
  }

  for (const q of calendar.quarters) {
    const qHasMonths = q.months.length > 0;
    const qExpanded = expandedQtrs.has(q.key) && qHasMonths;
    cols.push({
      key: q.key,
      level: 'qtr',
      label: q.key,
      hasChildren: qHasMonths,
      isExpanded: qExpanded,
    });

    if (qExpanded) {
      for (const m of q.months) {
        const mHasDates = m.dates.length > 0;
        const mExpanded = expandedMonths.has(m.key) && mHasDates;
        cols.push({
          key: m.key,
          level: 'month',
          label: m.label,
          parentQtr: q.key,
          hasChildren: mHasDates,
          isExpanded: mExpanded,
        });

        if (mExpanded) {
          for (const d of m.dates) {
            cols.push({
              key: d.key,
              level: 'date',
              label: d.dayLabel,
              parentQtr: q.key,
              parentMonth: m.key,
              hasChildren: false,
              isExpanded: false,
            });
          }
        }
      }
    }
  }

  return cols;
}

export function collectExpandableNodeIds(nodes: GmTreeNode[], maxDepth = 4): Set<string> {
  const ids = new Set<string>();
  const walk = (list: GmTreeNode[]) => {
    for (const n of list) {
      if (n.children.length > 0 && n.depth <= maxDepth) {
        ids.add(n.id);
        walk(n.children);
      }
    }
  };
  walk(nodes);
  return ids;
}

function getDualForKey(node: GmTreeNode, key: string): DualPeriodMetric {
  if (key === 'Y') return node.total;
  return node.byPeriod[key] ?? emptyDual();
}

function flattenNodesForExport(
  nodes: GmTreeNode[],
  expandedIds: Set<string> | null
): GmTreeNode[] {
  const rows: GmTreeNode[] = [];
  const walk = (list: GmTreeNode[]) => {
    for (const n of list) {
      rows.push(n);
      if (n.children.length > 0 && (expandedIds === null || expandedIds.has(n.id))) {
        walk(n.children);
      }
    }
  };
  walk(nodes);
  return rows;
}

function formatNsExport(amount: number, unit: DisplayUnit): number {
  if (unit === 'billion') return Number((amount / 1_000_000_000).toFixed(3));
  if (unit === 'million') return Number((amount / 1_000_000).toFixed(2));
  return Math.round(amount);
}

function getMetricHeaderLabel(metric: GmDisplayMetric, unitSuffix: string): string {
  if (metric === 'qty') return 'QTY';
  if (metric === 'ns') return `NS${unitSuffix}`;
  if (metric === 'gp') return `GP${unitSuffix}`;
  return 'GM%';
}

function getMetricExportValue(
  m: PeriodMetric,
  metric: GmDisplayMetric,
  unit: DisplayUnit,
  asFormattedString: boolean
): string | number {
  if (metric === 'qty') return m.qty;
  if (metric === 'ns') return formatNsExport(m.ns, unit);
  if (metric === 'gp') return formatNsExport(m.gp, unit);
  return asFormattedString ? `${m.gmPct.toFixed(2)}%` : Number(m.gmPct.toFixed(2));
}

/**
 * Export CSV with LY (2025) BEFORE TY (2026), Contr.% + active selected metric (QTY/NS/GP/GM%)
 * across visible period columns ordered left-to-right (Tahun -> QTR -> Bulan -> Tanggal)
 */
export function exportReportGmToCSV(params: {
  model: ReportGmModel;
  visibleColumns: VisiblePeriodColumn[];
  expandedIds: Set<string>;
  unit: DisplayUnit;
  selectedMetric?: GmDisplayMetric;
}): void {
  const { model, visibleColumns, expandedIds, unit, selectedMetric = 'gm' } = params;
  const rows = flattenNodesForExport(model.nodes, expandedIds);
  rows.push(model.grandTotal);

  const unitSuffix = unit === 'million' ? ' (Jt)' : unit === 'billion' ? ' (M)' : ' (Rp)';
  const metricLabel = getMetricHeaderLabel(selectedMetric, unitSuffix);
  const headers: string[] = ['Level', 'Group / Hierarki', 'SKU', 'Tag'];
  for (const col of visibleColumns) {
    headers.push(
      `${col.label} ${model.lyYear} Contr.%`,
      `${col.label} ${model.lyYear} ${metricLabel}`,
      `${col.label} ${model.tyYear} Contr.%`,
      `${col.label} ${model.tyYear} ${metricLabel}`
    );
  }
  headers.push('Budget GM%', 'Keterangan');

  const dataRows = rows.map((n) => {
    const indent = '  '.repeat(n.depth);
    const line: Array<string | number> = [
      n.id === 'grand-total' ? 'TOTAL' : GM_LEVEL_LABELS[n.level],
      `${indent}${n.label}`,
      n.subLabel ?? '',
      n.tag ?? '',
    ];
    for (const col of visibleColumns) {
      const d = getDualForKey(n, col.key);
      const gtD = getDualForKey(model.grandTotal, col.key);
      const lyContrib = computeMetricContribPct(d.ly, gtD.ly, selectedMetric);
      const tyContrib = computeMetricContribPct(d.ty, gtD.ty, selectedMetric);
      line.push(
        `${lyContrib.toFixed(1)}%`,
        getMetricExportValue(d.ly, selectedMetric, unit, true),
        `${tyContrib.toFixed(1)}%`,
        getMetricExportValue(d.ty, selectedMetric, unit, true)
      );
    }
    line.push(`${n.budgetPct.toFixed(2)}%`, n.keterangan);
    return line;
  });

  exportToCSV(
    `Report_GM_${selectedMetric.toUpperCase()}_${model.lyYear}_vs_${model.tyYear}.csv`,
    headers,
    dataRows
  );
}

function buildSheetRowsForTree(params: {
  nodes: GmTreeNode[];
  grandTotal: GmTreeNode;
  expandedIds: Set<string>;
  visibleColumns: VisiblePeriodColumn[];
  lyYear: number;
  tyYear: number;
  unit: DisplayUnit;
  primaryColTitle: string;
  selectedMetric: GmDisplayMetric;
}): Array<Record<string, string | number>> {
  const {
    nodes,
    grandTotal,
    expandedIds,
    visibleColumns,
    lyYear,
    tyYear,
    unit,
    primaryColTitle,
    selectedMetric,
  } = params;
  const rows = flattenNodesForExport(nodes, expandedIds);
  rows.push(grandTotal);

  const unitSuffix = unit === 'million' ? ' (Jt)' : unit === 'billion' ? ' (M)' : ' (Rp)';
  const metricLabel = getMetricHeaderLabel(selectedMetric, unitSuffix);

  return rows.map((n) => {
    const indent = '  '.repeat(n.depth);
    const rec: Record<string, string | number> = {
      Level: n.id.includes('grand-total') ? 'GRAND TOTAL' : GM_LEVEL_LABELS[n.level],
      [primaryColTitle]: `${indent}${n.label}`,
      SKU: n.subLabel ?? '',
      Tag: n.tag ?? '',
    };
    for (const col of visibleColumns) {
      const d = getDualForKey(n, col.key);
      const gtD = getDualForKey(grandTotal, col.key);
      rec[`${col.label} ${lyYear} Contr.%`] = Number(
        computeMetricContribPct(d.ly, gtD.ly, selectedMetric).toFixed(1)
      );
      rec[`${col.label} ${lyYear} ${metricLabel}`] = getMetricExportValue(
        d.ly,
        selectedMetric,
        unit,
        false
      );
      rec[`${col.label} ${tyYear} Contr.%`] = Number(
        computeMetricContribPct(d.ty, gtD.ty, selectedMetric).toFixed(1)
      );
      rec[`${col.label} ${tyYear} ${metricLabel}`] = getMetricExportValue(
        d.ty,
        selectedMetric,
        unit,
        false
      );
    }
    rec['Budget GM%'] = Number(n.budgetPct.toFixed(2));
    rec['Keterangan'] = n.keterangan;
    return rec;
  });
}

export function exportReportGmToXLSX(params: {
  model: ReportGmModel;
  visibleColumns: VisiblePeriodColumn[];
  expandedIds: Set<string>;
  storeExpandedIds?: Set<string>;
  unit: DisplayUnit;
  selectedMetric?: GmDisplayMetric;
  detailRows?: GmDetailAggregatedRow[];
  detailGrandTotal?: GmDetailAggregatedRow;
  detailColTitle?: string;
}): void {
  const {
    model,
    visibleColumns,
    expandedIds,
    storeExpandedIds,
    unit,
    selectedMetric = 'gm',
    detailRows,
    detailGrandTotal,
    detailColTitle = 'Item Name',
  } = params;

  const groupRows = buildSheetRowsForTree({
    nodes: model.nodes,
    grandTotal: model.grandTotal,
    expandedIds,
    visibleColumns,
    lyYear: model.lyYear,
    tyYear: model.tyYear,
    unit,
    primaryColTitle: 'Group / Hierarki',
    selectedMetric,
  });

  const storeRows = buildSheetRowsForTree({
    nodes: model.storeNodes,
    grandTotal: model.storeGrandTotal,
    expandedIds: storeExpandedIds ?? new Set<string>(),
    visibleColumns,
    lyYear: model.lyYear,
    tyYear: model.tyYear,
    unit,
    primaryColTitle: 'Toko / Hierarki',
    selectedMetric,
  });

  const wb = XLSX.utils.book_new();
  const wsGroup = XLSX.utils.json_to_sheet(groupRows);
  XLSX.utils.book_append_sheet(wb, wsGroup, `GM Group ${model.tyYear}`);
  const wsStore = XLSX.utils.json_to_sheet(storeRows);
  XLSX.utils.book_append_sheet(wb, wsStore, `GM Toko ${model.tyYear}`);

  if (detailRows && detailGrandTotal) {
    const unitSuffix = unit === 'million' ? ' (Jt)' : unit === 'billion' ? ' (M)' : ' (Rp)';
    const allDetail = [...detailRows, detailGrandTotal];
    const detSheetRows = allDetail.map((r) => ({
      [detailColTitle]: r.label,
      SKU: r.itemCode ?? '',
      Tag: r.tag ?? '',
      'Role Group': r.groupName,
      [`${model.lyYear} Contr.%`]: Number(
        computeContribPct(r.total.ly.ns, detailGrandTotal.total.ly.ns).toFixed(1)
      ),
      [`${model.lyYear} QTY`]: r.total.ly.qty,
      [`${model.lyYear} NS${unitSuffix}`]: formatNsExport(r.total.ly.ns, unit),
      [`${model.lyYear} GP${unitSuffix}`]: formatNsExport(r.total.ly.gp, unit),
      [`${model.lyYear} GM%`]: Number(r.total.ly.gmPct.toFixed(2)),
      [`${model.tyYear} Contr.%`]: Number(
        computeContribPct(r.total.ty.ns, detailGrandTotal.total.ty.ns).toFixed(1)
      ),
      [`${model.tyYear} QTY`]: r.total.ty.qty,
      [`${model.tyYear} NS${unitSuffix}`]: formatNsExport(r.total.ty.ns, unit),
      [`${model.tyYear} GP${unitSuffix}`]: formatNsExport(r.total.ty.gp, unit),
      [`${model.tyYear} GM%`]: Number(r.total.ty.gmPct.toFixed(2)),
      'Budget GM%': Number(r.budgetPct.toFixed(2)),
      Keterangan: r.keterangan,
    }));
    const wsDetail = XLSX.utils.json_to_sheet(detSheetRows);
    XLSX.utils.book_append_sheet(wb, wsDetail, `Detail ${model.tyYear}`);
  }

  XLSX.writeFile(
    wb,
    `Report_GM_${selectedMetric.toUpperCase()}_${model.lyYear}_vs_${model.tyYear}.xlsx`
  );
}
