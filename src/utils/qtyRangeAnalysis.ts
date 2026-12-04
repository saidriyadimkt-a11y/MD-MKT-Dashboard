import * as XLSX from 'xlsx';
import { Branch, DisplayUnit, ResolvedHierarchy, Transaction } from '../types/retail';
import { formatReportAmount } from './formatters';
import { resolveLineNsAndGp } from './gmMetrics';
import { matchesBranchFilter } from './branchFilter';
import { deduplicateTransactions } from './salesDedup';

export type QtyGroupId = 'KURMA' | 'NON KURMA';
export type QuarterId = 'Qtr1' | 'Qtr2' | 'Qtr3' | 'Qtr4';

export const QTY_GROUPS: QtyGroupId[] = ['KURMA', 'NON KURMA'];

export const QTY_BRACKETS = [
  '1 - 5',
  '6 - 20',
  '21 - 50',
  '51 - 100',
  '101 - 300',
  '> 300',
] as const;

export type QtyBracketId = (typeof QTY_BRACKETS)[number];

export const MONTH_SHORT_ID = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
] as const;

export const MONTH_SHORT_EN = [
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

export function makeMonthYearKey(year: number, monthIdx0: number): string {
  return `${year}-${String(monthIdx0 + 1).padStart(2, '0')}`;
}

export function formatCompactDateLabel(dateISO: string): string {
  const y = Number(dateISO.slice(0, 4));
  const m = Number(dateISO.slice(5, 7));
  const d = Number(dateISO.slice(8, 10));
  if (!y || !m || !d) return dateISO;
  return `${d}-${MONTH_SHORT_EN[m - 1] ?? String(m)}-${String(y).slice(-2)}`;
}

export interface QuarterConfig {
  id: QuarterId;
  label: string;
  monthIndices: [number, number, number];
}

export const QUARTERS: QuarterConfig[] = [
  { id: 'Qtr1', label: 'Qtr1', monthIndices: [0, 1, 2] },
  { id: 'Qtr2', label: 'Qtr2', monthIndices: [3, 4, 5] },
  { id: 'Qtr3', label: 'Qtr3', monthIndices: [6, 7, 8] },
  { id: 'Qtr4', label: 'Qtr4', monthIndices: [9, 10, 11] },
];

export interface MetricCell {
  count: number; // Count of unique (date + branch + item) occurrences in this QTY range
  qty: number;
  ns: number;
  gp: number;
}

export interface BracketRowData {
  bracket: QtyBracketId;
  months: MetricCell[]; // 12 entries (0..11) for selectedYear
  quarters: Record<QuarterId, MetricCell>;
  ytd: MetricCell;
  ytdByYear: Record<number, MetricCell>; // key: year (e.g. 2024, 2025, 2026) — apple-to-apple YTD
  byYearMonth: Record<string, MetricCell>; // key: "YYYY-MM"
  byDate: Record<string, MetricCell>; // key: "YYYY-MM-DD"
}

export interface GroupPivotData {
  group: QtyGroupId;
  subtotalMonths: MetricCell[]; // 12 entries for selectedYear
  subtotalQuarters: Record<QuarterId, MetricCell>;
  subtotalYtd: MetricCell;
  subtotalYtdByYear: Record<number, MetricCell>;
  subtotalByYearMonth: Record<string, MetricCell>;
  subtotalByDate: Record<string, MetricCell>;
  brackets: BracketRowData[];
}

export interface QtyRangePivotResult {
  year: number;
  years: number[]; // Sorted ascending comparison years (e.g. [2024, 2025, 2026])
  datesByMonthYear: Record<string, string[]>; // key: "YYYY-MM" -> sorted "YYYY-MM-DD"[]
  groups: Record<QtyGroupId, GroupPivotData>;
  grandTotalMonths: MetricCell[];
  grandTotalQuarters: Record<QuarterId, MetricCell>;
  grandTotalYtd: MetricCell;
  grandTotalYtdByYear: Record<number, MetricCell>;
  grandTotalByYearMonth: Record<string, MetricCell>;
  grandTotalByDate: Record<string, MetricCell>;
}

export const EMPTY_METRIC_CELL: MetricCell = { count: 0, qty: 0, ns: 0, gp: 0 };

function emptyCell(): MetricCell {
  return { count: 0, qty: 0, ns: 0, gp: 0 };
}

function addCell(target: MetricCell, add: MetricCell): void {
  target.count += add.count;
  target.qty += add.qty;
  target.ns += add.ns;
  target.gp += add.gp;
}

export function classifyQtyBracket(qty: number): QtyBracketId {
  if (qty <= 5) return '1 - 5';
  if (qty <= 20) return '6 - 20';
  if (qty <= 50) return '21 - 50';
  if (qty <= 100) return '51 - 100';
  if (qty <= 300) return '101 - 300';
  return '> 300';
}

export function classifyKurmaGroup(h: ResolvedHierarchy): QtyGroupId {
  const combined = `${h.dept} ${h.subdept} ${h.category}`.toLowerCase();
  return combined.includes('kurma') ? 'KURMA' : 'NON KURMA';
}

export function calcCellGmPct(cell: MetricCell): number | null {
  if (cell.ns <= 0) return null;
  return (cell.gp / cell.ns) * 100;
}

export type QtyRangeHierarchyLevel =
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'item';

export interface QtyRangeHierarchyRow {
  key: string;
  level: QtyRangeHierarchyLevel;
  label: string;
  hasChildren: boolean;
  months: MetricCell[];
  ytd: MetricCell;
  ytdByYear: Record<number, MetricCell>;
  byYearMonth: Record<string, MetricCell>;
  byDate: Record<string, MetricCell>;
}

export interface QtyRangeChildrenQuery {
  group: QtyGroupId;
  bracket: QtyBracketId;
  dept?: string;
  subdept?: string;
  category?: string;
  subcategory?: string;
}

export interface QtyRangeHierarchyIndex {
  selectedYear: number;
  years: number[];
  length: number;
  dates: string[];
  yms: string[];
  depts: string[];
  subdepts: string[];
  categories: string[];
  subcategories: string[];
  items: string[];
  dateIdx: Uint16Array;
  ymIdx: Uint16Array;
  yearIdx: Uint8Array;
  monthIdx: Uint8Array;
  grpIdx: Uint8Array;
  bracketIdx: Uint8Array;
  deptIdx: Uint16Array;
  subdeptIdx: Uint16Array;
  catIdx: Uint16Array;
  subcatIdx: Uint16Array;
  itemIdx: Uint16Array;
  isYtd: Uint8Array;
  isSelectedYear: Uint8Array;
  qty: Float64Array;
  ns: Float64Array;
  gp: Float64Array;
}

export function makeQtyRangeNodeKey(query: QtyRangeChildrenQuery): string {
  const parts: string[] = [query.group, query.bracket];
  if (query.dept !== undefined) parts.push(`d:${query.dept}`);
  if (query.subdept !== undefined) parts.push(`sd:${query.subdept}`);
  if (query.category !== undefined) parts.push(`c:${query.category}`);
  if (query.subcategory !== undefined) parts.push(`sc:${query.subcategory}`);
  return parts.join('||');
}

export interface QtyRangePivotParams {
  branches: Branch[];
  selectedYear: number;
  yearsToInclude?: number[];
  selectedBranchId: string;
  activeMonthKey?: string;
  mtdStartISO?: string;
  mtdEndISO?: string;
  resolveItemHierarchy: (
    itemCode: string,
    fallbackName?: string,
    fallbackPrice?: number,
    itemHint?: { sku?: string; subcategory?: string; dept?: string; subdept?: string; category?: string },
    dateISO?: string
  ) => ResolvedHierarchy;
}

export function createQtyRangePivotBuilder(params: QtyRangePivotParams): {
  feedTransactions: (batch: Transaction[]) => void;
  finalize: () => QtyRangePivotResult;
  finalizeWithIndex: () => { pivot: QtyRangePivotResult; index: QtyRangeHierarchyIndex };
} {
  const {
    branches,
    selectedYear,
    yearsToInclude,
    selectedBranchId,
    activeMonthKey,
    mtdStartISO,
    mtdEndISO,
    resolveItemHierarchy,
  } = params;
  const allowedBranchIds = new Set(branches.map((b) => b.id));
  const includedYearsSet = new Set<number>(
    yearsToInclude && yearsToInclude.length > 0
      ? [...yearsToInclude, selectedYear]
      : [selectedYear - 2, selectedYear - 1, selectedYear].filter((y) => y >= 2000)
  );
  const yearPrefix = `${selectedYear}-`;
  const hasActiveMonthInYear = Boolean(activeMonthKey && activeMonthKey.startsWith(yearPrefix));
  const ytdCutoffMd =
    hasActiveMonthInYear && mtdEndISO && mtdEndISO.length >= 10
      ? mtdEndISO.slice(5, 10)
      : '12-31';

  // Aggregate transactions first by (dateISO + branchId + itemCode) so invoice-level data (2026)
  // and daily item-summary data (2024/2025) use the exact same unit for QTY range classification & Count of Item.
  interface DailyStoreItemAgg {
    dateKey: string;
    txYear: number;
    monthIdx: number;
    txMonthKey: string;
    grp: QtyGroupId;
    dept: string;
    subdept: string;
    category: string;
    subcategory: string;
    itemLabel: string;
    qty: number;
    ns: number;
    gp: number;
  }
  const dailyItemMap = new Map<string, DailyStoreItemAgg>();

  const seenTxKeys = new Set<string>();
  const activeYearsSet = new Set<number>([selectedYear]);
  const datesByYmSet = new Map<string, Set<string>>();

  const feedTransactions = (batch: Transaction[]) => {
    const deduped = deduplicateTransactions(batch);
    for (let i = 0; i < deduped.length; i++) {
      const tx = deduped[i];
      if (tx.status === 'Retur') continue;
      if (!allowedBranchIds.has(tx.branchId)) continue;
      if (!matchesBranchFilter(tx.branchId, selectedBranchId)) continue;
      if (!tx.dateISO || tx.dateISO.length < 10) continue;

      const txYear = Number(tx.dateISO.slice(0, 4));
      if (!includedYearsSet.has(txYear)) continue;

      const txMonthKey = tx.dateISO.slice(0, 7);
      const isSelectedYr = txYear === selectedYear;
      if (isSelectedYr && hasActiveMonthInYear && activeMonthKey) {
        if (txMonthKey > activeMonthKey) continue;
        if (txMonthKey === activeMonthKey) {
          if (mtdStartISO && tx.dateISO < mtdStartISO) continue;
          if (mtdEndISO && tx.dateISO > mtdEndISO) continue;
        }
      }

      const branchNorm = tx.branchId.trim().toLowerCase();
      const txKey = `${tx.dateISO}::${branchNorm}::${String(tx.receiptNo || tx.id || '').trim().toLowerCase()}`;
      if (seenTxKeys.has(txKey)) continue;
      seenTxKeys.add(txKey);

      const monthIdx = Number(tx.dateISO.slice(5, 7)) - 1;
      if (monthIdx < 0 || monthIdx > 11) continue;

      const dateKey = tx.dateISO.slice(0, 10);
      let hadValidItem = false;

      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        if (it.qty <= 0) continue;
        hadValidItem = true;
        const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, tx.dateISO);
        const { ns, gp } = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), tx.dateISO);

        const itemKey = String(it.itemCode || it.productName || '').trim().toUpperCase();
        const aggKey = `${dateKey}|${branchNorm}|${itemKey}`;
        let agg = dailyItemMap.get(aggKey);
        if (!agg) {
          const cleanName = String(it.productName || '').trim();
          const cleanCode = String(it.itemCode || '').trim();
          agg = {
            dateKey,
            txYear,
            monthIdx,
            txMonthKey,
            grp: classifyKurmaGroup(h),
            dept: (h.dept || '').trim() || 'Tanpa Department',
            subdept: (h.subdept || '').trim() || 'Tanpa Subdepartment',
            category: (h.category || '').trim() || 'Tanpa Category',
            subcategory: (h.subcategory || '').trim() || 'Tanpa Subcategory',
            itemLabel: cleanName || cleanCode || 'Tanpa Item',
            qty: 0,
            ns: 0,
            gp: 0,
          };
          dailyItemMap.set(aggKey, agg);
        }
        agg.qty += it.qty;
        agg.ns += ns;
        agg.gp += gp;
      }

      if (hadValidItem) {
        activeYearsSet.add(txYear);
        let dSet = datesByYmSet.get(txMonthKey);
        if (!dSet) {
          dSet = new Set<string>();
          datesByYmSet.set(txMonthKey, dSet);
        }
        dSet.add(dateKey);
      }
    }
  };

  const buildResult = (buildIndex: boolean): { pivot: QtyRangePivotResult; index?: QtyRangeHierarchyIndex } => {
    // Initialize raw buckets: group -> bracket -> 12 months (selectedYear) + ytdByYear + byYearMonth + byDate
    const raw = new Map<QtyGroupId, Map<QtyBracketId, MetricCell[]>>();
    const rawYtdByYear = new Map<QtyGroupId, Map<QtyBracketId, Map<number, MetricCell>>>();
    const rawByYm = new Map<QtyGroupId, Map<QtyBracketId, Map<string, MetricCell>>>();
    const rawByDate = new Map<QtyGroupId, Map<QtyBracketId, Map<string, MetricCell>>>();
    QTY_GROUPS.forEach((grp) => {
      const bMap = new Map<QtyBracketId, MetricCell[]>();
      const ytdMap = new Map<QtyBracketId, Map<number, MetricCell>>();
      const ymMap = new Map<QtyBracketId, Map<string, MetricCell>>();
      const dtMap = new Map<QtyBracketId, Map<string, MetricCell>>();
      QTY_BRACKETS.forEach((br) => {
        bMap.set(
          br,
          Array.from({ length: 12 }, () => emptyCell())
        );
        ytdMap.set(br, new Map<number, MetricCell>());
        ymMap.set(br, new Map<string, MetricCell>());
        dtMap.set(br, new Map<string, MetricCell>());
      });
      raw.set(grp, bMap);
      rawYtdByYear.set(grp, ytdMap);
      rawByYm.set(grp, ymMap);
      rawByDate.set(grp, dtMap);
    });

    const years = Array.from(activeYearsSet).sort((a, b) => a - b);
    const yearToIdx = new Map<number, number>();
    years.forEach((y, idx) => yearToIdx.set(y, idx));
    const bracketToIdx = new Map<QtyBracketId, number>();
    QTY_BRACKETS.forEach((br, idx) => bracketToIdx.set(br, idx));

    // Optional compact columnar index for <5ms lazy drilldown (Dept -> Subdept -> Category -> Subcategory -> Item)
    const n = dailyItemMap.size;
    const dates: string[] = [];
    const yms: string[] = [];
    const depts: string[] = [];
    const subdepts: string[] = [];
    const categories: string[] = [];
    const subcategories: string[] = [];
    const items: string[] = [];
    const dateIntern = new Map<string, number>();
    const ymIntern = new Map<string, number>();
    const deptIntern = new Map<string, number>();
    const subdeptIntern = new Map<string, number>();
    const catIntern = new Map<string, number>();
    const subcatIntern = new Map<string, number>();
    const itemIntern = new Map<string, number>();
    const intern = (map: Map<string, number>, arr: string[], val: string): number => {
      let id = map.get(val);
      if (id === undefined) {
        id = arr.length;
        arr.push(val);
        map.set(val, id);
      }
      return id;
    };

    const dateIdxArr = buildIndex ? new Uint16Array(n) : null;
    const ymIdxArr = buildIndex ? new Uint16Array(n) : null;
    const yearIdxArr = buildIndex ? new Uint8Array(n) : null;
    const monthIdxArr = buildIndex ? new Uint8Array(n) : null;
    const grpIdxArr = buildIndex ? new Uint8Array(n) : null;
    const bracketIdxArr = buildIndex ? new Uint8Array(n) : null;
    const deptIdxArr = buildIndex ? new Uint16Array(n) : null;
    const subdeptIdxArr = buildIndex ? new Uint16Array(n) : null;
    const catIdxArr = buildIndex ? new Uint16Array(n) : null;
    const subcatIdxArr = buildIndex ? new Uint16Array(n) : null;
    const itemIdxArr = buildIndex ? new Uint16Array(n) : null;
    const isYtdArr = buildIndex ? new Uint8Array(n) : null;
    const isSelectedYearArr = buildIndex ? new Uint8Array(n) : null;
    const qtyArr = buildIndex ? new Float64Array(n) : null;
    const nsArr = buildIndex ? new Float64Array(n) : null;
    const gpArr = buildIndex ? new Float64Array(n) : null;
    let writePos = 0;

    // Classify every aggregated (date + branch + item) into its QTY range bracket
    dailyItemMap.forEach((agg) => {
      if (agg.qty <= 0) return;
      const bracket = classifyQtyBracket(agg.qty);
      const isSelectedYr = agg.txYear === selectedYear;
      const inYtd = agg.dateKey.slice(5, 10) <= ytdCutoffMd;

      if (isSelectedYr) {
        const cell = raw.get(agg.grp)!.get(bracket)![agg.monthIdx];
        cell.count += 1;
        cell.qty += agg.qty;
        cell.ns += agg.ns;
        cell.gp += agg.gp;
      }

      if (inYtd) {
        const ytdBucketMap = rawYtdByYear.get(agg.grp)!.get(bracket)!;
        let ytdCell = ytdBucketMap.get(agg.txYear);
        if (!ytdCell) {
          ytdCell = emptyCell();
          ytdBucketMap.set(agg.txYear, ytdCell);
        }
        ytdCell.count += 1;
        ytdCell.qty += agg.qty;
        ytdCell.ns += agg.ns;
        ytdCell.gp += agg.gp;
      }

      const ymBucketMap = rawByYm.get(agg.grp)!.get(bracket)!;
      let ymCell = ymBucketMap.get(agg.txMonthKey);
      if (!ymCell) {
        ymCell = emptyCell();
        ymBucketMap.set(agg.txMonthKey, ymCell);
      }
      ymCell.count += 1;
      ymCell.qty += agg.qty;
      ymCell.ns += agg.ns;
      ymCell.gp += agg.gp;

      const dtBucketMap = rawByDate.get(agg.grp)!.get(bracket)!;
      let dtCell = dtBucketMap.get(agg.dateKey);
      if (!dtCell) {
        dtCell = emptyCell();
        dtBucketMap.set(agg.dateKey, dtCell);
      }
      dtCell.count += 1;
      dtCell.qty += agg.qty;
      dtCell.ns += agg.ns;
      dtCell.gp += agg.gp;

      if (buildIndex && dateIdxArr && ymIdxArr && yearIdxArr && monthIdxArr && grpIdxArr && bracketIdxArr && deptIdxArr && subdeptIdxArr && catIdxArr && subcatIdxArr && itemIdxArr && isYtdArr && isSelectedYearArr && qtyArr && nsArr && gpArr) {
        dateIdxArr[writePos] = intern(dateIntern, dates, agg.dateKey);
        ymIdxArr[writePos] = intern(ymIntern, yms, agg.txMonthKey);
        yearIdxArr[writePos] = yearToIdx.get(agg.txYear) ?? 0;
        monthIdxArr[writePos] = agg.monthIdx;
        grpIdxArr[writePos] = agg.grp === 'KURMA' ? 0 : 1;
        bracketIdxArr[writePos] = bracketToIdx.get(bracket) ?? 0;
        deptIdxArr[writePos] = intern(deptIntern, depts, agg.dept);
        subdeptIdxArr[writePos] = intern(subdeptIntern, subdepts, agg.subdept);
        catIdxArr[writePos] = intern(catIntern, categories, agg.category);
        subcatIdxArr[writePos] = intern(subcatIntern, subcategories, agg.subcategory);
        itemIdxArr[writePos] = intern(itemIntern, items, agg.itemLabel);
        isYtdArr[writePos] = inYtd ? 1 : 0;
        isSelectedYearArr[writePos] = isSelectedYr ? 1 : 0;
        qtyArr[writePos] = agg.qty;
        nsArr[writePos] = agg.ns;
        gpArr[writePos] = agg.gp;
        writePos++;
      }
    });
    dailyItemMap.clear();

    const buildQuarters = (months: MetricCell[]): Record<QuarterId, MetricCell> => {
      const res = {} as Record<QuarterId, MetricCell>;
      QUARTERS.forEach((q) => {
        const qSum = emptyCell();
        q.monthIndices.forEach((mIdx) => addCell(qSum, months[mIdx]));
        res[q.id] = qSum;
      });
      return res;
    };

    const buildYtd = (months: MetricCell[]): MetricCell => {
      const ytd = emptyCell();
      months.forEach((c) => addCell(ytd, c));
      return ytd;
    };

    const accumulateRecord = (target: Record<string, MetricCell>, src: Record<string, MetricCell>) => {
      for (const k of Object.keys(src)) {
        if (!target[k]) target[k] = emptyCell();
        addCell(target[k], src[k]);
      }
    };

    const accumulateYearRecord = (
      target: Record<number, MetricCell>,
      src: Record<number, MetricCell>
    ) => {
      years.forEach((yr) => {
        if (!target[yr]) target[yr] = emptyCell();
        if (src[yr]) addCell(target[yr], src[yr]);
      });
    };

    const groups = {} as Record<QtyGroupId, GroupPivotData>;
    const grandTotalMonths = Array.from({ length: 12 }, () => emptyCell());
    const grandTotalYtdByYear: Record<number, MetricCell> = {};
    const grandTotalByYearMonth: Record<string, MetricCell> = {};
    const grandTotalByDate: Record<string, MetricCell> = {};
    years.forEach((yr) => {
      grandTotalYtdByYear[yr] = emptyCell();
    });

    QTY_GROUPS.forEach((grp) => {
      const bMap = raw.get(grp)!;
      const ytdGroupMap = rawYtdByYear.get(grp)!;
      const ymGroupMap = rawByYm.get(grp)!;
      const dtGroupMap = rawByDate.get(grp)!;
      const subtotalMonths = Array.from({ length: 12 }, () => emptyCell());
      const subtotalYtdByYear: Record<number, MetricCell> = {};
      const subtotalByYearMonth: Record<string, MetricCell> = {};
      const subtotalByDate: Record<string, MetricCell> = {};
      years.forEach((yr) => {
        subtotalYtdByYear[yr] = emptyCell();
      });

      const brackets: BracketRowData[] = QTY_BRACKETS.map((br) => {
        const months = bMap.get(br)!;
        months.forEach((c, idx) => addCell(subtotalMonths[idx], c));

        const ytdByYear: Record<number, MetricCell> = {};
        const brYtdMap = ytdGroupMap.get(br)!;
        years.forEach((yr) => {
          ytdByYear[yr] = brYtdMap.get(yr) ?? emptyCell();
        });
        accumulateYearRecord(subtotalYtdByYear, ytdByYear);

        const byYearMonth: Record<string, MetricCell> = {};
        ymGroupMap.get(br)!.forEach((cell, ymKey) => {
          byYearMonth[ymKey] = cell;
        });
        accumulateRecord(subtotalByYearMonth, byYearMonth);

        const byDate: Record<string, MetricCell> = {};
        dtGroupMap.get(br)!.forEach((cell, dtKey) => {
          byDate[dtKey] = cell;
        });
        accumulateRecord(subtotalByDate, byDate);

        return {
          bracket: br,
          months,
          quarters: buildQuarters(months),
          ytd: buildYtd(months),
          ytdByYear,
          byYearMonth,
          byDate,
        };
      });

      subtotalMonths.forEach((c, idx) => addCell(grandTotalMonths[idx], c));
      accumulateYearRecord(grandTotalYtdByYear, subtotalYtdByYear);
      accumulateRecord(grandTotalByYearMonth, subtotalByYearMonth);
      accumulateRecord(grandTotalByDate, subtotalByDate);

      groups[grp] = {
        group: grp,
        subtotalMonths,
        subtotalQuarters: buildQuarters(subtotalMonths),
        subtotalYtd: buildYtd(subtotalMonths),
        subtotalYtdByYear,
        subtotalByYearMonth,
        subtotalByDate,
        brackets,
      };
    });

    const datesByMonthYear: Record<string, string[]> = {};
    datesByYmSet.forEach((dSet, ymKey) => {
      datesByMonthYear[ymKey] = Array.from(dSet).sort();
    });

    const pivot: QtyRangePivotResult = {
      year: selectedYear,
      years,
      datesByMonthYear,
      groups,
      grandTotalMonths,
      grandTotalQuarters: buildQuarters(grandTotalMonths),
      grandTotalYtd: buildYtd(grandTotalMonths),
      grandTotalYtdByYear,
      grandTotalByYearMonth,
      grandTotalByDate,
    };

    if (
      buildIndex &&
      dateIdxArr &&
      ymIdxArr &&
      yearIdxArr &&
      monthIdxArr &&
      grpIdxArr &&
      bracketIdxArr &&
      deptIdxArr &&
      subdeptIdxArr &&
      catIdxArr &&
      subcatIdxArr &&
      itemIdxArr &&
      isYtdArr &&
      isSelectedYearArr &&
      qtyArr &&
      nsArr &&
      gpArr
    ) {
      const index: QtyRangeHierarchyIndex = {
        selectedYear,
        years,
        length: writePos,
        dates,
        yms,
        depts,
        subdepts,
        categories,
        subcategories,
        items,
        dateIdx: dateIdxArr,
        ymIdx: ymIdxArr,
        yearIdx: yearIdxArr,
        monthIdx: monthIdxArr,
        grpIdx: grpIdxArr,
        bracketIdx: bracketIdxArr,
        deptIdx: deptIdxArr,
        subdeptIdx: subdeptIdxArr,
        catIdx: catIdxArr,
        subcatIdx: subcatIdxArr,
        itemIdx: itemIdxArr,
        isYtd: isYtdArr,
        isSelectedYear: isSelectedYearArr,
        qty: qtyArr,
        ns: nsArr,
        gp: gpArr,
      };
      return { pivot, index };
    }

    return { pivot };
  };

  const finalize = (): QtyRangePivotResult => buildResult(false).pivot;
  const finalizeWithIndex = (): { pivot: QtyRangePivotResult; index: QtyRangeHierarchyIndex } => {
    const res = buildResult(true);
    return { pivot: res.pivot, index: res.index! };
  };

  return { feedTransactions, finalize, finalizeWithIndex };
}

export function computeQtyRangePivot(
  params: QtyRangePivotParams & { transactions: Transaction[] }
): QtyRangePivotResult {
  const builder = createQtyRangePivotBuilder(params);
  builder.feedTransactions(params.transactions);
  return builder.finalize();
}

export function computeQtyRangePivotWithIndex(
  params: QtyRangePivotParams & { transactions: Transaction[] }
): { pivot: QtyRangePivotResult; index: QtyRangeHierarchyIndex } {
  const builder = createQtyRangePivotBuilder(params);
  builder.feedTransactions(params.transactions);
  return builder.finalizeWithIndex();
}

export function queryQtyRangeHierarchyChildren(
  index: QtyRangeHierarchyIndex,
  query: QtyRangeChildrenQuery
): QtyRangeHierarchyRow[] {
  const targetGrpIdx = query.group === 'KURMA' ? 0 : 1;
  const targetBracketIdx = QTY_BRACKETS.indexOf(query.bracket);
  if (targetBracketIdx < 0) return [];

  let targetLevel: QtyRangeHierarchyLevel = 'dept';
  if (query.dept !== undefined) targetLevel = 'subdept';
  if (query.subdept !== undefined) targetLevel = 'category';
  if (query.category !== undefined) targetLevel = 'subcategory';
  if (query.subcategory !== undefined) targetLevel = 'item';

  const filterDeptIdx = query.dept !== undefined ? index.depts.indexOf(query.dept) : -1;
  if (query.dept !== undefined && filterDeptIdx < 0) return [];

  const filterSubdeptIdx = query.subdept !== undefined ? index.subdepts.indexOf(query.subdept) : -1;
  if (query.subdept !== undefined && filterSubdeptIdx < 0) return [];

  const filterCatIdx = query.category !== undefined ? index.categories.indexOf(query.category) : -1;
  if (query.category !== undefined && filterCatIdx < 0) return [];

  const filterSubcatIdx =
    query.subcategory !== undefined ? index.subcategories.indexOf(query.subcategory) : -1;
  if (query.subcategory !== undefined && filterSubcatIdx < 0) return [];

  const targetArr =
    targetLevel === 'dept'
      ? index.deptIdx
      : targetLevel === 'subdept'
        ? index.subdeptIdx
        : targetLevel === 'category'
          ? index.catIdx
          : targetLevel === 'subcategory'
            ? index.subcatIdx
            : index.itemIdx;

  const targetLabels =
    targetLevel === 'dept'
      ? index.depts
      : targetLevel === 'subdept'
        ? index.subdepts
        : targetLevel === 'category'
          ? index.categories
          : targetLevel === 'subcategory'
            ? index.subcategories
            : index.items;

  interface ChildBucket {
    months: MetricCell[];
    ytdByYear: Record<number, MetricCell>;
    byYearMonth: Record<string, MetricCell>;
    byDate: Record<string, MetricCell>;
    totalCount: number;
  }

  const buckets = new Map<number, ChildBucket>();
  const {
    length,
    years,
    dates,
    yms,
    dateIdx,
    ymIdx,
    yearIdx,
    monthIdx,
    grpIdx,
    bracketIdx,
    deptIdx,
    subdeptIdx,
    catIdx,
    subcatIdx,
    isYtd,
    isSelectedYear,
    qty,
    ns,
    gp,
  } = index;

  const hasDept = filterDeptIdx >= 0;
  const hasSubdept = filterSubdeptIdx >= 0;
  const hasCat = filterCatIdx >= 0;
  const hasSubcat = filterSubcatIdx >= 0;

  for (let i = 0; i < length; i++) {
    if (grpIdx[i] !== targetGrpIdx) continue;
    if (bracketIdx[i] !== targetBracketIdx) continue;
    if (hasDept && deptIdx[i] !== filterDeptIdx) continue;
    if (hasSubdept && subdeptIdx[i] !== filterSubdeptIdx) continue;
    if (hasCat && catIdx[i] !== filterCatIdx) continue;
    if (hasSubcat && subcatIdx[i] !== filterSubcatIdx) continue;

    const childId = targetArr[i];
    let b = buckets.get(childId);
    if (!b) {
      const ytdByYear: Record<number, MetricCell> = {};
      for (let y = 0; y < years.length; y++) {
        ytdByYear[years[y]] = emptyCell();
      }
      b = {
        months: Array.from({ length: 12 }, () => emptyCell()),
        ytdByYear,
        byYearMonth: {},
        byDate: {},
        totalCount: 0,
      };
      buckets.set(childId, b);
    }

    const q = qty[i];
    const nVal = ns[i];
    const gVal = gp[i];
    b.totalCount += 1;

    if (isSelectedYear[i] === 1) {
      const mCell = b.months[monthIdx[i]];
      mCell.count += 1;
      mCell.qty += q;
      mCell.ns += nVal;
      mCell.gp += gVal;
    }

    if (isYtd[i] === 1) {
      const yr = years[yearIdx[i]];
      let yCell = b.ytdByYear[yr];
      if (!yCell) {
        yCell = emptyCell();
        b.ytdByYear[yr] = yCell;
      }
      yCell.count += 1;
      yCell.qty += q;
      yCell.ns += nVal;
      yCell.gp += gVal;
    }

    const ymKey = yms[ymIdx[i]];
    let ymCell = b.byYearMonth[ymKey];
    if (!ymCell) {
      ymCell = emptyCell();
      b.byYearMonth[ymKey] = ymCell;
    }
    ymCell.count += 1;
    ymCell.qty += q;
    ymCell.ns += nVal;
    ymCell.gp += gVal;

    const dtKey = dates[dateIdx[i]];
    let dtCell = b.byDate[dtKey];
    if (!dtCell) {
      dtCell = emptyCell();
      b.byDate[dtKey] = dtCell;
    }
    dtCell.count += 1;
    dtCell.qty += q;
    dtCell.ns += nVal;
    dtCell.gp += gVal;
  }

  const rows: QtyRangeHierarchyRow[] = [];
  buckets.forEach((b, childId) => {
    const label = targetLabels[childId] ?? 'Lainnya';
    const childQuery: QtyRangeChildrenQuery = {
      ...query,
      ...(targetLevel === 'dept' ? { dept: label } : {}),
      ...(targetLevel === 'subdept' ? { subdept: label } : {}),
      ...(targetLevel === 'category' ? { category: label } : {}),
      ...(targetLevel === 'subcategory' ? { subcategory: label } : {}),
    };
    const key =
      targetLevel === 'item'
        ? `${makeQtyRangeNodeKey(query)}||i:${label}`
        : makeQtyRangeNodeKey(childQuery);

    const ytd = emptyCell();
    b.months.forEach((c) => addCell(ytd, c));

    rows.push({
      key,
      level: targetLevel,
      label,
      hasChildren: targetLevel !== 'item',
      months: b.months,
      ytd,
      ytdByYear: b.ytdByYear,
      byYearMonth: b.byYearMonth,
      byDate: b.byDate,
    });
  });

  rows.sort((a, b) => {
    const aYtd = a.ytd.count;
    const bYtd = b.ytd.count;
    if (bYtd !== aYtd) return bYtd - aYtd;
    const aAll = Object.values(a.byYearMonth).reduce((s, c) => s + c.count, 0);
    const bAll = Object.values(b.byYearMonth).reduce((s, c) => s + c.count, 0);
    if (bAll !== aAll) return bAll - aAll;
    return a.label.localeCompare(b.label, 'id');
  });

  return rows;
}

export type QtyRangeLeafColumn =
  | {
      kind: 'month-collapsed';
      key: string;
      monthIdx: number;
      year: number;
      ymKey: string;
    }
  | {
      kind: 'year-collapsed';
      key: string;
      monthIdx: number;
      year: number;
      ymKey: string;
    }
  | {
      kind: 'date';
      key: string;
      monthIdx: number;
      year: number;
      ymKey: string;
      dateISO: string;
      label: string;
    }
  | {
      kind: 'year-total';
      key: string;
      monthIdx: number;
      year: number;
      ymKey: string;
      label: string;
    };

export interface QtyRangeYtdColumn {
  key: string;
  year: number;
  label: string;
}

export function buildVisibleQtyRangeColumns(
  pivot: QtyRangePivotResult,
  expandedMonths: Record<number, boolean>,
  expandedMonthYears: Record<string, boolean>,
  expandedYtd = true
): {
  leafColumns: QtyRangeLeafColumn[];
  ytdColumns: QtyRangeYtdColumn[];
  ytdSpan: number;
  anyMonthExpanded: boolean;
  anyLevel2Visible: boolean;
  anyYearExpanded: boolean;
  headerRowCount: 1 | 2 | 3;
  monthSpans: number[]; // 12 entries
  yearSpansByYm: Record<string, number>;
} {
  const years = pivot.years && pivot.years.length > 0 ? pivot.years : [pivot.year];
  const leafColumns: QtyRangeLeafColumn[] = [];
  const monthSpans: number[] = [];
  const yearSpansByYm: Record<string, number> = {};
  let anyMonthExpanded = false;
  let anyYearExpanded = false;

  for (let mIdx = 0; mIdx < 12; mIdx++) {
    const isMonthOpen = Boolean(expandedMonths[mIdx]);
    if (!isMonthOpen) {
      const ymKey = makeMonthYearKey(pivot.year, mIdx);
      leafColumns.push({
        kind: 'month-collapsed',
        key: `m-${mIdx}`,
        monthIdx: mIdx,
        year: pivot.year,
        ymKey,
      });
      monthSpans.push(1);
      continue;
    }

    anyMonthExpanded = true;
    let mSpan = 0;
    for (let yIdx = 0; yIdx < years.length; yIdx++) {
      const yr = years[yIdx];
      const ymKey = makeMonthYearKey(yr, mIdx);
      const dates = pivot.datesByMonthYear?.[ymKey] ?? [];
      const isYrOpen = Boolean(expandedMonthYears[ymKey]) && dates.length > 0;

      if (!isYrOpen) {
        leafColumns.push({
          kind: 'year-collapsed',
          key: `my-${ymKey}`,
          monthIdx: mIdx,
          year: yr,
          ymKey,
        });
        yearSpansByYm[ymKey] = 1;
        mSpan += 1;
      } else {
        anyYearExpanded = true;
        for (let dIdx = 0; dIdx < dates.length; dIdx++) {
          const dateISO = dates[dIdx];
          leafColumns.push({
            kind: 'date',
            key: `d-${dateISO}`,
            monthIdx: mIdx,
            year: yr,
            ymKey,
            dateISO,
            label: formatCompactDateLabel(dateISO),
          });
        }
        leafColumns.push({
          kind: 'year-total',
          key: `yt-${ymKey}`,
          monthIdx: mIdx,
          year: yr,
          ymKey,
          label: `${yr} Total`,
        });
        const ySpan = dates.length + 1;
        yearSpansByYm[ymKey] = ySpan;
        mSpan += ySpan;
      }
    }
    monthSpans.push(Math.max(1, mSpan));
  }

  const ytdColumns: QtyRangeYtdColumn[] = expandedYtd
    ? years.map((yr) => ({ key: `ytd-${yr}`, year: yr, label: String(yr) }))
    : [{ key: `ytd-collapsed-${pivot.year}`, year: pivot.year, label: String(pivot.year) }];
  const ytdSpan = ytdColumns.length;
  const anyLevel2Visible = anyMonthExpanded || expandedYtd;
  const headerRowCount: 1 | 2 | 3 = anyYearExpanded ? 3 : anyLevel2Visible ? 2 : 1;
  return {
    leafColumns,
    ytdColumns,
    ytdSpan,
    anyMonthExpanded,
    anyLevel2Visible,
    anyYearExpanded,
    headerRowCount,
    monthSpans,
    yearSpansByYm,
  };
}

export function resolveLeafMetricCell(
  col: QtyRangeLeafColumn,
  row: {
    months: MetricCell[];
    byYearMonth?: Record<string, MetricCell>;
    byDate?: Record<string, MetricCell>;
  }
): MetricCell {
  if (col.kind === 'date') {
    return row.byDate?.[col.dateISO] ?? EMPTY_METRIC_CELL;
  }
  if (col.kind === 'month-collapsed') {
    return row.months[col.monthIdx] ?? row.byYearMonth?.[col.ymKey] ?? EMPTY_METRIC_CELL;
  }
  return row.byYearMonth?.[col.ymKey] ?? EMPTY_METRIC_CELL;
}

export function resolveYtdMetricCell(
  year: number,
  selectedYear: number,
  row: {
    ytd: MetricCell;
    ytdByYear?: Record<number, MetricCell>;
  }
): MetricCell {
  if (row.ytdByYear && row.ytdByYear[year]) {
    return row.ytdByYear[year];
  }
  return year === selectedYear ? row.ytd : EMPTY_METRIC_CELL;
}

export function exportQtyRangeToExcel(params: {
  pivot: QtyRangePivotResult;
  branchLabel: string;
  displayUnit: DisplayUnit;
  brandName: string;
  periodNote?: string;
  expandedMonths?: Record<number, boolean>;
  expandedMonthYears?: Record<string, boolean>;
  expandedYtd?: boolean;
  expandedNodes?: Record<string, boolean>;
  childrenByParentKey?: Record<string, QtyRangeHierarchyRow[]>;
}): void {
  const {
    pivot,
    branchLabel,
    displayUnit,
    brandName,
    periodNote,
    expandedMonths = {},
    expandedMonthYears = {},
    expandedYtd = true,
    expandedNodes = {},
    childrenByParentKey = {},
  } = params;
  const aoa: Array<Array<string | number>> = [];
  const merges: XLSX.Range[] = [];

  const unitHint =
    displayUnit === 'billion'
      ? 'Miliyaran (M)'
      : displayUnit === 'million'
        ? 'Jutaan (Jt)'
        : 'Rupiah Penuh (Rp)';

  aoa.push([`${brandName} — Analisis Range QTY (${pivot.year})`]);
  aoa.push([
    `Outlet: ${branchLabel} | Satuan Finansial (Net Sales & Gross Profit): ${unitHint}${periodNote ? ` | ${periodNote}` : ''}`,
  ]);
  aoa.push([]);

  type MetricMode = 'count' | 'ns' | 'gp' | 'gm';

  const tables: Array<{ title: string; mode: MetricMode }> = [
    { title: 'Tabel 1: Count of Item', mode: 'count' },
    { title: 'Tabel 2: Net Sales', mode: 'ns' },
    { title: 'Tabel 3: Gross Profit', mode: 'gp' },
    { title: 'Tabel 4: Gross Margin % (GM%)', mode: 'gm' },
  ];

  const formatCellForExcel = (cell: MetricCell, mode: MetricMode): string | number => {
    if (mode === 'count') return Math.round(cell.count ?? cell.qty);
    if (mode === 'gm') {
      const gm = calcCellGmPct(cell);
      return gm === null ? '-' : `${gm.toFixed(2).replace('.', ',')}%`;
    }
    const rawVal = mode === 'ns' ? cell.ns : cell.gp;
    if (displayUnit === 'billion') return Number((rawVal / 1_000_000_000).toFixed(2));
    if (displayUnit === 'million') return Number((rawVal / 1_000_000).toFixed(2));
    return Math.round(rawVal);
  };

  const layout = buildVisibleQtyRangeColumns(
    pivot,
    expandedMonths,
    expandedMonthYears,
    expandedYtd
  );
  const {
    leafColumns,
    ytdColumns,
    ytdSpan,
    anyLevel2Visible,
    anyYearExpanded,
    headerRowCount,
    monthSpans,
    yearSpansByYm,
  } = layout;
  const years = pivot.years && pivot.years.length > 0 ? pivot.years : [pivot.year];
  const totalCols = 1 + leafColumns.length + ytdSpan;
  const ytdStartColIdx = 1 + leafColumns.length;

  const pushTable = (title: string, mode: MetricMode) => {
    const titleRowIdx = aoa.length;
    aoa.push([title]);
    merges.push({ s: { r: titleRowIdx, c: 0 }, e: { r: titleRowIdx, c: totalCols - 1 } });

    const h1Idx = aoa.length;
    const h1: string[] = Array(totalCols).fill('');
    const h2: string[] = Array(totalCols).fill('');
    const h3: string[] = Array(totalCols).fill('');

    h1[0] = 'Row Labels';
    h1[ytdStartColIdx] = 'Total (YTD)';

    let colCursor = 1;
    for (let mIdx = 0; mIdx < 12; mIdx++) {
      const mSpan = monthSpans[mIdx];
      const mStart = colCursor;
      h1[mStart] = MONTH_SHORT_EN[mIdx];

      if (!expandedMonths[mIdx]) {
        if (headerRowCount > 1) {
          merges.push({ s: { r: h1Idx, c: mStart }, e: { r: h1Idx + headerRowCount - 1, c: mStart } });
        }
        colCursor += 1;
        continue;
      }

      if (mSpan > 1) {
        merges.push({ s: { r: h1Idx, c: mStart }, e: { r: h1Idx, c: mStart + mSpan - 1 } });
      }

      for (let yIdx = 0; yIdx < years.length; yIdx++) {
        const yr = years[yIdx];
        const ymKey = makeMonthYearKey(yr, mIdx);
        const ySpan = yearSpansByYm[ymKey] ?? 1;
        const yStart = colCursor;
        const dates = pivot.datesByMonthYear?.[ymKey] ?? [];
        const isYrOpen = Boolean(expandedMonthYears[ymKey]) && dates.length > 0;

        h2[yStart] = String(yr);
        if (!isYrOpen) {
          if (anyYearExpanded) {
            merges.push({ s: { r: h1Idx + 1, c: yStart }, e: { r: h1Idx + 2, c: yStart } });
          }
          colCursor += 1;
        } else {
          if (ySpan > 1) {
            merges.push({ s: { r: h1Idx + 1, c: yStart }, e: { r: h1Idx + 1, c: yStart + ySpan - 1 } });
          }
          for (let dIdx = 0; dIdx < dates.length; dIdx++) {
            h3[yStart + dIdx] = formatCompactDateLabel(dates[dIdx]);
          }
          h3[yStart + dates.length] = `${yr} Total`;
          colCursor += ySpan;
        }
      }
    }

    // Total (YTD) header merges (mirrors month expand behavior for 3 years)
    if (!expandedYtd) {
      if (headerRowCount > 1) {
        merges.push({
          s: { r: h1Idx, c: ytdStartColIdx },
          e: { r: h1Idx + headerRowCount - 1, c: ytdStartColIdx },
        });
      }
    } else {
      if (ytdSpan > 1) {
        merges.push({
          s: { r: h1Idx, c: ytdStartColIdx },
          e: { r: h1Idx, c: ytdStartColIdx + ytdSpan - 1 },
        });
      }
      ytdColumns.forEach((yc, idx) => {
        const cIdx = ytdStartColIdx + idx;
        h2[cIdx] = yc.label;
        if (anyYearExpanded) {
          merges.push({ s: { r: h1Idx + 1, c: cIdx }, e: { r: h1Idx + 2, c: cIdx } });
        }
      });
    }

    aoa.push(h1);
    if (anyLevel2Visible) aoa.push(h2);
    if (anyYearExpanded) aoa.push(h3);

    if (headerRowCount > 1) {
      merges.push({ s: { r: h1Idx, c: 0 }, e: { r: h1Idx + headerRowCount - 1, c: 0 } });
    }

    const pushDataRow = (
      label: string,
      rowSrc: {
        months: MetricCell[];
        byYearMonth?: Record<string, MetricCell>;
        byDate?: Record<string, MetricCell>;
      },
      ytdSrc: {
        ytd: MetricCell;
        ytdByYear?: Record<number, MetricCell>;
      }
    ) => {
      const row: Array<string | number> = [label];
      for (let i = 0; i < leafColumns.length; i++) {
        const cell = resolveLeafMetricCell(leafColumns[i], rowSrc);
        row.push(formatCellForExcel(cell, mode));
      }
      for (let i = 0; i < ytdColumns.length; i++) {
        const cell = resolveYtdMetricCell(ytdColumns[i].year, pivot.year, ytdSrc);
        row.push(formatCellForExcel(cell, mode));
      }
      aoa.push(row);
    };

    QTY_GROUPS.forEach((grpId) => {
      const grp = pivot.groups[grpId];
      pushDataRow(
        grp.group,
        {
          months: grp.subtotalMonths,
          byYearMonth: grp.subtotalByYearMonth,
          byDate: grp.subtotalByDate,
        },
        {
          ytd: grp.subtotalYtd,
          ytdByYear: grp.subtotalYtdByYear,
        }
      );
      const pushExpandedChildren = (parentKey: string, depth: number) => {
        if (!expandedNodes[parentKey]) return;
        const kids = childrenByParentKey[parentKey];
        if (!Array.isArray(kids) || kids.length === 0) return;
        const indent = '   '.repeat(depth);
        kids.forEach((child) => {
          pushDataRow(
            `${indent}${child.label}`,
            {
              months: child.months,
              byYearMonth: child.byYearMonth,
              byDate: child.byDate,
            },
            {
              ytd: child.ytd,
              ytdByYear: child.ytdByYear,
            }
          );
          if (child.hasChildren) {
            pushExpandedChildren(child.key, depth + 1);
          }
        });
      };

      grp.brackets.forEach((br) => {
        pushDataRow(
          `   ${br.bracket}`,
          {
            months: br.months,
            byYearMonth: br.byYearMonth,
            byDate: br.byDate,
          },
          {
            ytd: br.ytd,
            ytdByYear: br.ytdByYear,
          }
        );
        const brKey = makeQtyRangeNodeKey({ group: grpId, bracket: br.bracket });
        pushExpandedChildren(brKey, 2);
      });
    });

    pushDataRow(
      'Grand Total',
      {
        months: pivot.grandTotalMonths,
        byYearMonth: pivot.grandTotalByYearMonth,
        byDate: pivot.grandTotalByDate,
      },
      {
        ytd: pivot.grandTotalYtd,
        ytdByYear: pivot.grandTotalYtdByYear,
      }
    );
    aoa.push([]);
  };

  tables.forEach((t) => pushTable(t.title, t.mode));

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 22 },
    ...Array.from({ length: leafColumns.length }, () => ({ wch: 13 })),
    ...Array.from({ length: ytdSpan }, () => ({ wch: 14 })),
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Range_QTY_${pivot.year}`);
  XLSX.writeFile(wb, `Analisis-Range-QTY-${pivot.year}.xlsx`);
}

export function formatPivotMetricCell(
  cell: MetricCell,
  mode: 'count' | 'qty' | 'ns' | 'gp' | 'gm',
  unit: DisplayUnit
): string {
  if (mode === 'count') {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.round(cell.count ?? cell.qty));
  }
  if (mode === 'qty') {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.round(cell.qty));
  }
  if (mode === 'gm') {
    const gm = calcCellGmPct(cell);
    if (gm === null) return '-';
    return `${new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(gm)}%`;
  }
  const val = mode === 'ns' ? cell.ns : cell.gp;
  return formatReportAmount(val, unit);
}
