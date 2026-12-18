import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownRight,
  ArrowUpRight,
  Calendar,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Filter,
  ListFilter,
  Minus,
  Percent,
  Plus,
  RefreshCw,
  Store,
  TrendingUp,
  Wallet,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { WorkspaceFilterBar } from '../common/WorkspaceFilterBar';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import {
  SingleCalendarRangePicker,
  extractMonthsInRange,
  monthYearToRangeISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { apiFetch } from '../../lib/apiClient';
import { DisplayUnit } from '../../types/retail';
import {
  formatDateID,
  formatIDR,
  formatMillionIDR,
  formatNumber,
  formatPercent,
  formatReportAmount,
} from '../../utils/formatters';
import { formatBranchSelectionLabel } from '../../utils/branchFilter';
import {
  DualPeriodMetric,
  GM_LEVEL_LABELS,
  GM_MONTH_OPTIONS,
  GmDetailAggregatedRow,
  GmDetailItemRecord,
  GmDetailLevel,
  GmDetailMonthColumn,
  GmDisplayMetric,
  GmKeterangan,
  GmStatusFilter,
  GmTreeNode,
  PeriodCalendarStructure,
  PeriodMetric,
  ReportGmDetailPeriodResult,
  ReportGmFilters,
  ReportGmModel,
  VisiblePeriodColumn,
  buildReportGmDetailItemsForPeriod,
  buildReportGmDetailTable,
  buildReportGmModel,
  buildVisiblePeriodColumns,
  computeContribPct,
  computeMetricContribPct,
  exportReportGmToCSV,
  exportReportGmToXLSX,
} from '../../utils/reportGmCalc';
import {
  GroupGmBudgetMap,
  TagProductRule,
  hydrateTagProductRulesFromApi,
  readGroupGmBudgets,
  readTagProductRules,
} from '../../utils/tagProductRules';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';

type GmDetailFilterKey = 'group' | 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

const DETAIL_FILTER_ORDER: GmDetailFilterKey[] = [
  'group',
  'dept',
  'subdept',
  'category',
  'subcategory',
  'item',
];

const DETAIL_FILTER_DEFS: Array<{
  key: GmDetailFilterKey;
  label: string;
  shortLabel: string;
  widthClass: string;
}> = [
  { key: 'group', label: 'Group', shortLabel: 'Group', widthClass: 'w-64' },
  { key: 'dept', label: 'Department', shortLabel: 'Dept', widthClass: 'w-72' },
  { key: 'subdept', label: 'Subdepartment', shortLabel: 'Subdept', widthClass: 'w-72' },
  { key: 'category', label: 'Category', shortLabel: 'Category', widthClass: 'w-72' },
  { key: 'subcategory', label: 'Subcategory', shortLabel: 'Subcategory', widthClass: 'w-72' },
  { key: 'item', label: 'Item', shortLabel: 'Item', widthClass: 'w-80' },
];

const INITIAL_CHILD_SLICE = 60;
const CHILD_SLICE_STEP = 80;
const INITIAL_DETAIL_ROWS = 100;
const DETAIL_ROWS_STEP = 100;

const DISPLAY_METRIC_OPTIONS: Array<{ id: GmDisplayMetric; label: string }> = [
  { id: 'qty', label: 'QTY' },
  { id: 'ns', label: 'NS' },
  { id: 'gp', label: 'GP' },
  { id: 'gm', label: 'GM%' },
];

type DetailTreeLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

interface DetailHierarchyNode {
  id: string;
  level: DetailTreeLevel;
  depth: number; // 0: dept, 1: subdept, 2: category, 3: subcategory, 4: item
  label: string;
  itemCode?: string;
  tag?: string;
  groupName: string;
  total: DualPeriodMetric;
  byMonth: Record<string, DualPeriodMetric>;
  budgetPct: number;
  keterangan: GmKeterangan;
  itemCount: number;
  children: DetailHierarchyNode[];
}

interface FlatDetailTreeRow {
  type: 'node' | 'load-more';
  key: string;
  node?: DetailHierarchyNode;
  parentId?: string;
  depth: number;
  remainingCount?: number;
}

const DETAIL_CHILD_UNIT_LABEL: Record<Exclude<DetailTreeLevel, 'item'>, string> = {
  dept: 'subdept',
  subdept: 'cat',
  category: 'subcat',
  subcategory: 'item',
};

function buildDetailHierarchyTree(
  itemRows: GmDetailAggregatedRow[],
  fallbackBudget: number
): DetailHierarchyNode[] {
  interface MutableNode {
    id: string;
    level: DetailTreeLevel;
    depth: number;
    label: string;
    itemCode?: string;
    tag?: string;
    tyQty: number;
    tyNs: number;
    tyGp: number;
    lyQty: number;
    lyNs: number;
    lyGp: number;
    byMonth: Map<
      string,
      { tyQty: number; tyNs: number; tyGp: number; lyQty: number; lyNs: number; lyGp: number }
    >;
    groupScore: Map<string, number>;
    wBudgetNum: number;
    wBudgetDen: number;
    fBudgetSum: number;
    fBudgetCnt: number;
    itemCount: number;
    childrenMap: Map<string, MutableNode>;
  }

  const makeNode = (
    id: string,
    level: DetailTreeLevel,
    depth: number,
    label: string,
    itemCode?: string,
    tag?: string
  ): MutableNode => ({
    id,
    level,
    depth,
    label,
    itemCode,
    tag,
    tyQty: 0,
    tyNs: 0,
    tyGp: 0,
    lyQty: 0,
    lyNs: 0,
    lyGp: 0,
    byMonth: new Map(),
    groupScore: new Map(),
    wBudgetNum: 0,
    wBudgetDen: 0,
    fBudgetSum: 0,
    fBudgetCnt: 0,
    itemCount: 0,
    childrenMap: new Map(),
  });

  const accumulate = (target: MutableNode, row: GmDetailAggregatedRow) => {
    target.tyQty += row.total.ty.qty;
    target.tyNs += row.total.ty.ns;
    target.tyGp += row.total.ty.gp;
    target.lyQty += row.total.ly.qty;
    target.lyNs += row.total.ly.ns;
    target.lyGp += row.total.ly.gp;
    target.itemCount += 1;

    if (row.total.ty.ns > 0) {
      target.wBudgetNum += row.total.ty.ns * row.budgetPct;
      target.wBudgetDen += row.total.ty.ns;
    }
    target.fBudgetSum += row.budgetPct;
    target.fBudgetCnt += 1;

    const cleanGroup = row.groupName || 'LAINNYA';
    const prevScore = target.groupScore.get(cleanGroup) ?? 0;
    target.groupScore.set(
      cleanGroup,
      prevScore + Math.max(0, row.total.ty.ns) + Math.max(0, row.total.ly.ns) * 0.001
    );

    if (row.byMonth) {
      const mKeys = Object.keys(row.byMonth);
      for (let i = 0; i < mKeys.length; i++) {
        const mc = mKeys[i];
        const src = row.byMonth[mc];
        let dest = target.byMonth.get(mc);
        if (!dest) {
          dest = { tyQty: 0, tyNs: 0, tyGp: 0, lyQty: 0, lyNs: 0, lyGp: 0 };
          target.byMonth.set(mc, dest);
        }
        dest.tyQty += src.ty.qty;
        dest.tyNs += src.ty.ns;
        dest.tyGp += src.ty.gp;
        dest.lyQty += src.ly.qty;
        dest.lyNs += src.ly.ns;
        dest.lyGp += src.ly.gp;
      }
    }
  };

  const deptMap = new Map<string, MutableNode>();

  for (let i = 0; i < itemRows.length; i++) {
    const row = itemRows[i];
    const deptLabel = (row.dept || 'TANPA DEPARTMENT').trim();
    const subdeptLabel = (row.subdept || 'TANPA SUBDEPT').trim();
    const catLabel = (row.category || 'TANPA CATEGORY').trim();
    const subcatLabel = (row.subcategory || 'TANPA SUBCATEGORY').trim();

    const dId = `d:${deptLabel}`;
    let dNode = deptMap.get(dId);
    if (!dNode) {
      dNode = makeNode(dId, 'dept', 0, deptLabel);
      deptMap.set(dId, dNode);
    }
    accumulate(dNode, row);

    const sdId = `${dId}>sd:${subdeptLabel}`;
    let sdNode = dNode.childrenMap.get(sdId);
    if (!sdNode) {
      sdNode = makeNode(sdId, 'subdept', 1, subdeptLabel);
      dNode.childrenMap.set(sdId, sdNode);
    }
    accumulate(sdNode, row);

    const cId = `${sdId}>c:${catLabel}`;
    let cNode = sdNode.childrenMap.get(cId);
    if (!cNode) {
      cNode = makeNode(cId, 'category', 2, catLabel);
      sdNode.childrenMap.set(cId, cNode);
    }
    accumulate(cNode, row);

    const scId = `${cId}>sc:${subcatLabel}`;
    let scNode = cNode.childrenMap.get(scId);
    if (!scNode) {
      scNode = makeNode(scId, 'subcategory', 3, subcatLabel);
      cNode.childrenMap.set(scId, scNode);
    }
    accumulate(scNode, row);

    const itId = `${scId}>i:${row.key}`;
    let itNode = scNode.childrenMap.get(itId);
    if (!itNode) {
      itNode = makeNode(itId, 'item', 4, row.label, row.itemCode, row.tag);
      scNode.childrenMap.set(itId, itNode);
    }
    accumulate(itNode, row);
  }

  const finalize = (m: MutableNode): DetailHierarchyNode => {
    const tyGmPct = Math.abs(m.tyNs) > 1e-6 ? (m.tyGp / m.tyNs) * 100 : 0;
    const lyGmPct = Math.abs(m.lyNs) > 1e-6 ? (m.lyGp / m.lyNs) * 100 : 0;
    const total: DualPeriodMetric = {
      ty: { qty: m.tyQty, ns: m.tyNs, gp: m.tyGp, gmPct: tyGmPct },
      ly: { qty: m.lyQty, ns: m.lyNs, gp: m.lyGp, gmPct: lyGmPct },
    };

    const byMonth: Record<string, DualPeriodMetric> = {};
    m.byMonth.forEach((v, mc) => {
      byMonth[mc] = {
        ty: {
          qty: v.tyQty,
          ns: v.tyNs,
          gp: v.tyGp,
          gmPct: Math.abs(v.tyNs) > 1e-6 ? (v.tyGp / v.tyNs) * 100 : 0,
        },
        ly: {
          qty: v.lyQty,
          ns: v.lyNs,
          gp: v.lyGp,
          gmPct: Math.abs(v.lyNs) > 1e-6 ? (v.lyGp / v.lyNs) * 100 : 0,
        },
      };
    });

    const budgetPct =
      m.wBudgetDen > 0
        ? m.wBudgetNum / m.wBudgetDen
        : m.fBudgetCnt > 0
          ? m.fBudgetSum / m.fBudgetCnt
          : fallbackBudget;

    let dominantGroup = 'LAINNYA';
    if (m.groupScore.size === 1) {
      dominantGroup = Array.from(m.groupScore.keys())[0];
    } else if (m.groupScore.size > 1) {
      let best = -1;
      m.groupScore.forEach((sc, gn) => {
        if (sc > best) {
          best = sc;
          dominantGroup = gn;
        }
      });
      if (m.level !== 'item') {
        dominantGroup = `${dominantGroup} (+${m.groupScore.size - 1})`;
      }
    }

    const keterangan: GmKeterangan =
      Math.abs(m.tyNs) <= 1e-6
        ? '-'
        : tyGmPct + 1e-6 >= budgetPct
          ? 'OK'
          : 'UNDER TARGET';

    const children = Array.from(m.childrenMap.values())
      .map(finalize)
      .sort((a, b) => {
        if (Math.abs(b.total.ty.ns - a.total.ty.ns) > 0.01) {
          return b.total.ty.ns - a.total.ty.ns;
        }
        if (Math.abs(b.total.ly.ns - a.total.ly.ns) > 0.01) {
          return b.total.ly.ns - a.total.ly.ns;
        }
        return a.label.localeCompare(b.label, 'id');
      });

    return {
      id: m.id,
      level: m.level,
      depth: m.depth,
      label: m.label,
      itemCode: m.itemCode,
      tag: m.tag,
      groupName: dominantGroup,
      total,
      byMonth,
      budgetPct,
      keterangan,
      itemCount: m.itemCount,
      children,
    };
  };

  return Array.from(deptMap.values())
    .map(finalize)
    .sort((a, b) => {
      if (Math.abs(b.total.ty.ns - a.total.ty.ns) > 0.01) {
        return b.total.ty.ns - a.total.ty.ns;
      }
      if (Math.abs(b.total.ly.ns - a.total.ly.ns) > 0.01) {
        return b.total.ly.ns - a.total.ly.ns;
      }
      return a.label.localeCompare(b.label, 'id');
    });
}

interface FlatDisplayRow {
  type: 'node' | 'load-more';
  key: string;
  node?: GmTreeNode;
  parentId?: string;
  depth: number;
  remainingCount?: number;
}

function getPeriodDual(node: GmTreeNode, colKey: string): DualPeriodMetric {
  if (colKey === 'Y') return node.total;
  return (
    node.byPeriod[colKey] ?? {
      ty: { qty: 0, ns: 0, gp: 0, gmPct: 0 },
      ly: { qty: 0, ns: 0, gp: 0, gmPct: 0 },
    }
  );
}

function formatNsCell(amount: number, unit: DisplayUnit): string {
  if (Math.abs(amount) < 0.01) return '-';
  return formatReportAmount(amount, unit);
}

function formatQtyCell(qty: number): string {
  if (Math.abs(qty) < 1e-6) return '-';
  return formatNumber(qty, 0);
}

function formatGmCell(gmPct: number, hasData: boolean): string {
  if (!hasData) return '-';
  return formatPercent(gmPct, false, 2);
}

function formatContribCell(pct: number, hasData: boolean): string {
  if (!hasData || Math.abs(pct) < 1e-6) return '-';
  return `${pct.toFixed(1).replace('.', ',')}%`;
}

function hasMetricData(m: PeriodMetric, metric: GmDisplayMetric): boolean {
  if (metric === 'qty') return Math.abs(m.qty) > 1e-6;
  if (metric === 'gp') return Math.abs(m.gp) > 1e-6 || Math.abs(m.ns) > 1e-6;
  return Math.abs(m.ns) > 1e-6;
}

function formatSelectedMetricCell(
  m: PeriodMetric,
  metric: GmDisplayMetric,
  unit: DisplayUnit,
  hasData: boolean
): string {
  if (!hasData) return '-';
  if (metric === 'qty') return formatQtyCell(m.qty);
  if (metric === 'ns') return formatNsCell(m.ns, unit);
  if (metric === 'gp') return formatNsCell(m.gp, unit);
  return formatGmCell(m.gmPct, hasData);
}

function getSelectedMetricLabel(metric: GmDisplayMetric): string {
  if (metric === 'qty') return 'QTY';
  if (metric === 'ns') return 'NS';
  if (metric === 'gp') return 'GP';
  return 'GM%';
}

function getPeriodHeaderBg(level: VisiblePeriodColumn['level']): string {
  if (level === 'year') return 'bg-[#D2C8A5] dark:bg-slate-700/90';
  if (level === 'qtr') return 'bg-[#DDD5B8] dark:bg-slate-800';
  if (level === 'month') return 'bg-[#E5DEC5] dark:bg-slate-800/80';
  return 'bg-[#ECE6D2] dark:bg-slate-900/90';
}

function calcGrowthPct(curr: number, prev: number): number | null {
  if (!Number.isFinite(prev) || Math.abs(prev) < 1e-6) return null;
  return ((curr - prev) / Math.abs(prev)) * 100;
}

function renderKeteranganBadge(ket: GmKeterangan) {
  if (ket === 'OK') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-100/90 text-emerald-800 border border-emerald-300/80 dark:bg-emerald-950/70 dark:text-emerald-300 dark:border-emerald-800 whitespace-nowrap">
        <CheckCircle2 className="w-3 h-3 shrink-0" />
        OK
      </span>
    );
  }
  if (ket === 'UNDER TARGET') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-100/90 text-rose-800 border border-rose-300/80 dark:bg-rose-950/70 dark:text-rose-300 dark:border-rose-800 whitespace-nowrap">
        <AlertTriangle className="w-3 h-3 shrink-0" />
        UNDER TARGET
      </span>
    );
  }
  return <span className="text-xs text-slate-400 dark:text-slate-600">-</span>;
}

interface GmMatrixTableProps {
  nodes: GmTreeNode[];
  grandTotal: GmTreeNode;
  primaryColumnHeader: string;
  tyYear: number;
  lyYear: number;
  visibleColumns: VisiblePeriodColumn[];
  selectedMetric: GmDisplayMetric;
  expandedNodeIds: Set<string>;
  visibleChildLimit: Record<string, number>;
  unit: DisplayUnit;
  onToggleNode: (nodeId: string) => void;
  onLoadMoreChildren: (parentId: string) => void;
  onTogglePeriodColumn: (col: VisiblePeriodColumn) => void;
  emptyMessage: string;
}

const GmHierarchyMatrixTable: React.FC<GmMatrixTableProps> = ({
  nodes,
  grandTotal,
  primaryColumnHeader,
  tyYear,
  lyYear,
  visibleColumns,
  selectedMetric,
  expandedNodeIds,
  visibleChildLimit,
  unit,
  onToggleNode,
  onLoadMoreChildren,
  onTogglePeriodColumn,
  emptyMessage,
}) => {
  const effectiveInitialChildSlice = visibleColumns.length > 60 ? 25 : INITIAL_CHILD_SLICE;

  const flatRows = useMemo<FlatDisplayRow[]>(() => {
    const out: FlatDisplayRow[] = [];
    const walk = (list: GmTreeNode[], parentId?: string) => {
      const limit = parentId
        ? (visibleChildLimit[parentId] ?? effectiveInitialChildSlice)
        : list.length;
      const sliced = list.slice(0, limit);
      for (const n of sliced) {
        out.push({ type: 'node', key: n.id, node: n, depth: n.depth });
        if (n.children.length > 0 && expandedNodeIds.has(n.id)) {
          walk(n.children, n.id);
        }
      }
      if (parentId && list.length > limit) {
        out.push({
          type: 'load-more',
          key: `more:${parentId}`,
          parentId,
          depth: sliced[0]?.depth ?? 1,
          remainingCount: list.length - limit,
        });
      }
    };
    walk(nodes);
    return out;
  }, [nodes, expandedNodeIds, visibleChildLimit, effectiveInitialChildSlice]);

  const metricLabel = getSelectedMetricLabel(selectedMetric);

  if (nodes.length === 0) {
    return (
      <div className="p-10 text-center space-y-2">
        <div className="text-sm font-semibold text-[#5C4E0E] dark:text-slate-200">
          {emptyMessage}
        </div>
        <p className="text-xs text-[#7A6A22] dark:text-slate-400">
          Sesuaikan filter cabang atau periode di header atas untuk melihat data.
        </p>
      </div>
    );
  }

  return (
    <div className="overflow-x-auto max-h-[68vh] overflow-y-auto">
      <table className="w-full border-collapse text-xs">
        <thead className="sticky top-0 z-20">
          {/* Header Row 1: Primary Col + Period Headers (Tahun -> QTR -> Bulan -> Tanggal left-to-right, each with [+] / [-] toggle matching Group column) */}
          <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100">
            <th
              rowSpan={3}
              className="sticky left-0 z-30 bg-[#DDD5B8] dark:bg-slate-800 px-3 py-2.5 text-left font-bold border-b border-r border-[#C8BE9B] dark:border-slate-700 w-px whitespace-nowrap"
            >
              {primaryColumnHeader}
            </th>

            {visibleColumns.map((col) => (
              <th
                key={col.key}
                colSpan={4}
                className={`px-2.5 py-2 text-center font-bold border-b border-r border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap ${getPeriodHeaderBg(col.level)}`}
              >
                <div className="inline-flex items-center justify-center gap-1.5">
                  {col.hasChildren && (
                    <button
                      type="button"
                      onClick={() => onTogglePeriodColumn(col)}
                      aria-label={col.isExpanded ? `Collapse ${col.label}` : `Expand ${col.label}`}
                      title={
                        col.isExpanded
                          ? `Klik (-) untuk menutup breakdown ${col.label}`
                          : `Klik (+) untuk expand ${col.label}`
                      }
                      className="w-4 h-4 rounded border border-[#C8BE9B] dark:border-slate-600 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 inline-flex items-center justify-center shrink-0 hover:bg-[#FDF9EC] dark:hover:bg-slate-700 transition-colors"
                    >
                      {col.isExpanded ? (
                        <Minus className="w-2.5 h-2.5" />
                      ) : (
                        <Plus className="w-2.5 h-2.5" />
                      )}
                    </button>
                  )}
                  <span>{col.label}</span>
                </div>
              </th>
            ))}

            <th
              rowSpan={3}
              className="px-3 py-2.5 text-right font-bold border-b border-r border-[#C8BE9B] dark:border-slate-700 min-w-[74px] whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800"
            >
              Budget
            </th>
            <th
              rowSpan={3}
              className="px-3 py-2.5 text-center font-bold border-b border-[#C8BE9B] dark:border-slate-700 min-w-[116px] whitespace-nowrap bg-[#DDD5B8] dark:bg-slate-800"
            >
              Keterangan
            </th>
          </tr>

          {/* Header Row 2: 2025 (LY) FIRST on left, then 2026 (TY) on right */}
          <tr className="bg-[#EAE3CB] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 text-[11px]">
            {visibleColumns.map((col) => (
              <React.Fragment key={`${col.key}-yr`}>
                <th
                  colSpan={2}
                  className="px-2 py-1 text-center font-semibold text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#D6CEB2] dark:border-slate-700 bg-[#F4EFE0] dark:bg-slate-900/70 whitespace-nowrap"
                >
                  {lyYear} (LY)
                </th>
                <th
                  colSpan={2}
                  className="px-2 py-1 text-center font-bold border-b border-r border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap"
                >
                  {tyYear} (TY)
                </th>
              </React.Fragment>
            ))}
          </tr>

          {/* Header Row 3: Contr.% | Active Metric (QTY / NS / GP / GM%) for LY (2025) then TY (2026) */}
          <tr className="bg-[#F6F1E1] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 text-[10px] uppercase tracking-wide">
            {visibleColumns.map((col) => (
              <React.Fragment key={`${col.key}-m`}>
                <th className="px-2 py-1.5 text-right font-medium text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-slate-800 bg-[#FAF7EC] dark:bg-slate-950/60 min-w-[58px] whitespace-nowrap">
                  Contr.%
                </th>
                <th className="px-2 py-1.5 text-right font-semibold text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#D6CEB2] dark:border-slate-700 bg-[#FAF7EC] dark:bg-slate-950/60 min-w-[74px] whitespace-nowrap">
                  {metricLabel}
                </th>

                <th className="px-2 py-1.5 text-right font-semibold border-b border-r border-[#E8E2CC] dark:border-slate-800 min-w-[58px] whitespace-nowrap">
                  Contr.%
                </th>
                <th className="px-2 py-1.5 text-right font-bold border-b border-r border-[#C8BE9B] dark:border-slate-700 min-w-[76px] whitespace-nowrap">
                  {metricLabel}
                </th>
              </React.Fragment>
            ))}
          </tr>
        </thead>

        <tbody className="divide-y divide-[#EFEAD8] dark:divide-slate-800/80">
          {flatRows.map((row) => {
            if (row.type === 'load-more') {
              const totalColSpan = 1 + visibleColumns.length * 4 + 2;
              return (
                <tr key={row.key} className="bg-[#FDF9EC]/80 dark:bg-slate-900/70">
                  <td
                    colSpan={totalColSpan}
                    className="px-4 py-2 text-left"
                    style={{ paddingLeft: `${16 + row.depth * 16}px` }}
                  >
                    <button
                      type="button"
                      onClick={() => onLoadMoreChildren(row.parentId!)}
                      className="text-xs font-semibold text-[#5C4E0E] dark:text-amber-300 hover:underline"
                    >
                      + Tampilkan {Math.min(CHILD_SLICE_STEP, row.remainingCount ?? 0)} baris berikutnya ({row.remainingCount} tersisa)
                    </button>
                  </td>
                </tr>
              );
            }

            const node = row.node!;
            const isExpanded = expandedNodeIds.has(node.id);
            const hasChildren = node.children.length > 0;
            const isRoot = node.depth === 0;
            const isLevel1 = node.depth === 1;
            const isItem = node.level === 'item';

            const rowBgClass = isRoot
              ? 'bg-[#FDF9EC] dark:bg-slate-800/60 font-bold'
              : isLevel1
                ? 'bg-white dark:bg-slate-900 font-semibold'
                : 'bg-white dark:bg-slate-900/95 hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40';

            const stickyCellBg = isRoot
              ? 'bg-[#FDF9EC] dark:bg-slate-800'
              : 'bg-white dark:bg-slate-900';

            return (
              <tr key={node.id} className={`${rowBgClass} transition-colors`}>
                {/* Sticky Left Minimized Auto-Fit Hierarchy Cell */}
                <td
                  className={`sticky left-0 z-10 ${stickyCellBg} px-2.5 py-2 border-r border-[#E8E2CC] dark:border-slate-800 text-[#5C4E0E] dark:text-slate-100 w-px whitespace-nowrap`}
                >
                  <div
                    className="inline-flex items-center gap-1.5"
                    style={{ paddingLeft: `${node.depth * 14}px` }}
                  >
                    {hasChildren ? (
                      <button
                        type="button"
                        onClick={() => onToggleNode(node.id)}
                        aria-label={isExpanded ? 'Collapse' : 'Expand'}
                        className="w-4 h-4 rounded border border-[#C8BE9B] dark:border-slate-600 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 inline-flex items-center justify-center shrink-0 hover:bg-[#DDD5B8] dark:hover:bg-slate-700 transition-colors"
                      >
                        {isExpanded ? (
                          <Minus className="w-2.5 h-2.5" />
                        ) : (
                          <Plus className="w-2.5 h-2.5" />
                        )}
                      </button>
                    ) : (
                      <span className="w-4 h-4 inline-flex items-center justify-center shrink-0 text-[#B8AC7E] dark:text-slate-600">
                        •
                      </span>
                    )}

                    <span
                      className={`${
                        isRoot
                          ? 'text-xs font-bold tracking-wide text-[#5C4E0E] dark:text-amber-300'
                          : isItem
                            ? 'text-[11px] font-normal text-slate-800 dark:text-slate-200 max-w-[260px] truncate'
                            : 'text-xs text-[#5C4E0E] dark:text-slate-100'
                      }`}
                      title={node.label}
                    >
                      {node.label}
                    </span>

                    {!isRoot && !isItem && (
                      <span className="text-[10px] text-[#9C8D4A] dark:text-slate-500 shrink-0">
                        ({GM_LEVEL_LABELS[node.level]})
                      </span>
                    )}

                    {isItem && node.tag && (
                      <span className="px-1.5 py-0.2 rounded bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                        {node.tag}
                      </span>
                    )}
                  </div>
                </td>

                {/* Period Columns: LY (2025) FIRST, then TY (2026) — each [Contr.%, Active Value] */}
                {visibleColumns.map((col) => {
                  const d = getPeriodDual(node, col.key);
                  const gtD = getPeriodDual(grandTotal, col.key);
                  const lyHasData = hasMetricData(d.ly, selectedMetric);
                  const tyHasData = hasMetricData(d.ty, selectedMetric);
                  const lyContrib = computeMetricContribPct(d.ly, gtD.ly, selectedMetric);
                  const tyContrib = computeMetricContribPct(d.ty, gtD.ty, selectedMetric);

                  let tyValueColorClass = 'text-slate-900 dark:text-slate-100';
                  if (!tyHasData) {
                    tyValueColorClass = 'text-slate-400 dark:text-slate-600';
                  } else if (selectedMetric === 'gm') {
                    const tyUnder = d.ty.gmPct + 1e-6 < node.budgetPct;
                    tyValueColorClass = tyUnder
                      ? 'text-red-600 dark:text-rose-400'
                      : 'text-slate-900 dark:text-emerald-400';
                  } else if (selectedMetric === 'gp' && d.ty.gp < 0) {
                    tyValueColorClass = 'text-red-600 dark:text-rose-400';
                  }

                  return (
                    <React.Fragment key={`${node.id}:${col.key}`}>
                      {/* LY (2025): Contr.% | Value */}
                      <td className="px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 bg-[#FAF7EC]/60 dark:bg-slate-950/35 border-r border-[#F2ECD8] dark:border-slate-800/70 whitespace-nowrap">
                        {formatContribCell(lyContrib, lyHasData)}
                      </td>
                      <td className="px-2 py-2 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-300 bg-[#FAF7EC]/60 dark:bg-slate-950/35 border-r border-[#D6CEB2] dark:border-slate-700 whitespace-nowrap">
                        {formatSelectedMetricCell(d.ly, selectedMetric, unit, lyHasData)}
                      </td>

                      {/* TY (2026): Contr.% | Value */}
                      <td className="px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-r border-[#F2ECD8] dark:border-slate-800/70 whitespace-nowrap">
                        {formatContribCell(tyContrib, tyHasData)}
                      </td>
                      <td
                        className={`px-2 py-2 text-right font-mono-num tabular-nums font-semibold border-r border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap ${tyValueColorClass}`}
                      >
                        {formatSelectedMetricCell(d.ty, selectedMetric, unit, tyHasData)}
                      </td>
                    </React.Fragment>
                  );
                })}

                {/* Budget */}
                <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-200 border-r border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/40 dark:bg-slate-900/40 whitespace-nowrap">
                  {formatPercent(node.budgetPct, false, 2)}
                </td>

                {/* Keterangan */}
                <td className="px-3 py-2 text-center bg-[#FDF9EC]/40 dark:bg-slate-900/40 whitespace-nowrap">
                  {renderKeteranganBadge(node.keterangan)}
                </td>
              </tr>
            );
          })}
        </tbody>

        {/* Sticky Bottom Grand Total Row */}
        <tfoot className="sticky bottom-0 z-20">
          <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-t-2 border-[#C8BE9B] dark:border-slate-600">
            <td className="sticky left-0 z-30 bg-[#DDD5B8] dark:bg-slate-800 px-2.5 py-2.5 text-left border-r border-[#C8BE9B] dark:border-slate-700 w-px whitespace-nowrap">
              Grand Total
            </td>

            {visibleColumns.map((col) => {
              const d = getPeriodDual(grandTotal, col.key);
              const lyHasData = hasMetricData(d.ly, selectedMetric);
              const tyHasData = hasMetricData(d.ty, selectedMetric);
              return (
                <React.Fragment key={`gt:${col.key}`}>
                  <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-slate-800/80 border-r border-[#C8BE9B]/60 dark:border-slate-700 whitespace-nowrap">
                    {lyHasData ? '100,0%' : '-'}
                  </td>
                  <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-slate-800/80 border-r border-[#C8BE9B] dark:border-slate-600 whitespace-nowrap">
                    {formatSelectedMetricCell(d.ly, selectedMetric, unit, lyHasData)}
                  </td>

                  <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-r border-[#C8BE9B]/60 dark:border-slate-700 whitespace-nowrap">
                    {tyHasData ? '100,0%' : '-'}
                  </td>
                  <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-r border-[#C8BE9B] dark:border-slate-600 whitespace-nowrap">
                    {formatSelectedMetricCell(d.ty, selectedMetric, unit, tyHasData)}
                  </td>
                </React.Fragment>
              );
            })}

            <td className="px-3 py-2.5 text-right font-mono-num tabular-nums bg-[#D2C8A5] dark:bg-slate-700 border-r border-[#C8BE9B] dark:border-slate-600 whitespace-nowrap">
              {formatPercent(grandTotal.budgetPct, false, 2)}
            </td>
            <td className="px-3 py-2.5 text-center bg-[#D2C8A5] dark:bg-slate-700 whitespace-nowrap">
              {renderKeteranganBadge(grandTotal.keterangan)}
            </td>
          </tr>
        </tfoot>
      </table>
    </div>
  );
};

function createPeriodToggleHandler(
  calendar: PeriodCalendarStructure,
  setYearExpanded: React.Dispatch<React.SetStateAction<boolean>>,
  setExpandedQtrs: React.Dispatch<React.SetStateAction<Set<string>>>,
  setExpandedMonths: React.Dispatch<React.SetStateAction<Set<string>>>
) {
  return (col: VisiblePeriodColumn) => {
    if (col.level === 'year') {
      if (col.isExpanded) {
        setYearExpanded(false);
        setExpandedQtrs(new Set());
        setExpandedMonths(new Set());
      } else {
        setYearExpanded(true);
      }
      return;
    }

    if (col.level === 'qtr') {
      if (col.isExpanded) {
        setExpandedQtrs((prev) => {
          const next = new Set(prev);
          next.delete(col.key);
          return next;
        });
        const qObj = calendar.quarters.find((q) => q.key === col.key);
        if (qObj && qObj.months.length > 0) {
          const qMonthKeys = new Set(qObj.months.map((m) => m.key));
          setExpandedMonths((prev) => {
            const next = new Set(prev);
            qMonthKeys.forEach((mk) => next.delete(mk));
            return next;
          });
        }
      } else {
        setYearExpanded(true);
        setExpandedQtrs((prev) => {
          const next = new Set(prev);
          next.add(col.key);
          return next;
        });
      }
      return;
    }

    if (col.level === 'month') {
      if (col.isExpanded) {
        setExpandedMonths((prev) => {
          const next = new Set(prev);
          next.delete(col.key);
          return next;
        });
      } else {
        setExpandedMonths((prev) => {
          const next = new Set(prev);
          next.add(col.key);
          return next;
        });
      }
    }
  };
}

export const ReportGmView: React.FC = () => {
  const {
    transactions,
    dailyPerfRecords,
    isTransactionsPartial,
    accessibleBranches,
    resolveItemHierarchy,
    filters: globalFilters,
    dateBounds,
    calendarComparisonMode,
    hijriCalendarMap,
    settings,
    setDisplayUnit,
    currentUser,
    refreshVersion,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? true;
  const unit = settings.displayUnit;

  // Master Tag Product rules & group budgets (always sourced from Master Tag Product)
  const [tagRules, setTagRules] = useState<TagProductRule[]>(() => readTagProductRules());
  const [groupBudgets, setGroupBudgets] = useState<GroupGmBudgetMap>(() => readGroupGmBudgets());
  const [isRefreshing, setIsRefreshing] = useState(false);

  // Sync rules & budgets on mount, when Master Tag Product changes, and when TopBar global refresh fires
  useEffect(() => {
    let active = true;
    const syncLocalState = () => {
      if (!active) return;
      setTagRules(readTagProductRules());
      setGroupBudgets(readGroupGmBudgets());
    };
    const syncFromApi = () => {
      hydrateTagProductRulesFromApi().then(() => {
        syncLocalState();
      });
    };
    syncFromApi();
    window.addEventListener('mdmkt:tag-rules-updated', syncLocalState);
    window.addEventListener('mdmkt:master-dataset-updated', syncLocalState);
    window.addEventListener('mdmkt:data-hydrated', syncLocalState);
    window.addEventListener('mdmkt:global-refresh', syncFromApi);
    return () => {
      active = false;
      window.removeEventListener('mdmkt:tag-rules-updated', syncLocalState);
      window.removeEventListener('mdmkt:master-dataset-updated', syncLocalState);
      window.removeEventListener('mdmkt:data-hydrated', syncLocalState);
      window.removeEventListener('mdmkt:global-refresh', syncFromApi);
    };
  }, []);

  // Table 1 & Table 2 Value Selector (QTY | NS | GP | GM%) & Group/Status filters
  const [selectedMetric, setSelectedMetric] = useState<GmDisplayMetric>('gm');
  const [group, setGroup] = useState<string>('ALL');
  const [statusFilter, setStatusFilter] = useState<GmStatusFilter>('ALL');

  // Row hierarchy expand state (Group table & Per-Toko table)
  const [expandedNodeIds, setExpandedNodeIds] = useState<Set<string>>(() => new Set());
  const [visibleChildLimit, setVisibleChildLimit] = useState<Record<string, number>>({});
  const [storeExpandedNodeIds, setStoreExpandedNodeIds] = useState<Set<string>>(() => new Set());
  const [storeVisibleChildLimit, setStoreVisibleChildLimit] = useState<Record<string, number>>({});

  // Period column expand state (Table 1: Tahun -> QTR -> Bulan -> Tanggal)
  const [yearExpanded, setYearExpanded] = useState<boolean>(false);
  const [expandedQtrs, setExpandedQtrs] = useState<Set<string>>(() => new Set());
  const [expandedMonths, setExpandedMonths] = useState<Set<string>>(() => new Set());

  // Period column expand state (Table 2: Report GM% per Toko, independent so toggling doesn't jump Table 1)
  const [storeYearExpanded, setStoreYearExpanded] = useState<boolean>(false);
  const [storeExpandedQtrs, setStoreExpandedQtrs] = useState<Set<string>>(() => new Set());
  const [storeExpandedMonths, setStoreExpandedMonths] = useState<Set<string>>(() => new Set());

  // Table 3 (Detail GM% Hierarki 5 Level: Dept -> Subdept -> Category -> Subcategory -> Item Name) states
  const ALL_GM_MONTH_CODES = useMemo(() => GM_MONTH_OPTIONS.map((m) => m.code), []);
  const detailLevel: GmDetailLevel = 'item';
  const [detailYear, setDetailYear] = useState<string>(
    () => dateBounds.endISO.slice(0, 4) || String(new Date().getFullYear())
  );
  const [detailMonths, setDetailMonths] = useState<string[]>(() => {
    const m = dateBounds.endISO.slice(5, 7);
    return m && /^\d{2}$/.test(m) ? [m] : GM_MONTH_OPTIONS.map((opt) => opt.code);
  });
  const [detailFilters, setDetailFilters] = useState<Record<GmDetailFilterKey, string[]>>({
    group: [],
    dept: [],
    subdept: [],
    category: [],
    subcategory: [],
    item: [],
  });
  const [openDetailFilter, setOpenDetailFilter] = useState<GmDetailFilterKey | null>(null);
  const [detailExpandedIds, setDetailExpandedIds] = useState<Set<string>>(() => new Set());
  const [detailChildLimit, setDetailChildLimit] = useState<Record<string, number>>({});

  const isAllDetailMonthsSelected = detailMonths.length === ALL_GM_MONTH_CODES.length;

  const detailMonthsButtonLabel = useMemo(() => {
    if (isAllDetailMonthsSelected) return 'Semua Bulan (Jan–Des)';
    if (detailMonths.length === 1) {
      const found = GM_MONTH_OPTIONS.find((m) => m.code === detailMonths[0]);
      return found ? found.full : detailMonths[0];
    }
    if (detailMonths.length <= 3) {
      return detailMonths
        .map((c) => GM_MONTH_OPTIONS.find((m) => m.code === c)?.short ?? c)
        .join(', ');
    }
    return `${detailMonths.length} Bulan dipilih`;
  }, [detailMonths, isAllDetailMonthsSelected]);

  const detailMonthsKey = useMemo(() => detailMonths.join(','), [detailMonths]);

  const availableDetailYears = useMemo<string[]>(() => {
    const yearSet = new Set<string>();
    const addYr = (iso?: string) => {
      if (iso && /^\d{4}/.test(iso)) yearSet.add(iso.slice(0, 4));
    };
    addYr(dateBounds.endISO);
    addYr(dateBounds.startISO);
    for (let i = 0; i < dailyPerfRecords.length; i++) {
      addYr(dailyPerfRecords[i].dateISO);
    }
    for (let i = 0; i < transactions.length; i++) {
      addYr(transactions[i].dateISO);
    }
    if (yearSet.size === 0) yearSet.add(String(new Date().getFullYear()));
    return Array.from(yearSet).sort((a, b) => Number(b) - Number(a));
  }, [dateBounds.startISO, dateBounds.endISO, dailyPerfRecords, transactions]);

  const effectiveDetailYear = availableDetailYears.includes(detailYear)
    ? detailYear
    : availableDetailYears[0];

  const filters: ReportGmFilters = useMemo(
    () => ({
      dateStart: dateBounds.startISO,
      dateEnd: dateBounds.endISO,
      branchId: globalFilters.selectedBranchId,
      group,
      dept: 'ALL',
      subdept: 'ALL',
      category: 'ALL',
      subcategory: 'ALL',
      itemSearch: '',
      statusFilter,
    }),
    [dateBounds.startISO, dateBounds.endISO, globalFilters.selectedBranchId, group, statusFilter]
  );

  // Full-year PostgreSQL server-computed model & detail items when browser only hydrates partial recent transactions.
  // Populates 100% of all 12 months (TY & LY, including explicit 2024/2025 History DPP & GP) with zero browser freeze.
  const [serverModel, setServerModel] = useState<ReportGmModel | null>(null);
  const [isLoadingServerModel, setIsLoadingServerModel] = useState(false);
  const [serverDetailPeriodData, setServerDetailPeriodData] =
    useState<ReportGmDetailPeriodResult | null>(null);
  const [isLoadingServerDetail, setIsLoadingServerDetail] = useState(false);

  const accessibleBranchIds = useMemo(
    () => accessibleBranches.map((b) => b.id),
    [accessibleBranches]
  );

  useEffect(() => {
    if (!isTransactionsPartial) {
      setServerModel(null);
      return;
    }
    let cancelled = false;
    setIsLoadingServerModel(true);
    void (async () => {
      try {
        const res = await apiFetch<{ ok?: boolean; model?: ReportGmModel }>(
          '/api/reports/gm-model',
          {
            method: 'POST',
            body: JSON.stringify({
              filters,
              calendarComparisonMode,
              accessibleBranchIds,
              tagRules,
              groupBudgets,
            }),
            silent: true,
            timeoutMs: 120_000,
          }
        );
        if (!cancelled && res.ok && res.data?.model) {
          setServerModel(res.data.model);
        }
      } finally {
        if (!cancelled) setIsLoadingServerModel(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [
    isTransactionsPartial,
    filters,
    calendarComparisonMode,
    accessibleBranchIds,
    tagRules,
    groupBudgets,
    refreshVersion,
  ]);

  useEffect(() => {
    if (!isTransactionsPartial) {
      setServerDetailPeriodData(null);
      return;
    }
    let cancelled = false;
    setIsLoadingServerDetail(true);
    void (async () => {
      try {
        const res = await apiFetch<{
          ok?: boolean;
          items?: GmDetailItemRecord[];
          lyLabel?: string;
          tyLabel?: string;
          selectedMonths?: string[];
          monthColumns?: GmDetailMonthColumn[];
        }>('/api/reports/gm-detail', {
          method: 'POST',
          body: JSON.stringify({
            branchId: globalFilters.selectedBranchId,
            year: Number(effectiveDetailYear) || Number(dateBounds.endISO.slice(0, 4)) || 2026,
            months: detailMonths,
            activeStartISO: dateBounds.startISO,
            activeEndISO: dateBounds.endISO,
            calendarComparisonMode,
            accessibleBranchIds,
            tagRules,
            groupBudgets,
          }),
          silent: true,
          timeoutMs: 120_000,
        });
        if (!cancelled && res.ok && Array.isArray(res.data?.items)) {
          const yrNum = Number(effectiveDetailYear) || Number(dateBounds.endISO.slice(0, 4)) || 2026;
          const fallbackCols: GmDetailMonthColumn[] = detailMonths.map((code) => {
            const opt = GM_MONTH_OPTIONS.find((m) => m.code === code);
            const short = opt?.short ?? code;
            return {
              code,
              short,
              full: opt?.full ?? short,
              lyLabel: `${short} ${String(yrNum - 1).slice(-2)}`,
              tyLabel: `${short} ${String(yrNum).slice(-2)}`,
            };
          });
          setServerDetailPeriodData({
            items: res.data.items,
            lyLabel: res.data.lyLabel || '',
            tyLabel: res.data.tyLabel || '',
            selectedMonths: Array.isArray(res.data.selectedMonths)
              ? res.data.selectedMonths
              : detailMonths,
            monthColumns: Array.isArray(res.data.monthColumns)
              ? res.data.monthColumns
              : fallbackCols,
          });
        }
      } finally {
        if (!cancelled) setIsLoadingServerDetail(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [
    isTransactionsPartial,
    globalFilters.selectedBranchId,
    effectiveDetailYear,
    detailMonthsKey,
    dateBounds.startISO,
    dateBounds.endISO,
    calendarComparisonMode,
    accessibleBranchIds,
    tagRules,
    groupBudgets,
    refreshVersion,
  ]);

  const clientModel = useMemo(
    () =>
      isTransactionsPartial && serverModel
        ? serverModel
        : buildReportGmModel({
            transactions,
            branches: accessibleBranches,
            resolveItemHierarchy,
            tagRules,
            groupBudgets,
            filters,
            calendarComparisonMode,
            hijriCalendarMap,
          }),
    [
      isTransactionsPartial,
      serverModel,
      transactions,
      accessibleBranches,
      resolveItemHierarchy,
      tagRules,
      groupBudgets,
      filters,
      calendarComparisonMode,
      hijriCalendarMap,
      refreshVersion,
    ]
  );

  const model = serverModel ?? clientModel;

  // Table 3 period-scoped Detail items (independent Year & Multi-Month checklist selector in Table 3 header)
  const clientDetailPeriodData = useMemo(
    () =>
      isTransactionsPartial && serverDetailPeriodData
        ? serverDetailPeriodData
        : buildReportGmDetailItemsForPeriod({
            transactions,
            branches: accessibleBranches,
            resolveItemHierarchy,
            tagRules,
            groupBudgets,
            branchId: globalFilters.selectedBranchId,
            year: Number(effectiveDetailYear) || model.tyYear,
            months: detailMonths,
            activeStartISO: dateBounds.startISO,
            activeEndISO: dateBounds.endISO,
            calendarComparisonMode,
            hijriCalendarMap,
          }),
    [
      isTransactionsPartial,
      serverDetailPeriodData,
      transactions,
      accessibleBranches,
      resolveItemHierarchy,
      tagRules,
      groupBudgets,
      globalFilters.selectedBranchId,
      effectiveDetailYear,
      model.tyYear,
      detailMonthsKey,
      dateBounds.startISO,
      dateBounds.endISO,
      calendarComparisonMode,
      hijriCalendarMap,
      refreshVersion,
    ]
  );

  const detailPeriodData = serverDetailPeriodData ?? clientDetailPeriodData;
  const detailMonthColumns = detailPeriodData.monthColumns;
  const showPerMonthColumns = detailMonthColumns.length > 1;

  // Table 3 Detail aggregation (cascading 6 Excel-style multi-select filters + selectable first-column level)
  const detailTable = useMemo(
    () =>
      buildReportGmDetailTable({
        items: detailPeriodData.items,
        level: detailLevel,
        detailFilters: {
          group: 'ALL',
          dept: 'ALL',
          subdept: 'ALL',
          category: 'ALL',
          subcategory: 'ALL',
          itemSearch: '',
          groups: detailFilters.group,
          depts: detailFilters.dept,
          subdepts: detailFilters.subdept,
          categories: detailFilters.category,
          subcategories: detailFilters.subcategory,
          items: detailFilters.item,
        },
        fallbackBudget: groupBudgets.LAINNYA,
      }),
    [detailPeriodData.items, detailLevel, detailFilters, groupBudgets.LAINNYA]
  );

  const detailFilterOptionsByKey = useMemo<Record<GmDetailFilterKey, ExcelFilterOption[]>>(
    () => ({
      group: detailTable.filterOptions.groups.map((v) => ({ value: v, label: v })),
      dept: detailTable.filterOptions.depts.map((v) => ({ value: v, label: v })),
      subdept: detailTable.filterOptions.subdepts.map((v) => ({ value: v, label: v })),
      category: detailTable.filterOptions.categories.map((v) => ({ value: v, label: v })),
      subcategory: detailTable.filterOptions.subcategories.map((v) => ({ value: v, label: v })),
      item: (detailTable.filterOptions.items ?? []).map((it) => ({
        value: it.value,
        label: it.label,
        subLabel: it.subLabel,
        searchText: it.searchText,
      })),
    }),
    [detailTable.filterOptions]
  );

  const handleApplyDetailFilter = (
    key: GmDetailFilterKey,
    nextValues: string[],
    isAllSelected: boolean
  ) => {
    const normalized = isAllSelected ? [] : nextValues;
    setDetailFilters((prev) => {
      const next = { ...prev, [key]: normalized };
      const idx = DETAIL_FILTER_ORDER.indexOf(key);
      for (let i = idx + 1; i < DETAIL_FILTER_ORDER.length; i++) {
        next[DETAIL_FILTER_ORDER[i]] = [];
      }
      return next;
    });
    setOpenDetailFilter(null);
  };

  // Build 5-level Hierarchy Tree (Department -> Subdepartment -> Category -> Subcategory -> Item Name)
  const detailTreeNodes = useMemo<DetailHierarchyNode[]>(
    () => buildDetailHierarchyTree(detailTable.rows, groupBudgets.LAINNYA),
    [detailTable.rows, groupBudgets.LAINNYA]
  );

  // Auto-expand hierarchy down to matching depth when user narrows filters; default shows Department level cleanly
  useEffect(() => {
    setDetailChildLimit({});
    const targetDepth =
      detailFilters.item.length > 0 || detailFilters.subcategory.length > 0
        ? 4
        : detailFilters.category.length > 0
          ? 3
          : detailFilters.subdept.length > 0
            ? 2
            : detailFilters.dept.length > 0
              ? 1
              : 0;
    if (targetDepth === 0) {
      setDetailExpandedIds(new Set());
      return;
    }
    const ids = new Set<string>();
    const walk = (list: DetailHierarchyNode[]) => {
      for (let i = 0; i < list.length; i++) {
        const n = list[i];
        if (n.children.length > 0 && n.depth < targetDepth) {
          ids.add(n.id);
          walk(n.children);
        }
      }
    };
    walk(detailTreeNodes);
    setDetailExpandedIds(ids);
  }, [detailTreeNodes, detailFilters]);

  const toggleDetailNode = (nodeId: string) => {
    setDetailExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(nodeId)) next.delete(nodeId);
      else next.add(nodeId);
      return next;
    });
  };

  const handleExpandAllDetail = () => {
    const ids = new Set<string>();
    const collect = (list: DetailHierarchyNode[]) => {
      for (let i = 0; i < list.length; i++) {
        const n = list[i];
        if (n.children.length > 0) {
          ids.add(n.id);
          collect(n.children);
        }
      }
    };
    collect(detailTreeNodes);
    setDetailExpandedIds(ids);
  };

  const handleCollapseAllDetail = () => {
    setDetailExpandedIds(new Set());
    setDetailChildLimit({});
  };

  const handleLoadMoreDetailChildren = (parentId: string) => {
    setDetailChildLimit((prev) => ({
      ...prev,
      [parentId]: (prev[parentId] ?? INITIAL_DETAIL_ROWS) + DETAIL_ROWS_STEP,
    }));
  };

  const flatDetailTreeRows = useMemo<FlatDetailTreeRow[]>(() => {
    const out: FlatDetailTreeRow[] = [];
    const defaultLimit = detailMonths.length > 3 ? 60 : INITIAL_DETAIL_ROWS;
    const walk = (list: DetailHierarchyNode[], parentId?: string) => {
      const limit = parentId ? (detailChildLimit[parentId] ?? defaultLimit) : list.length;
      const sliced = list.slice(0, limit);
      for (let i = 0; i < sliced.length; i++) {
        const n = sliced[i];
        out.push({ type: 'node', key: n.id, node: n, depth: n.depth });
        if (n.children.length > 0 && detailExpandedIds.has(n.id)) {
          walk(n.children, n.id);
        }
      }
      if (parentId && list.length > limit) {
        out.push({
          type: 'load-more',
          key: `more:${parentId}`,
          parentId,
          depth: sliced[0]?.depth ?? 1,
          remainingCount: list.length - limit,
        });
      }
    };
    walk(detailTreeNodes);
    return out;
  }, [detailTreeNodes, detailExpandedIds, detailChildLimit, detailMonths.length]);

  // Visible period columns (Table 1 & Table 2) — left-to-right Tahun -> QTR -> Bulan -> Tanggal
  const visibleColumns = useMemo(
    () =>
      buildVisiblePeriodColumns(
        model.calendar,
        model.tyYear,
        model.lyYear,
        yearExpanded,
        expandedQtrs,
        expandedMonths
      ),
    [model.calendar, model.tyYear, model.lyYear, yearExpanded, expandedQtrs, expandedMonths]
  );

  const storeVisibleColumns = useMemo(
    () =>
      buildVisiblePeriodColumns(
        model.calendar,
        model.tyYear,
        model.lyYear,
        storeYearExpanded,
        storeExpandedQtrs,
        storeExpandedMonths
      ),
    [
      model.calendar,
      model.tyYear,
      model.lyYear,
      storeYearExpanded,
      storeExpandedQtrs,
      storeExpandedMonths,
    ]
  );

  // Period header [+] / [-] toggle handlers
  const handleTogglePeriodColumn = useMemo(
    () =>
      createPeriodToggleHandler(
        model.calendar,
        setYearExpanded,
        setExpandedQtrs,
        setExpandedMonths
      ),
    [model.calendar]
  );

  const handleToggleStorePeriodColumn = useMemo(
    () =>
      createPeriodToggleHandler(
        model.calendar,
        setStoreYearExpanded,
        setStoreExpandedQtrs,
        setStoreExpandedMonths
      ),
    [model.calendar]
  );

  const applyPeriodPreset = (
    mode: 'year' | 'qtr' | 'month' | 'date',
    setY: React.Dispatch<React.SetStateAction<boolean>>,
    setQ: React.Dispatch<React.SetStateAction<Set<string>>>,
    setM: React.Dispatch<React.SetStateAction<Set<string>>>
  ) => {
    if (mode === 'year') {
      setY(false);
      setQ(new Set());
      setM(new Set());
    } else if (mode === 'qtr') {
      setY(true);
      setQ(new Set());
      setM(new Set());
    } else if (mode === 'month') {
      setY(true);
      setQ(new Set(model.calendar.quarters.map((q) => q.key)));
      setM(new Set());
    } else {
      setY(true);
      setQ(new Set(model.calendar.quarters.map((q) => q.key)));
      const allMonths = model.calendar.quarters.flatMap((q) => q.months.map((m) => m.key));
      setM(new Set(allMonths));
    }
  };

  const activePeriodLevel = useMemo<'year' | 'qtr' | 'month' | 'date'>(() => {
    if (!yearExpanded) return 'year';
    if (expandedMonths.size > 0) return 'date';
    if (expandedQtrs.size > 0) return 'month';
    return 'qtr';
  }, [yearExpanded, expandedQtrs, expandedMonths]);

  const activeStorePeriodLevel = useMemo<'year' | 'qtr' | 'month' | 'date'>(() => {
    if (!storeYearExpanded) return 'year';
    if (storeExpandedMonths.size > 0) return 'date';
    if (storeExpandedQtrs.size > 0) return 'month';
    return 'qtr';
  }, [storeYearExpanded, storeExpandedQtrs, storeExpandedMonths]);

  // Row expand/collapse helpers (Group Table)
  const toggleGroupNode = (nodeId: string) => {
    setExpandedNodeIds((prev) => {
      const next = new Set(prev);
      if (next.has(nodeId)) next.delete(nodeId);
      else next.add(nodeId);
      return next;
    });
  };

  const handleCollapseAllGroups = () => {
    setExpandedNodeIds(new Set());
    setVisibleChildLimit({});
  };

  const handleExpandAllGroups = () => {
    const ids = new Set<string>();
    const collect = (nodes: GmTreeNode[], maxDepth: number, depth = 0) => {
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        if (n.children.length > 0 && depth < maxDepth) {
          ids.add(n.id);
          collect(n.children, maxDepth, depth + 1);
        }
      }
    };
    collect(model.nodes, 3);
    setExpandedNodeIds(ids);
  };

  const handleLoadMoreGroupChildren = (parentId: string) => {
    setVisibleChildLimit((prev) => ({
      ...prev,
      [parentId]: (prev[parentId] ?? INITIAL_CHILD_SLICE) + CHILD_SLICE_STEP,
    }));
  };

  // Row expand/collapse helpers (Store Table)
  const toggleStoreNode = (nodeId: string) => {
    setStoreExpandedNodeIds((prev) => {
      const next = new Set(prev);
      if (next.has(nodeId)) next.delete(nodeId);
      else next.add(nodeId);
      return next;
    });
  };

  const handleCollapseAllStores = () => {
    setStoreExpandedNodeIds(new Set());
    setStoreVisibleChildLimit({});
  };

  const handleLoadMoreStoreChildren = (parentId: string) => {
    setStoreVisibleChildLimit((prev) => ({
      ...prev,
      [parentId]: (prev[parentId] ?? INITIAL_CHILD_SLICE) + CHILD_SLICE_STEP,
    }));
  };

  const hasActiveDetailFilters = DETAIL_FILTER_ORDER.some((k) => detailFilters[k].length > 0);

  const handleResetDetailFilters = () => {
    setDetailFilters({
      group: [],
      dept: [],
      subdept: [],
      category: [],
      subcategory: [],
      item: [],
    });
    setOpenDetailFilter(null);
  };

  const handleRefresh = async () => {
    setIsRefreshing(true);
    try {
      await hydrateTagProductRulesFromApi();
      setTagRules(readTagProductRules());
      setGroupBudgets(readGroupGmBudgets());
      pushToast('Data Report GM% dan Budget Master Tag Produk diperbarui');
    } finally {
      window.setTimeout(() => setIsRefreshing(false), 320);
    }
  };

  // KPI metrics (TY vs LM vs LY) scoped apple-to-apple to the selected header period
  const gtTy = model.selectedPeriodTotal.ty;
  const gtLy = model.selectedPeriodTotal.ly;
  const gtLm = model.lmTotal;

  const nsGrowthLm = calcGrowthPct(gtTy.ns, gtLm.ns);
  const nsGrowthLy = calcGrowthPct(gtTy.ns, gtLy.ns);
  const gpGrowthLm = calcGrowthPct(gtTy.gp, gtLm.gp);
  const gpGrowthLy = calcGrowthPct(gtTy.gp, gtLy.gp);
  const gmDiffLm = Math.abs(gtLm.ns) > 1e-6 ? gtTy.gmPct - gtLm.gmPct : null;
  const gmDiffLy = Math.abs(gtLy.ns) > 1e-6 ? gtTy.gmPct - gtLy.gmPct : null;

  const okGroupConclusions = useMemo(
    () => model.groupConclusions.filter((g) => g.keterangan === 'OK'),
    [model.groupConclusions]
  );
  const underGroupConclusions = useMemo(
    () => model.groupConclusions.filter((g) => g.keterangan === 'UNDER TARGET'),
    [model.groupConclusions]
  );

  const activeBranchName = formatBranchSelectionLabel(
    accessibleBranches,
    globalFilters.selectedBranchId,
    { allLabel: `Semua Toko (${accessibleBranches.length} lokasi)`, maxNames: 4 }
  );

  const renderDeltaBadge = (val: number | null, suffix: '%' | ' pp') => {
    if (val === null) return null;
    const isPos = val >= 0;
    return (
      <span
        className={`inline-flex items-center gap-0.5 font-semibold font-mono-num ${
          isPos ? 'text-emerald-700 dark:text-emerald-400' : 'text-rose-700 dark:text-rose-400'
        }`}
      >
        {isPos ? <ArrowUpRight className="w-3.5 h-3.5" /> : <ArrowDownRight className="w-3.5 h-3.5" />}
        {suffix === ' pp'
          ? `${val >= 0 ? '+' : ''}${val.toFixed(2)} pp`
          : formatPercent(val, true, 1)}
      </span>
    );
  };

  const renderMetricToggleGroup = () => (
    <div className="inline-flex items-center gap-1.5">
      <span className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
        Nilai:
      </span>
      <div className="inline-flex items-center p-0.5 rounded-lg bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
        {DISPLAY_METRIC_OPTIONS.map((opt) => (
          <button
            key={opt.id}
            type="button"
            onClick={() => setSelectedMetric(opt.id)}
            className={`px-2.5 py-0.5 rounded-md text-[11px] font-bold transition-colors whitespace-nowrap ${
              selectedMetric === opt.id
                ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-2xs'
                : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
            }`}
          >
            {opt.label}
          </button>
        ))}
      </div>
    </div>
  );

  return (
    <div className="space-y-4">
      {/* Sub-header & Action Controls (Refresh replaces Budget GM%) */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Report GM%
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-2 no-print">
          {/* Display Unit Switcher */}
          <div className="inline-flex items-center p-1 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            {(
              [
                { id: 'million', label: 'Juta' },
                { id: 'full', label: 'Penuh' },
                { id: 'billion', label: 'Miliar' },
              ] as Array<{ id: DisplayUnit; label: string }>
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setDisplayUnit(opt.id)}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                  unit === opt.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          {canExport && (
            <>
              <button
                type="button"
                onClick={() => {
                  exportReportGmToXLSX({
                    model,
                    visibleColumns,
                    expandedIds: expandedNodeIds,
                    storeExpandedIds: storeExpandedNodeIds,
                    unit,
                    selectedMetric,
                    detailRows: detailTable.rows,
                    detailGrandTotal: detailTable.grandTotal,
                    detailColTitle: 'Struktur Produk / Item Name',
                  });
                  pushToast(
                    `Report GM% (${getSelectedMetricLabel(selectedMetric)}) .xlsx berhasil diekspor`
                  );
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#5C4E0E] hover:bg-[#493E0B] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors shadow-xs"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Excel</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  exportReportGmToCSV({
                    model,
                    visibleColumns,
                    expandedIds: expandedNodeIds,
                    unit,
                    selectedMetric,
                  });
                  pushToast(
                    `Report GM% (${getSelectedMetricLabel(selectedMetric)}) .csv berhasil diekspor`
                  );
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-xs font-semibold transition-colors"
              >
                <Download className="w-3.5 h-3.5" />
                <span>CSV</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Inline Store, Period & LY Filter Strip */}
      <WorkspaceFilterBar showStore showPeriod showLySwitch align="left" />

      {/* KPI Summary Cards — with LM row directly ABOVE LY row */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
        {/* KPI 1: Net Sales DPP */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
              Net Sales DPP ({model.tyYear})
            </span>
            <div className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-indigo-400">
              <Wallet className="w-4 h-4" />
            </div>
          </div>
          <div className="text-2xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white tracking-tight">
            {unit === 'full' ? formatIDR(gtTy.ns) : formatMillionIDR(gtTy.ns, unit)}
          </div>
          <div className="space-y-1.5 pt-1.5 border-t border-[#F2ECD8] dark:border-slate-800/80">
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LM: {Math.abs(gtLm.ns) > 1e-6 ? (unit === 'full' ? formatIDR(gtLm.ns) : formatMillionIDR(gtLm.ns, unit)) : '-'}
              </span>
              {renderDeltaBadge(nsGrowthLm, '%')}
            </div>
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LY {model.lyYear}: {Math.abs(gtLy.ns) > 1e-6 ? (unit === 'full' ? formatIDR(gtLy.ns) : formatMillionIDR(gtLy.ns, unit)) : '-'}
              </span>
              {renderDeltaBadge(nsGrowthLy, '%')}
            </div>
          </div>
        </div>

        {/* KPI 2: Gross Profit */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
              Gross Profit ({model.tyYear})
            </span>
            <div className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-emerald-400">
              <TrendingUp className="w-4 h-4" />
            </div>
          </div>
          <div className="text-2xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white tracking-tight">
            {unit === 'full' ? formatIDR(gtTy.gp) : formatMillionIDR(gtTy.gp, unit)}
          </div>
          <div className="space-y-1.5 pt-1.5 border-t border-[#F2ECD8] dark:border-slate-800/80">
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LM: {Math.abs(gtLm.ns) > 1e-6 ? (unit === 'full' ? formatIDR(gtLm.gp) : formatMillionIDR(gtLm.gp, unit)) : '-'}
              </span>
              {renderDeltaBadge(gpGrowthLm, '%')}
            </div>
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LY {model.lyYear}: {Math.abs(gtLy.ns) > 1e-6 ? (unit === 'full' ? formatIDR(gtLy.gp) : formatMillionIDR(gtLy.gp, unit)) : '-'}
              </span>
              {renderDeltaBadge(gpGrowthLy, '%')}
            </div>
          </div>
        </div>

        {/* KPI 3: GM% Aktual */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
              GM% Aktual ({model.tyYear})
            </span>
            <div className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-amber-400">
              <Percent className="w-4 h-4" />
            </div>
          </div>
          <div className="flex items-baseline gap-2">
            <span className="text-2xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white tracking-tight">
              {Math.abs(gtTy.ns) > 1e-6 ? formatPercent(gtTy.gmPct, false, 2) : '-'}
            </span>
            <span className="text-xs font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
              Budget {formatPercent(model.selectedPeriodBudgetPct, false, 2)}
            </span>
          </div>
          <div className="space-y-1.5 pt-1.5 border-t border-[#F2ECD8] dark:border-slate-800/80">
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LM: {Math.abs(gtLm.ns) > 1e-6 ? formatPercent(gtLm.gmPct, false, 2) : '-'}
              </span>
              {renderDeltaBadge(gmDiffLm, ' pp')}
            </div>
            <div className="flex items-center justify-between gap-2 text-xs">
              <span className="text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums">
                LY {model.lyYear}: {Math.abs(gtLy.ns) > 1e-6 ? formatPercent(gtLy.gmPct, false, 2) : '-'}
              </span>
              {renderDeltaBadge(gmDiffLy, ' pp')}
            </div>
          </div>
        </div>

        {/* KPI 4: Status Role Group */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
              Status Role Group
            </span>
            {renderKeteranganBadge(model.grandTotal.keterangan)}
          </div>
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={() => setStatusFilter((s) => (s === 'OK' ? 'ALL' : 'OK'))}
              className={`flex-1 rounded-xl border px-3 py-1.5 text-left transition-colors ${
                statusFilter === 'OK'
                  ? 'bg-emerald-100 border-emerald-400 dark:bg-emerald-950/60 dark:border-emerald-700'
                  : 'bg-[#FDF9EC]/80 border-[#E8E2CC] hover:bg-emerald-50/70 dark:bg-slate-800/60 dark:border-slate-700'
              }`}
            >
              <div className="text-[10px] font-bold uppercase text-emerald-700 dark:text-emerald-400">
                OK
              </div>
              <div className="text-lg font-bold font-mono-num text-emerald-800 dark:text-emerald-300">
                {okGroupConclusions.length}
              </div>
            </button>
            <button
              type="button"
              onClick={() => setStatusFilter((s) => (s === 'UNDER TARGET' ? 'ALL' : 'UNDER TARGET'))}
              className={`flex-1 rounded-xl border px-3 py-1.5 text-left transition-colors ${
                statusFilter === 'UNDER TARGET'
                  ? 'bg-rose-100 border-rose-400 dark:bg-rose-950/60 dark:border-rose-700'
                  : 'bg-[#FDF9EC]/80 border-[#E8E2CC] hover:bg-rose-50/70 dark:bg-slate-800/60 dark:border-slate-700'
              }`}
            >
              <div className="text-[10px] font-bold uppercase text-rose-700 dark:text-rose-400">
                Under
              </div>
              <div className="text-lg font-bold font-mono-num text-rose-800 dark:text-rose-300">
                {underGroupConclusions.length}
              </div>
            </button>
          </div>
          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num tabular-nums pt-1 border-t border-[#F2ECD8] dark:border-slate-800/80">
            Total {formatNumber(model.selectedPeriodItemCount || model.grandTotal.itemCount, 0)} SKU aktif · Qty{' '}
            {formatNumber(gtTy.qty, 0)}
          </div>
        </div>
      </div>

      {/* TABLE 1: GROUP / HIERARKI GM% MATRIX */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
        {/* Single-Row Integrated Toolbar: Left = Semua Group + Value Selector (QTY | NS | GP | GM%) | Right = Collapse All + Level Periode */}
        <div className="px-3.5 py-2.5 bg-[#FDF9EC] dark:bg-slate-800/70 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 no-print">
          <div className="flex flex-wrap items-center gap-2.5">
            <ExcelColumnFilter
              variant="pill"
              label="Group"
              shortLabel="Group"
              options={model.filterOptions.groups.map((g) => ({ value: g, label: g }))}
              selectedValues={group === 'ALL' ? [] : [group]}
              onApply={(vals, isAll) => {
                setGroup(isAll || vals.length === 0 ? 'ALL' : vals[0]);
              }}
            />

            {renderMetricToggleGroup()}

            {(group !== 'ALL' || statusFilter !== 'ALL') && (
              <button
                type="button"
                onClick={() => {
                  setGroup('ALL');
                  setStatusFilter('ALL');
                }}
                className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] font-semibold text-rose-700 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/40 whitespace-nowrap"
              >
                <X className="w-3 h-3" />
                Reset
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleExpandAllGroups}
              className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
            >
              Expand All
            </button>
            <button
              type="button"
              onClick={handleCollapseAllGroups}
              className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
            >
              Collapse All
            </button>

            <div className="flex items-center gap-1.5">
              <span className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                Level Periode:
              </span>
              <div className="inline-flex items-center p-0.5 rounded-lg bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                {(
                  [
                    { id: 'year', label: 'Tahun' },
                    { id: 'qtr', label: 'QTR' },
                    { id: 'month', label: 'Bulan' },
                    { id: 'date', label: 'Tanggal' },
                  ] as const
                ).map((lvl) => (
                  <button
                    key={lvl.id}
                    type="button"
                    onClick={() =>
                      applyPeriodPreset(
                        lvl.id,
                        setYearExpanded,
                        setExpandedQtrs,
                        setExpandedMonths
                      )
                    }
                    className={`px-2 py-0.5 rounded-md text-[11px] font-semibold transition-colors whitespace-nowrap ${
                      activePeriodLevel === lvl.id
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
                    }`}
                  >
                    {lvl.label}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>

        <GmHierarchyMatrixTable
          nodes={model.nodes}
          grandTotal={model.grandTotal}
          primaryColumnHeader="Group / Hierarki"
          tyYear={model.tyYear}
          lyYear={model.lyYear}
          visibleColumns={visibleColumns}
          selectedMetric={selectedMetric}
          expandedNodeIds={expandedNodeIds}
          visibleChildLimit={visibleChildLimit}
          unit={unit}
          onToggleNode={toggleGroupNode}
          onLoadMoreChildren={handleLoadMoreGroupChildren}
          onTogglePeriodColumn={handleTogglePeriodColumn}
          emptyMessage="Belum ada data transaksi GM% untuk filter ini."
        />
      </div>

      {/* TABLE 2: REPORT GM% PER TOKO (Identical structure: [+]/[-] Tahun->QTR->Bln->Tgl & Contr.% + Selected Metric) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
        <div className="px-3.5 py-2.5 bg-[#FDF9EC] dark:bg-slate-800/70 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 no-print">
          <div className="flex items-center gap-2">
            <div className="w-7 h-7 rounded-lg bg-[#DDD5B8]/80 dark:bg-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-amber-300">
              <Store className="w-3.5 h-3.5" />
            </div>
            <div>
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white leading-tight">
                Report GM% per Toko
              </h2>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <TableRefreshButton size="xs" onRefresh={handleRefresh} />
            {renderMetricToggleGroup()}

            <button
              type="button"
              onClick={handleCollapseAllStores}
              className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
            >
              Collapse All
            </button>

            <div className="flex items-center gap-1.5">
              <span className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                Level Periode:
              </span>
              <div className="inline-flex items-center p-0.5 rounded-lg bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                {(
                  [
                    { id: 'year', label: 'Tahun' },
                    { id: 'qtr', label: 'QTR' },
                    { id: 'month', label: 'Bulan' },
                    { id: 'date', label: 'Tanggal' },
                  ] as const
                ).map((lvl) => (
                  <button
                    key={lvl.id}
                    type="button"
                    onClick={() =>
                      applyPeriodPreset(
                        lvl.id,
                        setStoreYearExpanded,
                        setStoreExpandedQtrs,
                        setStoreExpandedMonths
                      )
                    }
                    className={`px-2 py-0.5 rounded-md text-[11px] font-semibold transition-colors whitespace-nowrap ${
                      activeStorePeriodLevel === lvl.id
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
                    }`}
                  >
                    {lvl.label}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>

        <GmHierarchyMatrixTable
          nodes={model.storeNodes}
          grandTotal={model.storeGrandTotal}
          primaryColumnHeader="Toko"
          tyYear={model.tyYear}
          lyYear={model.lyYear}
          visibleColumns={storeVisibleColumns}
          selectedMetric={selectedMetric}
          expandedNodeIds={storeExpandedNodeIds}
          visibleChildLimit={storeVisibleChildLimit}
          unit={unit}
          onToggleNode={toggleStoreNode}
          onLoadMoreChildren={handleLoadMoreStoreChildren}
          onTogglePeriodColumn={handleToggleStorePeriodColumn}
          emptyMessage="Belum ada data GM% per toko untuk periode dan filter ini."
        />
      </div>

      {/* TABLE 3: DETAIL GM% (5-Level Expand/Collapse Hierarchy: Dept -> Subdept -> Category -> Subcategory -> Item Name) */}
      <div className="bg-white dark:bg-[#0B1021] rounded-2xl border border-[#E8E2CC] dark:border-[#263044] shadow-xs">
        {/* Header Bar: Clean Title + Expand/Collapse All + Refresh */}
        <div className="px-4 py-3 rounded-t-2xl bg-[#FDF9EC] dark:bg-[#151C2C] border-b border-[#E8E2CC] dark:border-[#263044] flex flex-wrap items-center justify-between gap-2.5 no-print">
          <div className="flex items-center gap-2">
            <div className="w-7 h-7 rounded-lg bg-[#DDD5B8]/80 dark:bg-slate-800 border border-[#C9BE98]/60 dark:border-[#263044] flex items-center justify-center text-[#5C4E0E] dark:text-[#F59E0B]">
              <ListFilter className="w-3.5 h-3.5" />
            </div>
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white leading-tight">
              Detail GM%
            </h2>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" onRefresh={handleRefresh} />
            <button
              type="button"
              onClick={handleExpandAllDetail}
              disabled={detailTreeNodes.length === 0}
              className="px-2.5 py-1 rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors whitespace-nowrap shrink-0 disabled:opacity-40 cursor-pointer"
            >
              Buka Semua
            </button>
            <button
              type="button"
              onClick={handleCollapseAllDetail}
              disabled={detailExpandedIds.size === 0}
              className="px-2.5 py-1 rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors whitespace-nowrap shrink-0 disabled:opacity-40 cursor-pointer"
            >
              Tutup Semua
            </button>
          </div>
        </div>

        {/* Standardized Excel-Style Cascading Product Filter Bar + PERIODE pinned at Far Right (ml-auto) */}
        <div className="no-print px-3.5 py-2.5 bg-[#FAF6E8]/70 dark:bg-[#111827] border-b border-[#E8E2CC] dark:border-[#263044] flex flex-wrap items-center gap-2">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-0.5">
            <Filter className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B]" />
            <span>Filter:</span>
          </span>

          {DETAIL_FILTER_DEFS.map((def) => {
            const selectedArr = detailFilters[def.key];
            const options = detailFilterOptionsByKey[def.key];
            const isActive = selectedArr.length > 0;
            const isOpen = openDetailFilter === def.key;
            const singleLabel =
              selectedArr.length === 1
                ? options.find((o) => o.value === selectedArr[0])?.label ?? selectedArr[0]
                : '';
            const displayLabel =
              selectedArr.length === 1
                ? `${def.shortLabel}: ${singleLabel}`
                : selectedArr.length > 1
                  ? `${def.shortLabel} (${selectedArr.length})`
                  : `${def.label}: Semua`;

            return (
              <div key={def.key} className="relative">
                <button
                  type="button"
                  onClick={() =>
                    setOpenDetailFilter((prev) => (prev === def.key ? null : def.key))
                  }
                  className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[210px] cursor-pointer ${
                    isActive || isOpen
                      ? 'border-[#5C4E0E] dark:border-[#F59E0B] bg-[#DDD5B8]/60 dark:bg-[#F59E0B]/15 text-[#5C4E0E] dark:text-[#FACC15] font-semibold'
                      : 'border-[#E8E2CC] dark:border-[#263044] bg-white dark:bg-[#0B1021] text-slate-600 dark:text-slate-300 hover:border-[#C9BE98] dark:hover:border-slate-600'
                  }`}
                  title={`Filter ${def.label} (${options.length} pilihan tersedia)`}
                >
                  <span className="truncate">{displayLabel}</span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 shrink-0 opacity-70 transition-transform ${
                      isOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {isOpen && (
                  <ExcelFilterPopover
                    key={def.key}
                    className="absolute left-0 top-full mt-1.5 z-50"
                    widthClass={def.widthClass}
                    options={options}
                    selectedValues={selectedArr}
                    emptyMeansAll
                    onApply={(nextValues, isAll) =>
                      handleApplyDetailFilter(def.key, nextValues, isAll)
                    }
                    onCancel={() => setOpenDetailFilter(null)}
                  />
                )}
              </div>
            );
          })}

          {hasActiveDetailFilters && (
            <button
              type="button"
              onClick={handleResetDetailFilters}
              className="inline-flex items-center gap-1 ml-1 text-xs font-semibold text-[#5C4E0E] dark:text-[#F59E0B] hover:underline whitespace-nowrap shrink-0 cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
              <span>Reset Filter</span>
            </button>
          )}

          {/* Tombol PERIODE dipindahkan ke sisi paling kanan baris filter */}
          <div className="inline-flex items-center gap-1.5 ml-auto shrink-0">
            <span className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
              Periode:
            </span>
            {(() => {
              const yrNum = Number(effectiveDetailYear) || 2026;
              const sortedM = [...detailMonths].sort();
              const firstM = Number(sortedM[0]) || 1;
              const lastM = Number(sortedM[sortedM.length - 1]) || firstM;
              const range = isAllDetailMonthsSelected
                ? yearToRangeISO(yrNum)
                : {
                    startDate: monthYearToRangeISO(yrNum, firstM).startDate,
                    endDate: monthYearToRangeISO(yrNum, lastM).endDate,
                  };
              return (
                <SingleCalendarRangePicker
                  startDate={range.startDate}
                  endDate={range.endDate}
                  align="right"
                  displayLabel={
                    isAllDetailMonthsSelected
                      ? `Semua Bulan · ${yrNum}`
                      : detailMonths.length > 1
                        ? `${detailMonthsButtonLabel} · ${yrNum}`
                        : undefined
                  }
                  extraActionLabel="Semua Bulan"
                  onExtraAction={() => setDetailMonths([...ALL_GM_MONTH_CODES])}
                  onChangeRange={(startISO, endISO) => {
                    const { year, months } = extractMonthsInRange(startISO, endISO);
                    setDetailYear(String(year));
                    setDetailMonths(months);
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 rounded-xl border border-[#5C4E0E]/60 dark:border-[#F59E0B]/70 bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] px-2.5 py-1.5 text-xs font-bold text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}
          </div>
        </div>

        {/* Detail Hierarchy Table (Freeze Panes: sticky top-0 z-30 & sticky left-0 z-20/z-40) */}
        {(() => {
          const detailColumnGroups: Array<{
            key: string;
            groupTitle: string;
            lyLabel: string;
            tyLabel: string;
            monthCode?: string;
            isTotalGroup: boolean;
          }> = showPerMonthColumns
            ? [
                ...detailMonthColumns.map((mc) => ({
                  key: `m-${mc.code}`,
                  groupTitle: mc.full,
                  lyLabel: mc.lyLabel,
                  tyLabel: mc.tyLabel,
                  monthCode: mc.code,
                  isTotalGroup: false,
                })),
                {
                  key: 'total',
                  groupTitle: `Total (${detailMonthColumns.length} Bln)`,
                  lyLabel: detailPeriodData.lyLabel,
                  tyLabel: detailPeriodData.tyLabel,
                  isTotalGroup: true,
                },
              ]
            : [
                {
                  key: 'single',
                  groupTitle: detailMonthColumns[0]?.full ?? detailPeriodData.tyLabel,
                  lyLabel: detailMonthColumns[0]?.lyLabel ?? detailPeriodData.lyLabel,
                  tyLabel: detailMonthColumns[0]?.tyLabel ?? detailPeriodData.tyLabel,
                  monthCode: detailMonthColumns[0]?.code,
                  isTotalGroup: true,
                },
              ];
          const totalTableColSpan = 4 + detailColumnGroups.length * 10;
          const headerRowSpan = showPerMonthColumns ? 3 : 2;
          const zeroDual: DualPeriodMetric = {
            ty: { qty: 0, ns: 0, gp: 0, gmPct: 0 },
            ly: { qty: 0, ns: 0, gp: 0, gmPct: 0 },
          };

          const getRowStyleByDepth = (depth: number) => {
            if (depth === 0) {
              return {
                trBg: 'bg-[#FDF9EC] dark:bg-[#151C2C] hover:bg-[#F5EED6] dark:hover:bg-[#1E293B]',
                stickyBg:
                  'bg-[#FDF9EC] dark:bg-[#151C2C] group-hover:bg-[#F5EED6] dark:group-hover:bg-[#1E293B]',
                labelCls: 'font-bold text-xs text-[#5C4E0E] dark:text-[#FACC15]',
              };
            }
            if (depth === 1) {
              return {
                trBg: 'bg-[#FAF6E8]/80 dark:bg-[#111827] hover:bg-[#F3ECD2] dark:hover:bg-[#1A2438]',
                stickyBg:
                  'bg-[#FAF6E8] dark:bg-[#111827] group-hover:bg-[#F3ECD2] dark:group-hover:bg-[#1A2438]',
                labelCls: 'font-semibold text-xs text-[#5C4E0E] dark:text-slate-100',
              };
            }
            if (depth === 2) {
              return {
                trBg: 'bg-[#FDFBF4] dark:bg-[#0F172A] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C]',
                stickyBg:
                  'bg-[#FDFBF4] dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C]',
                labelCls: 'font-semibold text-xs text-slate-800 dark:text-slate-100',
              };
            }
            if (depth === 3) {
              return {
                trBg: 'bg-white dark:bg-[#0D1424] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C]',
                stickyBg:
                  'bg-white dark:bg-[#0D1424] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C]',
                labelCls: 'font-medium text-xs text-slate-700 dark:text-slate-200',
              };
            }
            return {
              trBg: 'bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4]/80 dark:hover:bg-[#151C2C]',
              stickyBg:
                'bg-white dark:bg-[#0B1021] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C]',
              labelCls: 'font-medium text-xs text-[#5C4E0E] dark:text-slate-100',
            };
          };

          return (
            <div className="overflow-auto max-h-[64vh] rounded-b-2xl">
              <table className="w-full border-separate border-spacing-0 text-xs">
                <thead className="sticky top-0 z-30">
                  {showPerMonthColumns && (
                    <tr className="bg-[#D5CCA8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100">
                      <th
                        rowSpan={headerRowSpan}
                        className="sticky left-0 z-40 bg-[#DDD5B8] dark:bg-[#151C2C] px-3 py-2 text-left font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] min-w-[300px] whitespace-nowrap shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]"
                      >
                        Struktur Produk / Item Name
                      </th>
                      <th
                        rowSpan={headerRowSpan}
                        className="px-2.5 py-2 text-left font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                      >
                        Role Group
                      </th>
                      {detailColumnGroups.map((grp) => (
                        <th
                          key={`g1-${grp.key}`}
                          colSpan={10}
                          className={`px-2.5 py-1.5 text-center font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap ${
                            grp.isTotalGroup
                              ? 'bg-[#CFC49B] dark:bg-indigo-950/80 text-[#4A3E0A] dark:text-indigo-200'
                              : 'bg-[#E5DEC3] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100'
                          }`}
                        >
                          {grp.groupTitle}
                        </th>
                      ))}
                      <th
                        rowSpan={headerRowSpan}
                        className="px-3 py-2 text-right font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                      >
                        Budget
                      </th>
                      <th
                        rowSpan={headerRowSpan}
                        className="px-3 py-2 text-center font-bold border-b border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                      >
                        Keterangan
                      </th>
                    </tr>
                  )}

                  <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100">
                    {!showPerMonthColumns && (
                      <>
                        <th
                          rowSpan={2}
                          className="sticky left-0 z-40 bg-[#DDD5B8] dark:bg-[#151C2C] px-3 py-2 text-left font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] min-w-[300px] whitespace-nowrap shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]"
                        >
                          Struktur Produk / Item Name
                        </th>
                        <th
                          rowSpan={2}
                          className="px-2.5 py-2 text-left font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                        >
                          Role Group
                        </th>
                      </>
                    )}
                    {detailColumnGroups.map((grp) => (
                      <React.Fragment key={`g2-${grp.key}`}>
                        <th
                          colSpan={5}
                          className="px-2 py-1.5 text-center font-semibold text-[#7A6A22] dark:text-slate-300 border-b border-r border-[#D6CEB2] dark:border-[#263044] bg-[#EFE9D5] dark:bg-[#111827] whitespace-nowrap"
                        >
                          {grp.lyLabel}
                        </th>
                        <th
                          colSpan={5}
                          className={`px-2 py-1.5 text-center font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap ${
                            grp.isTotalGroup && showPerMonthColumns
                              ? 'bg-[#D6CCAA] dark:bg-indigo-950/60'
                              : 'bg-[#DDD5B8] dark:bg-[#151C2C]'
                          }`}
                        >
                          {grp.tyLabel}
                        </th>
                      </React.Fragment>
                    ))}
                    {!showPerMonthColumns && (
                      <>
                        <th
                          rowSpan={2}
                          className="px-3 py-2 text-right font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                        >
                          Budget
                        </th>
                        <th
                          rowSpan={2}
                          className="px-3 py-2 text-center font-bold border-b border-[#C8BE9B] dark:border-[#263044] bg-[#DDD5B8] dark:bg-[#151C2C] whitespace-nowrap"
                        >
                          Keterangan
                        </th>
                      </>
                    )}
                  </tr>

                  <tr className="bg-[#F6F1E1] dark:bg-[#0F172A] text-[#5C4E0E] dark:text-slate-300 text-[10px] uppercase tracking-wide">
                    {detailColumnGroups.map((grp) => (
                      <React.Fragment key={`g3-${grp.key}`}>
                        <th className="px-2 py-1.5 text-right font-medium text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] bg-[#FAF7EC] dark:bg-[#0B1021] whitespace-nowrap">
                          Contr.%
                        </th>
                        <th className="px-2 py-1.5 text-right font-medium text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] bg-[#FAF7EC] dark:bg-[#0B1021] whitespace-nowrap">
                          QTY
                        </th>
                        <th className="px-2 py-1.5 text-right font-medium text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] bg-[#FAF7EC] dark:bg-[#0B1021] whitespace-nowrap">
                          NS
                        </th>
                        <th className="px-2 py-1.5 text-right font-medium text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] bg-[#FAF7EC] dark:bg-[#0B1021] whitespace-nowrap">
                          GP
                        </th>
                        <th className="px-2 py-1.5 text-right font-semibold text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#D6CEB2] dark:border-[#263044] bg-[#FAF7EC] dark:bg-[#0B1021] whitespace-nowrap">
                          GM%
                        </th>

                        <th className="px-2 py-1.5 text-right font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          Contr.%
                        </th>
                        <th className="px-2 py-1.5 text-right font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          QTY
                        </th>
                        <th className="px-2 py-1.5 text-right font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          NS
                        </th>
                        <th className="px-2 py-1.5 text-right font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          GP
                        </th>
                        <th className="px-2 py-1.5 text-right font-bold border-b border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                          GM%
                        </th>
                      </React.Fragment>
                    ))}
                  </tr>
                </thead>

                <tbody>
                  {flatDetailTreeRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={totalTableColSpan}
                        className="px-4 py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                      >
                        Belum ada data detail untuk filter yang dipilih.
                      </td>
                    </tr>
                  ) : (
                    flatDetailTreeRows.map((fRow) => {
                      if (fRow.type === 'load-more') {
                        return (
                          <tr
                            key={fRow.key}
                            className="bg-[#FDF9EC]/80 dark:bg-[#111827] border-b border-[#E8E2CC] dark:border-[#1E293B]"
                          >
                            <td
                              colSpan={totalTableColSpan}
                              className="px-4 py-2 text-left border-b border-[#E8E2CC] dark:border-[#1E293B]"
                              style={{ paddingLeft: `${16 + fRow.depth * 16}px` }}
                            >
                              <button
                                type="button"
                                onClick={() => handleLoadMoreDetailChildren(fRow.parentId!)}
                                className="text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] hover:underline cursor-pointer"
                              >
                                + Tampilkan{' '}
                                {Math.min(DETAIL_ROWS_STEP, fRow.remainingCount ?? 0)} baris
                                berikutnya ({formatNumber(fRow.remainingCount ?? 0, 0)} tersisa)
                              </button>
                            </td>
                          </tr>
                        );
                      }

                      const node = fRow.node!;
                      const hasChildren = node.children.length > 0;
                      const isExpanded = detailExpandedIds.has(node.id);
                      const isItem = node.level === 'item';
                      const styles = getRowStyleByDepth(node.depth);
                      const childUnit =
                        node.level !== 'item'
                          ? DETAIL_CHILD_UNIT_LABEL[node.level]
                          : undefined;

                      return (
                        <tr
                          key={node.id}
                          onClick={hasChildren ? () => toggleDetailNode(node.id) : undefined}
                          className={`group ${styles.trBg} ${
                            hasChildren ? 'cursor-pointer' : ''
                          } transition-colors`}
                        >
                          {/* Sticky Left Hierarchy Cell */}
                          <td
                            className={`sticky left-0 z-20 ${styles.stickyBg} px-3 py-2 border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.16)] min-w-[300px] whitespace-nowrap transition-colors`}
                          >
                            <div
                              className="inline-flex items-center gap-1.5"
                              style={{ paddingLeft: `${node.depth * 16}px` }}
                            >
                              {hasChildren ? (
                                <button
                                  type="button"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    toggleDetailNode(node.id);
                                  }}
                                  aria-label={isExpanded ? 'Tutup rincian' : 'Buka rincian'}
                                  className={`w-4 h-4 rounded inline-flex items-center justify-center shrink-0 transition-colors cursor-pointer ${
                                    isExpanded
                                      ? 'text-[#5C4E0E] dark:text-[#F59E0B]'
                                      : 'text-[#7A6A22] dark:text-slate-400 group-hover:text-[#5C4E0E] dark:group-hover:text-[#F59E0B]'
                                  }`}
                                >
                                  {isExpanded ? (
                                    <ChevronDown className="w-3.5 h-3.5" />
                                  ) : (
                                    <ChevronRight className="w-3.5 h-3.5" />
                                  )}
                                </button>
                              ) : (
                                <span className="w-4 h-4 inline-flex items-center justify-center shrink-0 text-[10px] text-[#B8AC7E] dark:text-slate-600">
                                  •
                                </span>
                              )}

                              <span
                                className={`${styles.labelCls} max-w-[260px] truncate`}
                                title={node.label}
                              >
                                {node.label}
                              </span>

                              {!isItem && childUnit && (
                                <span className="px-1.5 py-0.2 rounded-md text-[10px] font-mono-num font-medium bg-[#DDD5B8]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-400 border border-[#C9BE98]/60 dark:border-[#263044] shrink-0">
                                  {node.children.length} {childUnit}
                                </span>
                              )}

                              {isItem && node.tag && (
                                <span className="px-1.5 py-0.2 rounded bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                                  {node.tag}
                                </span>
                              )}
                              {isItem && node.itemCode && (
                                <span className="text-[10px] font-mono-num text-[#9C8D4A] dark:text-slate-500 shrink-0">
                                  {node.itemCode}
                                </span>
                              )}
                            </div>
                          </td>

                          <td className="px-2.5 py-2 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                            {node.groupName}
                          </td>

                          {detailColumnGroups.map((grp) => {
                            const cellDual = grp.isTotalGroup
                              ? node.total
                              : (grp.monthCode ? node.byMonth?.[grp.monthCode] : undefined) ??
                                zeroDual;
                            const gtDual = grp.isTotalGroup
                              ? detailTable.grandTotal.total
                              : (grp.monthCode
                                  ? detailTable.grandTotal.byMonth?.[grp.monthCode]
                                  : undefined) ?? zeroDual;
                            const lyHasData =
                              Math.abs(cellDual.ly.ns) > 1e-6 || Math.abs(cellDual.ly.qty) > 1e-6;
                            const tyHasData =
                              Math.abs(cellDual.ty.ns) > 1e-6 || Math.abs(cellDual.ty.qty) > 1e-6;
                            const lyContrib = computeContribPct(cellDual.ly.ns, gtDual.ly.ns);
                            const tyContrib = computeContribPct(cellDual.ty.ns, gtDual.ty.ns);
                            const tyUnder = tyHasData && cellDual.ty.gmPct + 1e-6 < node.budgetPct;
                            const totalHighlight =
                              grp.isTotalGroup && showPerMonthColumns
                                ? 'bg-[#FDF9EC]/50 dark:bg-indigo-950/15'
                                : '';
                            const parentWeight = node.depth === 0 ? 'font-bold' : node.depth <= 2 ? 'font-semibold' : '';

                            return (
                              <React.Fragment key={`${node.id}-${grp.key}`}>
                                {/* LY */}
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 bg-[#FAF7EC]/50 dark:bg-slate-950/30 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${parentWeight}`}>
                                  {formatContribCell(lyContrib, lyHasData)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 bg-[#FAF7EC]/50 dark:bg-slate-950/30 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${parentWeight}`}>
                                  {formatQtyCell(cellDual.ly.qty)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 bg-[#FAF7EC]/50 dark:bg-slate-950/30 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${parentWeight}`}>
                                  {formatNsCell(cellDual.ly.ns, unit)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 bg-[#FAF7EC]/50 dark:bg-slate-950/30 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${parentWeight}`}>
                                  {formatNsCell(cellDual.ly.gp, unit)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-300 bg-[#FAF7EC]/50 dark:bg-slate-950/30 border-b border-r border-[#D6CEB2] dark:border-[#263044] whitespace-nowrap ${parentWeight}`}>
                                  {formatGmCell(cellDual.ly.gmPct, lyHasData)}
                                </td>

                                {/* TY */}
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${totalHighlight} ${parentWeight}`}>
                                  {formatContribCell(tyContrib, tyHasData)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${totalHighlight} ${parentWeight}`}>
                                  {formatQtyCell(cellDual.ty.qty)}
                                </td>
                                <td className={`px-2 py-2 text-right font-mono-num tabular-nums text-slate-900 dark:text-slate-100 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${totalHighlight} ${parentWeight}`}>
                                  {formatNsCell(cellDual.ty.ns, unit)}
                                </td>
                                <td
                                  className={`px-2 py-2 text-right font-mono-num tabular-nums border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap ${totalHighlight} ${parentWeight} ${
                                    cellDual.ty.gp < 0
                                      ? 'text-red-600 dark:text-rose-400'
                                      : 'text-slate-900 dark:text-slate-200'
                                  }`}
                                >
                                  {formatNsCell(cellDual.ty.gp, unit)}
                                </td>
                                <td
                                  className={`px-2 py-2 text-right font-mono-num tabular-nums font-bold border-b border-r border-[#E8E2CC] dark:border-[#263044] whitespace-nowrap ${totalHighlight} ${
                                    !tyHasData
                                      ? 'text-slate-400 dark:text-slate-600'
                                      : tyUnder
                                        ? 'text-red-600 dark:text-rose-400'
                                        : 'text-slate-900 dark:text-emerald-400'
                                  }`}
                                >
                                  {formatGmCell(cellDual.ty.gmPct, tyHasData)}
                                </td>
                              </React.Fragment>
                            );
                          })}

                          <td className="px-3 py-2 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-200 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] bg-[#FDF9EC]/30 dark:bg-slate-900/30 whitespace-nowrap">
                            {formatPercent(node.budgetPct, false, 2)}
                          </td>
                          <td className="px-3 py-2 text-center border-b border-[#E8E2CC] dark:border-[#1E293B] bg-[#FDF9EC]/30 dark:bg-slate-900/30 whitespace-nowrap">
                            {renderKeteranganBadge(node.keterangan)}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>

                {/* Sticky Bottom Grand Total Row (Always visible even when all parents are collapsed) */}
                {detailTable.rows.length > 0 && (
                  <tfoot className="sticky bottom-0 z-30">
                    <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-white font-bold">
                      <td className="sticky left-0 z-40 bg-[#DDD5B8] dark:bg-[#151C2C] px-3 py-2.5 text-left border-t-2 border-r border-[#C8BE9B] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)] whitespace-nowrap">
                        Grand Total
                      </td>
                      <td className="px-2.5 py-2.5 text-left text-[11px] border-t-2 border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                        {formatNumber(detailTreeNodes.length, 0)} dept ·{' '}
                        {formatNumber(detailTable.rows.length, 0)} item
                      </td>

                      {detailColumnGroups.map((grp) => {
                        const gtDual = grp.isTotalGroup
                          ? detailTable.grandTotal.total
                          : (grp.monthCode
                              ? detailTable.grandTotal.byMonth?.[grp.monthCode]
                              : undefined) ?? zeroDual;
                        const lyHas = Math.abs(gtDual.ly.ns) > 1e-6;
                        const tyHas = Math.abs(gtDual.ty.ns) > 1e-6;
                        return (
                          <React.Fragment key={`gt-${grp.key}`}>
                            {/* LY */}
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-[#111827] border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {lyHas ? '100,0%' : '-'}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-[#111827] border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatQtyCell(gtDual.ly.qty)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-[#111827] border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatNsCell(gtDual.ly.ns, unit)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-[#111827] border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatNsCell(gtDual.ly.gp, unit)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums bg-[#E6DFC5] dark:bg-[#111827] border-t-2 border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                              {formatGmCell(gtDual.ly.gmPct, lyHas)}
                            </td>

                            {/* TY */}
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {tyHas ? '100,0%' : '-'}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatQtyCell(gtDual.ty.qty)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatNsCell(gtDual.ty.ns, unit)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#C8BE9B]/60 dark:border-[#263044] whitespace-nowrap">
                              {formatNsCell(gtDual.ty.gp, unit)}
                            </td>
                            <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                              {formatGmCell(gtDual.ty.gmPct, tyHas)}
                            </td>
                          </React.Fragment>
                        );
                      })}

                      <td className="px-3 py-2.5 text-right font-mono-num tabular-nums bg-[#D2C8A5] dark:bg-[#1E293B] border-t-2 border-r border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                        {formatPercent(detailTable.grandTotal.budgetPct, false, 2)}
                      </td>
                      <td className="px-3 py-2.5 text-center bg-[#D2C8A5] dark:bg-[#1E293B] border-t-2 border-[#C8BE9B] dark:border-[#263044] whitespace-nowrap">
                        {renderKeteranganBadge(detailTable.grandTotal.keterangan)}
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          );
        })()}
      </div>

      {/* Reference Footer Note: Rumus & Sumber Data */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 text-xs text-[#7A6A22] dark:text-slate-400 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
        <div>
          <strong className="text-[#5C4E0E] dark:text-slate-200">Rumus &amp; Sumber Data:</strong>{' '}
          GM% = (Total GP ÷ Total NS DPP) × 100%. Sales 2024–2025 menggunakan Net Sales DPP &amp;
          Profit Exc PPN / Total HPP file sales; Sales 2026 menggunakan Sales DPP dengan HPP otomatis
          dari Master Produk. Contr.% mengikuti nilai aktif (QTY / NS / GP / GM%). Budget GM% &amp;
          Role Group mengambil langsung dari Master Tag Produk.
        </div>
        <div className="font-mono-num tabular-nums shrink-0 text-[#5C4E0E] dark:text-slate-300 font-semibold">
          {formatNumber(model.matchedTxLines, 0)} baris transaksi diproses
        </div>
      </div>
    </div>
  );
};
