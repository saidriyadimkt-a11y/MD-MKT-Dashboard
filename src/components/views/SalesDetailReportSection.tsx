import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  FileDown,
  FileSpreadsheet,
  ArrowUpDown,
  ArrowUp,
  ArrowDown,
  Filter,
  ChevronDown,
  Plus,
  Minus,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { DisplayUnit } from '../../types/retail';
import { formatPercent, formatReportAmount } from '../../utils/formatters';
import {
  DetailSortColumn,
  HierarchyFilterOptions,
  HierarchyFilters,
  HierarchyLevel,
  SalesDetailLeafRecord,
  SalesDetailRow,
  computeSalesDetailChildren,
  getNextHierarchyLevel,
} from '../../utils/salesDetailCalc';
import { QtyRangeAnalysisSection } from './QtyRangeAnalysisSection';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { exportWorkbookXLSX } from '../../utils/promoMerchEngine';

interface SalesDetailReportSectionProps {
  groupBy: HierarchyLevel;
  onChangeGroupBy: (lvl: HierarchyLevel) => void;
  selectedLabels: string[] | null;
  onChangeSelectedLabels: (labels: string[] | null) => void;
  hierarchyFilters: HierarchyFilters;
  hierarchyOptions: HierarchyFilterOptions;
  onChangeHierarchyFilters: (next: HierarchyFilters) => void;
  sortCol: DetailSortColumn;
  sortDir: 'asc' | 'desc';
  onSort: (col: DetailSortColumn) => void;
  allLabels: string[];
  detailRows: SalesDetailRow[];
  leafRecords?: SalesDetailLeafRecord[];
  grandTotal: SalesDetailRow;
  ly2MonthLabel: string;
  ly1MonthLabel: string;
  lmMonthLabel: string;
  currMonthLabel: string;
  onExportPdf: () => void;
}

const HIERARCHY_LEVELS: Array<{ id: HierarchyLevel; label: string; shortLabel: string }> = [
  { id: 'dept', label: 'Department', shortLabel: 'Dept' },
  { id: 'subdept', label: 'Subdepartment', shortLabel: 'Subdept' },
  { id: 'category', label: 'Category', shortLabel: 'Category' },
  { id: 'subcategory', label: 'Subcategory', shortLabel: 'Subcategory' },
  { id: 'item', label: 'Item', shortLabel: 'Item' },
];

const LEVEL_BADGE_SHORT: Record<HierarchyLevel, string> = {
  dept: 'DEPT',
  subdept: 'SUBDEPT',
  category: 'CAT',
  subcategory: 'SUBCAT',
  item: 'ITEM',
};

const DETAIL_PAGE_SIZE = 100;
const CHILD_SLICE_INITIAL = 50;
const CHILD_SLICE_STEP = 50;

interface FlattenedDetailDisplayItem {
  type: 'row' | 'load-more';
  key: string;
  row?: SalesDetailRow;
  level: HierarchyLevel;
  depth: number;
  path?: Partial<Record<HierarchyLevel, string>>;
  canExpand?: boolean;
  isExpanded?: boolean;
  parentKey?: string;
  remainingCount?: number;
}

export const SalesDetailReportSection: React.FC<SalesDetailReportSectionProps> = ({
  groupBy,
  onChangeGroupBy,
  selectedLabels,
  onChangeSelectedLabels,
  hierarchyFilters,
  hierarchyOptions,
  onChangeHierarchyFilters,
  sortCol,
  sortDir,
  onSort,
  allLabels,
  detailRows,
  leafRecords = [],
  grandTotal,
  ly2MonthLabel,
  ly1MonthLabel,
  lmMonthLabel,
  currMonthLabel,
  onExportPdf,
}) => {
  const { settings, currentUser, products } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? false;

  const [activeTab, setActiveTab] = useState<'detail' | 'qty-range'>('detail');
  const [page, setPage] = useState(1);
  const [expandedKeys, setExpandedKeys] = useState<Set<string>>(() => new Set());
  const [childVisibleLimits, setChildVisibleLimits] = useState<Record<string, number>>({});
  const [labelColWidth, setLabelColWidth] = useState<number>(() => {
    try {
      const saved = Number(localStorage.getItem('sales_detail_label_col_width'));
      if (Number.isFinite(saved) && saved >= 180 && saved <= 720) return saved;
    } catch {
      // ignore storage errors
    }
    return 260;
  });

  const startResizeLabelCol = (e: React.MouseEvent<HTMLDivElement>) => {
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startW = labelColWidth;
    let latestW = startW;

    const onMove = (ev: MouseEvent) => {
      latestW = Math.min(720, Math.max(180, Math.round(startW + (ev.clientX - startX))));
      setLabelColWidth(latestW);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      try {
        localStorage.setItem('sales_detail_label_col_width', String(latestW));
      } catch {
        // ignore storage errors
      }
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const [openHierarchyLevel, setOpenHierarchyLevel] = useState<HierarchyLevel | null>(null);
  const [hierarchyPos, setHierarchyPos] = useState<{ top: number; left: number; maxHeight: number }>({
    top: 0,
    left: 0,
    maxHeight: 340,
  });
  const hierarchyPopoverRef = useRef<HTMLDivElement | null>(null);
  const hierarchyBtnRefs = useRef<Record<HierarchyLevel, HTMLButtonElement | null>>({
    dept: null,
    subdept: null,
    category: null,
    subcategory: null,
    item: null,
  });

  const unit = settings.displayUnit;

  // Reset pagination & expanded tree state when dataset/filter/sort/group changes
  useEffect(() => {
    setPage(1);
  }, [groupBy, detailRows.length, sortCol, sortDir, hierarchyFilters]);

  useEffect(() => {
    setExpandedKeys(new Set());
    setChildVisibleLimits({});
  }, [groupBy, hierarchyFilters, selectedLabels]);

  const totalPages = Math.max(1, Math.ceil(detailRows.length / DETAIL_PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const visibleDetailRows = useMemo(() => {
    if (detailRows.length <= DETAIL_PAGE_SIZE) return detailRows;
    const start = (safePage - 1) * DETAIL_PAGE_SIZE;
    return detailRows.slice(start, start + DETAIL_PAGE_SIZE);
  }, [detailRows, safePage]);

  // Fast O(1) lookup set of keys that have children at the active groupBy level
  const expandableTopKeySet = useMemo(() => {
    const set = new Set<string>();
    if (!getNextHierarchyLevel(groupBy) || leafRecords.length === 0) return set;
    for (let i = 0; i < leafRecords.length; i++) {
      const val = leafRecords[i][groupBy];
      if (val) set.add(val);
    }
    return set;
  }, [groupBy, leafRecords]);

  const flattenedDisplayItems = useMemo<FlattenedDetailDisplayItem[]>(() => {
    const result: FlattenedDetailDisplayItem[] = [];
    const nextFromRoot = getNextHierarchyLevel(groupBy);

    const pushSubtree = (
      row: SalesDetailRow,
      level: HierarchyLevel,
      depth: number,
      path: Partial<Record<HierarchyLevel, string>>
    ) => {
      const nextLvl = getNextHierarchyLevel(level);
      const canExpand =
        nextLvl !== null &&
        leafRecords.length > 0 &&
        (depth === 0 ? expandableTopKeySet.has(row.label) : true);
      const isExpanded = canExpand && expandedKeys.has(row.key);

      result.push({
        type: 'row',
        key: row.key,
        row,
        level,
        depth,
        path,
        canExpand,
        isExpanded,
      });

      if (!isExpanded || !nextLvl) return;

      const children = computeSalesDetailChildren({
        parentRow: row,
        parentLevel: level,
        parentPath: path,
        leafRecords,
        grandTotalNsCm: grandTotal.nsCm,
        sortCol,
        sortDir,
      });

      const limit = childVisibleLimits[row.key] ?? CHILD_SLICE_INITIAL;
      const shown = children.length > limit ? children.slice(0, limit) : children;

      for (let c = 0; c < shown.length; c++) {
        const childRow = shown[c];
        pushSubtree(childRow, nextLvl, depth + 1, {
          ...path,
          [nextLvl]: childRow.label,
        });
      }

      if (children.length > shown.length) {
        result.push({
          type: 'load-more',
          key: `${row.key}::__more__`,
          level: nextLvl,
          depth: depth + 1,
          parentKey: row.key,
          remainingCount: children.length - shown.length,
        });
      }
    };

    for (let i = 0; i < visibleDetailRows.length; i++) {
      const r = visibleDetailRows[i];
      if (!nextFromRoot) {
        result.push({
          type: 'row',
          key: r.key,
          row: r,
          level: groupBy,
          depth: 0,
          canExpand: false,
          isExpanded: false,
        });
      } else {
        pushSubtree(r, groupBy, 0, { [groupBy]: r.label });
      }
    }

    return result;
  }, [
    visibleDetailRows,
    groupBy,
    leafRecords,
    expandableTopKeySet,
    expandedKeys,
    childVisibleLimits,
    grandTotal.nsCm,
    sortCol,
    sortDir,
  ]);

  const toggleRowExpand = (rowKey: string) => {
    setExpandedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(rowKey)) next.delete(rowKey);
      else next.add(rowKey);
      return next;
    });
  };

  const handleLoadMoreChildren = (parentKey: string) => {
    setChildVisibleLimits((prev) => ({
      ...prev,
      [parentKey]: (prev[parentKey] ?? CHILD_SLICE_INITIAL) + CHILD_SLICE_STEP,
    }));
  };

  const computePopoverAnchor = (
    el: HTMLElement,
    popoverWidth: number
  ): { top: number; left: number; maxHeight: number; offscreen: boolean } => {
    const rect = el.getBoundingClientRect();
    const offscreen = rect.bottom < 0 || rect.top > window.innerHeight;
    const left = Math.max(12, Math.min(rect.left, window.innerWidth - popoverWidth - 12));
    const top = rect.bottom + 4;
    const availBelow = Math.max(160, window.innerHeight - top - 16);
    return {
      top,
      left,
      maxHeight: Math.min(360, availBelow),
      offscreen,
    };
  };

  // Keep open filter popover anchored to its trigger button when scrolling up/down
  useEffect(() => {
    if (!openHierarchyLevel) return;

    const syncPositions = () => {
      if (openHierarchyLevel) {
        const btn = hierarchyBtnRefs.current[openHierarchyLevel];
        if (btn) {
          const next = computePopoverAnchor(btn, 288);
          if (next.offscreen) {
            setOpenHierarchyLevel(null);
          } else {
            setHierarchyPos({ top: next.top, left: next.left, maxHeight: next.maxHeight });
          }
        }
      }
    };

    window.addEventListener('scroll', syncPositions, true);
    window.addEventListener('resize', syncPositions);
    return () => {
      window.removeEventListener('scroll', syncPositions, true);
      window.removeEventListener('resize', syncPositions);
    };
  }, [openHierarchyLevel]);

  const activeColTitle =
    groupBy === 'dept'
      ? 'DEPARTMENT'
      : groupBy === 'subdept'
        ? 'SUBDEPARTMENT'
        : groupBy === 'category'
          ? 'CATEGORY'
          : groupBy === 'subcategory'
            ? 'SUBCATEGORY'
            : 'ITEM';

  const isFiltered = selectedLabels !== null && selectedLabels.length < allLabels.length;
  const hasHierarchyFilter =
    hierarchyFilters.dept.length > 0 ||
    hierarchyFilters.subdept.length > 0 ||
    hierarchyFilters.category.length > 0 ||
    hierarchyFilters.subcategory.length > 0 ||
    hierarchyFilters.item.length > 0;

  const toggleHierarchyPopover = (lvl: HierarchyLevel) => {
    if (openHierarchyLevel === lvl) {
      setOpenHierarchyLevel(null);
      return;
    }
    const btn = hierarchyBtnRefs.current[lvl];
    if (btn) {
      const next = computePopoverAnchor(btn, 288);
      setHierarchyPos({ top: next.top, left: next.left, maxHeight: next.maxHeight });
    }
    setOpenHierarchyLevel(lvl);
  };

  const handleApplyHierarchyFilter = (
    lvl: HierarchyLevel,
    nextValues: string[],
    isAllSelected: boolean
  ) => {
    // Empty array means "All selected" in HierarchyFilters
    const resolved = isAllSelected || nextValues.length === 0 ? [] : nextValues;
    const next: HierarchyFilters = { ...hierarchyFilters, [lvl]: resolved };
    // Clear descendant selections when a parent changes so stale values never lock out rows
    if (lvl === 'dept') {
      next.subdept = [];
      next.category = [];
      next.subcategory = [];
      next.item = [];
    } else if (lvl === 'subdept') {
      next.category = [];
      next.subcategory = [];
      next.item = [];
    } else if (lvl === 'category') {
      next.subcategory = [];
      next.item = [];
    } else if (lvl === 'subcategory') {
      next.item = [];
    }
    onChangeHierarchyFilters(next);
    setOpenHierarchyLevel(null);
  };

  const handleResetAllFilters = () => {
    onChangeHierarchyFilters({ dept: [], subdept: [], category: [], subcategory: [], item: [] });
    onChangeSelectedLabels(null);
  };

  const renderAmountCell = (val: number, bold = false) => {
    const formatted = formatReportAmount(val, unit, 1, false);
    const isZeroDisplay =
      formatted === '0' ||
      formatted === '0,0' ||
      formatted === '0,00' ||
      formatted === '-0' ||
      formatted === '-0,0' ||
      formatted === '-0,00';
    const displayText =
      formatted === '-0' || formatted === '-0,0' || formatted === '-0,00'
        ? formatted.slice(1)
        : formatted;
    const colorClass = isZeroDisplay
      ? 'text-slate-500 dark:text-slate-400'
      : val < 0
        ? 'text-red-600 dark:text-rose-400'
        : 'text-slate-900 dark:text-emerald-400';
    return (
      <span className={`font-mono-num ${bold ? 'font-bold' : 'font-medium'} ${colorClass}`}>
        {displayText}
      </span>
    );
  };

  const renderQtyCell = (val: number, bold = false) => {
    const rounded = Math.round(val);
    const colorClass =
      rounded < 0
        ? 'text-red-600 dark:text-rose-400'
        : rounded === 0
          ? 'text-slate-500 dark:text-slate-400'
          : 'text-slate-900 dark:text-emerald-400';
    return (
      <span className={`font-mono-num ${bold ? 'font-bold' : 'font-medium'} ${colorClass}`}>
        {rounded.toLocaleString('id-ID')}
      </span>
    );
  };

  const renderPercentCell = (val: number, decimals: number, bold = false) => {
    const rounded = Number(val.toFixed(decimals));
    const colorClass =
      rounded < 0
        ? 'text-red-600 dark:text-rose-400'
        : rounded > 0
          ? 'text-slate-900 dark:text-emerald-400'
          : 'text-slate-500 dark:text-slate-400';
    return (
      <span className={`font-mono-num ${bold ? 'font-bold' : 'font-medium'} ${colorClass}`}>
        {rounded.toFixed(decimals)}%
      </span>
    );
  };

  const renderGrowth = (val: number | null, bold = false) => {
    if (val === null) return <span className="text-slate-400">-</span>;
    const rounded = Number(val.toFixed(1));
    const colorClass =
      rounded < 0
        ? 'text-red-600 dark:text-rose-400'
        : rounded > 0
          ? 'text-slate-900 dark:text-emerald-400'
          : 'text-slate-500 dark:text-slate-400';
    return (
      <span className={`font-mono-num ${bold ? 'font-bold' : 'font-semibold'} ${colorClass}`}>
        {formatPercent(val)}
      </span>
    );
  };

  const renderSortIcon = (col: DetailSortColumn) => {
    if (sortCol !== col) return <ArrowUpDown className="w-3 h-3 opacity-40" />;
    return sortDir === 'asc' ? (
      <ArrowUp className="w-3 h-3 text-[#F9A602]" />
    ) : (
      <ArrowDown className="w-3 h-3 text-[#F9A602]" />
    );
  };

  return (
    <section className="space-y-4">
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6 space-y-4">
        {/* Title Only + Sub-tabs (Detail Sales | Analisis Range QTY) + Ekspor PDF */}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-3">
            <h2 className="text-base font-bold text-slate-900 dark:text-white whitespace-nowrap">
              {activeTab === 'detail' ? 'Detail Sales' : 'Analisis Range QTY'}
            </h2>

            {activeTab === 'detail' && (
              <div className="no-print flex flex-wrap items-center gap-2">
                <span className="text-xs font-semibold text-slate-500 dark:text-slate-400 whitespace-nowrap">
                  Tampilkan Baris per:
                </span>
                <div className="flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                  {HIERARCHY_LEVELS.map((lvl) => (
                    <button
                      key={lvl.id}
                      type="button"
                      onClick={() => {
                        onChangeGroupBy(lvl.id);
                        setOpenHierarchyLevel(null);
                      }}
                      className={`px-3 py-1.5 rounded-lg font-medium transition-colors whitespace-nowrap shrink-0 ${
                        groupBy === lvl.id
                          ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-xs'
                          : 'text-slate-500 dark:text-slate-400'
                      }`}
                    >
                      {lvl.label}
                    </button>
                  ))}
                </div>

                {(isFiltered || hasHierarchyFilter) && (
                  <button
                    type="button"
                    onClick={handleResetAllFilters}
                    className="inline-flex items-center gap-1 text-xs font-semibold text-[#F9A602] hover:underline whitespace-nowrap ml-1"
                  >
                    <X className="w-3.5 h-3.5" />
                    <span>Reset Filter</span>
                  </button>
                )}
              </div>
            )}
          </div>

          <div className="no-print flex flex-wrap items-center gap-2.5">
            <div className="inline-flex items-center gap-1 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
              <button
                type="button"
                onClick={() => setActiveTab('detail')}
                className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  activeTab === 'detail'
                    ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                    : 'text-slate-600 dark:text-slate-300'
                }`}
              >
                Detail Sales
              </button>
              <button
                type="button"
                onClick={() => {
                  setActiveTab('qty-range');
                  setOpenHierarchyLevel(null);
                }}
                className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  activeTab === 'qty-range'
                    ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                    : 'text-slate-600 dark:text-slate-300'
                }`}
              >
                Analisis Range QTY
              </button>
            </div>

            <TableRefreshButton size="sm" />

            {canExport && activeTab === 'detail' && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    const leafMetaByItem = new Map<
                      string,
                      { dept: string; subdept: string; category: string; subcategory: string }
                    >();
                    leafRecords.forEach((lr) => {
                      if (lr.item && !leafMetaByItem.has(lr.item)) {
                        leafMetaByItem.set(lr.item, {
                          dept: lr.dept,
                          subdept: lr.subdept,
                          category: lr.category,
                          subcategory: lr.subcategory,
                        });
                      }
                    });
                    const productByName = new Map<string, (typeof products)[number]>();
                    products.forEach((p) => {
                      const key = (p.name || '').trim().toUpperCase();
                      if (key && !productByName.has(key)) productByName.set(key, p);
                    });

                    const formatDetailExcelRow = (
                      r: SalesDetailRow,
                      meta?: {
                        dept?: string;
                        subdept?: string;
                        category?: string;
                        subcategory?: string;
                        itemCode?: string;
                      },
                      includeHierarchy = true
                    ): Record<string, string | number> => ({
                      ...(includeHierarchy
                        ? {
                            Department: meta?.dept ?? '-',
                            Subdepartment: meta?.subdept ?? '-',
                            Category: meta?.category ?? '-',
                            Subcategory: meta?.subcategory ?? '-',
                            'Item Code': meta?.itemCode ?? '-',
                            Item: r.label,
                          }
                        : {
                            [activeColTitle]: r.label,
                          }),
                      '%Cont NS (%)': Number(r.contNs.toFixed(2)),
                      [`QTY ${ly2MonthLabel}`]: Math.round(r.qtyLy2),
                      [`QTY ${ly1MonthLabel}`]: Math.round(r.qtyLy1),
                      [`QTY ${lmMonthLabel}`]: Math.round(r.qtyLm),
                      [`QTY ${currMonthLabel}`]: Math.round(r.qtyCm),
                      'QTY Trgt': Math.round(r.qtyTrgt),
                      'QTY Grt LM (%)': r.qtyGrtLm !== null ? Number(r.qtyGrtLm.toFixed(2)) : '-',
                      'QTY Grt LY (%)': r.qtyGrtLy !== null ? Number(r.qtyGrtLy.toFixed(2)) : '-',
                      'QTY ACHV (%)': Number(r.qtyAchv.toFixed(2)),
                      [`NS ${ly2MonthLabel}`]: Math.round(r.nsLy2),
                      [`NS ${ly1MonthLabel}`]: Math.round(r.nsLy1),
                      [`NS ${lmMonthLabel}`]: Math.round(r.nsLm),
                      [`NS ${currMonthLabel}`]: Math.round(r.nsCm),
                      'NS Trgt': Math.round(r.nsTrgt),
                      'NS Grt LM (%)': r.nsGrtLm !== null ? Number(r.nsGrtLm.toFixed(2)) : '-',
                      'NS Grt LY (%)': r.nsGrtLy !== null ? Number(r.nsGrtLy.toFixed(2)) : '-',
                      'NS ACHV (%)': Number(r.nsAchv.toFixed(2)),
                      [`GP ${ly2MonthLabel}`]: Math.round(r.gpLy2),
                      [`GP ${ly1MonthLabel}`]: Math.round(r.gpLy1),
                      [`GP ${lmMonthLabel}`]: Math.round(r.gpLm),
                      [`GP ${currMonthLabel}`]: Math.round(r.gpCm),
                      'GP Trgt': Math.round(r.gpTrgt),
                      'GP Grt LM (%)': r.gpGrtLm !== null ? Number(r.gpGrtLm.toFixed(2)) : '-',
                      'GP Grt LY (%)': r.gpGrtLy !== null ? Number(r.gpGrtLy.toFixed(2)) : '-',
                      'GP ACHV (%)': Number(r.gpAchv.toFixed(2)),
                      [`%GM ${ly2MonthLabel}`]: Number(r.gmLy2.toFixed(2)),
                      [`%GM ${ly1MonthLabel}`]: Number(r.gmLy1.toFixed(2)),
                      [`%GM ${lmMonthLabel}`]: Number(r.gmLm.toFixed(2)),
                      [`%GM ${currMonthLabel}`]: Number(r.gmCm.toFixed(2)),
                      '%GM Trgt': Number(r.gmTrgt.toFixed(2)),
                      '%GM Grt LM (pt)': r.gmGrtLm !== null ? Number(r.gmGrtLm.toFixed(2)) : '-',
                      '%GM Grt LY (pt)': r.gmGrtLy !== null ? Number(r.gmGrtLy.toFixed(2)) : '-',
                      '%GM ACHV (%)': Number(r.gmAchv.toFixed(2)),
                    });

                    if (groupBy === 'item') {
                      const itemRows = detailRows.map((r) => {
                        const lMeta = leafMetaByItem.get(r.label);
                        const prod = productByName.get(r.label.trim().toUpperCase());
                        return formatDetailExcelRow(
                          r,
                          {
                            dept: lMeta?.dept ?? prod?.dept ?? '-',
                            subdept: lMeta?.subdept ?? prod?.subdept ?? '-',
                            category: lMeta?.category ?? prod?.category ?? '-',
                            subcategory: lMeta?.subcategory ?? prod?.subcategory ?? '-',
                            itemCode: prod?.itemCode ?? '-',
                          },
                          true
                        );
                      });
                      itemRows.push(
                        formatDetailExcelRow(
                          grandTotal,
                          {
                            dept: 'GRAND TOTAL',
                            subdept: '',
                            category: '',
                            subcategory: '',
                            itemCode: '',
                          },
                          true
                        )
                      );
                      void exportWorkbookXLSX(`Detail_Sales_Item_${currMonthLabel}.xlsx`, [
                        { name: 'Detail Item', rows: itemRows },
                      ]);
                    } else {
                      const summaryRows = [
                        ...detailRows.map((r) => formatDetailExcelRow(r, undefined, false)),
                        formatDetailExcelRow(grandTotal, undefined, false),
                      ];
                      const itemLeafRows = leafRecords.map((lr) => {
                        const prod = productByName.get(lr.item.trim().toUpperCase());
                        const nsTrgt = lr.rawTrgtNs;
                        const gpTrgt = lr.rawTrgtGp;
                        const gmLy2 = lr.nsLy2 !== 0 ? (lr.gpLy2 / lr.nsLy2) * 100 : 0;
                        const gmLy1 = lr.nsLy1 !== 0 ? (lr.gpLy1 / lr.nsLy1) * 100 : 0;
                        const gmLm = lr.nsLm !== 0 ? (lr.gpLm / lr.nsLm) * 100 : 0;
                        const gmCm = lr.nsCm !== 0 ? (lr.gpCm / lr.nsCm) * 100 : 0;
                        const gmTrgt = nsTrgt !== 0 ? (gpTrgt / nsTrgt) * 100 : 0;
                        return {
                          Department: lr.dept,
                          Subdepartment: lr.subdept,
                          Category: lr.category,
                          Subcategory: lr.subcategory,
                          'Item Code': prod?.itemCode ?? '-',
                          Item: lr.item,
                          [`QTY ${ly2MonthLabel}`]: Math.round(lr.qtyLy2),
                          [`QTY ${ly1MonthLabel}`]: Math.round(lr.qtyLy1),
                          [`QTY ${lmMonthLabel}`]: Math.round(lr.qtyLm),
                          [`QTY ${currMonthLabel}`]: Math.round(lr.qtyCm),
                          [`NS ${ly2MonthLabel}`]: Math.round(lr.nsLy2),
                          [`NS ${ly1MonthLabel}`]: Math.round(lr.nsLy1),
                          [`NS ${lmMonthLabel}`]: Math.round(lr.nsLm),
                          [`NS ${currMonthLabel}`]: Math.round(lr.nsCm),
                          'NS Trgt': Math.round(nsTrgt),
                          [`GP ${ly2MonthLabel}`]: Math.round(lr.gpLy2),
                          [`GP ${ly1MonthLabel}`]: Math.round(lr.gpLy1),
                          [`GP ${lmMonthLabel}`]: Math.round(lr.gpLm),
                          [`GP ${currMonthLabel}`]: Math.round(lr.gpCm),
                          'GP Trgt': Math.round(gpTrgt),
                          [`%GM ${ly2MonthLabel}`]: Number(gmLy2.toFixed(2)),
                          [`%GM ${ly1MonthLabel}`]: Number(gmLy1.toFixed(2)),
                          [`%GM ${lmMonthLabel}`]: Number(gmLm.toFixed(2)),
                          [`%GM ${currMonthLabel}`]: Number(gmCm.toFixed(2)),
                          '%GM Trgt': Number(gmTrgt.toFixed(2)),
                        };
                      });
                      const sheets: Array<{
                        name: string;
                        rows: Record<string, string | number>[];
                      }> = [{ name: `Detail ${activeColTitle}`, rows: summaryRows }];
                      if (itemLeafRows.length > 0) {
                        sheets.push({ name: 'Detail Item', rows: itemLeafRows });
                      }
                      void exportWorkbookXLSX(
                        `Detail_Sales_${activeColTitle}_${currMonthLabel}.xlsx`,
                        sheets
                      );
                    }
                  }}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-emerald-50/70 dark:bg-emerald-950/40 text-emerald-700 dark:text-emerald-300 hover:bg-emerald-100/80 dark:hover:bg-emerald-900/50 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>Ekspor Excel</span>
                </button>
                <button
                  type="button"
                  onClick={onExportPdf}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-700 text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
                >
                  <FileDown className="w-3.5 h-3.5 text-[#F9A602]" />
                  <span>Ekspor PDF</span>
                </button>
              </>
            )}
          </div>
        </div>

        {/* TAB 1: DETAIL SALES TABLE */}
        {activeTab === 'detail' && (
          <div className="space-y-3">

            {/* Unified Freeze-Pane Table Card: Filter Bar Menempel Langsung di Atas Kolom Header */}
            <div className="rounded-xl border border-slate-200 dark:border-slate-700 overflow-hidden bg-white dark:bg-slate-900">
              <div className="no-print px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-2">
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
                  <Filter className="w-3 h-3 text-[#F9A602]" />
                  <span>Filter:</span>
                </span>
                {HIERARCHY_LEVELS.map((lvl) => {
                  const selectedArr = hierarchyFilters[lvl.id];
                  const options = hierarchyOptions[lvl.id];
                  const isActive = selectedArr.length > 0;
                  const isOpen = openHierarchyLevel === lvl.id;
                  const displayLabel =
                    selectedArr.length === 1
                      ? `${lvl.shortLabel}: ${selectedArr[0]}`
                      : selectedArr.length > 1
                        ? `${lvl.shortLabel} (${selectedArr.length})`
                        : `${lvl.label}: Semua`;

                  return (
                    <button
                      key={lvl.id}
                      ref={(el) => {
                        hierarchyBtnRefs.current[lvl.id] = el;
                      }}
                      type="button"
                      onClick={() => toggleHierarchyPopover(lvl.id)}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[200px] ${
                        isActive || isOpen
                          ? 'border-[#F9A602] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300 font-semibold'
                          : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                      }`}
                      title={`Filter ${lvl.label} (${options.length} pilihan tersedia)`}
                    >
                      <span className="truncate">{displayLabel}</span>
                      <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
                    </button>
                  );
                })}
              </div>

              <div className="overflow-auto max-h-[65vh] min-h-[260px]">
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-amber-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 font-semibold">
                      <th
                        rowSpan={2}
                        onClick={() => onSort('label')}
                        title={`Urutkan ${activeColTitle} (seret garis kanan untuk atur lebar kolom)`}
                        style={{
                          width: labelColWidth,
                          minWidth: labelColWidth,
                          maxWidth: labelColWidth,
                        }}
                        className="py-2.5 px-3 text-center sticky left-0 z-30 bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 cursor-pointer select-none whitespace-nowrap hover:bg-amber-100/80 dark:hover:bg-slate-700 transition-colors"
                      >
                        <div className="inline-flex items-center justify-center gap-1.5 uppercase">
                          <span>{activeColTitle}</span>
                          {renderSortIcon('label')}
                          {expandedKeys.size > 0 && (
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                setExpandedKeys(new Set());
                              }}
                              title="Tutup semua rincian"
                              className="no-print ml-1 px-1.5 py-0.5 rounded bg-white/90 dark:bg-slate-700 border border-slate-300 dark:border-slate-600 text-[10px] font-semibold normal-case text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-600"
                            >
                              Tutup ({expandedKeys.size})
                            </button>
                          )}
                        </div>
                        <div
                          role="separator"
                          aria-orientation="vertical"
                          title="Seret untuk mengatur lebar kolom (klik ganda untuk reset)"
                          onMouseDown={startResizeLabelCol}
                          onClick={(e) => e.stopPropagation()}
                          onDoubleClick={(e) => {
                            e.stopPropagation();
                            setLabelColWidth(260);
                            try {
                              localStorage.setItem('sales_detail_label_col_width', '260');
                            } catch {
                              // ignore
                            }
                          }}
                          className="no-print absolute top-0 right-0 bottom-0 w-2 cursor-col-resize hover:bg-[#F9A602]/60 active:bg-[#F9A602] transition-colors z-40"
                        />
                      </th>
                      <th
                        rowSpan={2}
                        onClick={() => onSort('contNs')}
                        title="Urutkan berdasarkan %Cont NS"
                        style={{ left: labelColWidth }}
                        className="py-2.5 px-2.5 text-center sticky z-30 bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 cursor-pointer select-none whitespace-nowrap w-[92px] min-w-[92px] shadow-[2px_0_4px_-2px_rgba(15,23,42,0.12)] hover:bg-amber-100/80 dark:hover:bg-slate-700 transition-colors"
                      >
                        <span className="inline-flex items-center justify-center gap-1">
                          %Cont NS
                          {renderSortIcon('contNs')}
                        </span>
                      </th>
                      <th
                        colSpan={8}
                        className="py-1.5 px-2 text-center bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700"
                      >
                        Sales QTY (Pcs)
                      </th>
                      <th
                        colSpan={8}
                        className="py-1.5 px-2 text-center bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700"
                      >
                        NS (Net Sales)
                      </th>
                      <th
                        colSpan={8}
                        className="py-1.5 px-2 text-center bg-amber-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700"
                      >
                        GP (Gross Profit)
                      </th>
                      <th
                        colSpan={8}
                        className="py-1.5 px-2 text-center bg-amber-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700"
                      >
                        %GM (Gross Margin)
                      </th>
                    </tr>
                    <tr className="bg-[#FFFBEB] dark:bg-slate-800 text-slate-600 dark:text-slate-300 font-semibold whitespace-nowrap">
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly2MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly1MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{lmMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{currMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Trgt</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LM</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LY</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700">
                        ACHV.
                      </th>

                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly2MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly1MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{lmMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{currMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Trgt</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LM</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LY</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700">
                        ACHV.
                      </th>

                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly2MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly1MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{lmMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{currMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Trgt</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LM</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LY</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700">
                        ACHV.
                      </th>

                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly2MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{ly1MonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{lmMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">{currMonthLabel}</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Trgt</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LM</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">Grt LY</th>
                      <th className="py-2 px-2 text-center bg-[#FFFBEB] dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700">ACHV.</th>
                    </tr>
                  </thead>
                  <tbody>
                    {detailRows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={34}
                          className="py-8 text-center text-slate-400 dark:text-slate-500 border-b border-slate-100 dark:border-slate-800"
                        >
                          Tidak ada pilihan {activeColTitle.toLowerCase()} yang dicentang.
                        </td>
                      </tr>
                    ) : (
                      flattenedDisplayItems.map((item) => {
                        if (item.type === 'load-more') {
                          return (
                            <tr
                              key={item.key}
                              className="bg-slate-50/70 dark:bg-slate-900/60 hover:bg-slate-100/80 dark:hover:bg-slate-800/60"
                            >
                              <td
                                colSpan={34}
                                style={{ paddingLeft: `${12 + item.depth * 18}px` }}
                                className="py-1.5 pr-3 border-b border-slate-100 dark:border-slate-800"
                              >
                                <button
                                  type="button"
                                  onClick={() => item.parentKey && handleLoadMoreChildren(item.parentKey)}
                                  className="text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline"
                                >
                                  + Tampilkan {Math.min(CHILD_SLICE_STEP, item.remainingCount ?? 0)} dari{' '}
                                  {(item.remainingCount ?? 0).toLocaleString('id-ID')} {LEVEL_BADGE_SHORT[item.level]} lainnya...
                                </button>
                              </td>
                            </tr>
                          );
                        }

                        const row = item.row!;
                        const isChild = item.depth > 0;
                        const rowBgClass =
                          item.depth === 0
                            ? 'bg-white dark:bg-slate-900 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                            : item.depth === 1
                              ? 'bg-[#FAF6EF]/65 dark:bg-slate-900/75 hover:bg-[#FAF6EF] dark:hover:bg-slate-800/70'
                              : item.depth === 2
                                ? 'bg-[#FDF9EC]/55 dark:bg-slate-950/50 hover:bg-[#FAF6EF]/90 dark:hover:bg-slate-800/60'
                                : 'bg-slate-50/50 dark:bg-slate-950/70 hover:bg-slate-100/70 dark:hover:bg-slate-800/60';
                        const stickyBgClass =
                          item.depth === 0
                            ? 'bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800'
                            : item.depth === 1
                              ? 'bg-[#FAF6EF] dark:bg-[#111829] group-hover:bg-[#F5EFE2] dark:group-hover:bg-slate-800'
                              : item.depth === 2
                                ? 'bg-[#FDF9EC] dark:bg-[#0D1322] group-hover:bg-[#FAF6EF] dark:group-hover:bg-slate-800'
                                : 'bg-slate-50 dark:bg-[#0B1021] group-hover:bg-slate-100 dark:group-hover:bg-slate-800';

                        return (
                        <tr
                          key={item.key}
                          className={`group transition-colors ${rowBgClass}`}
                        >
                          <td
                            title={row.label}
                            style={{
                              paddingLeft: `${12 + item.depth * 18}px`,
                              width: labelColWidth,
                              minWidth: labelColWidth,
                              maxWidth: labelColWidth,
                            }}
                            className={`py-2.5 pr-3 sticky left-0 z-10 border-b border-r border-slate-100 dark:border-slate-800 whitespace-nowrap transition-colors ${stickyBgClass} ${
                              isChild
                                ? 'font-medium text-slate-700 dark:text-slate-200'
                                : 'font-semibold text-slate-800 dark:text-slate-100'
                            }`}
                          >
                            <div className="flex items-center gap-1.5 min-w-0">
                              {item.canExpand ? (
                                <button
                                  type="button"
                                  onClick={() => toggleRowExpand(row.key)}
                                  aria-label={item.isExpanded ? `Tutup ${row.label}` : `Buka rincian ${row.label}`}
                                  title={item.isExpanded ? 'Tutup rincian' : `Lihat rincian ${LEVEL_BADGE_SHORT[getNextHierarchyLevel(item.level)!]}`}
                                  className={`no-print w-4 h-4 rounded-[4px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                                    item.isExpanded
                                      ? 'border-[#F9A602] bg-[#F9A602] text-white'
                                      : 'border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 hover:border-[#F9A602] hover:text-[#F9A602]'
                                  }`}
                                >
                                  {item.isExpanded ? (
                                    <Minus className="w-2.5 h-2.5 stroke-[2.75]" />
                                  ) : (
                                    <Plus className="w-2.5 h-2.5 stroke-[2.75]" />
                                  )}
                                </button>
                              ) : (
                                <span className="w-4 h-4 inline-flex items-center justify-center shrink-0 text-slate-300 dark:text-slate-600">
                                  {isChild ? '└' : ''}
                                </span>
                              )}
                              {isChild && (
                                <span className="px-1 py-0.2 rounded text-[9px] font-bold tracking-tight bg-slate-200/80 dark:bg-slate-800 text-slate-600 dark:text-slate-400 shrink-0">
                                  {LEVEL_BADGE_SHORT[item.level]}
                                </span>
                              )}
                              <span
                                onClick={() => item.canExpand && toggleRowExpand(row.key)}
                                className={`truncate ${item.canExpand ? 'cursor-pointer hover:underline' : ''}`}
                              >
                                {row.label}
                              </span>
                            </div>
                          </td>
                          <td
                            style={{ left: labelColWidth }}
                            className={`py-2.5 px-2.5 text-right sticky z-10 w-[92px] min-w-[92px] whitespace-nowrap border-b border-r border-slate-100 dark:border-slate-800 transition-colors shadow-[2px_0_4px_-2px_rgba(15,23,42,0.08)] ${stickyBgClass}`}
                          >
                            {renderPercentCell(row.contNs, 2)}
                          </td>

                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderQtyCell(row.qtyLy2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderQtyCell(row.qtyLy1)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderQtyCell(row.qtyLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderQtyCell(row.qtyCm, !isChild)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderQtyCell(row.qtyTrgt)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.qtyGrtLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.qtyGrtLy)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-r border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.qtyAchv, 1, !isChild)}
                          </td>

                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.nsLy2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.nsLy1)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.nsLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.nsCm, !isChild)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.nsTrgt)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.nsGrtLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.nsGrtLy)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-r border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.nsAchv, 1, !isChild)}
                          </td>

                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.gpLy2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.gpLy1)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.gpLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.gpCm, !isChild)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderAmountCell(row.gpTrgt)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.gpGrtLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.gpGrtLy)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-r border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gpAchv, 1, !isChild)}
                          </td>

                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmLy2, 2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmLy1, 2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmLm, 2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmCm, 2, !isChild)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmTrgt, 2)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.gmGrtLm)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderGrowth(row.gmGrtLy)}
                          </td>
                          <td className="py-2.5 px-2 text-right border-b border-slate-100 dark:border-slate-800">
                            {renderPercentCell(row.gmAchv, 1, !isChild)}
                          </td>
                        </tr>
                        );
                      })
                    )}
                  </tbody>
                  <tfoot className="sticky bottom-0 z-20">
                    <tr className="bg-slate-100 dark:bg-slate-800 font-bold text-slate-900 dark:text-white">
                      <td
                        style={{
                          width: labelColWidth,
                          minWidth: labelColWidth,
                          maxWidth: labelColWidth,
                        }}
                        className="py-3 px-3 sticky left-0 z-30 bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 whitespace-nowrap"
                      >
                        Grand Total
                      </td>
                      <td
                        style={{ left: labelColWidth }}
                        className="py-3 px-2.5 text-right sticky z-30 w-[92px] min-w-[92px] whitespace-nowrap bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600 shadow-[2px_0_4px_-2px_rgba(15,23,42,0.12)]"
                      >
                        {renderPercentCell(grandTotal.contNs, 2, true)}
                      </td>

                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderQtyCell(grandTotal.qtyLy2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderQtyCell(grandTotal.qtyLy1, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderQtyCell(grandTotal.qtyLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderQtyCell(grandTotal.qtyCm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderQtyCell(grandTotal.qtyTrgt, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.qtyGrtLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.qtyGrtLy, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.qtyAchv, 1, true)}
                      </td>

                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.nsLy2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.nsLy1, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.nsLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.nsCm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.nsTrgt, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.nsGrtLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.nsGrtLy, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.nsAchv, 1, true)}
                      </td>

                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.gpLy2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.gpLy1, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.gpLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.gpCm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderAmountCell(grandTotal.gpTrgt, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.gpGrtLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.gpGrtLy, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gpAchv, 1, true)}
                      </td>

                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmLy2, 2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmLy1, 2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmLm, 2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmCm, 2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmTrgt, 2, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.gmGrtLm, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderGrowth(grandTotal.gmGrtLy, true)}
                      </td>
                      <td className="py-3 px-2 text-right bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-300 dark:border-slate-600">
                        {renderPercentCell(grandTotal.gmAchv, 2, true)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>

              {detailRows.length > DETAIL_PAGE_SIZE && (
                <div className="no-print px-3.5 py-2.5 bg-slate-50/80 dark:bg-slate-800/70 border-t border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="text-slate-500 dark:text-slate-400 font-mono-num">
                    Menampilkan {((safePage - 1) * DETAIL_PAGE_SIZE + 1).toLocaleString('id-ID')}–
                    {Math.min(safePage * DETAIL_PAGE_SIZE, detailRows.length).toLocaleString('id-ID')} dari{' '}
                    {detailRows.length.toLocaleString('id-ID')} baris
                  </span>
                  <div className="inline-flex items-center gap-1.5">
                    <button
                      type="button"
                      disabled={safePage <= 1}
                      onClick={() => setPage((p) => Math.max(1, p - 1))}
                      className="px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 disabled:opacity-40 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
                    >
                      Sebelumnya
                    </button>
                    <span className="px-2 font-mono-num text-slate-600 dark:text-slate-300">
                      {safePage} / {totalPages}
                    </span>
                    <button
                      type="button"
                      disabled={safePage >= totalPages}
                      onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                      className="px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 disabled:opacity-40 hover:bg-slate-100 dark:hover:bg-slate-800 font-medium"
                    >
                      Berikutnya
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Standardized Excel-Style Cascading Hierarchy Multi-Select Filter Popover */}
            {openHierarchyLevel && (
              <ExcelFilterPopover
                key={openHierarchyLevel}
                popoverRef={hierarchyPopoverRef}
                ignoreOutsideRef={{ current: hierarchyBtnRefs.current[openHierarchyLevel] }}
                className="fixed z-50"
                widthClass="w-72"
                style={{
                  top: hierarchyPos.top,
                  left: hierarchyPos.left,
                }}
                options={hierarchyOptions[openHierarchyLevel].map((opt) => ({
                  value: opt,
                  label: opt,
                }))}
                selectedValues={hierarchyFilters[openHierarchyLevel]}
                emptyMeansAll
                onApply={(nextValues, isAll) =>
                  handleApplyHierarchyFilter(openHierarchyLevel, nextValues, isAll)
                }
                onCancel={() => setOpenHierarchyLevel(null)}
              />
            )}
          </div>
        )}

        {/* TAB 2: ANALISIS RANGE QTY */}
        {activeTab === 'qty-range' && <QtyRangeAnalysisSection />}
      </div>
    </section>
  );
};
