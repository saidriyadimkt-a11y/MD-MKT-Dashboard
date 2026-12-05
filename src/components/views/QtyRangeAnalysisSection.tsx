import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Store,
  ChevronsDownUp,
  ChevronsUpDown,
  FileSpreadsheet,
  Plus,
  Minus,
  Loader2,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { apiFetch, isDbConnected } from '../../lib/apiClient';
import { DisplayUnit } from '../../types/retail';
import { formatDateID } from '../../utils/formatters';
import {
  clampSelectedBranchFilter,
  formatBranchSelectionLabel,
  parseSelectedBranchIds,
} from '../../utils/branchFilter';
import {
  buildVisibleQtyRangeColumns,
  calcCellGmPct,
  computeQtyRangePivotWithIndex,
  exportQtyRangeToExcel,
  formatCompactDateLabel,
  formatPivotMetricCell,
  makeMonthYearKey,
  makeQtyRangeNodeKey,
  MONTH_SHORT_EN,
  MONTH_SHORT_ID,
  QTY_GROUPS,
  QtyGroupId,
  QtyRangeChildrenQuery,
  QtyRangeHierarchyLevel,
  QtyRangeHierarchyRow,
  QtyRangePivotResult,
  queryQtyRangeHierarchyChildren,
  resolveLeafMetricCell,
  resolveYtdMetricCell,
  MetricCell,
} from '../../utils/qtyRangeAnalysis';

type PivotMetricMode = 'count' | 'ns' | 'gp' | 'gm';

const HIERARCHY_LEVEL_META: Record<
  QtyRangeHierarchyLevel,
  { paddingLeft: string; badge: string; rowClass: string; stickyClass: string; nextLabel: string }
> = {
  dept: {
    paddingLeft: 'pl-11',
    badge: 'Dept',
    rowClass:
      'bg-slate-50/45 dark:bg-slate-800/30 text-slate-800 dark:text-slate-100 hover:bg-indigo-50/30 dark:hover:bg-slate-800/55 transition-colors',
    stickyClass: 'bg-slate-50 dark:bg-slate-800/95',
    nextLabel: 'Subdepartment',
  },
  subdept: {
    paddingLeft: 'pl-14',
    badge: 'Subdept',
    rowClass:
      'bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 hover:bg-slate-50/90 dark:hover:bg-slate-800/40 transition-colors',
    stickyClass: 'bg-white dark:bg-slate-900',
    nextLabel: 'Category',
  },
  category: {
    paddingLeft: 'pl-[68px]',
    badge: 'Cat',
    rowClass:
      'bg-slate-50/30 dark:bg-slate-900/90 text-slate-700 dark:text-slate-200 hover:bg-slate-50/90 dark:hover:bg-slate-800/40 transition-colors',
    stickyClass: 'bg-slate-50/90 dark:bg-slate-900',
    nextLabel: 'Subcategory',
  },
  subcategory: {
    paddingLeft: 'pl-[80px]',
    badge: 'Subcat',
    rowClass:
      'bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:bg-slate-50/90 dark:hover:bg-slate-800/40 transition-colors',
    stickyClass: 'bg-white dark:bg-slate-900',
    nextLabel: 'Item',
  },
  item: {
    paddingLeft: 'pl-[94px]',
    badge: 'Item',
    rowClass:
      'bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:bg-slate-50/80 dark:hover:bg-slate-800/35 transition-colors',
    stickyClass: 'bg-white dark:bg-slate-900',
    nextLabel: '',
  },
};

const STACKED_TABLES: Array<{
  id: PivotMetricMode;
  title: string;
  subtitle?: string;
}> = [
  { id: 'count', title: 'Tabel 1: Count of Item' },
  { id: 'ns', title: 'Tabel 2: Net Sales' },
  { id: 'gp', title: 'Tabel 3: Gross Profit' },
  {
    id: 'gm',
    title: 'Tabel 4: Gross Margin % (GM%)',
    subtitle: 'SUM(Gross Profit) ÷ SUM(Net Sales)',
  },
];

const UNIT_OPTIONS: Array<{ id: DisplayUnit; label: string }> = [
  { id: 'full', label: 'Penuh (Rp)' },
  { id: 'million', label: 'Jutaan (Jt)' },
  { id: 'billion', label: 'Miliyaran (M)' },
];

export const QtyRangeAnalysisSection: React.FC = () => {
  const {
    accessibleBranches: branches,
    transactions,
    filters,
    dateBounds,
    settings,
    currentUser,
    refreshVersion,
    resolveItemHierarchy,
    setDisplayUnit,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? false;
  const unit = settings.displayUnit;

  // Base reference year derived from active dateBounds (all comparison years appear inside each month column)
  const selectedYear = Number((dateBounds.endISO || '2026-11-19').slice(0, 4)) || 2026;
  const [selectedBranchId, setSelectedBranchId] = useState<string>(filters.selectedBranchId);

  useEffect(() => {
    setSelectedBranchId(filters.selectedBranchId);
  }, [filters.selectedBranchId]);

  // Active month MTD bounds (other months remain full month per imported sales data)
  const activeMonthKey = (dateBounds.endISO || '2026-11-19').slice(0, 7);
  const activeMtdStartISO =
    dateBounds.startISO.slice(0, 7) === activeMonthKey
      ? dateBounds.startISO
      : `${activeMonthKey}-01`;
  const activeMtdEndISO = dateBounds.endISO || `${activeMonthKey}-30`;
  const activeMonthInSelectedYear = activeMonthKey.startsWith(`${selectedYear}-`);
  const activeMonthShort =
    MONTH_SHORT_ID[Math.max(0, Math.min(11, Number(activeMonthKey.slice(5, 7)) - 1))];
  const periodNote = activeMonthInSelectedYear
    ? `Bulan lain: Penuh · ${activeMonthShort} ${selectedYear}: MTD (${formatDateID(activeMtdStartISO)} s.d. ${formatDateID(activeMtdEndISO)}) · YTD (per tahun): 01 Jan s.d. ${activeMtdEndISO.slice(8, 10)} ${activeMonthShort}`
    : `Menampilkan data penuh per bulan untuk Tahun ${selectedYear}`;

  // Sync branch fallback if user switches global branch permissions
  const effectiveBranchId = clampSelectedBranchFilter(
    selectedBranchId,
    branches.map((b) => b.id)
  );
  const isMultiBranchEffective = parseSelectedBranchIds(effectiveBranchId).length > 1;

  const isSingleBranchRestricted =
    Boolean(currentUser?.permissions?.allowedBranchIds?.length) && branches.length === 1;

  // Row Group Expand/Collapse state (KURMA & NON KURMA)
  const [expandedGroups, setExpandedGroups] = useState<Record<QtyGroupId, boolean>>({
    KURMA: true,
    'NON KURMA': true,
  });

  // Month (Level 1), Year-under-Month (Level 2), and Total YTD (3-year comparison) Expand/Collapse state
  const [expandedMonths, setExpandedMonths] = useState<Record<number, boolean>>({});
  const [expandedMonthYears, setExpandedMonthYears] = useState<Record<string, boolean>>({});
  const [expandedYtd, setExpandedYtd] = useState<boolean>(true);

  // Row hierarchy drilldown state under Range QTY:
  // Range QTY -> Department -> Subdepartment -> Category -> Subcategory -> Item
  const [expandedNodes, setExpandedNodes] = useState<Record<string, boolean>>({});
  const [childrenByParentKey, setChildrenByParentKey] = useState<
    Record<string, QtyRangeHierarchyRow[]>
  >({});
  const [loadingNodeKeys, setLoadingNodeKeys] = useState<Record<string, boolean>>({});

  const activeBranchParam = isSingleBranchRestricted ? branches[0].id : effectiveBranchId;
  const accessibleBranchIdsKey = useMemo(
    () => branches.map((b) => b.id).sort().join(','),
    [branches]
  );

  // Full-year PostgreSQL server pivot (guarantees all 12 months & comparison years are populated)
  const [serverPivot, setServerPivot] = useState<QtyRangePivotResult | null>(null);
  const [isLoadingServerPivot, setIsLoadingServerPivot] = useState(false);
  const fetchSeqRef = useRef(0);

  useEffect(() => {
    const seq = ++fetchSeqRef.current;
    // Reset drilldown cache whenever active filter/period/refresh context changes
    setExpandedNodes({});
    setChildrenByParentKey({});
    setLoadingNodeKeys({});

    if (!isDbConnected()) {
      setServerPivot(null);
      return;
    }
    setIsLoadingServerPivot(true);

    void apiFetch<{ ok?: boolean; pivot?: QtyRangePivotResult }>('/api/reports/qty-range', {
      method: 'POST',
      body: JSON.stringify({
        selectedYear,
        selectedBranchId: activeBranchParam,
        activeMonthKey,
        mtdStartISO: activeMtdStartISO,
        mtdEndISO: activeMtdEndISO,
        accessibleBranchIds: accessibleBranchIdsKey ? accessibleBranchIdsKey.split(',') : undefined,
      }),
      silent: true,
      timeoutMs: 90_000,
    }).then((res) => {
      if (seq !== fetchSeqRef.current) return;
      setIsLoadingServerPivot(false);
      if (res.ok && res.data?.pivot) {
        setServerPivot(res.data.pivot);
      }
    });
  }, [
    selectedYear,
    activeBranchParam,
    activeMonthKey,
    activeMtdStartISO,
    activeMtdEndISO,
    accessibleBranchIdsKey,
    refreshVersion,
  ]);

  const clientFallbackData = useMemo(
    () =>
      serverPivot
        ? null
        : computeQtyRangePivotWithIndex({
            transactions,
            branches,
            selectedYear,
            selectedBranchId: activeBranchParam,
            activeMonthKey,
            mtdStartISO: activeMtdStartISO,
            mtdEndISO: activeMtdEndISO,
            resolveItemHierarchy,
          }),
    [
      serverPivot,
      transactions,
      branches,
      selectedYear,
      activeBranchParam,
      activeMonthKey,
      activeMtdStartISO,
      activeMtdEndISO,
      resolveItemHierarchy,
      refreshVersion,
    ]
  );

  const pivot: QtyRangePivotResult = serverPivot ?? clientFallbackData!.pivot;

  const pivotYears = useMemo(
    () => (pivot.years && pivot.years.length > 0 ? pivot.years : [pivot.year]),
    [pivot.years, pivot.year]
  );

  const columnLayout = useMemo(
    () => buildVisibleQtyRangeColumns(pivot, expandedMonths, expandedMonthYears, expandedYtd),
    [pivot, expandedMonths, expandedMonthYears, expandedYtd]
  );

  const toggleGroup = (grp: QtyGroupId) => {
    setExpandedGroups((prev) => ({ ...prev, [grp]: !prev[grp] }));
  };

  const toggleHierarchyNode = (parentKey: string, query: QtyRangeChildrenQuery) => {
    const isCurrentlyOpen = Boolean(expandedNodes[parentKey]);
    if (isCurrentlyOpen) {
      setExpandedNodes((prev) => ({ ...prev, [parentKey]: false }));
      return;
    }

    setExpandedNodes((prev) => ({ ...prev, [parentKey]: true }));

    if (childrenByParentKey[parentKey] !== undefined) {
      return;
    }

    if (!isDbConnected() || !serverPivot) {
      if (clientFallbackData?.index) {
        const rows = queryQtyRangeHierarchyChildren(clientFallbackData.index, query);
        setChildrenByParentKey((prev) => ({ ...prev, [parentKey]: rows }));
      }
      return;
    }

    if (loadingNodeKeys[parentKey]) return;
    const seqAtRequest = fetchSeqRef.current;
    setLoadingNodeKeys((prev) => ({ ...prev, [parentKey]: true }));

    void apiFetch<{ ok?: boolean; rows?: QtyRangeHierarchyRow[] }>('/api/reports/qty-range-children', {
      method: 'POST',
      body: JSON.stringify({
        selectedYear,
        selectedBranchId: activeBranchParam,
        activeMonthKey,
        mtdStartISO: activeMtdStartISO,
        mtdEndISO: activeMtdEndISO,
        accessibleBranchIds: accessibleBranchIdsKey ? accessibleBranchIdsKey.split(',') : undefined,
        ...query,
      }),
      silent: true,
      timeoutMs: 60_000,
    }).then((res) => {
      if (seqAtRequest !== fetchSeqRef.current) return;
      setLoadingNodeKeys((prev) => ({ ...prev, [parentKey]: false }));
      if (res.ok && Array.isArray(res.data?.rows)) {
        setChildrenByParentKey((prev) => ({ ...prev, [parentKey]: res.data!.rows! }));
      } else {
        setChildrenByParentKey((prev) => ({ ...prev, [parentKey]: [] }));
      }
    });
  };

  const toggleMonth = (mIdx: number) => {
    setExpandedMonths((prev) => ({ ...prev, [mIdx]: !prev[mIdx] }));
  };

  const toggleMonthYear = (ymKey: string) => {
    setExpandedMonthYears((prev) => ({ ...prev, [ymKey]: !prev[ymKey] }));
  };

  const toggleYtd = () => {
    setExpandedYtd((prev) => !prev);
  };

  const handleExpandAll = () => {
    setExpandedGroups({ KURMA: true, 'NON KURMA': true });
    setExpandedYtd(true);
    const allMonths: Record<number, boolean> = {};
    for (let mIdx = 0; mIdx < 12; mIdx++) {
      allMonths[mIdx] = true;
    }
    setExpandedMonths(allMonths);

    // Expand all (month, year) entries that have daily dates; if total date columns across all years
    // exceed 400, expand selectedYear dates to keep the DOM responsive while still showing all 3 levels.
    const allDateEntries = Object.entries(pivot.datesByMonthYear ?? {}).filter(
      ([, dates]) => Array.isArray(dates) && dates.length > 0
    );
    const totalDateCols = allDateEntries.reduce((sum, [, dates]) => sum + dates.length, 0);
    const allMonthYears: Record<string, boolean> = {};
    allDateEntries.forEach(([ymKey]) => {
      if (totalDateCols <= 400 || ymKey.startsWith(`${pivot.year}-`)) {
        allMonthYears[ymKey] = true;
      }
    });
    setExpandedMonthYears(allMonthYears);
  };

  const handleCollapseAll = () => {
    setExpandedGroups({ KURMA: false, 'NON KURMA': false });
    setExpandedNodes({});
    setExpandedMonths({});
    setExpandedMonthYears({});
    setExpandedYtd(false);
  };

  const handleExportExcel = () => {
    const activeBranchId = isSingleBranchRestricted ? branches[0].id : effectiveBranchId;
    const branchLabel = formatBranchSelectionLabel(branches, activeBranchId, {
      allLabel: `Semua Akses (${branches.length} Toko)`,
      maxNames: 6,
    });

    exportQtyRangeToExcel({
      pivot,
      branchLabel,
      displayUnit: unit,
      brandName: settings.storeBrandName,
      periodNote,
      expandedMonths,
      expandedMonthYears,
      expandedYtd,
      expandedNodes,
      childrenByParentKey,
    });
    pushToast(`Analisis Range QTY ${selectedYear} berhasil diekspor ke Excel (.xlsx)`);
  };

  const renderMetricValue = (
    cell: MetricCell,
    mode: PivotMetricMode,
    isBold = false
  ): React.ReactNode => {
    const text = formatPivotMetricCell(cell, mode, unit);
    if (mode === 'gm') {
      const gm = calcCellGmPct(cell);
      const colorClass =
        gm === null
          ? 'text-slate-400 dark:text-slate-500'
          : gm < 0
            ? 'text-red-600 dark:text-rose-400'
            : gm >= 25
              ? 'text-slate-900 dark:text-emerald-400'
              : 'text-slate-800 dark:text-slate-100';
      return (
        <span className={`font-mono-num ${isBold ? 'font-bold' : 'font-semibold'} ${colorClass}`}>
          {text}
        </span>
      );
    }
    const zeroCount = (cell.count ?? cell.qty) === 0;
    return (
      <span className={`font-mono-num ${isBold ? 'font-bold' : ''}`}>
        {zeroCount && (mode === 'count' || (cell.ns === 0 && cell.gp === 0)) ? '0' : text}
      </span>
    );
  };

  const renderPivotTable = (table: { id: PivotMetricMode; title: string; subtitle?: string }) => {
    const unitBadge =
      table.id === 'count'
        ? 'Count of Item'
        : table.id === 'gm'
          ? 'Persentase (%)'
          : unit === 'billion'
            ? 'Miliyaran (M)'
            : unit === 'million'
              ? 'Jutaan (Jt)'
              : 'Rupiah Penuh (Rp)';

    return (
      <div
        key={table.id}
        className="rounded-xl border border-slate-200/90 dark:border-slate-800 overflow-hidden bg-white dark:bg-slate-900"
      >
        <div className="px-4 py-2.5 bg-slate-50/90 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-baseline gap-2">
            <h3 className="text-xs sm:text-sm font-bold text-slate-900 dark:text-white">
              {table.title}
            </h3>
            {table.subtitle && (
              <span className="text-[11px] text-slate-500 dark:text-slate-400">
                ({table.subtitle})
              </span>
            )}
          </div>
          <div className="flex items-center gap-2">
            <span className="text-[11px] font-mono-num text-slate-500 dark:text-slate-400">
              Satuan: {unitBadge}
            </span>
            <TableRefreshButton size="xs" />
          </div>
        </div>

        <div className="overflow-auto max-h-[540px]">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="sticky top-0 z-20">
              {/* Header Level 1: Row Labels | Jan..Dec (+/-) | Total (YTD) */}
              <tr className="bg-amber-50 dark:bg-slate-800 text-slate-800 dark:text-slate-100 font-bold border-b border-slate-200 dark:border-slate-700">
                <th
                  rowSpan={columnLayout.headerRowCount}
                  className="py-2.5 px-3 sticky left-0 z-30 bg-amber-50 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 min-w-[185px] whitespace-nowrap align-middle"
                >
                  Row Labels
                </th>
                {MONTH_SHORT_EN.map((monthLabel, mIdx) => {
                  const isMonthOpen = Boolean(expandedMonths[mIdx]);
                  return (
                    <th
                      key={`m-hdr-${mIdx}`}
                      colSpan={columnLayout.monthSpans[mIdx]}
                      rowSpan={!isMonthOpen ? columnLayout.headerRowCount : 1}
                      className={`py-2 px-2.5 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap align-middle ${
                        isMonthOpen ? 'text-center' : 'text-right min-w-[92px]'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleMonth(mIdx)}
                        title={
                          isMonthOpen
                            ? `Tutup perbandingan tahun untuk ${monthLabel}`
                            : `Buka perbandingan tahun untuk ${monthLabel}`
                        }
                        className="inline-flex items-center gap-1.5 hover:text-[#F9A602] dark:hover:text-indigo-400 transition-colors"
                      >
                        <span className="w-4 h-4 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                          {isMonthOpen ? (
                            <Minus className="w-2.5 h-2.5" />
                          ) : (
                            <Plus className="w-2.5 h-2.5" />
                          )}
                        </span>
                        <span>{monthLabel}</span>
                      </button>
                    </th>
                  );
                })}
                <th
                  colSpan={columnLayout.ytdSpan}
                  rowSpan={!expandedYtd ? columnLayout.headerRowCount : 1}
                  className={`py-2.5 px-3 bg-amber-100/70 dark:bg-slate-800 whitespace-nowrap align-middle ${
                    expandedYtd ? 'text-center' : 'text-right min-w-[105px]'
                  }`}
                >
                  <button
                    type="button"
                    onClick={toggleYtd}
                    title={
                      expandedYtd
                        ? 'Tutup perbandingan tahun untuk Total (YTD)'
                        : 'Buka perbandingan 3 tahun untuk Total (YTD)'
                    }
                    className="inline-flex items-center gap-1.5 hover:text-[#F9A602] dark:hover:text-indigo-400 transition-colors"
                  >
                    <span className="w-4 h-4 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                      {expandedYtd ? (
                        <Minus className="w-2.5 h-2.5" />
                      ) : (
                        <Plus className="w-2.5 h-2.5" />
                      )}
                    </span>
                    <span>Total (YTD)</span>
                  </button>
                </th>
              </tr>

              {/* Header Level 2: Comparison Years (e.g. 2024, 2025, 2026) under expanded Months & Total (YTD) */}
              {columnLayout.anyLevel2Visible && (
                <tr className="bg-amber-50/85 dark:bg-slate-800/95 text-slate-700 dark:text-slate-200 font-semibold border-b border-slate-200 dark:border-slate-700">
                  {MONTH_SHORT_EN.map((monthLabel, mIdx) => {
                    if (!expandedMonths[mIdx]) return null;
                    return (
                      <React.Fragment key={`m-yrs-${mIdx}`}>
                        {pivotYears.map((yr) => {
                          const ymKey = makeMonthYearKey(yr, mIdx);
                          const dates = pivot.datesByMonthYear?.[ymKey] ?? [];
                          const hasDates = dates.length > 0;
                          const isYrOpen = Boolean(expandedMonthYears[ymKey]) && hasDates;
                          const span = columnLayout.yearSpansByYm[ymKey] ?? 1;

                          return (
                            <th
                              key={`my-hdr-${ymKey}`}
                              colSpan={span}
                              rowSpan={columnLayout.anyYearExpanded && !isYrOpen ? 2 : 1}
                              className={`py-2 px-2.5 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap align-middle font-mono-num ${
                                isYrOpen ? 'text-center' : 'text-right min-w-[92px]'
                              }`}
                            >
                              <button
                                type="button"
                                disabled={!hasDates}
                                onClick={() => hasDates && toggleMonthYear(ymKey)}
                                title={
                                  !hasDates
                                    ? `Tidak ada data harian untuk ${monthLabel} ${yr}`
                                    : isYrOpen
                                      ? `Tutup rincian tanggal ${monthLabel} ${yr}`
                                      : `Buka rincian tanggal ${monthLabel} ${yr} (${dates.length} hari)`
                                }
                                className={`inline-flex items-center gap-1.5 transition-colors ${
                                  hasDates
                                    ? 'hover:text-[#F9A602] dark:hover:text-indigo-400 cursor-pointer'
                                    : 'opacity-50 cursor-default'
                                }`}
                              >
                                <span className="w-4 h-4 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                                  {isYrOpen ? (
                                    <Minus className="w-2.5 h-2.5" />
                                  ) : (
                                    <Plus className="w-2.5 h-2.5" />
                                  )}
                                </span>
                                <span>{yr}</span>
                              </button>
                            </th>
                          );
                        })}
                      </React.Fragment>
                    );
                  })}
                  {expandedYtd &&
                    columnLayout.ytdColumns.map((yc) => (
                      <th
                        key={`ytd-hdr-${yc.key}`}
                        rowSpan={columnLayout.anyYearExpanded ? 2 : 1}
                        className="py-2 px-2.5 text-right bg-amber-100/60 dark:bg-slate-800 border-l border-slate-200/80 dark:border-slate-700 whitespace-nowrap align-middle min-w-[92px] font-mono-num"
                      >
                        {yc.label}
                      </th>
                    ))}
                </tr>
              )}

              {/* Header Level 3: Daily Dates (1-Oct-26 .. 31-Oct-26) + Year Total under expanded Years */}
              {columnLayout.anyYearExpanded && (
                <tr className="bg-amber-50/55 dark:bg-slate-800/80 text-slate-600 dark:text-slate-300 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  {MONTH_SHORT_EN.map((_, mIdx) => {
                    if (!expandedMonths[mIdx]) return null;
                    return (
                      <React.Fragment key={`m-dates-${mIdx}`}>
                        {pivotYears.map((yr) => {
                          const ymKey = makeMonthYearKey(yr, mIdx);
                          const dates = pivot.datesByMonthYear?.[ymKey] ?? [];
                          if (!expandedMonthYears[ymKey] || dates.length === 0) return null;
                          return (
                            <React.Fragment key={`my-dates-${ymKey}`}>
                              {dates.map((dateISO) => (
                                <th
                                  key={`dt-hdr-${dateISO}`}
                                  className="py-1.5 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70 min-w-[82px] font-mono-num"
                                >
                                  {formatCompactDateLabel(dateISO)}
                                </th>
                              ))}
                              <th className="py-1.5 px-2.5 text-right bg-amber-100/50 dark:bg-slate-700/60 border-r border-slate-200 dark:border-slate-700 font-bold min-w-[96px] font-mono-num">
                                {yr} Total
                              </th>
                            </React.Fragment>
                          );
                        })}
                      </React.Fragment>
                    );
                  })}
                </tr>
              )}
            </thead>

            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {QTY_GROUPS.map((grpId) => {
                const grpData = pivot.groups[grpId];
                const isGroupOpen = expandedGroups[grpId];
                const grpRowSource = {
                  months: grpData.subtotalMonths,
                  byYearMonth: grpData.subtotalByYearMonth,
                  byDate: grpData.subtotalByDate,
                };

                return (
                  <React.Fragment key={grpId}>
                    {/* Level 1 Group Row (KURMA / NON KURMA) */}
                    <tr className="bg-slate-50/80 dark:bg-slate-800/45 font-semibold text-slate-900 dark:text-white hover:bg-indigo-50/40 dark:hover:bg-slate-800/70 transition-colors">
                      <td className="py-2.5 px-3 sticky left-0 z-10 bg-slate-50 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => toggleGroup(grpId)}
                          className="inline-flex items-center gap-2 hover:text-[#F9A602] dark:hover:text-indigo-400 transition-colors"
                        >
                          <span className="w-4 h-4 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                            {isGroupOpen ? (
                              <Minus className="w-2.5 h-2.5" />
                            ) : (
                              <Plus className="w-2.5 h-2.5" />
                            )}
                          </span>
                          <span>{grpData.group}</span>
                        </button>
                      </td>

                      {columnLayout.leafColumns.map((col) => {
                        const cell = resolveLeafMetricCell(col, grpRowSource);
                        const isSubtotal = col.kind === 'year-total';
                        return (
                          <td
                            key={`${grpId}-${col.key}`}
                            className={
                              isSubtotal
                                ? 'py-2.5 px-2.5 text-right bg-slate-100/70 dark:bg-slate-800/70 border-r border-slate-200 dark:border-slate-700'
                                : 'py-2.5 px-2.5 text-right border-r border-slate-100/80 dark:border-slate-800/70'
                            }
                          >
                            {renderMetricValue(cell, table.id, true)}
                          </td>
                        );
                      })}

                      {columnLayout.ytdColumns.map((yc) => {
                        const ytdCell = resolveYtdMetricCell(yc.year, pivot.year, {
                          ytd: grpData.subtotalYtd,
                          ytdByYear: grpData.subtotalYtdByYear,
                        });
                        return (
                          <td
                            key={`${grpId}-${yc.key}`}
                            className="py-2.5 px-3 text-right bg-indigo-50/40 dark:bg-indigo-950/30 border-l border-slate-200/60 dark:border-slate-700/60"
                          >
                            {renderMetricValue(ytdCell, table.id, true)}
                          </td>
                        );
                      })}
                    </tr>

                    {/* Level 2 Bracket Sub-Rows (1-5 .. >300) + Expandable Dept -> Subdept -> Cat -> Subcat -> Item */}
                    {isGroupOpen &&
                      grpData.brackets.map((br) => {
                        const brQuery: QtyRangeChildrenQuery = {
                          group: grpId,
                          bracket: br.bracket,
                        };
                        const brKey = makeQtyRangeNodeKey(brQuery);
                        const isBrOpen = Boolean(expandedNodes[brKey]);
                        const isBrLoading = Boolean(loadingNodeKeys[brKey]);
                        const brHasAnyActivity =
                          Object.values(br.byYearMonth ?? {}).some((c) => (c.count ?? c.qty) > 0) ||
                          (br.ytd.count ?? br.ytd.qty) > 0;

                        const renderHierarchyChildren = (
                          parentKey: string,
                          parentQuery: QtyRangeChildrenQuery
                        ): React.ReactNode => {
                          if (!expandedNodes[parentKey]) return null;
                          const isLoadingParent = Boolean(loadingNodeKeys[parentKey]);
                          const children = childrenByParentKey[parentKey];
                          const totalTableCols =
                            1 + columnLayout.leafColumns.length + columnLayout.ytdSpan;

                          if (isLoadingParent && children === undefined) {
                            return (
                              <tr key={`${table.id}-loading-${parentKey}`}>
                                <td
                                  colSpan={totalTableCols}
                                  className="py-2 pl-12 pr-3 text-[11px] text-slate-400 dark:text-slate-500 italic"
                                >
                                  <span className="inline-flex items-center gap-1.5">
                                    <Loader2 className="w-3 h-3 animate-spin" />
                                    <span>Memuat rincian hierarki...</span>
                                  </span>
                                </td>
                              </tr>
                            );
                          }

                          if (!children || children.length === 0) {
                            return (
                              <tr key={`${table.id}-empty-${parentKey}`}>
                                <td
                                  colSpan={totalTableCols}
                                  className="py-1.5 pl-12 pr-3 text-[11px] text-slate-400 dark:text-slate-500 italic"
                                >
                                  Tidak ada data rincian pada rentang ini.
                                </td>
                              </tr>
                            );
                          }

                          return children.map((child) => {
                            const meta = HIERARCHY_LEVEL_META[child.level];
                            const isNodeOpen = Boolean(expandedNodes[child.key]);
                            const isNodeLoading = Boolean(loadingNodeKeys[child.key]);
                            const childQuery: QtyRangeChildrenQuery = {
                              ...parentQuery,
                              ...(child.level === 'dept' ? { dept: child.label } : {}),
                              ...(child.level === 'subdept' ? { subdept: child.label } : {}),
                              ...(child.level === 'category' ? { category: child.label } : {}),
                              ...(child.level === 'subcategory' ? { subcategory: child.label } : {}),
                            };

                            return (
                              <React.Fragment key={`${table.id}-${child.key}`}>
                                <tr className={meta.rowClass}>
                                  <td
                                    className={`py-1.5 ${meta.paddingLeft} pr-3 sticky left-0 z-10 ${meta.stickyClass} border-r border-slate-100 dark:border-slate-800 whitespace-nowrap`}
                                  >
                                    {child.hasChildren ? (
                                      <button
                                        type="button"
                                        onClick={() => toggleHierarchyNode(child.key, childQuery)}
                                        title={
                                          isNodeOpen
                                            ? `Tutup ${meta.nextLabel} di bawah ${child.label}`
                                            : `Buka ${meta.nextLabel} di bawah ${child.label}`
                                        }
                                        className="inline-flex items-center gap-1.5 hover:text-[#F9A602] dark:hover:text-indigo-400 transition-colors max-w-[275px]"
                                      >
                                        <span className="w-3.5 h-3.5 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                                          {isNodeLoading ? (
                                            <Loader2 className="w-2.5 h-2.5 animate-spin" />
                                          ) : isNodeOpen ? (
                                            <Minus className="w-2 h-2" />
                                          ) : (
                                            <Plus className="w-2 h-2" />
                                          )}
                                        </span>
                                        <span className="text-[9px] uppercase tracking-wider px-1 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-slate-500 dark:text-slate-400 font-semibold shrink-0">
                                          {meta.badge}
                                        </span>
                                        <span className="truncate font-medium" title={child.label}>
                                          {child.label}
                                        </span>
                                      </button>
                                    ) : (
                                      <div
                                        className="inline-flex items-center gap-1.5 max-w-[265px]"
                                        title={child.label}
                                      >
                                        <span className="w-1.5 h-1.5 rounded-full bg-slate-300 dark:bg-slate-600 shrink-0" />
                                        <span className="text-[9px] uppercase tracking-wider px-1 py-0.5 rounded bg-indigo-50/70 dark:bg-indigo-950/60 text-indigo-600 dark:text-indigo-300 font-semibold shrink-0">
                                          {meta.badge}
                                        </span>
                                        <span className="truncate">{child.label}</span>
                                      </div>
                                    )}
                                  </td>

                                  {columnLayout.leafColumns.map((col) => {
                                    const cell = resolveLeafMetricCell(col, child);
                                    const isSubtotal = col.kind === 'year-total';
                                    return (
                                      <td
                                        key={`${child.key}-${col.key}`}
                                        className={
                                          isSubtotal
                                            ? 'py-1.5 px-2.5 text-right bg-slate-50/60 dark:bg-slate-800/45 border-r border-slate-200 dark:border-slate-700 font-semibold'
                                            : 'py-1.5 px-2.5 text-right border-r border-slate-100/70 dark:border-slate-800/70'
                                        }
                                      >
                                        {renderMetricValue(cell, table.id, isSubtotal)}
                                      </td>
                                    );
                                  })}

                                  {columnLayout.ytdColumns.map((yc) => {
                                    const ytdCell = resolveYtdMetricCell(
                                      yc.year,
                                      pivot.year,
                                      child
                                    );
                                    return (
                                      <td
                                        key={`${child.key}-${yc.key}`}
                                        className="py-1.5 px-3 text-right bg-slate-50/50 dark:bg-slate-800/35 border-l border-slate-200/50 dark:border-slate-700/50"
                                      >
                                        {renderMetricValue(ytdCell, table.id)}
                                      </td>
                                    );
                                  })}
                                </tr>
                                {child.hasChildren &&
                                  renderHierarchyChildren(child.key, childQuery)}
                              </React.Fragment>
                            );
                          });
                        };

                        return (
                          <React.Fragment key={`${grpId}-${br.bracket}`}>
                            <tr className="hover:bg-slate-50/90 dark:hover:bg-slate-800/40 text-slate-700 dark:text-slate-200 transition-colors">
                              <td className="py-2 pl-7 pr-3 sticky left-0 z-10 bg-white dark:bg-slate-900 border-r border-slate-100 dark:border-slate-800 whitespace-nowrap font-mono-num">
                                <button
                                  type="button"
                                  disabled={!brHasAnyActivity}
                                  onClick={() =>
                                    brHasAnyActivity && toggleHierarchyNode(brKey, brQuery)
                                  }
                                  title={
                                    !brHasAnyActivity
                                      ? `Tidak ada data di rentang ${br.bracket}`
                                      : isBrOpen
                                        ? `Tutup rincian Department untuk ${br.bracket}`
                                        : `Buka rincian Department untuk ${br.bracket}`
                                  }
                                  className={`inline-flex items-center gap-2 transition-colors ${
                                    brHasAnyActivity
                                      ? 'hover:text-[#F9A602] dark:hover:text-indigo-400 cursor-pointer'
                                      : 'opacity-45 cursor-default'
                                  }`}
                                >
                                  <span className="w-4 h-4 rounded border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-700 inline-flex items-center justify-center shrink-0">
                                    {isBrLoading ? (
                                      <Loader2 className="w-2.5 h-2.5 animate-spin" />
                                    ) : isBrOpen ? (
                                      <Minus className="w-2.5 h-2.5" />
                                    ) : (
                                      <Plus className="w-2.5 h-2.5" />
                                    )}
                                  </span>
                                  <span>{br.bracket}</span>
                                </button>
                              </td>

                              {columnLayout.leafColumns.map((col) => {
                                const cell = resolveLeafMetricCell(col, br);
                                const isSubtotal = col.kind === 'year-total';
                                return (
                                  <td
                                    key={`${grpId}-${br.bracket}-${col.key}`}
                                    className={
                                      isSubtotal
                                        ? 'py-2 px-2.5 text-right bg-slate-50/70 dark:bg-slate-800/50 border-r border-slate-200 dark:border-slate-700 font-semibold'
                                        : 'py-2 px-2.5 text-right border-r border-slate-100/70 dark:border-slate-800/70'
                                    }
                                  >
                                    {renderMetricValue(cell, table.id, isSubtotal)}
                                  </td>
                                );
                              })}

                              {columnLayout.ytdColumns.map((yc) => {
                                const ytdCell = resolveYtdMetricCell(yc.year, pivot.year, br);
                                return (
                                  <td
                                    key={`${grpId}-${br.bracket}-${yc.key}`}
                                    className="py-2 px-3 text-right bg-slate-50/60 dark:bg-slate-800/40 border-l border-slate-200/50 dark:border-slate-700/50 font-semibold"
                                  >
                                    {renderMetricValue(ytdCell, table.id, true)}
                                  </td>
                                );
                              })}
                            </tr>
                            {renderHierarchyChildren(brKey, brQuery)}
                          </React.Fragment>
                        );
                      })}
                  </React.Fragment>
                );
              })}
            </tbody>

            <tfoot>
              <tr className="bg-slate-100 dark:bg-slate-800 font-bold text-slate-900 dark:text-white border-t-2 border-slate-300 dark:border-slate-600">
                <td className="py-2.5 px-3 sticky left-0 z-10 bg-slate-100 dark:bg-slate-800 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  Grand Total
                </td>

                {columnLayout.leafColumns.map((col) => {
                  const cell = resolveLeafMetricCell(col, {
                    months: pivot.grandTotalMonths,
                    byYearMonth: pivot.grandTotalByYearMonth,
                    byDate: pivot.grandTotalByDate,
                  });
                  const isSubtotal = col.kind === 'year-total';
                  return (
                    <td
                      key={`gt-${col.key}`}
                      className={
                        isSubtotal
                          ? 'py-2.5 px-2.5 text-right bg-slate-200/60 dark:bg-slate-700/70 border-r border-slate-200 dark:border-slate-700'
                          : 'py-2.5 px-2.5 text-right border-r border-slate-200/70 dark:border-slate-700/70'
                      }
                    >
                      {renderMetricValue(cell, table.id, true)}
                    </td>
                  );
                })}

                {columnLayout.ytdColumns.map((yc) => {
                  const ytdCell = resolveYtdMetricCell(yc.year, pivot.year, {
                    ytd: pivot.grandTotalYtd,
                    ytdByYear: pivot.grandTotalYtdByYear,
                  });
                  return (
                    <td
                      key={`gt-${yc.key}`}
                      className="py-2.5 px-3 text-right bg-indigo-50/70 dark:bg-indigo-950/50 border-l border-slate-200/70 dark:border-slate-700/70 text-[#F9A602] dark:text-indigo-300"
                    >
                      {renderMetricValue(ytdCell, table.id, true)}
                    </td>
                  );
                })}
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  };

  return (
    <div className="space-y-4 pt-3 border-t border-slate-100 dark:border-slate-800">
      {/* Global Toolbar inside Analisis Range QTY */}
      <div className="no-print flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {/* Filter Toko */}
          <div className="relative flex items-center">
            <Store className="w-3.5 h-3.5 text-slate-400 absolute left-3 pointer-events-none" />
            <select
              value={isSingleBranchRestricted ? branches[0].id : effectiveBranchId}
              onChange={(e) => setSelectedBranchId(e.target.value)}
              disabled={isSingleBranchRestricted}
              aria-label="Filter Toko Analisis Range QTY"
              className="pl-8 pr-7 py-1.5 text-xs font-medium rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 cursor-pointer disabled:opacity-80 disabled:cursor-not-allowed"
            >
              {!isSingleBranchRestricted && (
                <option value="all">
                  {currentUser?.permissions?.allowedBranchIds?.length
                    ? `Semua Akses (${branches.length} Toko)`
                    : 'Semua Toko'}
                </option>
              )}
              {isMultiBranchEffective && (
                <option value={effectiveBranchId}>
                  {formatBranchSelectionLabel(branches, effectiveBranchId, {
                    compact: false,
                    maxNames: 2,
                  })}
                </option>
              )}
              {branches.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.name}
                </option>
              ))}
            </select>
          </div>

          {/* Expand All & Collapse All */}
          <button
            type="button"
            onClick={handleExpandAll}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-[#F9A602] hover:text-[#F9A602] transition-colors whitespace-nowrap"
          >
            <ChevronsUpDown className="w-3.5 h-3.5" />
            <span>Expand All</span>
          </button>

          <button
            type="button"
            onClick={handleCollapseAll}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-[#F9A602] hover:text-[#F9A602] transition-colors whitespace-nowrap"
          >
            <ChevronsDownUp className="w-3.5 h-3.5" />
            <span>Collapse All</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Unit Display Switcher */}
          <div className="flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
            {UNIT_OPTIONS.map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setDisplayUnit(opt.id)}
                className={`px-2.5 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  unit === opt.id
                    ? 'bg-[#F9A602] text-white shadow-xs'
                    : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          {canExport && (
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-700 dark:text-emerald-400 hover:bg-emerald-100/70 text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Export Excel (.xlsx)</span>
            </button>
          )}
        </div>
      </div>

      <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-500 dark:text-slate-400 font-medium">
        <span>{periodNote}</span>
        {isLoadingServerPivot && (
          <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full bg-indigo-50 dark:bg-indigo-500/15 text-indigo-600 dark:text-indigo-300 border border-indigo-200/70 dark:border-indigo-500/30">
            <Loader2 className="w-3 h-3 animate-spin" />
            <span>Memuat data penuh dari database...</span>
          </span>
        )}
      </div>

      {/* 4 Stacked Pivot Tables */}
      <div className="space-y-5">{STACKED_TABLES.map((tbl) => renderPivotTable(tbl))}</div>
    </div>
  );
};
