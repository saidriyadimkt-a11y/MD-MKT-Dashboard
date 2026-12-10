import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Boxes,
  Calendar,
  Check,
  ChevronDown,
  Clock,
  Download,
  FileSpreadsheet,
  Filter,
  Gauge,
  PackageX,
  RotateCcw,
  Search,
  Store,
  Wallet,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { formatDateID, formatIDR } from '../../utils/formatters';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { TablePagination } from '../common/TablePagination';
import {
  DeadStockSkuItem,
  InventoryKurmaGroupFilter,
  StoreInventoryReportRow,
  buildCanonicalStoreGroups,
  computeReportInventory,
  exportDeadStockListXlsx,
  exportReportInventoryXlsx,
} from '../../utils/reportInventoryCalc';

type StoreSortKey =
  | 'branchName'
  | 'activeItemCount'
  | 'qtyStok'
  | 'rpStok'
  | 'avgSalesPerDay'
  | 'dsiDays'
  | 'noSales30Count'
  | 'noSales90Count';

type DeadStockSortKey =
  | 'branchName'
  | 'itemCode'
  | 'itemName'
  | 'qtyStok'
  | 'hpp'
  | 'rpStok'
  | 'lastSoldDateISO'
  | 'daysSinceLastSale';

interface DeadStockModalState {
  storeKey: string | 'ALL';
  storeLabel: string;
  thresholdDays: 30 | 90;
}

const MODAL_PAGE_SIZE = 50;

function formatDsiDisplay(dsiDays: number | null): string {
  if (dsiDays === null || !Number.isFinite(dsiDays)) return '-';
  if (dsiDays < 10) {
    return `${dsiDays.toLocaleString('id-ID', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    })} hr`;
  }
  return `${Math.round(dsiDays).toLocaleString('id-ID')} hr`;
}

function getDsiBadgeClass(dsiDays: number | null): string {
  if (dsiDays === null || !Number.isFinite(dsiDays)) {
    return 'bg-slate-100 text-slate-500 border-slate-200 dark:bg-slate-800 dark:text-slate-400 dark:border-slate-700';
  }
  if (dsiDays <= 30) {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (dsiDays <= 60) {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800';
  }
  return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800';
}

function getDsiStatusLabel(dsiDays: number | null): string {
  if (dsiDays === null || !Number.isFinite(dsiDays)) return 'Tanpa Sales';
  if (dsiDays <= 30) return 'Sehat (≤ 30 hr)';
  if (dsiDays <= 60) return 'Waspada (31–60 hr)';
  return 'Overstok (> 60 hr)';
}

export interface ReportInventoryStoreSectionProps {
  /** Optional external branch filter sync from TopBar/global store */
  externalBranchId?: string;
}

export const ReportInventoryStoreSection: React.FC<ReportInventoryStoreSectionProps> = ({
  externalBranchId,
}) => {
  const {
    products,
    accessibleBranches,
    dailyStockSnapshots,
    transactions,
    dateBounds,
    currentUser,
    resolveItemHierarchy,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? true;

  // Filter states
  const [selectedSnapshotDate, setSelectedSnapshotDate] = useState<string>('latest');
  const [kurmaGroupFilter, setKurmaGroupFilter] =
    useState<InventoryKurmaGroupFilter>('all');
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedStoreKeys, setSelectedStoreKeys] = useState<string[]>([]);

  // Snapshot date popover state (Portal at z-9999, no native <select>)
  const [snapPopoverOpen, setSnapPopoverOpen] = useState(false);
  const [snapSearch, setSnapSearch] = useState('');
  const snapTriggerRef = useRef<HTMLButtonElement | null>(null);
  const snapPopoverRef = useRef<HTMLDivElement | null>(null);
  const [snapPos, setSnapPos] = useState<{ top: number; left: number }>({ top: 0, left: 0 });

  // Main table sort state
  const [sortKey, setSortKey] = useState<StoreSortKey>('rpStok');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');

  // Dead stock drill-down modal state
  const [modalState, setModalState] = useState<DeadStockModalState | null>(null);
  const [modalSearch, setModalSearch] = useState('');
  const [modalStoreFilter, setModalStoreFilter] = useState<string[]>([]);
  const [modalDeptFilter, setModalDeptFilter] = useState<string[]>([]);
  const [modalSortKey, setModalSortKey] = useState<DeadStockSortKey>('rpStok');
  const [modalSortDir, setModalSortDir] = useState<'asc' | 'desc'>('desc');
  const [modalPage, setModalPage] = useState(1);

  // Respect external global branch filter if user picked specific branch(es) in TopBar
  const scopedBranches = useMemo(() => {
    if (!externalBranchId || externalBranchId === 'all') return accessibleBranches;
    const ids = new Set(
      externalBranchId
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean)
    );
    if (ids.size === 0) return accessibleBranches;
    const matched = accessibleBranches.filter((b) => ids.has(b.id));
    return matched.length > 0 ? matched : accessibleBranches;
  }, [accessibleBranches, externalBranchId]);

  const canonicalStoreOptions = useMemo(() => {
    const { groups } = buildCanonicalStoreGroups(scopedBranches);
    return groups.map((g) => ({
      value: g.storeKey,
      label: g.displayName,
    }));
  }, [scopedBranches]);

  // Core memoized aggregation connecting Master Stok + Master Harga (HPP) + Master Sales
  const report = useMemo(
    () =>
      computeReportInventory({
        products,
        branches: scopedBranches,
        dailyStockSnapshots,
        transactions,
        resolveItemHierarchy,
        selectedSnapshotDate,
        kurmaGroupFilter,
        selectedDepts,
        selectedSubdepts,
        selectedCategories,
        selectedStoreKeys,
        fallbackEndDateISO: dateBounds.endISO,
      }),
    [
      products,
      scopedBranches,
      dailyStockSnapshots,
      transactions,
      resolveItemHierarchy,
      selectedSnapshotDate,
      kurmaGroupFilter,
      selectedDepts,
      selectedSubdepts,
      selectedCategories,
      selectedStoreKeys,
      dateBounds.endISO,
    ]
  );

  // Close snapshot popover on outside click / Escape
  useEffect(() => {
    if (!snapPopoverOpen) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (snapTriggerRef.current?.contains(target)) return;
      if (snapPopoverRef.current?.contains(target)) return;
      setSnapPopoverOpen(false);
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSnapPopoverOpen(false);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleEsc);
    };
  }, [snapPopoverOpen]);

  // Close dead-stock modal on Escape
  useEffect(() => {
    if (!modalState) return;
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setModalState(null);
    };
    document.addEventListener('keydown', handleEsc);
    return () => document.removeEventListener('keydown', handleEsc);
  }, [modalState]);

  const handleOpenSnapPopover = () => {
    if (snapPopoverOpen) {
      setSnapPopoverOpen(false);
      return;
    }
    const rect = snapTriggerRef.current?.getBoundingClientRect();
    if (rect) {
      const popW = 264;
      const left = Math.max(12, Math.min(rect.left, window.innerWidth - popW - 12));
      const top = Math.min(rect.bottom + 6, window.innerHeight - 320);
      setSnapPos({ top: Math.max(12, top), left });
    }
    setSnapSearch('');
    setSnapPopoverOpen(true);
  };

  const filteredSnapshotDates = useMemo(() => {
    const q = snapSearch.trim().toLowerCase();
    if (!q) return report.availableSnapshotDates;
    return report.availableSnapshotDates.filter(
      (d) => d.includes(q) || formatDateID(d).toLowerCase().includes(q)
    );
  }, [report.availableSnapshotDates, snapSearch]);

  // Sorted store rows
  const sortedRows = useMemo(() => {
    const list = [...report.rows];
    list.sort((a, b) => {
      let cmp = 0;
      switch (sortKey) {
        case 'branchName':
          cmp = a.branchName.localeCompare(b.branchName, 'id');
          break;
        case 'activeItemCount':
          cmp = a.activeItemCount - b.activeItemCount;
          break;
        case 'qtyStok':
          cmp = a.qtyStok - b.qtyStok;
          break;
        case 'rpStok':
          cmp = a.rpStok - b.rpStok;
          break;
        case 'avgSalesPerDay':
          cmp = a.avgSalesPerDay - b.avgSalesPerDay;
          break;
        case 'dsiDays': {
          const av = a.dsiDays ?? -1;
          const bv = b.dsiDays ?? -1;
          cmp = av - bv;
          break;
        }
        case 'noSales30Count':
          cmp = a.noSales30Count - b.noSales30Count;
          break;
        case 'noSales90Count':
          cmp = a.noSales90Count - b.noSales90Count;
          break;
      }
      return sortDir === 'asc' ? cmp : -cmp;
    });
    return list;
  }, [report.rows, sortKey, sortDir]);

  const handleSort = (key: StoreSortKey) => {
    if (sortKey === key) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir(key === 'branchName' ? 'asc' : 'desc');
    }
  };

  const hasAnyFilter =
    selectedSnapshotDate !== 'latest' ||
    kurmaGroupFilter !== 'all' ||
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedStoreKeys.length > 0;

  const handleResetFilters = () => {
    setSelectedSnapshotDate('latest');
    setKurmaGroupFilter('all');
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedStoreKeys([]);
  };

  const activeFilterSummaryLabel = useMemo(() => {
    const parts: string[] = [];
    if (kurmaGroupFilter !== 'all') parts.push(kurmaGroupFilter);
    if (selectedDepts.length > 0) parts.push(`Dept:${selectedDepts.length}`);
    if (selectedSubdepts.length > 0) parts.push(`Subdept:${selectedSubdepts.length}`);
    if (selectedCategories.length > 0) parts.push(`Cat:${selectedCategories.length}`);
    if (selectedStoreKeys.length > 0) parts.push(`Toko:${selectedStoreKeys.length}`);
    return parts.length > 0 ? parts.join(' · ') : 'Semua Kategori';
  }, [
    kurmaGroupFilter,
    selectedDepts.length,
    selectedSubdepts.length,
    selectedCategories.length,
    selectedStoreKeys.length,
  ]);

  const handleExportExcel = () => {
    exportReportInventoryXlsx({
      rows: sortedRows,
      grandTotal: report.grandTotal,
      refDateISO: report.refDateISO,
      filterLabel: activeFilterSummaryLabel,
    });
    pushToast('Report Inventory berhasil diekspor ke Excel (.xlsx)', 'success');
  };

  // Dead stock modal helpers
  const openDeadStockModal = (
    storeKey: string | 'ALL',
    storeLabel: string,
    thresholdDays: 30 | 90
  ) => {
    setModalState({ storeKey, storeLabel, thresholdDays });
    setModalSearch('');
    setModalStoreFilter([]);
    setModalDeptFilter([]);
    setModalSortKey('rpStok');
    setModalSortDir('desc');
    setModalPage(1);
  };

  const modalBaseItems = useMemo((): DeadStockSkuItem[] => {
    if (!modalState) return [];
    if (modalState.storeKey === 'ALL') {
      return modalState.thresholdDays === 90
        ? report.grandTotal.deadStock90Items
        : report.grandTotal.deadStock30Items;
    }
    const storeRow = report.rows.find((r) => r.storeKey === modalState.storeKey);
    if (!storeRow) return [];
    return modalState.thresholdDays === 90
      ? storeRow.deadStock90Items
      : storeRow.deadStock30Items;
  }, [modalState, report.grandTotal, report.rows]);

  const modalStoreOptions = useMemo(() => {
    const s = new Set<string>();
    for (let i = 0; i < modalBaseItems.length; i++) s.add(modalBaseItems[i].branchName);
    return Array.from(s)
      .sort((a, b) => a.localeCompare(b, 'id'))
      .map((v) => ({ value: v, label: v }));
  }, [modalBaseItems]);

  const modalDeptOptions = useMemo(() => {
    const s = new Set<string>();
    for (let i = 0; i < modalBaseItems.length; i++) s.add(modalBaseItems[i].dept || '-');
    return Array.from(s)
      .sort((a, b) => a.localeCompare(b, 'id'))
      .map((v) => ({ value: v, label: v }));
  }, [modalBaseItems]);

  const filteredModalItems = useMemo(() => {
    const q = modalSearch.trim().toLowerCase();
    const storeSet = modalStoreFilter.length > 0 ? new Set(modalStoreFilter) : null;
    const deptSet = modalDeptFilter.length > 0 ? new Set(modalDeptFilter) : null;

    const list = modalBaseItems.filter((it) => {
      if (storeSet && !storeSet.has(it.branchName)) return false;
      if (deptSet && !deptSet.has(it.dept || '-')) return false;
      if (q) {
        const hit =
          it.itemCode.toLowerCase().includes(q) ||
          it.sku.toLowerCase().includes(q) ||
          it.itemName.toLowerCase().includes(q) ||
          it.branchName.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });

    list.sort((a, b) => {
      let cmp = 0;
      switch (modalSortKey) {
        case 'branchName':
          cmp = a.branchName.localeCompare(b.branchName, 'id');
          break;
        case 'itemCode':
          cmp = a.itemCode.localeCompare(b.itemCode, 'id');
          break;
        case 'itemName':
          cmp = a.itemName.localeCompare(b.itemName, 'id');
          break;
        case 'qtyStok':
          cmp = a.qtyStok - b.qtyStok;
          break;
        case 'hpp':
          cmp = a.hpp - b.hpp;
          break;
        case 'rpStok':
          cmp = a.rpStok - b.rpStok;
          break;
        case 'lastSoldDateISO':
          cmp = (a.lastSoldDateISO ?? '').localeCompare(b.lastSoldDateISO ?? '');
          break;
        case 'daysSinceLastSale': {
          const av = a.daysSinceLastSale ?? 999_999;
          const bv = b.daysSinceLastSale ?? 999_999;
          cmp = av - bv;
          break;
        }
      }
      return modalSortDir === 'asc' ? cmp : -cmp;
    });

    return list;
  }, [
    modalBaseItems,
    modalSearch,
    modalStoreFilter,
    modalDeptFilter,
    modalSortKey,
    modalSortDir,
  ]);

  const modalTotals = useMemo(() => {
    let qty = 0;
    let rp = 0;
    for (let i = 0; i < filteredModalItems.length; i++) {
      qty += filteredModalItems[i].qtyStok;
      rp += filteredModalItems[i].rpStok;
    }
    return { qty, rp };
  }, [filteredModalItems]);

  const paginatedModalItems = useMemo(() => {
    const start = (modalPage - 1) * MODAL_PAGE_SIZE;
    return filteredModalItems.slice(start, start + MODAL_PAGE_SIZE);
  }, [filteredModalItems, modalPage]);

  useEffect(() => {
    setModalPage(1);
  }, [modalSearch, modalStoreFilter, modalDeptFilter, modalState?.thresholdDays]);

  const handleModalSort = (key: DeadStockSortKey) => {
    if (modalSortKey === key) {
      setModalSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setModalSortKey(key);
      setModalSortDir(
        key === 'itemName' || key === 'itemCode' || key === 'branchName' ? 'asc' : 'desc'
      );
    }
  };

  const renderSortIcon = (active: boolean, dir: 'asc' | 'desc') => {
    if (!active) return <ArrowUpDown className="w-3 h-3 opacity-45 shrink-0" />;
    return dir === 'asc' ? (
      <ArrowUp className="w-3 h-3 shrink-0 text-[#5E5CE6] dark:text-[#F9A602]" />
    ) : (
      <ArrowDown className="w-3 h-3 shrink-0 text-[#5E5CE6] dark:text-[#F9A602]" />
    );
  };

  const snapshotLabel =
    selectedSnapshotDate === 'latest'
      ? report.latestSnapshotDateISO
        ? `${formatDateID(report.latestSnapshotDateISO)} (Terbaru)`
        : 'Master Stok Terkini'
      : formatDateID(report.refDateISO);

  return (
    <div className="space-y-4 rounded-2xl bg-[#FDF9EC] dark:bg-transparent p-3 sm:p-4 border border-[#E8E2CC]/70 dark:border-transparent">
      {/* FILTER BAR ATAS — Champagne Light Mode (#FDF9EC / #FFFFFF / #E8E2CC / #DDD5B8 / #5C4E0E) & Dark Mode */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 sm:p-4 space-y-3 shadow-2xs">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          {/* Left: Snapshot Date Picker + Quick Kurma/Non-Kurma Toggle */}
          <div className="flex flex-wrap items-center gap-2">
            {/* Portal Snapshot Date Trigger */}
            <button
              ref={snapTriggerRef}
              type="button"
              onClick={handleOpenSnapPopover}
              className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#C9BE98] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors cursor-pointer whitespace-nowrap"
            >
              <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>Snapshot:</span>
              <span className="font-mono-num">{snapshotLabel}</span>
              <ChevronDown className="w-3.5 h-3.5 opacity-70" />
            </button>

            {/* Quick Category Group Toggle: Semua Kategori / Kurma / Non-Kurma */}
            <div className="inline-flex items-center gap-0.5 p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
              {(
                [
                  { id: 'all', label: 'Semua Kategori' },
                  { id: 'KURMA', label: 'Kurma' },
                  { id: 'NON KURMA', label: 'Non-Kurma' },
                ] as const
              ).map((opt) => {
                const active = kurmaGroupFilter === opt.id;
                return (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setKurmaGroupFilter(opt.id)}
                    className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                      active
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                        : 'text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                    }`}
                  >
                    {opt.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Right: Export Excel (.xlsx) */}
          {canExport && (
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors shadow-2xs whitespace-nowrap cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Export Excel (.xlsx)</span>
            </button>
          )}
        </div>

        {/* Standardized Excel-Style Filter Strip (AGENTS.md) */}
        <div className="flex flex-wrap items-center gap-1.5 pt-2 border-t border-[#E8E2CC]/70 dark:border-slate-800">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-1">
            <Filter className="w-3 h-3 text-[#5E5CE6]" />
            <span>Filter:</span>
          </span>

          <ExcelColumnFilter
            variant="pill"
            label="Department"
            shortLabel="Dept"
            options={report.availableDepts.map((d) => ({ value: d, label: d }))}
            selectedValues={selectedDepts}
            onApply={(vals, isAll) => setSelectedDepts(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            variant="pill"
            label="Subdepartment"
            shortLabel="Subdept"
            options={report.availableSubdepts.map((s) => ({ value: s, label: s }))}
            selectedValues={selectedSubdepts}
            onApply={(vals, isAll) => setSelectedSubdepts(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            variant="pill"
            label="Category"
            shortLabel="Category"
            options={report.availableCategories.map((c) => ({ value: c, label: c }))}
            selectedValues={selectedCategories}
            onApply={(vals, isAll) => setSelectedCategories(isAll ? [] : vals)}
          />

          <ExcelColumnFilter
            variant="pill"
            label="Toko"
            shortLabel="Toko"
            options={canonicalStoreOptions}
            selectedValues={selectedStoreKeys}
            onApply={(vals, isAll) => setSelectedStoreKeys(isAll ? [] : vals)}
          />

          {hasAnyFilter && (
            <button
              type="button"
              onClick={handleResetFilters}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Reset Filter</span>
            </button>
          )}
        </div>
      </div>

      {/* 4 KARTU KPI SUMMARY */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        {/* KPI 1: Total Qty Stok */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-2xs">
          <div className="flex items-center justify-between gap-2 mb-2.5">
            <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
              Total Qty Stok
            </span>
            <span className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602]">
              <Boxes className="w-4 h-4" />
            </span>
          </div>
          <div className="text-2xl font-bold text-[#5C4E0E] dark:text-white font-mono-num tracking-tight">
            {Math.round(report.grandTotal.qtyStok).toLocaleString('id-ID')}
          </div>
          <div className="mt-2 flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-semibold bg-[#FDF9EC] text-[#5C4E0E] border border-[#E8E2CC] dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700 font-mono-num">
              {report.grandTotal.uniqueActiveSkuCount.toLocaleString('id-ID')} SKU unik
            </span>
            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-semibold bg-[#DDD5B8]/50 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-300 font-mono-num">
              {report.grandTotal.storeCount} toko
            </span>
          </div>
        </div>

        {/* KPI 2: Total Rp Stok */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-2xs">
          <div className="flex items-center justify-between gap-2 mb-2.5">
            <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
              Total Rp Stok (HPP)
            </span>
            <span className="w-8 h-8 rounded-xl bg-emerald-50 dark:bg-emerald-950/60 border border-emerald-200 dark:border-emerald-800 flex items-center justify-center text-emerald-700 dark:text-emerald-400">
              <Wallet className="w-4 h-4" />
            </span>
          </div>
          <div
            className="text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white font-mono-num tracking-tight truncate"
            title={formatIDR(report.grandTotal.rpStok)}
          >
            {formatIDR(report.grandTotal.rpStok)}
          </div>
          <div className="mt-2 flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-semibold bg-[#FDF9EC] text-[#5C4E0E] border border-[#E8E2CC] dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700 font-mono-num">
              Avg Sales: {formatIDR(report.grandTotal.avgSalesPerDay)}/hr
            </span>
          </div>
        </div>

        {/* KPI 3: Rata-rata DSI (Hari) */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-2xs">
          <div className="flex items-center justify-between gap-2 mb-2.5">
            <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
              Rata-rata DSI (Hari)
            </span>
            <span className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602]">
              <Gauge className="w-4 h-4" />
            </span>
          </div>
          <div className="text-2xl font-bold text-[#5C4E0E] dark:text-white font-mono-num tracking-tight">
            {formatDsiDisplay(report.grandTotal.dsiDays)}
          </div>
          <div className="mt-2 flex items-center gap-1.5">
            <span
              className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-semibold ${getDsiBadgeClass(
                report.grandTotal.dsiDays
              )}`}
            >
              {getDsiStatusLabel(report.grandTotal.dsiDays)}
            </span>
          </div>
        </div>

        {/* KPI 4: Total Item No Sales > 30 Hari & > 90 Hari */}
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-2xs">
          <div className="flex items-center justify-between gap-2 mb-2.5">
            <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
              Item No Sales (&gt;30 &amp; &gt;90 Hari)
            </span>
            <span className="w-8 h-8 rounded-xl bg-rose-50 dark:bg-rose-950/60 border border-rose-200 dark:border-rose-800 flex items-center justify-center text-rose-600 dark:text-rose-400">
              <PackageX className="w-4 h-4" />
            </span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => openDeadStockModal('ALL', 'Semua Toko', 30)}
              disabled={report.grandTotal.noSales30Count === 0}
              className="flex-1 text-left px-2.5 py-1.5 rounded-xl bg-amber-50 hover:bg-amber-100/80 dark:bg-amber-950/40 dark:hover:bg-amber-950/70 border border-amber-200 dark:border-amber-800/80 transition-colors cursor-pointer disabled:opacity-60 disabled:cursor-default"
              title="Klik untuk melihat rincian SKU No Sales > 30 Hari seluruh toko"
            >
              <div className="text-[10px] font-bold uppercase tracking-wide text-amber-700 dark:text-amber-300">
                &gt; 30 Hari
              </div>
              <div className="text-lg font-bold font-mono-num text-amber-800 dark:text-amber-200 leading-tight">
                {report.grandTotal.noSales30Count.toLocaleString('id-ID')}
              </div>
            </button>
            <button
              type="button"
              onClick={() => openDeadStockModal('ALL', 'Semua Toko', 90)}
              disabled={report.grandTotal.noSales90Count === 0}
              className="flex-1 text-left px-2.5 py-1.5 rounded-xl bg-rose-50 hover:bg-rose-100/80 dark:bg-rose-950/40 dark:hover:bg-rose-950/70 border border-rose-200 dark:border-rose-800/80 transition-colors cursor-pointer disabled:opacity-60 disabled:cursor-default"
              title="Klik untuk melihat rincian SKU No Sales > 90 Hari seluruh toko"
            >
              <div className="text-[10px] font-bold uppercase tracking-wide text-rose-700 dark:text-rose-300">
                &gt; 90 Hari
              </div>
              <div className="text-lg font-bold font-mono-num text-rose-800 dark:text-rose-200 leading-tight">
                {report.grandTotal.noSales90Count.toLocaleString('id-ID')}
              </div>
            </button>
          </div>
        </div>
      </div>

      {/* TABEL UTAMA: REPORT INVENTORY PER TOKO (8 KOLOM WAJIB + GRAND TOTAL) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-2xs">
        {/* Clean Minimalist Card Header — Icon + Main Title + Badge Only (AGENTS.md) */}
        <div className="flex flex-wrap items-center justify-between gap-3 px-4 sm:px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/70 dark:bg-slate-900">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-[#DDD5B8]/70 dark:bg-slate-800 border border-[#C9BE98]/60 dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602] shrink-0">
              <Store className="w-4 h-4" />
            </div>
            <h2 className="text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white tracking-tight">
              Report Inventory per Toko
            </h2>
            <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-[11px] font-bold font-mono-num bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
              {sortedRows.length} Toko
            </span>
            <span className="hidden sm:inline-flex items-center px-2 py-0.5 rounded-lg text-[11px] font-semibold bg-white text-[#7A6A22] border border-[#E8E2CC] dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700 font-mono-num">
              {formatDateID(report.refDateISO)}
            </span>
          </div>

          {/* Compact DSI Legend Pills */}
          <div className="flex flex-wrap items-center gap-1.5 text-[11px] font-semibold">
            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800">
              <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
              ≤ 30 hr
            </span>
            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-50 text-amber-700 border border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800">
              <span className="w-1.5 h-1.5 rounded-full bg-amber-500" />
              31–60 hr
            </span>
            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-rose-50 text-rose-700 border border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800">
              <span className="w-1.5 h-1.5 rounded-full bg-rose-500" />
              &gt; 60 hr
            </span>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-[#DDD5B8]/65 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 text-xs font-bold border-b border-[#C9BE98]/70 dark:border-slate-700">
                <th className="py-3 pl-4 sm:pl-5 pr-3 whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('branchName')}
                    className="inline-flex items-center gap-1.5 hover:opacity-80 cursor-pointer"
                  >
                    <span>Nama Toko</span>
                    {renderSortIcon(sortKey === 'branchName', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('activeItemCount')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Jumlah Item</span>
                    {renderSortIcon(sortKey === 'activeItemCount', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('qtyStok')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Qty Stok</span>
                    {renderSortIcon(sortKey === 'qtyStok', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('rpStok')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Rp Stok</span>
                    {renderSortIcon(sortKey === 'rpStok', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('avgSalesPerDay')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Avg Sales (per Hari)</span>
                    {renderSortIcon(sortKey === 'avgSalesPerDay', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-center whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('dsiDays')}
                    className="inline-flex items-center justify-center gap-1.5 hover:opacity-80 cursor-pointer mx-auto"
                  >
                    <span>DSI</span>
                    {renderSortIcon(sortKey === 'dsiDays', sortDir)}
                  </button>
                </th>
                <th className="py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('noSales30Count')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Item No Sales &gt; 30 Hari</span>
                    {renderSortIcon(sortKey === 'noSales30Count', sortDir)}
                  </button>
                </th>
                <th className="py-3 pl-3 pr-4 sm:pr-5 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('noSales90Count')}
                    className="inline-flex items-center justify-end gap-1.5 hover:opacity-80 cursor-pointer ml-auto"
                  >
                    <span>Item No Sales &gt; 90 Hari</span>
                    {renderSortIcon(sortKey === 'noSales90Count', sortDir)}
                  </button>
                </th>
              </tr>
            </thead>

            <tbody className="divide-y divide-[#E8E2CC]/75 dark:divide-slate-800/80 text-sm">
              {sortedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={8}
                    className="py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                  >
                    Tidak ada data inventory yang sesuai dengan filter terpilih.
                  </td>
                </tr>
              ) : (
                sortedRows.map((row: StoreInventoryReportRow) => (
                  <tr
                    key={row.storeKey}
                    className="hover:bg-[#FDF9EC]/85 dark:hover:bg-slate-800/50 transition-colors"
                  >
                    {/* 1. Nama Toko */}
                    <td className="py-3 pl-4 sm:pl-5 pr-3 whitespace-nowrap">
                      <div className="flex items-center gap-2">
                        <span className="font-semibold text-[#5C4E0E] dark:text-slate-100">
                          {row.branchName}
                        </span>
                        {row.branchCategory === 'Warehouse' && (
                          <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-300">
                            WH
                          </span>
                        )}
                      </div>
                      {row.effectiveSnapshotDateISO &&
                        row.effectiveSnapshotDateISO !== report.refDateISO && (
                          <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                            Snap: {formatDateID(row.effectiveSnapshotDateISO)}
                          </div>
                        )}
                    </td>

                    {/* 2. Jumlah Item */}
                    <td className="py-3 px-3 text-right font-mono-num font-semibold text-slate-800 dark:text-slate-200 whitespace-nowrap">
                      {row.activeItemCount.toLocaleString('id-ID')}
                    </td>

                    {/* 3. Qty Stok */}
                    <td className="py-3 px-3 text-right font-mono-num font-semibold text-slate-800 dark:text-slate-200 whitespace-nowrap">
                      {Math.round(row.qtyStok).toLocaleString('id-ID')}
                    </td>

                    {/* 4. Rp Stok */}
                    <td className="py-3 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      {formatIDR(row.rpStok)}
                    </td>

                    {/* 5. Avg Sales (per Hari) */}
                    <td
                      className="py-3 px-3 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap"
                      title={
                        row.salesActiveDays > 0
                          ? `${row.salesWindowLabel} · Total NS DPP: ${formatIDR(
                              row.totalPeriodSalesNs
                            )} · Total HPP Terjual: ${formatIDR(row.totalPeriodSalesHpp)}`
                          : 'Belum ada transaksi penjualan pada periode aktif'
                      }
                    >
                      {row.avgSalesPerDay > 0 ? formatIDR(row.avgSalesPerDay) : '-'}
                    </td>

                    {/* 6. DSI */}
                    <td
                      className="py-3 px-3 text-center whitespace-nowrap"
                      title={
                        row.dsiDays !== null
                          ? `DSI = Rp Stok / Avg Sales per Hari = ${row.dsiDays.toFixed(1)} hari (${getDsiStatusLabel(
                              row.dsiDays
                            )})`
                          : 'Avg Sales = 0'
                      }
                    >
                      <span
                        className={`inline-flex items-center justify-center min-w-[68px] px-2.5 py-1 rounded-lg border text-xs font-bold font-mono-num ${getDsiBadgeClass(
                          row.dsiDays
                        )}`}
                      >
                        {formatDsiDisplay(row.dsiDays)}
                      </span>
                    </td>

                    {/* 7. Item No Sales > 30 Hari (Clickable Drill-Down) */}
                    <td className="py-3 px-3 text-right whitespace-nowrap">
                      {row.noSales30Count > 0 ? (
                        <button
                          type="button"
                          onClick={() =>
                            openDeadStockModal(row.storeKey, row.branchName, 30)
                          }
                          title={`Klik untuk rincian ${row.noSales30Count} SKU No Sales > 30 Hari (${formatIDR(
                            row.deadStock30Rp
                          )})`}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 dark:bg-amber-950/50 dark:hover:bg-amber-900/60 dark:text-amber-300 dark:border-amber-800 text-xs font-bold font-mono-num transition-colors cursor-pointer"
                        >
                          <span>{row.noSales30Count.toLocaleString('id-ID')}</span>
                          <Clock className="w-3 h-3 opacity-75" />
                        </button>
                      ) : (
                        <span className="font-mono-num text-xs text-slate-400">0</span>
                      )}
                    </td>

                    {/* 8. Item No Sales > 90 Hari (Clickable Drill-Down) */}
                    <td className="py-3 pl-3 pr-4 sm:pr-5 text-right whitespace-nowrap">
                      {row.noSales90Count > 0 ? (
                        <button
                          type="button"
                          onClick={() =>
                            openDeadStockModal(row.storeKey, row.branchName, 90)
                          }
                          title={`Klik untuk rincian ${row.noSales90Count} SKU No Sales > 90 Hari (${formatIDR(
                            row.deadStock90Rp
                          )})`}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 dark:bg-rose-950/50 dark:hover:bg-rose-900/60 dark:text-rose-300 dark:border-rose-800 text-xs font-bold font-mono-num transition-colors cursor-pointer"
                        >
                          <span>{row.noSales90Count.toLocaleString('id-ID')}</span>
                          <AlertTriangle className="w-3 h-3 opacity-75" />
                        </button>
                      ) : (
                        <span className="font-mono-num text-xs text-slate-400">0</span>
                      )}
                    </td>
                  </tr>
                ))
              )}
            </tbody>

            {/* GRAND TOTAL FOOTER ROW */}
            {sortedRows.length > 0 && (
              <tfoot>
                <tr className="bg-[#DDD5B8]/75 dark:bg-slate-800/95 border-t-2 border-[#C9BE98] dark:border-slate-700 font-bold text-sm text-[#5C4E0E] dark:text-white">
                  <td className="py-3.5 pl-4 sm:pl-5 pr-3 whitespace-nowrap">
                    GRAND TOTAL
                  </td>
                  <td
                    className="py-3.5 px-3 text-right font-mono-num whitespace-nowrap"
                    title={`${report.grandTotal.uniqueActiveSkuCount.toLocaleString(
                      'id-ID'
                    )} SKU unik lintas toko`}
                  >
                    {report.grandTotal.activeItemCount.toLocaleString('id-ID')}
                  </td>
                  <td className="py-3.5 px-3 text-right font-mono-num whitespace-nowrap">
                    {Math.round(report.grandTotal.qtyStok).toLocaleString('id-ID')}
                  </td>
                  <td className="py-3.5 px-3 text-right font-mono-num whitespace-nowrap">
                    {formatIDR(report.grandTotal.rpStok)}
                  </td>
                  <td className="py-3.5 px-3 text-right font-mono-num whitespace-nowrap">
                    {report.grandTotal.avgSalesPerDay > 0
                      ? formatIDR(report.grandTotal.avgSalesPerDay)
                      : '-'}
                  </td>
                  <td className="py-3.5 px-3 text-center whitespace-nowrap">
                    <span
                      className={`inline-flex items-center justify-center min-w-[68px] px-2.5 py-1 rounded-lg border text-xs font-bold font-mono-num ${getDsiBadgeClass(
                        report.grandTotal.dsiDays
                      )}`}
                    >
                      {formatDsiDisplay(report.grandTotal.dsiDays)}
                    </span>
                  </td>
                  <td className="py-3.5 px-3 text-right whitespace-nowrap">
                    {report.grandTotal.noSales30Count > 0 ? (
                      <button
                        type="button"
                        onClick={() => openDeadStockModal('ALL', 'Semua Toko', 30)}
                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-amber-100/90 hover:bg-amber-200/90 text-amber-900 border border-amber-300 dark:bg-amber-950/70 dark:hover:bg-amber-900 dark:text-amber-200 dark:border-amber-700 text-xs font-bold font-mono-num transition-colors cursor-pointer"
                      >
                        <span>
                          {report.grandTotal.noSales30Count.toLocaleString('id-ID')}
                        </span>
                        <Clock className="w-3 h-3 opacity-80" />
                      </button>
                    ) : (
                      <span className="font-mono-num text-xs">0</span>
                    )}
                  </td>
                  <td className="py-3.5 pl-3 pr-4 sm:pr-5 text-right whitespace-nowrap">
                    {report.grandTotal.noSales90Count > 0 ? (
                      <button
                        type="button"
                        onClick={() => openDeadStockModal('ALL', 'Semua Toko', 90)}
                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-rose-100/90 hover:bg-rose-200/90 text-rose-900 border border-rose-300 dark:bg-rose-950/70 dark:hover:bg-rose-900 dark:text-rose-200 dark:border-rose-700 text-xs font-bold font-mono-num transition-colors cursor-pointer"
                      >
                        <span>
                          {report.grandTotal.noSales90Count.toLocaleString('id-ID')}
                        </span>
                        <AlertTriangle className="w-3 h-3 opacity-80" />
                      </button>
                    ) : (
                      <span className="font-mono-num text-xs">0</span>
                    )}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* PORTAL: SNAPSHOT DATE POPOVER */}
      {snapPopoverOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={snapPopoverRef}
            style={{ position: 'fixed', top: snapPos.top, left: snapPos.left, zIndex: 9999 }}
            className="w-64 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-2.5 space-y-2"
          >
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={snapSearch}
                onChange={(e) => setSnapSearch(e.target.value)}
                placeholder="Cari tanggal snapshot..."
                className="w-full pl-8 pr-7 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:border-[#5E5CE6]"
              />
              {snapSearch && (
                <button
                  type="button"
                  onClick={() => setSnapSearch('')}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3 h-3" />
                </button>
              )}
            </div>

            <div className="max-h-60 overflow-y-auto space-y-0.5 pr-0.5">
              <button
                type="button"
                onClick={() => {
                  setSelectedSnapshotDate('latest');
                  setSnapPopoverOpen(false);
                }}
                className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                  selectedSnapshotDate === 'latest'
                    ? 'bg-[#DDD5B8]/70 text-[#5C4E0E] dark:bg-[#F9A602]/20 dark:text-[#F9A602]'
                    : 'text-slate-700 dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                }`}
              >
                <span className="truncate">
                  {report.latestSnapshotDateISO
                    ? `${formatDateID(report.latestSnapshotDateISO)} (Terbaru)`
                    : 'Master Stok Terkini'}
                </span>
                {selectedSnapshotDate === 'latest' && <Check className="w-3.5 h-3.5 shrink-0" />}
              </button>

              {filteredSnapshotDates.map((d, idx) => {
                const isSelected = selectedSnapshotDate === d;
                return (
                  <button
                    key={d}
                    type="button"
                    onClick={() => {
                      setSelectedSnapshotDate(d);
                      setSnapPopoverOpen(false);
                    }}
                    className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg text-xs transition-colors cursor-pointer ${
                      isSelected
                        ? 'bg-[#DDD5B8]/70 text-[#5C4E0E] font-semibold dark:bg-[#F9A602]/20 dark:text-[#F9A602]'
                        : 'text-slate-700 dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                    }`}
                  >
                    <span className="font-mono-num">
                      {formatDateID(d)}
                      {idx === 0 && (
                        <span className="ml-1.5 text-[10px] font-sans font-bold text-emerald-600 dark:text-emerald-400">
                          Terbaru
                        </span>
                      )}
                    </span>
                    {isSelected && <Check className="w-3.5 h-3.5 shrink-0" />}
                  </button>
                );
              })}

              {filteredSnapshotDates.length === 0 && (
                <div className="py-4 text-center text-[11px] text-slate-400">
                  Tidak ada snapshot cocok
                </div>
              )}
            </div>
          </div>,
          document.body
        )}

      {/* PORTAL: MODAL DRILL-DOWN RINCIAN SKU DEAD STOCK */}
      {modalState &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-[9999] flex items-center justify-center p-3 sm:p-5 bg-slate-950/60 backdrop-blur-[2px]"
            onClick={() => setModalState(null)}
          >
            <div
              onClick={(e) => e.stopPropagation()}
              className="w-full max-w-6xl max-h-[90vh] flex flex-col rounded-2xl bg-[#FDF9EC] dark:bg-slate-950 border border-[#E8E2CC] dark:border-slate-800 shadow-2xl overflow-hidden"
            >
              {/* Modal Header — Clean Icon + Main Title + Badges Only (AGENTS.md) */}
              <div className="flex flex-wrap items-center justify-between gap-3 px-5 py-4 bg-white dark:bg-slate-900 border-b border-[#E8E2CC] dark:border-slate-800">
                <div className="flex flex-wrap items-center gap-2.5 min-w-0">
                  <div
                    className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 border ${
                      modalState.thresholdDays === 90
                        ? 'bg-rose-50 text-rose-600 border-rose-200 dark:bg-rose-950/60 dark:text-rose-400 dark:border-rose-800'
                        : 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800'
                    }`}
                  >
                    <PackageX className="w-4 h-4" />
                  </div>
                  <h3 className="text-base sm:text-lg font-bold text-[#5C4E0E] dark:text-white truncate">
                    Rincian SKU Dead Stock — {modalState.storeLabel}
                  </h3>
                  <span
                    className={`inline-flex items-center px-2.5 py-0.5 rounded-lg text-xs font-bold font-mono-num border ${
                      modalState.thresholdDays === 90
                        ? 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800'
                        : 'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800'
                    }`}
                  >
                    No Sales &gt; {modalState.thresholdDays} Hari
                  </span>
                  <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-xs font-bold font-mono-num bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
                    {filteredModalItems.length.toLocaleString('id-ID')} SKU
                  </span>
                  <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-xs font-bold font-mono-num bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800">
                    {formatIDR(modalTotals.rp)}
                  </span>
                </div>

                <button
                  type="button"
                  onClick={() => setModalState(null)}
                  aria-label="Tutup modal"
                  className="p-2 rounded-xl text-slate-400 hover:text-slate-700 hover:bg-slate-100 dark:hover:text-slate-200 dark:hover:bg-slate-800 transition-colors cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              {/* Modal Toolbar */}
              <div className="flex flex-wrap items-center justify-between gap-2.5 px-5 py-3 bg-white/80 dark:bg-slate-900/80 border-b border-[#E8E2CC] dark:border-slate-800">
                <div className="flex flex-wrap items-center gap-2">
                  {/* Threshold Switcher */}
                  <div className="inline-flex items-center gap-0.5 p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
                    {([30, 90] as const).map((days) => (
                      <button
                        key={days}
                        type="button"
                        onClick={() =>
                          setModalState((prev) =>
                            prev ? { ...prev, thresholdDays: days } : null
                          )
                        }
                        className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                          modalState.thresholdDays === days
                            ? days === 90
                              ? 'bg-rose-600 text-white shadow-2xs'
                              : 'bg-amber-500 text-white shadow-2xs'
                            : 'text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                        }`}
                      >
                        &gt; {days} Hari
                      </button>
                    ))}
                  </div>

                  {/* Search SKU / Item Name */}
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      type="text"
                      value={modalSearch}
                      onChange={(e) => setModalSearch(e.target.value)}
                      placeholder="Cari Item Code / Item Name..."
                      className="w-56 sm:w-64 pl-8 pr-7 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:border-[#5E5CE6]"
                    />
                    {modalSearch && (
                      <button
                        type="button"
                        onClick={() => setModalSearch('')}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    )}
                  </div>

                  {modalState.storeKey === 'ALL' && (
                    <ExcelColumnFilter
                      variant="pill"
                      label="Toko"
                      shortLabel="Toko"
                      options={modalStoreOptions}
                      selectedValues={modalStoreFilter}
                      onApply={(vals, isAll) => setModalStoreFilter(isAll ? [] : vals)}
                    />
                  )}

                  <ExcelColumnFilter
                    variant="pill"
                    label="Department"
                    shortLabel="Dept"
                    options={modalDeptOptions}
                    selectedValues={modalDeptFilter}
                    onApply={(vals, isAll) => setModalDeptFilter(isAll ? [] : vals)}
                  />
                </div>

                {canExport && filteredModalItems.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      exportDeadStockListXlsx({
                        items: filteredModalItems,
                        storeLabel: modalState.storeLabel,
                        thresholdDays: modalState.thresholdDays,
                        refDateISO: report.refDateISO,
                        includeStoreCol: modalState.storeKey === 'ALL',
                      });
                      pushToast('Rincian Dead Stock berhasil diekspor ke Excel (.xlsx)', 'success');
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>Export Excel</span>
                  </button>
                )}
              </div>

              {/* Modal Table Body */}
              <div className="flex-1 overflow-auto bg-white dark:bg-slate-900">
                <table className="w-full text-left border-collapse">
                  <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-bold border-b border-[#C9BE98] dark:border-slate-700">
                    <tr>
                      {modalState.storeKey === 'ALL' && (
                        <th className="py-2.5 pl-5 pr-3 whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => handleModalSort('branchName')}
                            className="inline-flex items-center gap-1 cursor-pointer"
                          >
                            <span>Toko</span>
                            {renderSortIcon(modalSortKey === 'branchName', modalSortDir)}
                          </button>
                        </th>
                      )}
                      <th
                        className={`py-2.5 ${
                          modalState.storeKey === 'ALL' ? 'px-3' : 'pl-5 pr-3'
                        } whitespace-nowrap`}
                      >
                        <button
                          type="button"
                          onClick={() => handleModalSort('itemCode')}
                          className="inline-flex items-center gap-1 cursor-pointer"
                        >
                          <span>Item Code</span>
                          {renderSortIcon(modalSortKey === 'itemCode', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('itemName')}
                          className="inline-flex items-center gap-1 cursor-pointer"
                        >
                          <span>Item Name</span>
                          {renderSortIcon(modalSortKey === 'itemName', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('qtyStok')}
                          className="inline-flex items-center gap-1 cursor-pointer ml-auto"
                        >
                          <span>Qty Stok</span>
                          {renderSortIcon(modalSortKey === 'qtyStok', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('hpp')}
                          className="inline-flex items-center gap-1 cursor-pointer ml-auto"
                        >
                          <span>HPP</span>
                          {renderSortIcon(modalSortKey === 'hpp', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('rpStok')}
                          className="inline-flex items-center gap-1 cursor-pointer ml-auto"
                        >
                          <span>Rp Stok</span>
                          {renderSortIcon(modalSortKey === 'rpStok', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 text-center whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('lastSoldDateISO')}
                          className="inline-flex items-center gap-1 cursor-pointer mx-auto"
                        >
                          <span>Tanggal Terjual Terakhir</span>
                          {renderSortIcon(modalSortKey === 'lastSoldDateISO', modalSortDir)}
                        </button>
                      </th>
                      <th className="py-2.5 pl-3 pr-5 text-right whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => handleModalSort('daysSinceLastSale')}
                          className="inline-flex items-center gap-1 cursor-pointer ml-auto"
                        >
                          <span>Lama Hari Tidak Terjual</span>
                          {renderSortIcon(modalSortKey === 'daysSinceLastSale', modalSortDir)}
                        </button>
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#E8E2CC]/70 dark:divide-slate-800 text-xs">
                    {paginatedModalItems.length === 0 ? (
                      <tr>
                        <td
                          colSpan={modalState.storeKey === 'ALL' ? 8 : 7}
                          className="py-10 text-center text-slate-400"
                        >
                          Tidak ada item dead stock yang cocok dengan filter.
                        </td>
                      </tr>
                    ) : (
                      paginatedModalItems.map((it) => (
                        <tr
                          key={`${it.branchId}::${it.itemCode}`}
                          className="hover:bg-[#FDF9EC]/80 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          {modalState.storeKey === 'ALL' && (
                            <td className="py-2.5 pl-5 pr-3 font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
                              {it.branchName}
                            </td>
                          )}
                          <td
                            className={`py-2.5 ${
                              modalState.storeKey === 'ALL' ? 'px-3' : 'pl-5 pr-3'
                            } font-mono-num font-semibold text-slate-700 dark:text-slate-300 whitespace-nowrap`}
                          >
                            {it.itemCode}
                          </td>
                          <td className="py-2.5 px-3 max-w-[300px]">
                            <div
                              className="font-semibold text-slate-800 dark:text-slate-100 truncate"
                              title={it.itemName}
                            >
                              {it.itemName}
                            </div>
                            <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate">
                              {it.dept} · {it.subdept}
                            </div>
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-slate-800 dark:text-slate-200 whitespace-nowrap">
                            {Math.round(it.qtyStok).toLocaleString('id-ID')}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                            {it.hpp > 0 ? formatIDR(it.hpp) : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatIDR(it.rpStok)}
                          </td>
                          <td className="py-2.5 px-3 text-center font-mono-num whitespace-nowrap">
                            {it.lastSoldDateISO ? (
                              <span className="text-slate-700 dark:text-slate-300">
                                {formatDateID(it.lastSoldDateISO)}
                              </span>
                            ) : (
                              <span className="text-slate-400 italic">
                                Belum pernah terjual
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 pl-3 pr-5 text-right whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2 py-0.5 rounded-md border font-mono-num font-bold ${
                                it.daysSinceLastSale === null || it.daysSinceLastSale > 90
                                  ? 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800'
                                  : 'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800'
                              }`}
                            >
                              {it.daysSinceLastSale === null
                                ? '> 90 hr (Belum terjual)'
                                : `${it.daysSinceLastSale.toLocaleString('id-ID')} hari`}
                            </span>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

              {/* Modal Footer with Pagination & Summary */}
              <div className="px-5 py-3 bg-white dark:bg-slate-900 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
                <div className="text-xs text-[#7A6A22] dark:text-slate-400 font-mono-num">
                  Total Qty:{' '}
                  <strong className="text-[#5C4E0E] dark:text-white">
                    {Math.round(modalTotals.qty).toLocaleString('id-ID')}
                  </strong>{' '}
                  · Total Rp Stok:{' '}
                  <strong className="text-[#5C4E0E] dark:text-white">
                    {formatIDR(modalTotals.rp)}
                  </strong>
                </div>
                <TablePagination
                  currentPage={modalPage}
                  totalItems={filteredModalItems.length}
                  pageSize={MODAL_PAGE_SIZE}
                  onPageChange={setModalPage}
                  unitLabel="SKU"
                />
              </div>
            </div>
          </div>,
          document.body
        )}
    </div>
  );
};
