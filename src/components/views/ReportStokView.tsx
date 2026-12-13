import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Boxes,
  AlertTriangle,
  XCircle,
  CheckCircle2,
  Download,
  Upload,
  FileSpreadsheet,
  Plus,
  X,
  PackagePlus,
  CalendarX,
  Gauge,
  Tag,
  Search,
  ChevronDown,
  Check,
  Loader2,
  Filter,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { WorkspaceFilterBar } from '../common/WorkspaceFilterBar';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { DailyStockSnapshot, Product } from '../../types/retail';
import { exportToCSV, formatCompactIDR, formatDateID, formatIDR } from '../../utils/formatters';
import {
  filterBranchesBySelection,
  formatBranchSelectionLabel,
} from '../../utils/branchFilter';
import {
  RoleCategoryGroup,
  TagProductRule,
  buildMasterTagItemIndex,
  getPbOtomatisTagCodes,
  hydrateTagProductRulesFromApi,
  isEligibleForOosByTag,
  isProductActiveStatus,
  normalizeTagCode,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import { downloadTemplateXLSX } from '../../utils/excelImport';
import { parseSpreadsheetFileOffThread } from '../../utils/excelImportWorkerClient';
import {
  DSI_GROUP_BY_LABELS,
  DSI_MONTH_NAMES_ID,
  DsiGroupByLevel,
  buildMonthlyDsiMatrix,
  readDsiMinSafeDays,
  readDsiTargetDays,
  writeDsiMinSafeDays,
  writeDsiTargetDays,
} from '../../utils/reportDsiCalc';
import { TablePagination } from '../common/TablePagination';
import {
  ReportSlideDeck,
  ReportSlideItem,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';
import { DailyInventoryProgressCard } from './DailyInventoryProgressCard';
import { ReportInventoryStoreSection } from './ReportInventoryStoreSection';
import { ExcelColumnFilter, ExcelFilterPopover } from '../common/ExcelFilterPopover';

type StockTab = 'overview' | 'oos' | 'dsi';
type StockStatusFilter = 'all' | 'aman' | 'menipis' | 'habis';
type OosTagScopeMode = 'pb-default' | 'all' | 'custom';

const MONTH_SHORT_EN_OOS = [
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

function formatCompactOosPeriod(minDateISO: string, maxDateISO: string, year: number, month1: number): string {
  const mLabel = MONTH_SHORT_EN_OOS[Math.max(0, Math.min(11, month1 - 1))];
  const yy = String(year).slice(-2);
  if (!minDateISO || !maxDateISO) {
    const lastDay = new Date(year, month1, 0).getDate();
    return `1-${lastDay} ${mLabel} ${yy}`;
  }
  const d1 = Number(minDateISO.slice(8, 10));
  const d2 = Number(maxDateISO.slice(8, 10));
  if (!d1 || !d2) return `${mLabel} ${yy}`;
  if (d1 === d2) return `${d1} ${mLabel} ${yy}`;
  return `${d1}-${d2} ${mLabel} ${yy}`;
}

function getRoleGroupBadgeClass(role: RoleCategoryGroup | 'LAINNYA'): string {
  if (role === 'IMAGE BUILDER') {
    return 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800';
  }
  if (role === 'CASH PROFIT') {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (role === 'DESTINATION') {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800';
  }
  if (role === 'COMPLEMENTARY') {
    return 'bg-sky-50 text-sky-700 border-sky-200 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800';
  }
  return 'bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-400 dark:border-slate-700';
}

interface ReportStokViewProps {
  lockedTab?: StockTab;
}

export const ReportStokView: React.FC<ReportStokViewProps> = ({ lockedTab }) => {
  const {
    products,
    branches: allBranches,
    accessibleBranches: branches,
    currentUser,
    dailyStockSnapshots,
    transactions,
    productByItemCode,
    filters,
    dateBounds,
    settings,
    resolveItemHierarchy,
    adjustStock,
    importDailyStock,
    recordUploadLog,
    selectNavNode,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? false;
  const canEditMaster = currentUser?.permissions.canEditMaster ?? false;
  const canImport = currentUser?.permissions.canImport ?? canEditMaster;

  const [tab, setTab] = useState<StockTab>(lockedTab ?? 'overview');
  useEffect(() => {
    if (lockedTab) setTab(lockedTab);
  }, [lockedTab]);
  const [slideshowOpen, setSlideshowOpen] = useState(false);
  const [statusFilter, setStatusFilter] = useState<StockStatusFilter>('all');
  const [categoryFilter, setCategoryFilter] = useState<string>('all');
  const [tagFilter, setTagFilter] = useState<string>('all');
  const [localBranchFilter, setLocalBranchFilter] = useState<string>('all');

  // OOS Period filter (Year & Month) + optional single-day click drilldown + multi-select Tag Product filter
  const oosDatasetSummary = useMemo(() => {
    let maxOosD = '';
    let maxAnyD = '';
    let oosReportCount = 0;
    const monthSet = new Set<string>();
    for (let i = 0; i < dailyStockSnapshots.length; i++) {
      const s = dailyStockSnapshots[i];
      const d = s.dateISO;
      if (d && d > maxAnyD) maxAnyD = d;
      if (s.isOosReport || s.qty === 0) {
        if (s.isOosReport) oosReportCount += 1;
        if (d && d.length >= 7) {
          monthSet.add(d.slice(0, 7));
          if (d > maxOosD) maxOosD = d;
        }
      }
    }
    const fallback = maxOosD || maxAnyD || dateBounds.endISO || new Date().toISOString().slice(0, 10);
    const availableMonths = Array.from(monthSet)
      .sort((a, b) => b.localeCompare(a))
      .map((ym) => ({
        ym,
        year: Number(ym.slice(0, 4)),
        month: Math.max(1, Math.min(12, Number(ym.slice(5, 7)))),
      }))
      .filter((m) => m.year >= 2000 && m.year <= 2100);
    return {
      year: Number(fallback.slice(0, 4)) || 2026,
      month: Math.max(1, Math.min(12, Number(fallback.slice(5, 7)) || 11)),
      hasUploadedOosReport: oosReportCount > 0,
      oosReportCount,
      availableMonths,
    };
  }, [dailyStockSnapshots, dateBounds.endISO]);

  const initialOosDateRef = oosDatasetSummary;

  const [oosYear, setOosYear] = useState<number>(initialOosDateRef.year);
  const [oosMonth, setOosMonth] = useState<number>(initialOosDateRef.month);
  const [oosSelectedDateISO, setOosSelectedDateISO] = useState<string>('all');
  const [oosTagScopeMode, setOosTagScopeMode] = useState<OosTagScopeMode>(() =>
    initialOosDateRef.hasUploadedOosReport ? 'all' : 'pb-default'
  );
  const [selectedOosTags, setSelectedOosTags] = useState<string[]>([]);
  const [oosTagPopoverOpen, setOosTagPopoverOpen] = useState<boolean>(false);
  const [draftOosTagValues, setDraftOosTagValues] = useState<Set<string>>(() => new Set());
  const [oosTagSearch, setOosTagSearch] = useState<string>('');
  const [oosItemSearch, setOosItemSearch] = useState<string>('');
  // Excel-style multi-select column header filters for Rincian Item OOS (Periode .. OOS Rate)
  const [oosColFilters, setOosColFilters] = useState<Record<string, string[]>>({});
  const [openOosColFilter, setOpenOosColFilter] = useState<{
    colKey: string;
    title: string;
    top: number;
    left: number;
  } | null>(null);
  const [draftOosColValues, setDraftOosColValues] = useState<Set<string>>(() => new Set());
  const [draftOosColSearch, setDraftOosColSearch] = useState<string>('');
  const oosColPopoverRef = useRef<HTMLDivElement | null>(null);
  const [isImportingOos, setIsImportingOos] = useState<boolean>(false);
  const [oosImportStatusText, setOosImportStatusText] = useState<string>('');
  const oosFileInputRef = useRef<HTMLInputElement | null>(null);
  const oosTagPopoverRef = useRef<HTMLDivElement | null>(null);
  const hasUserChangedOosPeriodRef = useRef<boolean>(false);
  const hasUserChangedOosTagFilterRef = useRef<boolean>(false);
  const prevGlobalEndRef = useRef<string>(dateBounds.endISO);

  const [dsiGroupBy, setDsiGroupBy] = useState<DsiGroupByLevel>('dept');
  const [dsiYear, setDsiYear] = useState<number>(
    () => extractYearMonthFromISO(dateBounds.endISO).year
  );
  const [dsiTargetDays, setDsiTargetDays] = useState<number>(() => readDsiTargetDays());
  const [dsiMinSafeDays, setDsiMinSafeDays] = useState<number>(() => readDsiMinSafeDays());
  const [dsiSearch, setDsiSearch] = useState<string>('');
  const [tagRules, setTagRules] = useState<TagProductRule[]>(() => readTagProductRules());

  // Sync OOS Year/Month whenever the user changes the global TopBar period picker
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const { year, month } = extractYearMonthFromISO(dateBounds.endISO);
      hasUserChangedOosPeriodRef.current = true;
      setOosYear(year);
      setOosMonth(month);
      setOosSelectedDateISO('all');
    }
  }, [dateBounds.endISO]);

  // Auto-sync OOS Year/Month whenever snapshots hydrate or newly uploaded OOS data arrives (unless user manually picked a period)
  useEffect(() => {
    if (!hasUserChangedOosPeriodRef.current && dailyStockSnapshots.length > 0) {
      setOosYear(initialOosDateRef.year);
      setOosMonth(initialOosDateRef.month);
    }
  }, [dailyStockSnapshots.length, initialOosDateRef.year, initialOosDateRef.month]);

  // Auto-switch Tag Scope to 'all' when uploaded OOS report data (e.g. from Master > Stok) hydrates,
  // so non-PB tags & Warehouse (UUB) OOS rows are immediately visible (user can still pick PB Otomatis in the dropdown)
  useEffect(() => {
    if (
      !hasUserChangedOosTagFilterRef.current &&
      oosDatasetSummary.hasUploadedOosReport &&
      oosTagScopeMode === 'pb-default'
    ) {
      setOosTagScopeMode('all');
    }
  }, [oosDatasetSummary.hasUploadedOosReport, oosTagScopeMode]);

  // Close Tag Product multi-select popover on outside click
  useEffect(() => {
    if (!oosTagPopoverOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if ((e.target as Element | null)?.closest?.('[data-col-filter-popover="true"]')) return;
      if (oosTagPopoverRef.current && !oosTagPopoverRef.current.contains(e.target as Node)) {
        setOosTagPopoverOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [oosTagPopoverOpen]);

  // Close Excel-style column filter popover on outside click or Escape
  useEffect(() => {
    if (!openOosColFilter) return;
    const handleOutside = (e: MouseEvent) => {
      if (oosColPopoverRef.current && !oosColPopoverRef.current.contains(e.target as Node)) {
        setOpenOosColFilter(null);
      }
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenOosColFilter(null);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleEsc);
    };
  }, [openOosColFilter]);

  // Clear column header filters when period / tag / branch scope changes
  useEffect(() => {
    setOosColFilters({});
    setOpenOosColFilter(null);
  }, [oosYear, oosMonth, oosSelectedDateISO, oosTagScopeMode, selectedOosTags, localBranchFilter, filters.selectedBranchId]);

  useEffect(() => {
    void hydrateTagProductRulesFromApi().then(() => {
      setTagRules(readTagProductRules());
    });
    const syncRules = () => setTagRules(readTagProductRules());
    window.addEventListener('mdmkt:tag-rules-updated', syncRules);
    window.addEventListener('mdmkt:global-refresh', syncRules);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', syncRules);
      window.removeEventListener('mdmkt:global-refresh', syncRules);
    };
  }, []);

  const STOCK_PAGE_SIZE = 50;
  const [overviewPage, setOverviewPage] = useState<number>(1);
  const [oosItemsPage, setOosItemsPage] = useState<number>(1);
  const [dsiPage, setDsiPage] = useState<number>(1);

  const [restockTarget, setRestockTarget] = useState<{
    product: Product;
    branchId: string;
    qtyToAdd: number;
  } | null>(null);

  const effectiveBranchId =
    localBranchFilter !== 'all' ? localBranchFilter : filters.selectedBranchId;

  const activeBranches = useMemo(
    () => filterBranchesBySelection(branches, effectiveBranchId),
    [branches, effectiveBranchId]
  );

  const branchById = useMemo(
    () => new Map(branches.map((b) => [b.id, b])),
    [branches]
  );

  const productByAnyCode = useMemo(() => {
    const map = new Map<string, Product>(productByItemCode);
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (p.sku) map.set(p.sku.trim().toLowerCase(), p);
      if (p.itemCode) map.set(p.itemCode.trim().toLowerCase(), p);
    }
    return map;
  }, [productByItemCode, products]);

  const allCategories = useMemo(
    () => Array.from(new Set(products.map((p) => p.category))).sort(),
    [products]
  );

  const allProductTags = useMemo(
    () =>
      Array.from(
        new Set(
          products
            .map((p) => String(p.tag ?? '').trim().toUpperCase())
            .filter(Boolean)
        )
      ).sort(),
    [products]
  );

  const pbOtomatisTokoTags = useMemo(
    () => getPbOtomatisTagCodes(tagRules, 'Toko'),
    [tagRules]
  );
  const pbOtomatisDcTags = useMemo(
    () => getPbOtomatisTagCodes(tagRules, 'Warehouse'),
    [tagRules]
  );

  // 1. Overview Stock Table Data (with Tag Product PB-Otomatis awareness)
  const inventoryRows = useMemo(() => {
    const q = filters.searchQuery.trim().toLowerCase();

    return products
      .map((prod) => {
        const stockTotal = activeBranches.reduce(
          (sum, b) => sum + (prod.stockByBranch[b.id] ?? 0),
          0
        );
        const minTotal =
          Math.max(prod.minStock, settings.lowStockThreshold) * activeBranches.length;

        const isActive = isProductActiveStatus(prod.status);
        const tagCode = String(prod.tag ?? '').trim().toUpperCase();
        const isPbEligible = activeBranches.some((b) =>
          isEligibleForOosByTag({
            status: prod.status,
            tag: prod.tag,
            branchCategory: b.category,
            rules: tagRules,
          })
        );

        let status: 'aman' | 'menipis' | 'habis' = 'aman';
        const hasZeroBranch = activeBranches.some((b) => (prod.stockByBranch[b.id] ?? 0) === 0);
        const hasZeroPbBranch = activeBranches.some(
          (b) =>
            (prod.stockByBranch[b.id] ?? 0) === 0 &&
            isEligibleForOosByTag({
              status: prod.status,
              tag: prod.tag,
              branchCategory: b.category,
              rules: tagRules,
            })
        );
        const hasLowBranch = activeBranches.some(
          (b) =>
            (prod.stockByBranch[b.id] ?? 0) > 0 &&
            (prod.stockByBranch[b.id] ?? 0) <= Math.max(prod.minStock, settings.lowStockThreshold)
        );

        if (isPbEligible && (stockTotal === 0 || (activeBranches.length === 1 && hasZeroPbBranch))) {
          status = 'habis';
        } else if (hasZeroBranch || hasLowBranch || stockTotal <= minTotal) {
          status = 'menipis';
        }

        return {
          product: prod,
          skuDisplay: prod.sku || prod.itemCode,
          tagCode,
          isActive,
          isPbEligible,
          stockTotal,
          minTotal,
          status,
          inventoryValue: stockTotal * prod.costPrice,
        };
      })
      .filter((row) => {
        if (categoryFilter !== 'all' && row.product.category !== categoryFilter) return false;
        if (tagFilter === 'pb-only' && !row.isPbEligible) return false;
        if (tagFilter === 'non-pb' && row.isPbEligible) return false;
        if (tagFilter !== 'all' && tagFilter !== 'pb-only' && tagFilter !== 'non-pb') {
          if (row.tagCode !== tagFilter) return false;
        }
        if (statusFilter !== 'all' && row.status !== statusFilter) return false;
        if (q) {
          const matchName = row.product.name.toLowerCase().includes(q);
          const matchCode =
            row.skuDisplay.toLowerCase().includes(q) ||
            row.product.itemCode.toLowerCase().includes(q);
          if (!matchName && !matchCode) return false;
        }
        return true;
      });
  }, [
    products,
    activeBranches,
    settings.lowStockThreshold,
    categoryFilter,
    tagFilter,
    statusFilter,
    filters.searchQuery,
    tagRules,
  ]);

  const summary = useMemo(() => {
    let totalActiveSku = 0;
    let totalUnits = 0;
    let totalValuation = 0;
    let lowCount = 0;
    let outCount = 0;
    const branchCount = activeBranches.length;

    for (let i = 0; i < products.length; i++) {
      const prod = products[i];
      const isActive = isProductActiveStatus(prod.status);
      if (isActive) totalActiveSku += 1;

      let stockTotal = 0;
      let hasZero = false;
      let hasZeroPbEligible = false;
      let hasLow = false;
      const threshold = Math.max(prod.minStock, settings.lowStockThreshold);

      for (let b = 0; b < branchCount; b++) {
        const br = activeBranches[b];
        const qty = prod.stockByBranch[br.id] ?? 0;
        stockTotal += qty;
        if (qty === 0) {
          hasZero = true;
          if (
            isEligibleForOosByTag({
              status: prod.status,
              tag: prod.tag,
              branchCategory: br.category,
              rules: tagRules,
            })
          ) {
            hasZeroPbEligible = true;
          }
        }
        if (qty <= threshold) hasLow = true;
      }

      totalUnits += stockTotal;
      totalValuation += stockTotal * prod.costPrice;

      // Report OOS rule: ONLY Active items whose Tag has P (PB otomatis) checked count as OOS
      const isPbEligibleAny = activeBranches.some((br) =>
        isEligibleForOosByTag({
          status: prod.status,
          tag: prod.tag,
          branchCategory: br.category,
          rules: tagRules,
        })
      );
      const isOutOos = isPbEligibleAny && ((stockTotal === 0 && hasZeroPbEligible) || (branchCount === 1 && hasZeroPbEligible));
      if (isOutOos) outCount += 1;
      else if (isActive && (hasZero || hasLow)) lowCount += 1;
    }

    return {
      totalSku: products.length,
      totalActiveSku,
      totalUnits,
      totalValuation,
      lowCount,
      outCount,
    };
  }, [products, activeBranches, settings.lowStockThreshold, tagRules]);

  // Master Tag Product item-level lookup (same source as Report GM% for Role of Group)
  const masterTagItemIndex = useMemo(() => buildMasterTagItemIndex(tagRules), [tagRules]);

  const oosAvailableYears = useMemo(() => {
    const yrs = new Set<number>([initialOosDateRef.year, new Date().getFullYear()]);
    for (let i = 0; i < dailyStockSnapshots.length; i++) {
      const y = Number((dailyStockSnapshots[i].dateISO || '').slice(0, 4));
      if (y >= 2000 && y <= 2100) yrs.add(y);
    }
    return Array.from(yrs).sort((a, b) => b - a);
  }, [dailyStockSnapshots, initialOosDateRef.year]);

  const pbOtomatisTagSet = useMemo(() => {
    const s = new Set<string>();
    pbOtomatisTokoTags.forEach((t) => s.add(t.toUpperCase()));
    pbOtomatisDcTags.forEach((t) => s.add(t.toUpperCase()));
    return s;
  }, [pbOtomatisTokoTags, pbOtomatisDcTags]);

  // All Tag Product options for the multi-select searchable dropdown in Report OOS
  const oosTagOptions = useMemo(() => {
    const byCode = new Map<string, { code: string; description: string; isPb: boolean }>();
    tagRules.forEach((r) => {
      const code = r.tag.trim().toUpperCase();
      if (!code) return;
      byCode.set(code, {
        code,
        description: r.description || '',
        isPb: Boolean(r.toko.p || r.dc.p),
      });
    });
    products.forEach((p) => {
      const code = normalizeTagCode(p.tag, tagRules);
      if (code && !byCode.has(code)) {
        byCode.set(code, { code, description: '', isPb: pbOtomatisTagSet.has(code) });
      }
    });
    dailyStockSnapshots.forEach((s) => {
      const code = normalizeTagCode(s.tag, tagRules);
      if (code && !byCode.has(code)) {
        byCode.set(code, {
          code,
          description: s.tagValue || '',
          isPb: pbOtomatisTagSet.has(code),
        });
      }
    });
    return Array.from(byCode.values()).sort((a, b) => a.code.localeCompare(b.code, 'id'));
  }, [tagRules, products, dailyStockSnapshots, pbOtomatisTagSet]);

  const oosTagMetaByCode = useMemo(() => {
    const map = new Map<string, { description: string; isPb: boolean }>();
    oosTagOptions.forEach((opt) => {
      map.set(opt.code, { description: opt.description, isPb: opt.isPb });
    });
    return map;
  }, [oosTagOptions]);

  const filteredOosTagOptions = useMemo(() => {
    const q = oosTagSearch.trim().toLowerCase();
    if (!q) return oosTagOptions;
    return oosTagOptions.filter(
      (opt) =>
        opt.code.toLowerCase().includes(q) || opt.description.toLowerCase().includes(q)
    );
  }, [oosTagOptions, oosTagSearch]);

  const handleToggleOosTagPopover = () => {
    if (oosTagPopoverOpen) {
      setOosTagPopoverOpen(false);
      return;
    }
    const initialSet = new Set<string>(
      oosTagScopeMode === 'all'
        ? oosTagOptions.map((o) => o.code)
        : oosTagScopeMode === 'pb-default'
          ? oosTagOptions.filter((o) => o.isPb).map((o) => o.code)
          : selectedOosTags
    );
    setDraftOosTagValues(initialSet);
    setOosTagSearch('');
    setOosTagPopoverOpen(true);
  };

  const handleCommitOosTagFilter = () => {
    hasUserChangedOosTagFilterRef.current = true;
    const allCodes = oosTagOptions.map((o) => o.code);
    const pbCodes = oosTagOptions.filter((o) => o.isPb).map((o) => o.code);
    const chosen = Array.from(draftOosTagValues);
    if (chosen.length === 0 || (chosen.length === pbCodes.length && pbCodes.every((c) => draftOosTagValues.has(c)))) {
      setOosTagScopeMode('pb-default');
      setSelectedOosTags([]);
    } else if (chosen.length >= allCodes.length && allCodes.length > 0) {
      setOosTagScopeMode('all');
      setSelectedOosTags(allCodes);
    } else {
      setOosTagScopeMode('custom');
      setSelectedOosTags(chosen);
    }
    setOosTagPopoverOpen(false);
  };

  const handleOosFilesSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) return;
    const files = Array.from(fileList);
    e.target.value = '';

    setIsImportingOos(true);
    setOosImportStatusText(`Membaca ${files.length} file OOS...`);
    try {
      const combinedSnaps: DailyStockSnapshot[] = [];
      const failedNames: string[] = [];
      const branchNameLookup = new Map(allBranches.map((b) => [b.id, b.name]));
      const perFileLogs: Array<{
        fileName: string;
        rowCount: number;
        coveredDates: string[];
        branchLabels: string[];
      }> = [];

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setOosImportStatusText(`Memproses file ${i + 1}/${files.length}: ${file.name}`);
        try {
          const parsed = await parseSpreadsheetFileOffThread(
            file,
            {
              task: 'daily-stock',
              branches: allBranches,
              masterProducts: products,
            },
            (stage) => setOosImportStatusText(`[${i + 1}/${files.length}] ${file.name} — ${stage}`)
          );
          if (parsed.snapshots.length === 0) {
            failedNames.push(file.name);
            continue;
          }
          const taggedSnaps = parsed.snapshots.map((s) => ({
            ...s,
            isOosReport: parsed.isOosReport ?? s.qty === 0,
          }));
          for (let j = 0; j < taggedSnaps.length; j++) {
            combinedSnaps.push(taggedSnaps[j]);
          }
          const bLabels = new Set<string>();
          taggedSnaps.forEach((s) => bLabels.add(branchNameLookup.get(s.branchId) ?? s.branchId));
          perFileLogs.push({
            fileName: file.name,
            rowCount: taggedSnaps.length,
            coveredDates: parsed.coveredDates,
            branchLabels: Array.from(bLabels),
          });
        } catch {
          failedNames.push(file.name);
        }
      }

      if (combinedSnaps.length === 0) {
        pushToast(
          'Tidak ada kejadian OOS (YES / stok 0) yang terbaca. Pastikan file memakai format OUT OF STOCK BY ITEM (Tag & OOS: YES/NO) atau Out of Stock Date.',
          'warning'
        );
        return;
      }

      const isAllOosOnly = combinedSnaps.every((s) => Boolean(s.isOosReport));
      importDailyStock(combinedSnaps, 'merge', { isOosReport: isAllOosOnly });

      perFileLogs.forEach((f) => {
        recordUploadLog({
          importKind: 'oos-report',
          fileName: f.fileName,
          importMode: 'merge',
          rowCount: f.rowCount,
          coveredDates: f.coveredDates,
          branchLabels: f.branchLabels,
          summaryText: `Report OOS: ${f.rowCount.toLocaleString('id-ID')} baris (${f.coveredDates.length} tanggal)`,
        });
      });

      // Automatically jump Periode (Tahun, Bulan) to the latest date in the imported OOS files
      let latestDate = '';
      for (let i = 0; i < combinedSnaps.length; i++) {
        if (combinedSnaps[i].dateISO > latestDate) latestDate = combinedSnaps[i].dateISO;
      }
      if (latestDate.length >= 7) {
        setOosYear(Number(latestDate.slice(0, 4)) || oosYear);
        setOosMonth(Math.max(1, Math.min(12, Number(latestDate.slice(5, 7)) || oosMonth)));
        setOosSelectedDateISO('all');
      }

      // If imported OOS contains non-PB tags (like S / 3), switch tag scope to 'all' so user sees imported rows immediately
      const hasNonPbTag = combinedSnaps.some((s) => {
        const t = normalizeTagCode(s.tag, tagRules);
        return Boolean(t) && !pbOtomatisTagSet.has(t);
      });
      if (hasNonPbTag && oosTagScopeMode === 'pb-default') {
        setOosTagScopeMode('all');
      }

      if (failedNames.length > 0) {
        pushToast(
          `${failedNames.length} file dilewati karena format tidak terbaca: ${failedNames.slice(0, 3).join(', ')}`,
          'warning'
        );
      }
    } finally {
      setIsImportingOos(false);
      setOosImportStatusText('');
    }
  };

  // 2. OOS (Out of Stock) per Day & per Store for Selected Month/Year Period
  const oosAnalytics = useMemo(() => {
    const monthPrefix = `${oosYear}-${String(oosMonth).padStart(2, '0')}`;
    const daysInMonth = new Date(oosYear, oosMonth, 0).getDate();
    const allMonthDates: string[] = [];
    for (let d = 1; d <= daysInMonth; d++) {
      allMonthDates.push(`${monthPrefix}-${String(d).padStart(2, '0')}`);
    }

    const branchIdSet = new Set(activeBranches.map((b) => b.id));
    const selectedTagSet = new Set(selectedOosTags.map((t) => t.toUpperCase()));
    const itemSearchQ = [filters.searchQuery, oosItemSearch].filter(Boolean).join(' ').trim().toLowerCase();

    // Helper: check whether a product/snapshot passes the active Tag Product filter
    const matchesTagRule = (
      statusVal: string | undefined,
      tagCode: string,
      branchCategory: 'Toko' | 'Warehouse' | undefined
    ): boolean => {
      if (!isProductActiveStatus(statusVal)) return false;
      if (oosTagScopeMode === 'all') return true;
      if (oosTagScopeMode === 'custom') {
        if (selectedTagSet.size === 0) return true;
        return Boolean(tagCode) && selectedTagSet.has(tagCode);
      }
      // Default 'pb-default': Active items with P (PB Otomatis) checked
      return isEligibleForOosByTag({
        status: statusVal,
        tag: tagCode,
        branchCategory,
        rules: tagRules,
      });
    };

    // Estimate eligible SKU × Store pairs denominator so OOS-only uploads (File 1) compute accurate OOS Rate %
    let eligibleSkuStorePairs = 0;
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (categoryFilter !== 'all' && p.category !== categoryFilter) continue;
      const mt = masterTagItemIndex.lookup(p.itemCode, p.sku, p.name);
      const tCode = normalizeTagCode(p.tag || mt?.tag, tagRules);
      for (let b = 0; b < activeBranches.length; b++) {
        if (matchesTagRule(p.status, tCode, activeBranches[b].category)) {
          eligibleSkuStorePairs += 1;
        }
      }
    }

    const dailyMatrixMap = new Map<
      string,
      {
        dateISO: string;
        hasData: boolean;
        totalOos: number;
        totalChecked: number;
        byBranch: Record<string, number>;
      }
    >();
    allMonthDates.forEach((dateISO) => {
      dailyMatrixMap.set(dateISO, {
        dateISO,
        hasData: false,
        totalOos: 0,
        totalChecked: 0,
        byBranch: {},
      });
    });

    interface OosItemAgg {
      key: string;
      dateISO: string;
      periodDisplay: string;
      sku: string;
      itemCode: string;
      productName: string;
      tagCode: string;
      roleGroup: RoleCategoryGroup | 'LAINNYA';
      category: string;
      byBranch: Record<string, number>;
      totalOos: number;
      productObj: Product | undefined;
    }
    const itemAggMap = new Map<string, OosItemAgg>();
    const activeDataDatesSet = new Set<string>();
    const uniqueOosSkuSet = new Set<string>();
    let excludedNonPbCount = 0;

    for (let i = 0; i < dailyStockSnapshots.length; i++) {
      const snap = dailyStockSnapshots[i];
      if (!branchIdSet.has(snap.branchId)) continue;
      if (!snap.dateISO || !snap.dateISO.startsWith(monthPrefix)) continue;

      const productObj = productByAnyCode.get(snap.itemCode.trim().toLowerCase());
      const branch = branchById.get(snap.branchId);
      const h = resolveItemHierarchy(snap.itemCode, snap.itemName);
      const mt = masterTagItemIndex.lookup(
        productObj?.itemCode ?? snap.itemCode,
        productObj?.sku ?? snap.itemCode,
        productObj?.name ?? snap.itemName ?? h.name
      );

      const resolvedStatus = snap.status || productObj?.status || 'Active';
      const resolvedTag = normalizeTagCode(snap.tag || productObj?.tag || mt?.tag, tagRules);

      if (!matchesTagRule(resolvedStatus, resolvedTag, branch?.category)) {
        excludedNonPbCount += 1;
        continue;
      }

      const resolvedCategory = productObj?.category || h.category;
      if (categoryFilter !== 'all' && resolvedCategory !== categoryFilter) continue;

      const entry = dailyMatrixMap.get(snap.dateISO);
      if (!entry) continue;
      entry.hasData = true;
      entry.totalChecked += 1;
      activeDataDatesSet.add(snap.dateISO);

      if (snap.qty === 0) {
        entry.totalOos += 1;
        entry.byBranch[snap.branchId] = (entry.byBranch[snap.branchId] ?? 0) + 1;

        if (oosSelectedDateISO === 'all' || snap.dateISO === oosSelectedDateISO) {
          const sku = productObj?.sku || snap.itemCode;
          const skuKey = sku.trim().toLowerCase();
          uniqueOosSkuSet.add(skuKey);
          // Group per Tanggal × SKU within the 1-month period
          const rowKey = `${snap.dateISO}::${skuKey}`;
          let agg = itemAggMap.get(rowKey);
          if (!agg) {
            const roleFromRule =
              (mt?.roleGroup || '') ||
              resolveRoleCategoryGroup(productObj?.tag || mt?.tag || snap.tag, tagRules);
            const roleGroup: RoleCategoryGroup | 'LAINNYA' = roleFromRule || 'LAINNYA';
            agg = {
              key: rowKey,
              dateISO: snap.dateISO,
              periodDisplay: formatDateID(snap.dateISO),
              sku,
              itemCode: snap.itemCode,
              productName: productObj?.name || snap.itemName || h.name || snap.itemCode,
              tagCode: resolvedTag,
              roleGroup,
              category: resolvedCategory,
              byBranch: {},
              totalOos: 0,
              productObj,
            };
            itemAggMap.set(rowKey, agg);
          }
          agg.byBranch[snap.branchId] = (agg.byBranch[snap.branchId] ?? 0) + 1;
          agg.totalOos += 1;
        }
      }
    }

    const dailyMatrix = allMonthDates.map((d) => {
      const row = dailyMatrixMap.get(d)!;
      const denom = row.hasData
        ? Math.max(row.totalChecked, eligibleSkuStorePairs)
        : 0;
      const ratePct = denom > 0 ? (row.totalOos / denom) * 100 : 0;
      return {
        ...row,
        denom,
        ratePct,
      };
    });

    const sortedActiveDates = Array.from(activeDataDatesSet).sort();
    const minActiveDate =
      oosSelectedDateISO !== 'all'
        ? oosSelectedDateISO
        : sortedActiveDates[0] ?? '';
    const maxActiveDate =
      oosSelectedDateISO !== 'all'
        ? oosSelectedDateISO
        : sortedActiveDates[sortedActiveDates.length - 1] ?? '';

    const periodLabel = formatCompactOosPeriod(minActiveDate, maxActiveDate, oosYear, oosMonth);
    const branchDenom = Math.max(1, activeBranches.length);

    const oosItems = Array.from(itemAggMap.values())
      .map((agg) => {
        const oosRatePct = (agg.totalOos / branchDenom) * 100;
        const oosRateLabel = `${oosRatePct.toFixed(1)}%`;
        return {
          ...agg,
          oosRatePct,
          oosRateLabel,
        };
      })
      .filter((item) => {
        if (!itemSearchQ) return true;
        return (
          item.periodDisplay.toLowerCase().includes(itemSearchQ) ||
          item.productName.toLowerCase().includes(itemSearchQ) ||
          item.sku.toLowerCase().includes(itemSearchQ) ||
          item.tagCode.toLowerCase().includes(itemSearchQ) ||
          item.roleGroup.toLowerCase().includes(itemSearchQ)
        );
      })
      .sort((a, b) => {
        const dCmp = a.dateISO.localeCompare(b.dateISO);
        if (dCmp !== 0) return dCmp;
        if (b.totalOos !== a.totalOos) return b.totalOos - a.totalOos;
        return a.productName.localeCompare(b.productName, 'id');
      });

    let totalDenom = 0;
    let totalOosCount = 0;
    const totalByBranch: Record<string, number> = {};
    for (let i = 0; i < dailyMatrix.length; i++) {
      const r = dailyMatrix[i];
      totalDenom += r.denom;
      totalOosCount += r.totalOos;
      activeBranches.forEach((b) => {
        totalByBranch[b.id] = (totalByBranch[b.id] ?? 0) + (r.byBranch[b.id] ?? 0);
      });
    }
    const oosRatePct = totalDenom > 0 ? (totalOosCount / totalDenom) * 100 : 0;

    return {
      dailyMatrix,
      oosItems,
      uniqueOosSkuCount: uniqueOosSkuSet.size,
      totalOosCount,
      totalByBranch,
      oosRatePct,
      excludedNonPbCount,
      activeDaysWithData: sortedActiveDates.length,
      daysInMonth,
      periodLabel,
    };
  }, [
    dailyStockSnapshots,
    products,
    activeBranches,
    branchById,
    productByAnyCode,
    masterTagItemIndex,
    categoryFilter,
    oosYear,
    oosMonth,
    oosSelectedDateISO,
    oosTagScopeMode,
    selectedOosTags,
    filters.searchQuery,
    oosItemSearch,
    resolveItemHierarchy,
    tagRules,
  ]);

  // 3. DSI (Days Sales Inventory) — 12-Month Matrix per Dept / Subdept / Cat / Subcat / Item
  const dsiFilteredProducts = useMemo(() => {
    return products.filter((p) => {
      if (categoryFilter !== 'all' && p.category !== categoryFilter) return false;
      const tagCode = String(p.tag ?? '').trim().toUpperCase();
      const isPbEligible = activeBranches.some((b) =>
        isEligibleForOosByTag({
          status: p.status,
          tag: p.tag,
          branchCategory: b.category,
          rules: tagRules,
        })
      );
      if (tagFilter === 'pb-only' && !isPbEligible) return false;
      if (tagFilter === 'non-pb' && isPbEligible) return false;
      if (tagFilter !== 'all' && tagFilter !== 'pb-only' && tagFilter !== 'non-pb') {
        if (tagCode !== tagFilter) return false;
      }
      return true;
    });
  }, [products, categoryFilter, tagFilter, activeBranches, tagRules]);

  const dsiMatrix = useMemo(() => {
    const combinedSearch = [filters.searchQuery, dsiSearch].filter(Boolean).join(' ').trim();
    return buildMonthlyDsiMatrix({
      products: dsiFilteredProducts,
      activeBranches,
      transactions,
      dailyStockSnapshots,
      year: dsiYear,
      groupBy: dsiGroupBy,
      targetDsi: dsiTargetDays,
      minSafeDsi: dsiMinSafeDays,
      searchQuery: combinedSearch,
    });
  }, [
    dsiFilteredProducts,
    activeBranches,
    transactions,
    dailyStockSnapshots,
    dsiYear,
    dsiGroupBy,
    dsiTargetDays,
    dsiMinSafeDays,
    filters.searchQuery,
    dsiSearch,
  ]);

  type OosDetailRowItem = (typeof oosAnalytics.oosItems)[number];

  const getOosColValue = (item: OosDetailRowItem, colKey: string): string => {
    if (colKey === 'periode') return item.periodDisplay;
    if (colKey === 'product') return `${item.productName} (${item.sku})`;
    if (colKey === 'tag') return item.tagCode || '-';
    if (colKey === 'roleGroup') return item.roleGroup;
    if (colKey === 'totalOos') return String(item.totalOos);
    if (colKey === 'oosRate') return item.oosRateLabel;
    if (colKey.startsWith('branch:')) {
      const bId = colKey.slice(7);
      return String(item.byBranch[bId] ?? 0);
    }
    return '';
  };

  const activeOosColFilterKeys = useMemo(
    () => Object.keys(oosColFilters).filter((k) => Array.isArray(oosColFilters[k])),
    [oosColFilters]
  );

  const filteredOosItems = useMemo(() => {
    if (activeOosColFilterKeys.length === 0) return oosAnalytics.oosItems;
    const filterSets = activeOosColFilterKeys.map((k) => ({
      colKey: k,
      allowed: new Set(oosColFilters[k]),
    }));
    return oosAnalytics.oosItems.filter((item) => {
      for (let i = 0; i < filterSets.length; i++) {
        const { colKey, allowed } = filterSets[i];
        if (!allowed.has(getOosColValue(item, colKey))) return false;
      }
      return true;
    });
  }, [oosAnalytics.oosItems, oosColFilters, activeOosColFilterKeys]);

  // Distinct options for currently open Excel-style column filter (cross-filtered by other columns)
  const openColFilterOptions = useMemo(() => {
    if (!openOosColFilter) return [] as Array<{ value: string; count: number; sortKey: string | number }>;
    const targetCol = openOosColFilter.colKey;
    const otherFilters = activeOosColFilterKeys
      .filter((k) => k !== targetCol)
      .map((k) => ({ colKey: k, allowed: new Set(oosColFilters[k]) }));

    const counts = new Map<string, { value: string; count: number; sortKey: string | number }>();
    for (let i = 0; i < oosAnalytics.oosItems.length; i++) {
      const item = oosAnalytics.oosItems[i];
      let passesOthers = true;
      for (let j = 0; j < otherFilters.length; j++) {
        if (!otherFilters[j].allowed.has(getOosColValue(item, otherFilters[j].colKey))) {
          passesOthers = false;
          break;
        }
      }
      if (!passesOthers) continue;
      const val = getOosColValue(item, targetCol);
      const existing = counts.get(val);
      if (existing) {
        existing.count += 1;
      } else {
        const sortKey: string | number =
          targetCol === 'periode'
            ? item.dateISO
            : targetCol === 'totalOos'
              ? item.totalOos
              : targetCol === 'oosRate'
                ? item.oosRatePct
                : targetCol.startsWith('branch:')
                  ? Number(val) || 0
                  : val.toLowerCase();
        counts.set(val, { value: val, count: 1, sortKey });
      }
    }

    return Array.from(counts.values()).sort((a, b) => {
      if (typeof a.sortKey === 'number' && typeof b.sortKey === 'number') {
        return a.sortKey - b.sortKey;
      }
      return String(a.sortKey).localeCompare(String(b.sortKey), 'id');
    });
  }, [openOosColFilter, oosAnalytics.oosItems, oosColFilters, activeOosColFilterKeys]);

  const visibleColFilterOptions = useMemo(() => {
    const q = draftOosColSearch.trim().toLowerCase();
    if (!q) return openColFilterOptions;
    const isTagCol = openOosColFilter?.colKey === 'tag';
    return openColFilterOptions.filter((opt) => {
      if (opt.value.toLowerCase().includes(q)) return true;
      if (isTagCol) {
        const desc = oosTagMetaByCode.get(opt.value)?.description ?? '';
        if (desc.toLowerCase().includes(q)) return true;
      }
      return false;
    });
  }, [openColFilterOptions, draftOosColSearch, openOosColFilter?.colKey, oosTagMetaByCode]);

  const handleOpenOosColFilter = (
    colKey: string,
    title: string,
    e: React.MouseEvent<HTMLButtonElement>
  ) => {
    e.stopPropagation();
    if (openOosColFilter?.colKey === colKey) {
      setOpenOosColFilter(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const popoverW = colKey === 'tag' ? 320 : 288;
    const popoverH = 360;
    const left = Math.max(12, Math.min(rect.left - 180, window.innerWidth - popoverW - 12));
    const top =
      rect.bottom + 6 + popoverH > window.innerHeight
        ? Math.max(12, rect.top - popoverH - 6)
        : rect.bottom + 6;

    // Pre-populate draft checkboxes from existing filter or all distinct values
    const existing = oosColFilters[colKey];
    if (Array.isArray(existing)) {
      setDraftOosColValues(new Set(existing));
    } else {
      const otherFilters = activeOosColFilterKeys
        .filter((k) => k !== colKey)
        .map((k) => ({ colKey: k, allowed: new Set(oosColFilters[k]) }));
      const allVals = new Set<string>();
      for (let i = 0; i < oosAnalytics.oosItems.length; i++) {
        const item = oosAnalytics.oosItems[i];
        let ok = true;
        for (let j = 0; j < otherFilters.length; j++) {
          if (!otherFilters[j].allowed.has(getOosColValue(item, otherFilters[j].colKey))) {
            ok = false;
            break;
          }
        }
        if (ok) allVals.add(getOosColValue(item, colKey));
      }
      setDraftOosColValues(allVals);
    }
    setDraftOosColSearch('');
    setOpenOosColFilter({ colKey, title, top, left });
  };

  const handleCommitOosColFilter = () => {
    if (!openOosColFilter) return;
    const colKey = openOosColFilter.colKey;
    const allDistinctCount = openColFilterOptions.length;
    setOosColFilters((prev) => {
      const next = { ...prev };
      if (draftOosColValues.size >= allDistinctCount && allDistinctCount > 0) {
        delete next[colKey];
      } else {
        next[colKey] = Array.from(draftOosColValues);
      }
      return next;
    });
    setOpenOosColFilter(null);
  };

  const paginatedOverviewRows = useMemo(() => {
    const start = (overviewPage - 1) * STOCK_PAGE_SIZE;
    return inventoryRows.slice(start, start + STOCK_PAGE_SIZE);
  }, [inventoryRows, overviewPage]);

  const paginatedOosItems = useMemo(() => {
    const start = (oosItemsPage - 1) * STOCK_PAGE_SIZE;
    return filteredOosItems.slice(start, start + STOCK_PAGE_SIZE);
  }, [filteredOosItems, oosItemsPage]);

  const paginatedDsiRows = useMemo(() => {
    const start = (dsiPage - 1) * STOCK_PAGE_SIZE;
    return dsiMatrix.rows.slice(start, start + STOCK_PAGE_SIZE);
  }, [dsiMatrix.rows, dsiPage]);

  React.useEffect(() => {
    setOverviewPage(1);
    setOosItemsPage(1);
    setDsiPage(1);
  }, [
    tab,
    categoryFilter,
    tagFilter,
    statusFilter,
    localBranchFilter,
    filters.selectedBranchId,
    filters.searchQuery,
    oosYear,
    oosMonth,
    oosSelectedDateISO,
    oosTagScopeMode,
    selectedOosTags,
    oosItemSearch,
    oosColFilters,
    dsiGroupBy,
    dsiYear,
    dsiSearch,
  ]);

  const handleUpdateDsiTarget = (val: number) => {
    const clamped = Math.max(1, Math.min(365, Math.round(val || 30)));
    setDsiTargetDays(clamped);
    writeDsiTargetDays(clamped);
  };

  const handleUpdateDsiMinSafe = (val: number) => {
    const clamped = Math.max(0, Math.min(180, Math.round(val || 0)));
    setDsiMinSafeDays(clamped);
    writeDsiMinSafeDays(clamped);
  };

  const handleExportActiveTab = () => {
    if (tab === 'overview') {
      const headers = [
        'SKU',
        'Nama Produk',
        'Tag',
        'PB Otomatis (P)',
        'Status Produk',
        'Dept',
        'Category',
        ...activeBranches.map((b) => `Stok ${b.name}`),
        'Total Stok',
        'Nilai Persediaan (HPP)',
        'Status Stok',
      ];
      const rows = inventoryRows.map((r) => [
        r.skuDisplay,
        r.product.name,
        r.tagCode || '-',
        r.isPbEligible ? 'YA' : 'TIDAK',
        r.isActive ? 'Active' : 'Inactive',
        r.product.dept,
        r.product.category,
        ...activeBranches.map((b) => r.product.stockByBranch[b.id] ?? 0),
        r.stockTotal,
        r.inventoryValue,
        r.status.toUpperCase(),
      ]);
      exportToCSV('report-stok-ringkasan.csv', headers, rows);
    } else if (tab === 'oos') {
      const headers = [
        'Periode',
        'SKU',
        'Nama Produk',
        'Tag',
        'Role of Group',
        ...activeBranches.map((b) => b.name.replace(/^Outlet\s+/i, '').toUpperCase()),
        'Total OOS',
        'OOS Rate (%)',
      ];
      const rows = filteredOosItems.map((o) => [
        o.periodDisplay,
        o.sku,
        o.productName,
        o.tagCode || '-',
        o.roleGroup,
        ...activeBranches.map((b) => o.byBranch[b.id] ?? 0),
        o.totalOos,
        Number(o.oosRatePct.toFixed(1)),
      ]);
      exportToCSV(`report-oos-${oosYear}-${String(oosMonth).padStart(2, '0')}.csv`, headers, rows);
    } else {
      const levelHeader = DSI_GROUP_BY_LABELS[dsiGroupBy];
      const headers: string[] = [levelHeader, 'Jumlah SKU'];
      for (let m = 0; m < 12; m++) {
        const mLabel = `${DSI_MONTH_NAMES_ID[m]} ${dsiMatrix.year}`;
        headers.push(
          `${mLabel} Stock QTY`,
          `${mLabel} Stock Rp`,
          `${mLabel} Avg Sales/Day`,
          `${mLabel} DSI`,
          `${mLabel} Target DSI`,
          `${mLabel} Keterangan`
        );
      }

      const allExportRows = [...dsiMatrix.rows, dsiMatrix.grandTotal];
      const rows = allExportRows.map((row) => {
        const line: Array<string | number> = [
          row.subLabel ? `${row.label} (${row.subLabel})` : row.label,
          row.skuCount,
        ];
        for (let m = 0; m < 12; m++) {
          const cell = row.months[m];
          line.push(
            cell.hasStockData ? Math.round(cell.stockQty) : '-',
            cell.hasStockData ? Math.round(cell.stockRp) : '-',
            cell.hasSalesData ? Number(cell.avgSalesPerDay.toFixed(2)) : 0,
            cell.dsiDays === null
              ? '-'
              : cell.dsiDays === Infinity
                ? '>999'
                : Number(cell.dsiDays.toFixed(1)),
            cell.targetDsi,
            cell.keterangan
          );
        }
        return line;
      });
      exportToCSV(`report-dsi-${dsiGroupBy}-${dsiMatrix.year}.csv`, headers, rows);
    }
    pushToast('Report Stok berhasil diekspor ke CSV');
  };

  const handleSubmitRestock = (e: React.FormEvent) => {
    e.preventDefault();
    if (!restockTarget || restockTarget.qtyToAdd <= 0) return;
    adjustStock(
      restockTarget.product.id,
      restockTarget.branchId,
      restockTarget.qtyToAdd,
      'add'
    );
    setRestockTarget(null);
  };

  const overviewKpiSection = (
    <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5">
        <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
          <span>Total SKU &amp; Unit</span>
          <Boxes className="w-4 h-4 text-[#F9A602]" />
        </div>
        <div className="text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
          {summary.totalUnits.toLocaleString('id-ID')}{' '}
          <span className="text-sm font-normal text-slate-400">unit</span>
        </div>
        <div className="text-xs text-slate-400 mt-1">
          {summary.totalActiveSku.toLocaleString('id-ID')} SKU aktif / {summary.totalSku.toLocaleString('id-ID')} total
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5">
        <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
          <span>Nilai Persediaan (HPP)</span>
          <CheckCircle2 className="w-4 h-4 text-emerald-500" />
        </div>
        <div className="text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
          {formatIDR(summary.totalValuation)}
        </div>
        <div className="text-xs text-slate-400 mt-1">
          Mencakup {activeBranches.length} outlet
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5">
        <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
          <span>Stok Menipis</span>
          <AlertTriangle className="w-4 h-4 text-amber-500" />
        </div>
        <div className="text-2xl font-bold text-amber-600 dark:text-amber-400 font-mono-num">
          {summary.lowCount} <span className="text-sm font-normal text-slate-400">SKU</span>
        </div>
        <div className="text-xs text-slate-400 mt-1">
          Batas min. {settings.lowStockThreshold} unit
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5">
        <div className="flex items-center justify-between text-xs font-medium text-slate-500 dark:text-slate-400 mb-2">
          <span>Stok Kosong (OOS · PB Otomatis)</span>
          <XCircle className="w-4 h-4 text-rose-500" />
        </div>
        <div className="text-2xl font-bold text-rose-600 dark:text-rose-400 font-mono-num">
          {summary.outCount} <span className="text-sm font-normal text-slate-400">SKU</span>
        </div>
        <div className="text-xs text-slate-400 mt-1">
          Hanya item Aktif dengan Tag centang P (PB otomatis)
        </div>
        {oosDatasetSummary.hasUploadedOosReport && (
          <button
            type="button"
            onClick={() =>
              lockedTab ? selectNavNode('analytic-report', 'ar-inventory-oos') : setTab('oos')
            }
            className="mt-2 inline-flex items-center gap-1 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline"
          >
            <span>
              Data Report OOS terupload ({oosDatasetSummary.oosReportCount.toLocaleString('id-ID')} kejadian) → Buka Report OOS
            </span>
          </button>
        )}
      </div>
    </div>
  );

  const overviewTableSection = (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6">
      <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602] shrink-0">
            <Boxes className="w-4 h-4" />
          </div>
          <h2 className="text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
            Daftar Persediaan SKU
          </h2>
          <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-[11px] font-bold font-mono-num bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
            {inventoryRows.length.toLocaleString('id-ID')} SKU
          </span>
        </div>

        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton size="xs" />
          <div className="flex items-center gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            {(
              [
                { id: 'all', label: 'Semua' },
                { id: 'aman', label: 'Aman' },
                { id: 'menipis', label: 'Menipis' },
                { id: 'habis', label: 'Habis' },
              ] as const
            ).map((st) => (
              <button
                key={st.id}
                type="button"
                onClick={() => setStatusFilter(st.id)}
                className={`px-2.5 py-1 rounded-lg font-medium transition-colors whitespace-nowrap cursor-pointer ${
                  statusFilter === st.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-white shadow-2xs'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                {st.label}
              </button>
            ))}
          </div>
          {canExport && (
            <button
              type="button"
              onClick={handleExportActiveTab}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#C9BE98] text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>CSV SKU</span>
            </button>
          )}
        </div>
      </div>

      {/* Excel-style Filter Bar untuk Daftar Persediaan SKU */}
      <div className="no-print flex flex-wrap items-center gap-1.5 mb-4 pb-3 border-b border-[#E8E2CC]/70 dark:border-slate-800">
        <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-1">
          <Filter className="w-3 h-3 text-[#5E5CE6]" />
          <span>Filter:</span>
        </span>
        <ExcelColumnFilter
          variant="pill"
          label="Toko"
          shortLabel="Toko"
          options={branches.map((b) => ({ value: b.id, label: b.name }))}
          selectedValues={localBranchFilter === 'all' ? [] : [localBranchFilter]}
          onApply={(vals, isAll) => {
            setLocalBranchFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
          }}
        />
        <ExcelColumnFilter
          variant="pill"
          label="Category"
          shortLabel="Cat"
          options={allCategories.map((c) => ({ value: c, label: c }))}
          selectedValues={categoryFilter === 'all' ? [] : [categoryFilter]}
          onApply={(vals, isAll) => {
            setCategoryFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
          }}
        />
        <ExcelColumnFilter
          variant="pill"
          label="Tag Produk"
          shortLabel="Tag"
          options={[
            { value: 'pb-only', label: 'PB Otomatis (Centang P · Aktif)' },
            { value: 'non-pb', label: 'Non-PB Otomatis / Inactive' },
            ...allProductTags.map((tg) => ({ value: tg, label: `Tag ${tg}` })),
          ]}
          selectedValues={tagFilter === 'all' ? [] : [tagFilter]}
          onApply={(vals, isAll) => {
            setTagFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
          }}
        />
        {(localBranchFilter !== 'all' ||
          categoryFilter !== 'all' ||
          tagFilter !== 'all') && (
          <button
            type="button"
            onClick={() => {
              setLocalBranchFilter('all');
              setCategoryFilter('all');
              setTagFilter('all');
            }}
            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline cursor-pointer"
          >
            Reset Filter
          </button>
        )}
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="border-b border-slate-100 dark:border-slate-800 text-xs font-medium text-slate-400 dark:text-slate-500">
              <th className="py-2.5 pr-3">Produk &amp; SKU</th>
              <th className="py-2.5 px-3">Tag</th>
              <th className="py-2.5 px-3">Dept / Category</th>
              {activeBranches.map((b) => (
                <th key={b.id} className="py-2.5 px-3 text-right whitespace-nowrap">
                  {b.name.replace('Outlet ', '')}
                </th>
              ))}
              <th className="py-2.5 px-3 text-right">Total</th>
              <th className="py-2.5 px-3">Status</th>
              {canEditMaster && (
                <th className="no-print py-2.5 pl-3 text-right">Aksi</th>
              )}
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80 text-sm">
            {paginatedOverviewRows.map(({ product, skuDisplay, tagCode, isActive, isPbEligible, stockTotal, status }) => (
              <tr
                key={product.id}
                className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40 transition-colors"
              >
                <td className="py-3 pr-3">
                  <div className="min-w-[200px]">
                    <div className="font-semibold text-slate-800 dark:text-slate-100 truncate max-w-[260px]">
                      {product.name}
                    </div>
                    <div className="text-xs text-slate-400 font-mono-num">
                      SKU: {skuDisplay} · Jual {formatIDR(product.sellPrice)}
                    </div>
                  </div>
                </td>
                <td className="py-3 px-3 whitespace-nowrap">
                  <div className="flex items-center gap-1.5">
                    <span
                      className={`inline-flex items-center justify-center min-w-[22px] px-1.5 py-0.5 rounded text-[11px] font-bold font-mono-num ${
                        isPbEligible
                          ? 'bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800'
                          : 'bg-slate-100 text-slate-500 border border-slate-200 dark:bg-slate-800 dark:text-slate-400 dark:border-slate-700'
                      }`}
                    >
                      {tagCode || '-'}
                    </span>
                    <span className="text-[10px] font-medium text-slate-400">
                      {!isActive ? 'Nonaktif' : isPbEligible ? 'PB-P' : 'Non-PB'}
                    </span>
                  </div>
                </td>
                <td className="py-3 px-3 text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">
                  <div>{product.dept}</div>
                  <div className="text-[11px] text-slate-400">{product.category}</div>
                </td>
                {activeBranches.map((b) => {
                  const qty = product.stockByBranch[b.id] ?? 0;
                  const isOut = qty === 0;
                  const isLow = qty > 0 && qty <= product.minStock;
                  return (
                    <td
                      key={b.id}
                      className={`py-3 px-3 text-right font-mono-num text-xs font-semibold ${
                        isOut
                          ? 'text-rose-600 dark:text-rose-400'
                          : isLow
                            ? 'text-amber-600 dark:text-amber-400'
                            : 'text-slate-700 dark:text-slate-200'
                      }`}
                    >
                      {qty}
                    </td>
                  );
                })}
                <td className="py-3 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-white">
                  {stockTotal}
                </td>
                <td className="py-3 px-3 whitespace-nowrap">
                  {status === 'aman' ? (
                    <span className="inline-flex items-center gap-1 text-xs font-medium text-emerald-600 dark:text-emerald-400">
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      Aman
                    </span>
                  ) : status === 'menipis' ? (
                    <span className="inline-flex items-center gap-1 text-xs font-medium text-amber-600 dark:text-amber-400">
                      <AlertTriangle className="w-3.5 h-3.5" />
                      Menipis
                    </span>
                  ) : (
                    <span className="inline-flex items-center gap-1 text-xs font-medium text-rose-600 dark:text-rose-400">
                      <XCircle className="w-3.5 h-3.5" />
                      Habis
                    </span>
                  )}
                </td>
                {canEditMaster && (
                  <td className="no-print py-3 pl-3 text-right whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() =>
                        setRestockTarget({
                          product,
                          branchId: activeBranches[0]?.id ?? 'br-ngl',
                          qtyToAdd: 25,
                        })
                      }
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 hover:bg-indigo-100 text-xs font-semibold transition-colors"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Restok</span>
                    </button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <TablePagination
        currentPage={overviewPage}
        totalItems={inventoryRows.length}
        pageSize={STOCK_PAGE_SIZE}
        onPageChange={setOverviewPage}
        unitLabel="SKU"
      />
    </div>
  );

  const oosTagButtonLabel = useMemo(() => {
    if (oosTagScopeMode === 'all') return 'Tag Product: Semua Tag';
    if (oosTagScopeMode === 'pb-default') return 'Tag Product: PB Otomatis (P)';
    if (selectedOosTags.length === 0) return 'Tag Product: PB Otomatis (P)';
    if (selectedOosTags.length <= 3) return `Tag: ${selectedOosTags.join(', ')}`;
    return `Tag Product (${selectedOosTags.length} dipilih)`;
  }, [oosTagScopeMode, selectedOosTags]);

  const allVisibleOosTagDraftChecked =
    filteredOosTagOptions.length > 0 &&
    filteredOosTagOptions.every((opt) => draftOosTagValues.has(opt.code));

  const oosMatrixSection = (
    <div className="space-y-5">
      {/* Hidden multi-file input for internal OOS report format (File 1) */}
      <input
        ref={oosFileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        multiple
        onChange={handleOosFilesSelected}
        className="hidden"
      />

      {/* Slim OOS Tag Product Filter Toolbar */}
      <div className="no-print flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          {/* Multi-Select Filter Tag Product (Model Excel sama seperti Filter Kolom, dengan keterangan tag + OK/Batal) */}
          <div className="relative" ref={oosTagPopoverRef}>
            <button
              type="button"
              onClick={handleToggleOosTagPopover}
              className={`inline-flex items-center gap-2 px-3 py-2 text-xs font-semibold rounded-xl border transition-colors whitespace-nowrap ${
                oosTagScopeMode === 'custom' || oosTagPopoverOpen
                  ? 'border-[#F9A602] bg-indigo-50/70 dark:bg-indigo-950/50 text-[#F9A602] dark:text-indigo-300'
                  : 'border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:border-[#F9A602]/60'
              }`}
            >
              <Tag className="w-3.5 h-3.5 shrink-0" />
              <span>{oosTagButtonLabel}</span>
              <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
            </button>

            {oosTagPopoverOpen && (
              <ExcelFilterPopover
                className="absolute left-0 top-full mt-1.5 z-50"
                widthClass="w-80"
                options={oosTagOptions.map((opt) => ({
                  value: opt.code,
                  label: opt.code,
                  subLabel: opt.description ? `— ${opt.description}` : undefined,
                  searchText: `${opt.code} ${opt.description}`,
                  badge: opt.isPb ? (
                    <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                      PB-P
                    </span>
                  ) : undefined,
                }))}
                selectedValues={
                  oosTagScopeMode === 'all'
                    ? oosTagOptions.map((o) => o.code)
                    : oosTagScopeMode === 'pb-default'
                      ? oosTagOptions.filter((o) => o.isPb).map((o) => o.code)
                      : selectedOosTags
                }
                headerSlot={({ setDraftSet }) => (
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-bold text-slate-700 dark:text-slate-200">
                      Filter: Tag Product
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setDraftSet(
                          new Set(oosTagOptions.filter((o) => o.isPb).map((o) => o.code))
                        )
                      }
                      className="px-2 py-0.5 rounded text-[10px] font-semibold border border-emerald-200 dark:border-emerald-800 bg-emerald-50/80 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 hover:bg-emerald-100 dark:hover:bg-emerald-900/60 transition-colors"
                    >
                      PB Otomatis (P)
                    </button>
                  </div>
                )}
                onApply={(chosen, isAll) => {
                  hasUserChangedOosTagFilterRef.current = true;
                  const pbCodes = oosTagOptions.filter((o) => o.isPb).map((o) => o.code);
                  const chosenSet = new Set(chosen);
                  if (
                    chosen.length === 0 ||
                    (chosen.length === pbCodes.length && pbCodes.every((c) => chosenSet.has(c)))
                  ) {
                    setOosTagScopeMode('pb-default');
                    setSelectedOosTags([]);
                  } else if (isAll) {
                    setOosTagScopeMode('all');
                    setSelectedOosTags(chosen);
                  } else {
                    setOosTagScopeMode('custom');
                    setSelectedOosTags(chosen);
                  }
                  setOosTagPopoverOpen(false);
                }}
                onCancel={() => setOosTagPopoverOpen(false)}
              />
            )}
          </div>

          {oosSelectedDateISO !== 'all' && (
            <button
              type="button"
              onClick={() => setOosSelectedDateISO('all')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 border border-indigo-200 dark:border-indigo-800 text-xs font-semibold text-[#F9A602] dark:text-indigo-300"
            >
              <span>Filter 1 Hari: {formatDateID(oosSelectedDateISO)}</span>
              <X className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>

      {/* Laporan Perkembangan Persediaan Harian Toko (menggantikan ringkasan atas OOS) */}
      <DailyInventoryProgressCard
        year={oosYear}
        month={oosMonth}
        accessibleBranches={branches}
        globalSelectedBranchId={effectiveBranchId}
        products={products}
        dailyStockSnapshots={dailyStockSnapshots}
        transactions={transactions}
        tagRules={tagRules}
        masterTagItemIndex={masterTagItemIndex}
        categoryFilter={categoryFilter}
        oosTagScopeMode={oosTagScopeMode}
        selectedOosTags={selectedOosTags}
        dsiMinSafeDays={dsiMinSafeDays}
        dsiTargetDays={dsiTargetDays}
        selectedDateISO={oosSelectedDateISO}
        onSelectDateISO={setOosSelectedDateISO}
        canExport={canExport}
        onNotify={(title, type) => pushToast(title, type)}
      />

      {/* Matrix OOS per Tanggal & Toko — 1 Bulan Penuh dengan Freeze Panes (Header & Kolom Tanggal) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Matriks Jumlah SKU Out of Stock (OOS) — {DSI_MONTH_NAMES_ID[oosMonth - 1]} {oosYear}
          </h2>
          <div className="flex items-center gap-2">
            <TableRefreshButton size="xs" />
          </div>
        </div>

        <div className="overflow-auto max-h-[440px] rounded-xl border border-slate-200/80 dark:border-slate-800">
          <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
            <thead>
              <tr className="text-slate-500 dark:text-slate-300 font-semibold">
                <th className="sticky top-0 left-0 z-30 min-w-[140px] bg-slate-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                  Tanggal
                </th>
                {activeBranches.map((b) => (
                  <th
                    key={b.id}
                    className="sticky top-0 z-20 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right whitespace-nowrap min-w-[115px] uppercase"
                  >
                    {b.name.replace(/^Outlet\s+/i, '')}
                  </th>
                ))}
                <th className="sticky top-0 z-20 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right whitespace-nowrap min-w-[95px]">
                  Total OOS
                </th>
                <th className="sticky top-0 z-20 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right whitespace-nowrap min-w-[90px]">
                  OOS Rate
                </th>
              </tr>
            </thead>
            <tbody>
              {oosAnalytics.dailyMatrix.map((row) => {
                const isSelectedDay = oosSelectedDateISO === row.dateISO;
                const rowBg = isSelectedDay
                  ? 'bg-indigo-50 dark:bg-indigo-950/60'
                  : 'bg-white dark:bg-slate-900 hover:bg-slate-50 dark:hover:bg-slate-800/60';
                const stickyCellBg = isSelectedDay
                  ? 'bg-indigo-50 dark:bg-indigo-950'
                  : 'bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800';
                return (
                  <tr
                    key={row.dateISO}
                    onClick={() =>
                      setOosSelectedDateISO((prev) => (prev === row.dateISO ? 'all' : row.dateISO))
                    }
                    className={`group cursor-pointer transition-colors ${rowBg}`}
                  >
                    <td
                      className={`sticky left-0 z-10 min-w-[140px] py-2.5 px-3 font-medium whitespace-nowrap border-b border-r border-slate-100 dark:border-slate-800 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.06)] ${stickyCellBg} ${
                        row.hasData
                          ? 'text-slate-800 dark:text-slate-100'
                          : 'text-slate-400 dark:text-slate-500'
                      }`}
                    >
                      {formatDateID(row.dateISO)}
                    </td>
                    {activeBranches.map((b) => {
                      const cnt = row.byBranch[b.id] ?? 0;
                      return (
                        <td
                          key={b.id}
                          className={`py-2.5 px-3 text-right font-mono-num font-semibold whitespace-nowrap border-b border-slate-100 dark:border-slate-800 ${
                            cnt > 0
                              ? 'text-rose-600 dark:text-rose-400'
                              : 'text-slate-400 dark:text-slate-500'
                          }`}
                        >
                          {cnt} SKU
                        </td>
                      );
                    })}
                    <td className="py-2.5 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap border-b border-slate-100 dark:border-slate-800">
                      {row.totalOos}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-rose-600 dark:text-rose-400 whitespace-nowrap border-b border-slate-100 dark:border-slate-800">
                      {row.ratePct.toFixed(1)}%
                    </td>
                  </tr>
                );
              })}
            </tbody>
            <tfoot>
              <tr className="font-bold text-slate-900 dark:text-white">
                <td className="sticky bottom-0 left-0 z-30 min-w-[140px] bg-slate-100 dark:bg-slate-800 border-t-2 border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                  Total ({DSI_MONTH_NAMES_ID[oosMonth - 1]})
                </td>
                {activeBranches.map((b) => {
                  const tot = oosAnalytics.totalByBranch[b.id] ?? 0;
                  return (
                    <td
                      key={`tot-${b.id}`}
                      className={`sticky bottom-0 z-20 bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right font-mono-num whitespace-nowrap ${
                        tot > 0 ? 'text-rose-600 dark:text-rose-400' : 'text-slate-400'
                      }`}
                    >
                      {tot} SKU
                    </td>
                  );
                })}
                <td className="sticky bottom-0 z-20 bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right font-mono-num whitespace-nowrap">
                  {oosAnalytics.totalOosCount}
                </td>
                <td className="sticky bottom-0 z-20 bg-slate-100 dark:bg-slate-800 border-t-2 border-slate-200 dark:border-slate-700 py-2.5 px-3 text-right font-mono-num text-rose-600 dark:text-rose-400 whitespace-nowrap">
                  {oosAnalytics.oosRatePct.toFixed(1)}%
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );

  const renderOosHeaderFilterBtn = (colKey: string, title: string) => {
    const isActive = Array.isArray(oosColFilters[colKey]);
    const isOpen = openOosColFilter?.colKey === colKey;
    return (
      <button
        type="button"
        onClick={(e) => handleOpenOosColFilter(colKey, title, e)}
        title={`Filter ${title}`}
        aria-label={`Filter ${title}`}
        className={`no-print inline-flex items-center justify-center w-5 h-5 rounded transition-colors shrink-0 ${
          isActive || isOpen
            ? 'bg-[#F9A602] text-white'
            : 'text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-200/70 dark:hover:bg-slate-700'
        }`}
      >
        <Filter className="w-3 h-3" />
      </button>
    );
  };

  const allVisibleDraftChecked =
    visibleColFilterOptions.length > 0 &&
    visibleColFilterOptions.every((opt) => draftOosColValues.has(opt.value));

  const oosDetailSection = (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 sm:p-6">
      <div className="flex flex-wrap items-center justify-between gap-3 mb-3">
        <div>
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            Rincian Item OOS ({filteredOosItems.length.toLocaleString('id-ID')} baris)
          </h2>
        </div>
        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton size="xs" />
          {activeOosColFilterKeys.length > 0 && (
            <button
              type="button"
              onClick={() => {
                setOosColFilters({});
                setOpenOosColFilter(null);
              }}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 border border-indigo-200 dark:border-indigo-800 text-xs font-semibold text-[#F9A602] dark:text-indigo-300 hover:bg-indigo-100"
            >
              <X className="w-3.5 h-3.5" />
              <span>Reset Filter Kolom ({activeOosColFilterKeys.length})</span>
            </button>
          )}
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={oosItemSearch}
              onChange={(e) => setOosItemSearch(e.target.value)}
              placeholder="Cari Tanggal, SKU, Produk, Tag..."
              className="pl-8 pr-7 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs text-slate-800 dark:text-slate-100 w-56"
            />
            {oosItemSearch && (
              <button
                type="button"
                onClick={() => setOosItemSearch('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X className="w-3 h-3" />
              </button>
            )}
          </div>
        </div>
      </div>

      {oosAnalytics.oosItems.length === 0 ? (
        <p className="text-sm text-slate-500 py-8 text-center">
          Tidak ada kejadian OOS pada periode &amp; filter tag yang dipilih.
        </p>
      ) : (
        <>
          <div className="overflow-auto max-h-[540px] rounded-xl border border-slate-200/80 dark:border-slate-800">
            <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
              <thead>
                <tr className="text-slate-500 dark:text-slate-300 font-semibold">
                  {/* Frozen Column 1: Periode */}
                  <th className="sticky top-0 left-0 z-30 w-[138px] min-w-[138px] max-w-[138px] bg-slate-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap">
                    <div className="flex items-center justify-between gap-1.5">
                      <span>Periode</span>
                      {renderOosHeaderFilterBtn('periode', 'Periode')}
                    </div>
                  </th>
                  {/* Frozen Column 2: SKU & Product */}
                  <th className="sticky top-0 left-[138px] z-30 w-[240px] min-w-[240px] max-w-[240px] bg-slate-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap">
                    <div className="flex items-center justify-between gap-1.5">
                      <span>SKU &amp; Product</span>
                      {renderOosHeaderFilterBtn('product', 'SKU & Product')}
                    </div>
                  </th>
                  {/* Frozen Column 3: Tag (Freeze Panes end here) */}
                  <th className="sticky top-0 left-[378px] z-30 w-[90px] min-w-[90px] max-w-[90px] bg-slate-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.09)]">
                    <div className="flex items-center justify-between gap-1">
                      <span>Tag</span>
                      {renderOosHeaderFilterBtn('tag', 'Tag')}
                    </div>
                  </th>
                  {/* Scrollable Column: Role of Group */}
                  <th className="sticky top-0 z-20 min-w-[148px] bg-slate-50 dark:bg-slate-800 border-b border-r border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap">
                    <div className="flex items-center justify-between gap-1.5">
                      <span>Role of Group</span>
                      {renderOosHeaderFilterBtn('roleGroup', 'Role of Group')}
                    </div>
                  </th>
                  {/* Scrollable Columns: List Toko */}
                  {activeBranches.map((b) => {
                    const shortName = b.name.replace(/^Outlet\s+/i, '').toUpperCase();
                    return (
                      <th
                        key={`det-hdr-${b.id}`}
                        className="sticky top-0 z-20 min-w-[118px] bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap uppercase"
                      >
                        <div className="flex items-center justify-end gap-1.5">
                          <span>{shortName}</span>
                          {renderOosHeaderFilterBtn(`branch:${b.id}`, shortName)}
                        </div>
                      </th>
                    );
                  })}
                  {/* Scrollable Column: Total OOS */}
                  <th className="sticky top-0 z-20 min-w-[104px] bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap">
                    <div className="flex items-center justify-end gap-1.5">
                      <span>Total OOS</span>
                      {renderOosHeaderFilterBtn('totalOos', 'Total OOS')}
                    </div>
                  </th>
                  {/* Scrollable Column: OOS Rate */}
                  <th className="sticky top-0 z-20 min-w-[102px] bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 py-2.5 px-3 whitespace-nowrap">
                    <div className="flex items-center justify-end gap-1.5">
                      <span>OOS Rate</span>
                      {renderOosHeaderFilterBtn('oosRate', 'OOS Rate')}
                    </div>
                  </th>
                </tr>
              </thead>
              <tbody>
                {paginatedOosItems.length === 0 ? (
                  <tr>
                    <td
                      colSpan={6 + activeBranches.length}
                      className="py-8 text-center text-xs text-slate-400"
                    >
                      Tidak ada baris yang cocok dengan filter kolom yang dipilih.
                    </td>
                  </tr>
                ) : (
                  paginatedOosItems.map((item) => (
                    <tr
                      key={item.key}
                      className="group bg-white dark:bg-slate-900 hover:bg-slate-50/90 dark:hover:bg-slate-800/50 transition-colors"
                    >
                      {/* Frozen Cell 1: Periode (per tanggal) */}
                      <td className="sticky left-0 z-10 w-[138px] min-w-[138px] max-w-[138px] bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800 py-2.5 px-3 font-mono-num text-xs font-medium text-slate-700 dark:text-slate-200 whitespace-nowrap border-b border-r border-slate-100 dark:border-slate-800">
                        {item.periodDisplay}
                      </td>
                      {/* Frozen Cell 2: SKU & Product */}
                      <td className="sticky left-[138px] z-10 w-[240px] min-w-[240px] max-w-[240px] bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800 py-2.5 px-3 border-b border-r border-slate-100 dark:border-slate-800">
                        <div
                          className="font-semibold text-slate-900 dark:text-white truncate"
                          title={item.productName}
                        >
                          {item.productName}
                        </div>
                        <div className="text-[11px] text-slate-400 font-mono-num truncate">
                          SKU: {item.sku}
                        </div>
                      </td>
                      {/* Frozen Cell 3: Tag */}
                      <td className="sticky left-[378px] z-10 w-[90px] min-w-[90px] max-w-[90px] bg-white dark:bg-slate-900 group-hover:bg-slate-50 dark:group-hover:bg-slate-800 py-2.5 px-3 text-center whitespace-nowrap border-b border-r border-slate-200 dark:border-slate-700 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.06)]">
                        <span className="inline-flex items-center justify-center min-w-[24px] px-1.5 py-0.5 rounded text-[11px] font-bold font-mono-num bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800">
                          {item.tagCode || '-'}
                        </span>
                      </td>
                      {/* Role of Group */}
                      <td className="py-2.5 px-3 whitespace-nowrap border-b border-r border-slate-100 dark:border-slate-800">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-md text-[10px] font-bold border ${getRoleGroupBadgeClass(
                            item.roleGroup
                          )}`}
                        >
                          {item.roleGroup}
                        </span>
                      </td>
                      {/* List Toko */}
                      {activeBranches.map((b) => {
                        const cnt = item.byBranch[b.id] ?? 0;
                        return (
                          <td
                            key={`${item.key}-${b.id}`}
                            className={`py-2.5 px-3 text-right font-mono-num font-semibold whitespace-nowrap border-b border-slate-100 dark:border-slate-800 ${
                              cnt > 0
                                ? 'text-rose-600 dark:text-rose-400'
                                : 'text-slate-400 dark:text-slate-500'
                            }`}
                          >
                            {cnt}
                          </td>
                        );
                      })}
                      {/* Total OOS */}
                      <td className="py-2.5 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-white whitespace-nowrap border-b border-slate-100 dark:border-slate-800">
                        {item.totalOos}
                      </td>
                      {/* OOS Rate */}
                      <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-rose-600 dark:text-rose-400 whitespace-nowrap border-b border-slate-100 dark:border-slate-800">
                        {item.oosRateLabel}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
          <TablePagination
            currentPage={oosItemsPage}
            totalItems={filteredOosItems.length}
            pageSize={STOCK_PAGE_SIZE}
            onPageChange={setOosItemsPage}
            unitLabel="baris OOS"
          />
        </>
      )}

      {/* Standardized Fixed-Position Excel-Style Multi-Select Column Filter Popover */}
      {openOosColFilter && (
        <ExcelFilterPopover
          key={openOosColFilter.colKey}
          popoverRef={oosColPopoverRef}
          className="fixed z-[80]"
          widthClass={openOosColFilter.colKey === 'tag' ? 'w-80' : 'w-72'}
          style={{ top: openOosColFilter.top, left: openOosColFilter.left }}
          options={openColFilterOptions.map((opt) => {
            const isTagCol = openOosColFilter.colKey === 'tag';
            const tagMeta = isTagCol ? oosTagMetaByCode.get(opt.value) : undefined;
            return {
              value: opt.value,
              label: opt.value,
              subLabel: isTagCol && tagMeta?.description ? `— ${tagMeta.description}` : undefined,
              searchText: isTagCol ? `${opt.value} ${tagMeta?.description ?? ''}` : opt.value,
              rightText: opt.count,
              badge:
                isTagCol && tagMeta?.isPb ? (
                  <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                    PB-P
                  </span>
                ) : undefined,
            };
          })}
          selectedValues={
            Array.isArray(oosColFilters[openOosColFilter.colKey])
              ? oosColFilters[openOosColFilter.colKey]
              : openColFilterOptions.map((o) => o.value)
          }
          onApply={(nextValues, isAll) => {
            const colKey = openOosColFilter.colKey;
            setOosColFilters((prev) => {
              const next = { ...prev };
              if (isAll) {
                delete next[colKey];
              } else {
                next[colKey] = nextValues;
              }
              return next;
            });
            setOpenOosColFilter(null);
          }}
          onCancel={() => setOpenOosColFilter(null)}
        />
      )}
    </div>
  );

  const dsiActiveMonthLabel = `${DSI_MONTH_NAMES_ID[dsiMatrix.latestActiveMonthIndex]} ${dsiMatrix.year}`;
  const dsiActiveGrandCell = dsiMatrix.grandTotal.months[dsiMatrix.latestActiveMonthIndex];
  const dsiLevelLabel = DSI_GROUP_BY_LABELS[dsiGroupBy];

  const renderDsiKeteranganBadge = (ket: string) => {
    if (ket === 'Overstok') {
      return (
        <span className="inline-block px-1.5 py-0.5 rounded text-[10px] font-bold bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 whitespace-nowrap">
          Overstok
        </span>
      );
    }
    if (ket === 'Stok Kurang') {
      return (
        <span className="inline-block px-1.5 py-0.5 rounded text-[10px] font-bold bg-rose-100 text-rose-700 dark:bg-rose-950/60 dark:text-rose-300 whitespace-nowrap">
          Stok Kurang
        </span>
      );
    }
    if (ket === 'Stok Aman') {
      return (
        <span className="inline-block px-1.5 py-0.5 rounded text-[10px] font-bold bg-emerald-100 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300 whitespace-nowrap">
          Stok Aman
        </span>
      );
    }
    return <span className="text-slate-400">-</span>;
  };

  const dsiCategorySection = (
    <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5">
        <div className="text-xs font-medium text-[#7A6A22] dark:text-slate-400 mb-1">
          DSI Keseluruhan ({dsiActiveMonthLabel})
        </div>
        <div className="text-2xl font-bold text-[#5C4E0E] dark:text-white font-mono-num">
          {dsiActiveGrandCell?.dsiDays === null || dsiActiveGrandCell?.dsiDays === undefined
            ? '-'
            : dsiActiveGrandCell.dsiDays === Infinity
              ? '>999 hr'
              : `${dsiActiveGrandCell.dsiDays.toFixed(1)} hr`}
        </div>
        <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
          Target DSI: <strong>{dsiTargetDays} hr</strong> · Min Aman: <strong>{dsiMinSafeDays} hr</strong>
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5">
        <div className="text-xs font-medium text-[#7A6A22] dark:text-slate-400 mb-1">
          Overstok ({dsiLevelLabel} · {dsiActiveMonthLabel})
        </div>
        <div className="text-2xl font-bold text-amber-600 dark:text-amber-400 font-mono-num">
          {dsiMatrix.summaryCounts.overstok.toLocaleString('id-ID')}
        </div>
        <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
          DSI &gt; {dsiTargetDays} hari (perlu kontrol stok)
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5">
        <div className="text-xs font-medium text-[#7A6A22] dark:text-slate-400 mb-1">
          Stok Aman ({dsiLevelLabel} · {dsiActiveMonthLabel})
        </div>
        <div className="text-2xl font-bold text-emerald-600 dark:text-emerald-400 font-mono-num">
          {dsiMatrix.summaryCounts.stokAman.toLocaleString('id-ID')}
        </div>
        <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
          DSI ideal {dsiMinSafeDays}–{dsiTargetDays} hari
        </div>
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5">
        <div className="text-xs font-medium text-[#7A6A22] dark:text-slate-400 mb-1">
          Stok Kurang ({dsiLevelLabel} · {dsiActiveMonthLabel})
        </div>
        <div className="text-2xl font-bold text-rose-600 dark:text-rose-400 font-mono-num">
          {dsiMatrix.summaryCounts.stokKurang.toLocaleString('id-ID')}
        </div>
        <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
          DSI &lt; {dsiMinSafeDays} hari (prioritas restok)
        </div>
      </div>
    </div>
  );

  const dsiTableSection = (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-4">
      {/* Toolbar Pilihan Level, Tahun, Target DSI & Search */}
      <div className="no-print flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-200 mr-1">
            Tampilkan Baris:
          </span>
          <div className="inline-flex flex-wrap items-center gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
            {(
              [
                { id: 'dept', label: 'Dept' },
                { id: 'subdept', label: 'Subdept' },
                { id: 'category', label: 'Category' },
                { id: 'subcategory', label: 'Subcategory' },
                { id: 'item', label: 'Item' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setDsiGroupBy(opt.id)}
                className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors whitespace-nowrap ${
                  dsiGroupBy === opt.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-2xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1.5 text-xs">
            <span className="font-semibold text-[#7A6A22] dark:text-slate-400">
              Periode:
            </span>
            {(() => {
              const { startDate, endDate } = yearToRangeISO(dsiYear);
              return (
                <SingleCalendarRangePicker
                  startDate={startDate}
                  endDate={endDate}
                  displayLabel={`${dsiYear} (Jan–Des)`}
                  onChangeRange={(_, endISO) => {
                    const { year } = extractYearMonthFromISO(endISO);
                    setDsiYear(year);
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 font-mono-num transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}
          </div>

          <div className="flex items-center gap-1.5 text-xs">
            <label
              htmlFor="dsi-target-input"
              className="font-semibold text-[#7A6A22] dark:text-slate-400 whitespace-nowrap"
            >
              Target DSI:
            </label>
            <input
              id="dsi-target-input"
              type="number"
              min={1}
              max={365}
              value={dsiTargetDays}
              onChange={(e) => handleUpdateDsiTarget(Number(e.target.value))}
              className="w-16 px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-bold text-right font-mono-num text-[#5C4E0E] dark:text-white"
            />
            <span className="text-[11px] text-[#7A6A22] dark:text-slate-400">hr</span>
          </div>

          <div className="flex items-center gap-1.5 text-xs">
            <label
              htmlFor="dsi-min-input"
              className="font-semibold text-[#7A6A22] dark:text-slate-400 whitespace-nowrap"
            >
              Min Aman:
            </label>
            <input
              id="dsi-min-input"
              type="number"
              min={0}
              max={180}
              value={dsiMinSafeDays}
              onChange={(e) => handleUpdateDsiMinSafe(Number(e.target.value))}
              className="w-14 px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-bold text-right font-mono-num text-[#5C4E0E] dark:text-white"
            />
            <span className="text-[11px] text-[#7A6A22] dark:text-slate-400">hr</span>
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={dsiSearch}
              onChange={(e) => setDsiSearch(e.target.value)}
              placeholder={`Cari ${dsiLevelLabel}...`}
              className="pl-8 pr-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 w-44"
            />
          </div>
          <TableRefreshButton size="xs" />
        </div>
      </div>

      {/* Info Baris */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-[#7A6A22] dark:text-slate-400">
        <div>
          <strong className="text-[#5C4E0E] dark:text-slate-200">
            Report DSI {dsiMatrix.year} per {dsiLevelLabel}
          </strong>{' '}
          ({dsiMatrix.rows.length.toLocaleString('id-ID')} baris ·{' '}
          {dsiMatrix.summaryCounts.totalSku.toLocaleString('id-ID')} SKU) — Geser ke kanan untuk melihat seluruh 12 bulan (Jan–Des).
        </div>
        <div className="text-[11px]">
          Keterangan: <strong>Stok Kurang</strong> (&lt;{dsiMinSafeDays} hr) ·{' '}
          <strong>Stok Aman</strong> ({dsiMinSafeDays}–{dsiTargetDays} hr) ·{' '}
          <strong>Overstok</strong> (&gt;{dsiTargetDays} hr)
        </div>
      </div>

      {/* 12-Month Grouped Matrix Table with Sticky Headers & 2 Frozen Left Columns */}
      <div className="overflow-auto max-h-[65vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
        <table className="w-max min-w-full text-left border-separate border-spacing-0 text-[11px]">
          <thead>
            {/* Header Row 1: Primary Level + Jumlah SKU + 12 Month Groups */}
            <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
              <th
                rowSpan={2}
                className="sticky top-0 left-0 z-30 w-[210px] min-w-[210px] max-w-[210px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left"
              >
                {dsiLevelLabel}
              </th>
              <th
                rowSpan={2}
                className="sticky top-0 left-[210px] z-30 w-[82px] min-w-[82px] max-w-[82px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]"
              >
                Jumlah SKU
              </th>
              {DSI_MONTH_NAMES_ID.map((mName, mIdx) => {
                const isEven = mIdx % 2 === 0;
                const isActiveMonth = mIdx === dsiMatrix.latestActiveMonthIndex;
                return (
                  <th
                    key={mName}
                    colSpan={6}
                    className={`sticky top-0 z-20 h-[30px] border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap ${
                      isActiveMonth
                        ? 'bg-[#CFC49E] dark:bg-indigo-950/90 text-[#5C4E0E] dark:text-indigo-200'
                        : isEven
                          ? 'bg-[#DDD5B8] dark:bg-slate-800'
                          : 'bg-[#E8E2CC] dark:bg-slate-800/90'
                    }`}
                  >
                    {mName} {dsiMatrix.year}
                  </th>
                );
              })}
            </tr>

            {/* Header Row 2: 6 Sub-Columns inside Each Month */}
            <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 font-semibold">
              {DSI_MONTH_NAMES_ID.map((mName, mIdx) => {
                const isEven = mIdx % 2 === 0;
                const bgCls = isEven
                  ? 'bg-[#FAF5E4] dark:bg-slate-900'
                  : 'bg-[#FDF9EC] dark:bg-slate-800/80';
                return (
                  <React.Fragment key={`${mName}-sub`}>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap`}
                    >
                      Stock QTY
                    </th>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap`}
                    >
                      Stock Rp
                    </th>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap`}
                    >
                      Avg Sales/Day
                    </th>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap`}
                    >
                      DSI
                    </th>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap`}
                    >
                      Target DSI
                    </th>
                    <th
                      className={`sticky top-[30px] z-20 ${bgCls} border-b border-r border-[#C9BE98] dark:border-slate-600 px-2 py-1.5 text-center whitespace-nowrap`}
                    >
                      Keterangan
                    </th>
                  </React.Fragment>
                );
              })}
            </tr>
          </thead>

          <tbody>
            {paginatedDsiRows.length === 0 ? (
              <tr>
                <td
                  colSpan={2 + 12 * 6}
                  className="py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                >
                  Tidak ada data DSI yang sesuai dengan filter yang dipilih.
                </td>
              </tr>
            ) : (
              paginatedDsiRows.map((row) => (
                <tr
                  key={row.key}
                  className="group hover:bg-[#FAF5E4]/60 dark:hover:bg-slate-800/50 transition-colors"
                >
                  <td className="sticky left-0 z-10 w-[210px] min-w-[210px] max-w-[210px] bg-white dark:bg-slate-900 group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
                    <div
                      className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate"
                      title={row.label}
                    >
                      {row.label}
                    </div>
                    {row.subLabel && (
                      <div
                        className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate font-mono-num"
                        title={row.subLabel}
                      >
                        {row.subLabel}
                      </div>
                    )}
                  </td>
                  <td className="sticky left-[210px] z-10 w-[82px] min-w-[82px] max-w-[82px] bg-white dark:bg-slate-900 group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-indigo-300 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                    {row.skuCount.toLocaleString('id-ID')}
                  </td>

                  {row.months.map((cell, mIdx) => {
                    const isEven = mIdx % 2 === 0;
                    const monthBg = isEven
                      ? ''
                      : 'bg-[#FDF9EC]/45 dark:bg-slate-800/20';
                    const dsiText =
                      cell.dsiDays === null
                        ? '-'
                        : cell.dsiDays === Infinity
                          ? '>999 hr'
                          : `${cell.dsiDays.toFixed(1)} hr`;
                    const dsiTone =
                      cell.keterangan === 'Stok Kurang'
                        ? 'text-red-600 dark:text-rose-400'
                        : cell.keterangan === 'Overstok'
                          ? 'text-amber-600 dark:text-amber-400'
                          : cell.keterangan === 'Stok Aman'
                            ? 'text-slate-900 dark:text-emerald-400'
                            : 'text-slate-400';

                    return (
                      <React.Fragment key={`${row.key}-m-${mIdx}`}>
                        <td
                          className={`${monthBg} border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap text-slate-800 dark:text-slate-200`}
                        >
                          {cell.hasStockData
                            ? Math.round(cell.stockQty).toLocaleString('id-ID')
                            : '-'}
                        </td>
                        <td
                          className={`${monthBg} border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap text-slate-700 dark:text-slate-300`}
                          title={cell.hasStockData ? formatIDR(cell.stockRp) : undefined}
                        >
                          {cell.hasStockData ? formatCompactIDR(cell.stockRp) : '-'}
                        </td>
                        <td
                          className={`${monthBg} border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap text-slate-700 dark:text-slate-300`}
                        >
                          {cell.hasSalesData
                            ? cell.avgSalesPerDay.toLocaleString('id-ID', {
                                minimumFractionDigits: 1,
                                maximumFractionDigits: 2,
                              })
                            : '-'}
                        </td>
                        <td
                          className={`${monthBg} border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold whitespace-nowrap ${dsiTone}`}
                        >
                          {dsiText}
                        </td>
                        <td
                          className={`${monthBg} border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 px-2 py-2 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-slate-400`}
                        >
                          {cell.targetDsi} hr
                        </td>
                        <td
                          className={`${monthBg} border-b border-r border-[#C9BE98]/80 dark:border-slate-700 px-2 py-2 text-center whitespace-nowrap`}
                        >
                          {renderDsiKeteranganBadge(cell.keterangan)}
                        </td>
                      </React.Fragment>
                    );
                  })}
                </tr>
              ))
            )}
          </tbody>

          {/* Grand Total Footer Row */}
          {dsiMatrix.rows.length > 0 && (
            <tfoot>
              <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800/95 font-bold text-[#5C4E0E] dark:text-white">
                <td className="sticky bottom-0 left-0 z-20 w-[210px] min-w-[210px] max-w-[210px] bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                  GRAND TOTAL
                </td>
                <td className="sticky bottom-0 left-[210px] z-20 w-[82px] min-w-[82px] max-w-[82px] bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]">
                  {dsiMatrix.grandTotal.skuCount.toLocaleString('id-ID')}
                </td>
                {dsiMatrix.grandTotal.months.map((cell, mIdx) => {
                  const dsiText =
                    cell.dsiDays === null
                      ? '-'
                      : cell.dsiDays === Infinity
                        ? '>999 hr'
                        : `${cell.dsiDays.toFixed(1)} hr`;
                  return (
                    <React.Fragment key={`gt-m-${mIdx}`}>
                      <td className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap">
                        {cell.hasStockData
                          ? Math.round(cell.stockQty).toLocaleString('id-ID')
                          : '-'}
                      </td>
                      <td
                        className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap"
                        title={cell.hasStockData ? formatIDR(cell.stockRp) : undefined}
                      >
                        {cell.hasStockData ? formatCompactIDR(cell.stockRp) : '-'}
                      </td>
                      <td className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap">
                        {cell.hasSalesData
                          ? cell.avgSalesPerDay.toLocaleString('id-ID', {
                              minimumFractionDigits: 1,
                              maximumFractionDigits: 2,
                            })
                          : '-'}
                      </td>
                      <td className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap">
                        {dsiText}
                      </td>
                      <td className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap">
                        {cell.targetDsi} hr
                      </td>
                      <td className="sticky bottom-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 border-t-2 border-r border-[#C9BE98] dark:border-slate-600 px-2 py-2.5 text-center whitespace-nowrap">
                        {renderDsiKeteranganBadge(cell.keterangan)}
                      </td>
                    </React.Fragment>
                  );
                })}
              </tr>
            </tfoot>
          )}
        </table>
      </div>

      <TablePagination
        currentPage={dsiPage}
        totalItems={dsiMatrix.rows.length}
        pageSize={STOCK_PAGE_SIZE}
        onPageChange={setDsiPage}
        unitLabel={dsiLevelLabel}
      />
    </div>
  );

  const reportInventorySection = (
    <ReportInventoryStoreSection externalBranchId={filters.selectedBranchId} />
  );

  const inventorySlides: ReportSlideItem[] = [
    {
      id: 'stok-kpi',
      title: 'Report Inventory per Toko',
      subtitle: 'Ringkasan Qty Stok, Rp Stok (HPP), Avg Sales, DSI, dan Dead Stock per Toko',
      content: reportInventorySection,
    },
    {
      id: 'stok-daftar',
      title: 'Daftar Persediaan SKU per Toko',
      subtitle: `Rincian stok ${inventoryRows.length.toLocaleString('id-ID')} SKU aktif dan status kecukupan`,
      content: overviewTableSection,
    },
    {
      id: 'stok-oos-matrix',
      title: 'KPI & Matriks OOS Harian per Toko',
      subtitle: 'Frekuensi kejadian Out of Stock harian pada tiap toko',
      content: oosMatrixSection,
    },
    {
      id: 'stok-oos-detail',
      title: 'Rincian Item Out of Stock (OOS)',
      subtitle: 'Daftar SKU dengan stok 0 yang memerlukan tindak lanjut restok',
      content: oosDetailSection,
    },
    {
      id: 'stok-dsi-category',
      title: `Ringkasan KPI DSI ${dsiMatrix.year}`,
      subtitle: `Ringkasan Overstok, Stok Aman, dan Stok Kurang per ${dsiLevelLabel}`,
      content: dsiCategorySection,
    },
    {
      id: 'stok-dsi-detail',
      title: `Matriks Report DSI Bulanan ${dsiMatrix.year} per ${dsiLevelLabel}`,
      subtitle: 'Stock QTY, Stock Rp, Avg Sales/Day, DSI, Target DSI & Keterangan (Jan–Des)',
      content: dsiTableSection,
    },
  ];

  const activeBranchLabel =
    effectiveBranchId === 'all'
      ? 'Semua Toko'
      : branches.find((b) => b.id === effectiveBranchId)?.name ?? effectiveBranchId;

  const pageHeading =
    lockedTab === 'oos'
      ? {
          title: 'Report OOS (Out of Stock)',
          subtitle: 'Laporan OOS harian per toko, perkembangan persediaan, serta rincian item stok habis',
        }
      : lockedTab === 'dsi'
        ? {
            title: 'Report DSI (Days Sales Inventory)',
            subtitle: 'Analisa kecukupan stok, overstok, stok aman, dan stok kurang bulanan per toko',
          }
        : lockedTab === 'overview'
          ? {
              title: 'Report Inventory',
              subtitle: '',
            }
          : {
              title: 'Report Inventory',
              subtitle: '',
            };

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <div className="w-9 h-9 rounded-xl bg-[#DDD5B8]/70 dark:bg-slate-800 border border-[#C9BE98]/70 dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602] shrink-0">
            {lockedTab === 'oos' ? (
              <CalendarX className="w-4 h-4" />
            ) : lockedTab === 'dsi' ? (
              <Gauge className="w-4 h-4" />
            ) : (
              <Boxes className="w-4 h-4" />
            )}
          </div>
          <h1 className="text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            {pageHeading.title}
          </h1>
        </div>

        <div className="no-print flex flex-wrap items-center gap-2">
          <TableRefreshButton />
          <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
          {tab === 'oos' && (
            <>
              <button
                type="button"
                onClick={() => downloadTemplateXLSX('oos-report')}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:border-[#F9A602] hover:text-[#F9A602] text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Template OOS</span>
              </button>

              {canImport && (
                <button
                  type="button"
                  disabled={isImportingOos}
                  onClick={() => oosFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer"
                >
                  {isImportingOos ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Upload className="w-3.5 h-3.5" />
                  )}
                  <span>
                    {isImportingOos ? oosImportStatusText || 'Mengimpor...' : 'Import Data OOS'}
                  </span>
                </button>
              )}
            </>
          )}
          {canExport && tab !== 'overview' && (
            <button
              type="button"
              onClick={handleExportActiveTab}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs sm:text-sm font-medium transition-colors"
            >
              <Download className="w-4 h-4" />
              <span>Ekspor CSV</span>
            </button>
          )}
        </div>
      </div>

      {/* Inline Store & Period Filter Strip */}
      <WorkspaceFilterBar showStore showPeriod align="left" />

      {/* Sub-navigation (hanya jika tidak dikunci oleh submenu sidebar) + Shared Store & Category Filters (khusus DSI) */}
      {(!lockedTab || tab === 'dsi') && (
        <div className="no-print flex flex-wrap items-center justify-between gap-3">
          {!lockedTab && (
            <div className="inline-flex flex-wrap items-center gap-1 p-1.5 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800">
              {(
                [
                  { id: 'overview', label: 'Report Inventory', icon: Boxes },
                  { id: 'oos', label: 'Report OOS (Harian & Toko)', icon: CalendarX },
                  { id: 'dsi', label: 'Report DSI (Day Sales Inventory)', icon: Gauge },
                ] as const
              ).map((item) => {
                const Icon = item.icon;
                const active = tab === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => setTab(item.id)}
                    className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                      active
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-2xs'
                        : 'text-[#7A6A22] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                    }`}
                  >
                    <Icon className="w-4 h-4" />
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </div>
          )}

          {tab === 'dsi' && (
            <div className="flex flex-wrap items-center gap-2">
              <ExcelColumnFilter
                variant="pill"
                label="Toko"
                shortLabel="Toko"
                options={branches.map((b) => ({ value: b.id, label: b.name }))}
                selectedValues={localBranchFilter === 'all' ? [] : [localBranchFilter]}
                onApply={(vals, isAll) => {
                  setLocalBranchFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
                }}
              />

              <ExcelColumnFilter
                variant="pill"
                label="Category"
                shortLabel="Cat"
                options={allCategories.map((c) => ({ value: c, label: c }))}
                selectedValues={categoryFilter === 'all' ? [] : [categoryFilter]}
                onApply={(vals, isAll) => {
                  setCategoryFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
                }}
              />

              <ExcelColumnFilter
                variant="pill"
                label="Tag Produk"
                shortLabel="Tag"
                options={[
                  { value: 'pb-only', label: 'PB Otomatis (Centang P · Aktif)' },
                  { value: 'non-pb', label: 'Non-PB Otomatis / Inactive' },
                  ...allProductTags.map((tg) => ({ value: tg, label: `Tag ${tg}` })),
                ]}
                selectedValues={tagFilter === 'all' ? [] : [tagFilter]}
                onApply={(vals, isAll) => {
                  setTagFilter(isAll || vals.length === 0 ? 'all' : vals[0]);
                }}
              />

              {(localBranchFilter !== 'all' ||
                categoryFilter !== 'all' ||
                tagFilter !== 'all') && (
                <button
                  type="button"
                  onClick={() => {
                    setLocalBranchFilter('all');
                    setCategoryFilter('all');
                    setTagFilter('all');
                  }}
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
                >
                  Reset Filter
                </button>
              )}
            </div>
          )}
        </div>
      )}

      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="Report Stok & Inventory"
        reportSubtitle={`${activeBranchLabel} · ${categoryFilter === 'all' ? 'Semua Category' : categoryFilter}`}
        initialSlideIndex={tab === 'overview' ? 0 : tab === 'oos' ? 2 : 4}
        presentationSlides={inventorySlides}
      >
        {/* TAB 1: REPORT INVENTORY PER TOKO + DAFTAR PERSEDIAAN SKU */}
        {tab === 'overview' && (
          <div className="space-y-5">
            {reportInventorySection}
            {overviewTableSection}
          </div>
        )}

        {/* TAB 2: OOS (OUT OF STOCK) PER HARI & PER TOKO */}
        {tab === 'oos' && (
          <div className="space-y-5">
            {oosMatrixSection}
            {oosDetailSection}
          </div>
        )}

        {/* TAB 3: DSI (DAYS SALES INVENTORY) */}
        {tab === 'dsi' && (
          <div className="space-y-5">
            {dsiCategorySection}
            {dsiTableSection}
          </div>
        )}
      </ReportSlideDeck>

      {/* Quick Restock Modal */}
      {restockTarget && (
        <div
          className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-[1px] no-print"
          onClick={() => setRestockTarget(null)}
        >
          <form
            onSubmit={handleSubmitRestock}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-md rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-xl p-6 space-y-4"
          >
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 flex items-center justify-center text-[#F9A602]">
                  <PackagePlus className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900 dark:text-white">
                    Tambah Stok (Restok)
                  </h3>
                  <p className="text-xs text-slate-400 truncate max-w-[260px]">
                    {restockTarget.product.name}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setRestockTarget(null)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1.5">
                Pilih Toko Tujuan
              </label>
              <select
                value={restockTarget.branchId}
                onChange={(e) =>
                  setRestockTarget({ ...restockTarget, branchId: e.target.value })
                }
                className="w-full px-3 py-2 text-sm rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-800 dark:text-slate-100"
              >
                {branches.map((b) => (
                  <option key={b.id} value={b.id}>
                    {b.name} (Saat ini: {restockTarget.product.stockByBranch[b.id] ?? 0} unit)
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 dark:text-slate-300 mb-1.5">
                Jumlah Unit Ditambahkan
              </label>
              <input
                type="number"
                min={1}
                max={9999}
                required
                value={restockTarget.qtyToAdd}
                onChange={(e) =>
                  setRestockTarget({
                    ...restockTarget,
                    qtyToAdd: Math.max(1, Number(e.target.value)),
                  })
                }
                className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-800 dark:text-slate-100"
              />
            </div>

            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setRestockTarget(null)}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-sm font-medium text-slate-600 dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-sm font-semibold"
              >
                Simpan Restok
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
