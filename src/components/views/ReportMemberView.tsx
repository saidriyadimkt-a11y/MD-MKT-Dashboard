import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Award,
  Calendar,
  Check,
  ChevronDown,
  Coins,
  Download,
  Filter,
  Flame,
  Lightbulb,
  Percent,
  Plus,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  ShoppingBag,
  SlidersHorizontal,
  Sparkles,
  Store,
  Trash2,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  DEFAULT_MASTER_SEGMENT_RULES,
  MasterSegmentRule,
  MemberReportOverrides,
  MemberRfmProfile,
  SEGMENT_COLOR_PALETTE,
  SegmentFreqPeriod,
  computeMemberAnalytics,
  computeMemberExecutiveTables,
  convertErpStoreToMemberDataset,
  exportMemberReportCSV,
  exportMemberReportXLSX,
  generateDemoMemberDataset,
  hydrateMasterSegmentRulesFromApi,
  loadMasterSegmentRules,
  loadMemberReportOverrides,
  resolveSegmentMeta,
  saveMasterSegmentRules,
  saveMemberReportOverrides,
} from '../../utils/memberAnalytics';
import { readStoredMasterDataset } from '../../utils/masterSubmenuStorage';
import { formatCompactIDR, formatDateID, formatIDR } from '../../utils/formatters';
import { TablePagination } from '../common/TablePagination';
import {
  DiscountSensitivityChart,
  MemberTrendChart,
  RfmSegmentationChart,
  TopDepartmentFamilyChart,
} from './ReportMemberCharts';
import { ReportMemberExecutiveTables } from './ReportMemberExecutiveTables';
import { ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { ReportMemberModal } from './ReportMemberModal';
import {
  ReportSlideDeck,
  ReportSlideItem,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';
import { resolveCrmPeriodsFromDateISO } from '../../utils/crmComparisonHelper';
import {
  CrmComparisonMetricRow,
  CrmKpiDeltaStrip,
  CrmPeriodComparisonTable,
} from '../common/CrmPeriodComparisonTable';

type SortField =
  | 'customerId'
  | 'customerName'
  | 'site'
  | 'registerDateISO'
  | 'totalPoints'
  | 'frequency'
  | 'totalQty'
  | 'monetary'
  | 'discountRatioPct'
  | 'lastTransactionISO'
  | 'segment';

const PAGE_SIZE = 25;

const SHORT_MONTHS_ID = [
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
];

function formatCompactDateRangeLabel(startISO: string, endISO: string): string {
  const fmt = (iso: string) => {
    if (!iso || iso.length < 10) return '-';
    const [y, m, d] = iso.slice(0, 10).split('-').map(Number);
    if (!y || !m || !d) return iso;
    return `${String(d).padStart(2, '0')} ${SHORT_MONTHS_ID[m - 1] ?? m} ${String(y).slice(-2)}`;
  };
  return `${fmt(startISO)} – ${fmt(endISO)}`;
}

interface MultiCheckboxOption {
  value: string;
  label: string;
  count?: number;
  colorHex?: string;
}

interface MultiSelectCheckboxPopoverProps {
  title: string;
  placeholderAll: string;
  searchPlaceholder: string;
  icon: React.ReactNode;
  options: MultiCheckboxOption[];
  selectedValues: string[]; // empty array = all selected
  onApply: (nextValues: string[]) => void;
}

const MultiSelectCheckboxPopover: React.FC<MultiSelectCheckboxPopoverProps> = ({
  title,
  placeholderAll,
  searchPlaceholder,
  icon,
  options,
  selectedValues,
  onApply,
}) => {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState('');
  const [draftSet, setDraftSet] = useState<Set<string>>(new Set());
  const containerRef = useRef<HTMLDivElement | null>(null);

  const allValues = useMemo(() => options.map((o) => o.value), [options]);

  const openPopover = () => {
    const initial =
      selectedValues.length === 0 ? new Set(allValues) : new Set(selectedValues);
    setDraftSet(initial);
    setSearch('');
    setOpen(true);
  };

  useEffect(() => {
    if (!open) return;
    const onMouseDown = (e: MouseEvent) => {
      if ((e.target as Element | null)?.closest?.('[data-col-filter-popover="true"]')) return;
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  const filteredOptions = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return options;
    return options.filter((o) => o.label.toLowerCase().includes(q));
  }, [options, search]);

  const isAllDraftSelected =
    allValues.length > 0 && allValues.every((v) => draftSet.has(v));

  const toggleAll = () => {
    if (isAllDraftSelected) {
      setDraftSet(new Set());
    } else {
      setDraftSet(new Set(allValues));
    }
  };

  const toggleOne = (val: string) => {
    setDraftSet((prev) => {
      const next = new Set(prev);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next;
    });
  };

  const handleOk = () => {
    if (draftSet.size === 0 || draftSet.size >= allValues.length) {
      onApply([]);
    } else {
      onApply(allValues.filter((v) => draftSet.has(v)));
    }
    setOpen(false);
  };

  const buttonText =
    selectedValues.length === 0 || selectedValues.length >= allValues.length
      ? `${placeholderAll} (${allValues.length})`
      : selectedValues.length === 1
        ? options.find((o) => o.value === selectedValues[0])?.label ?? selectedValues[0]
        : `${selectedValues.length} Dipilih`;

  return (
    <div className="relative" ref={containerRef}>
      <button
        type="button"
        onClick={() => (open ? setOpen(false) : openPopover())}
        className={`w-full flex items-center justify-between gap-2 px-3 py-2 rounded-xl border text-xs font-semibold transition-colors ${
          selectedValues.length > 0
            ? 'border-[#7A6A22] dark:border-indigo-500 bg-[#FAF5E4] dark:bg-indigo-950/50 text-[#5C4E0E] dark:text-white'
            : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 hover:bg-[#FAF5E4] dark:hover:bg-slate-700/80'
        }`}
      >
        <span className="inline-flex items-center gap-1.5 min-w-0 truncate">
          {icon}
          <span className="truncate">{buttonText}</span>
        </span>
        <ChevronDown
          className={`w-3.5 h-3.5 shrink-0 opacity-70 transition-transform ${open ? 'rotate-180' : ''}`}
        />
      </button>

      {open && (
        <ExcelFilterPopover
          className="absolute left-0 top-full mt-1.5 z-50"
          widthClass="w-72"
          searchPlaceholder={searchPlaceholder}
          options={options.map((opt) => ({
            value: opt.value,
            label: opt.label,
            colorDot: opt.colorHex,
            rightText: opt.count !== undefined ? opt.count.toLocaleString('id-ID') : undefined,
          }))}
          selectedValues={selectedValues}
          emptyMeansAll
          onApply={(nextValues, isAll) => {
            if (isAll || nextValues.length === 0) {
              onApply([]);
            } else {
              onApply(nextValues);
            }
            setOpen(false);
          }}
          onCancel={() => setOpen(false)}
        />
      )}
    </div>
  );
};

export const ReportMemberView: React.FC = () => {
  const { transactions, branches, products, currentUser, pushToast } = useRetailStore();
  const canExport = currentUser?.permissions.canExport ?? true;

  const [hydrationTick, setHydrationTick] = useState(0);

  useEffect(() => {
    void hydrateMasterSegmentRulesFromApi().then((rules) => setMasterSegments(rules));
    const onHydrated = () => {
      setHydrationTick((t) => t + 1);
      setReportOverrides(loadMemberReportOverrides());
      setMasterSegments(loadMasterSegmentRules());
    };
    window.addEventListener('mdmkt:data-hydrated', onHydrated);
    return () => window.removeEventListener('mdmkt:data-hydrated', onHydrated);
  }, []);

  // Resolve data automatically from Master Member + Master Sales (fallback to realistic sample when Master Member has not been imported yet)
  const masterDataset = useMemo(() => {
    void hydrationTick;
    const storedMember = readStoredMasterDataset('master-member');
    if (storedMember.rows.length > 0) {
      return convertErpStoreToMemberDataset({ transactions, branches, products });
    }
    return generateDemoMemberDataset();
  }, [transactions, branches, products, hydrationTick]);

  // Compute min/max date bounds from active invoices
  const dataDateBounds = useMemo(() => {
    if (masterDataset.invoices.length === 0) {
      return { minISO: '2026-06-01', maxISO: '2026-11-19' };
    }
    let minISO = masterDataset.invoices[0].dateISO;
    let maxISO = masterDataset.invoices[0].dateISO;
    for (let i = 1; i < masterDataset.invoices.length; i++) {
      const d = masterDataset.invoices[i].dateISO;
      if (d < minISO) minISO = d;
      if (d > maxISO) maxISO = d;
    }
    return { minISO, maxISO };
  }, [masterDataset.invoices]);

  // Filter bar state (multi-select arrays: [] = all selected)
  const [selectedSites, setSelectedSites] = useState<string[]>([]);
  const [startDateISO, setStartDateISO] = useState<string>(dataDateBounds.minISO);
  const [endDateISO, setEndDateISO] = useState<string>(dataDateBounds.maxISO);
  const [selectedSegments, setSelectedSegments] = useState<string[]>([]);

  // Single Periode popover state
  const [showPeriodPopover, setShowPeriodPopover] = useState(false);
  const [draftStartISO, setDraftStartISO] = useState<string>(dataDateBounds.minISO);
  const [draftEndISO, setDraftEndISO] = useState<string>(dataDateBounds.maxISO);
  const periodPopoverRef = useRef<HTMLDivElement | null>(null);

  // Master Segment state & modal
  const [masterSegments, setMasterSegments] = useState<MasterSegmentRule[]>(() =>
    loadMasterSegmentRules()
  );
  const [showMasterSegmentModal, setShowMasterSegmentModal] = useState(false);
  const [draftSegments, setDraftSegments] = useState<MasterSegmentRule[]>([]);
  const [isSavingSegments, setIsSavingSegments] = useState(false);

  useEffect(() => {
    setStartDateISO(dataDateBounds.minISO);
    setEndDateISO(dataDateBounds.maxISO);
    setDraftStartISO(dataDateBounds.minISO);
    setDraftEndISO(dataDateBounds.maxISO);
  }, [dataDateBounds.minISO, dataDateBounds.maxISO]);

  useEffect(() => {
    if (!showPeriodPopover) return;
    const onMouseDown = (e: MouseEvent) => {
      if (periodPopoverRef.current && !periodPopoverRef.current.contains(e.target as Node)) {
        setShowPeriodPopover(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setShowPeriodPopover(false);
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [showPeriodPopover]);

  // Table state
  const [searchQuery, setSearchQuery] = useState('');
  const [sortField, setSortField] = useState<SortField>('monetary');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [currentPage, setCurrentPage] = useState(1);
  const [selectedMember, setSelectedMember] = useState<MemberRfmProfile | null>(null);
  const [slideshowOpen, setSlideshowOpen] = useState(false);

  // Inline target & voucher overrides for the 4 executive tables
  const [reportOverrides, setReportOverrides] = useState<MemberReportOverrides>(() =>
    loadMemberReportOverrides()
  );

  const updateOverrides = (updater: (prev: MemberReportOverrides) => MemberReportOverrides) => {
    setReportOverrides((prev) => {
      const next = updater(prev);
      saveMemberReportOverrides(next);
      return next;
    });
  };

  // Core memoized 4 Executive Tables calculations
  const executiveTables = useMemo(
    () =>
      computeMemberExecutiveTables({
        customers: masterDataset.customers,
        invoices: masterDataset.invoices,
        siteFilters: selectedSites,
        endDateISO,
        overrides: reportOverrides,
      }),
    [masterDataset.customers, masterDataset.invoices, selectedSites, endDateISO, reportOverrides]
  );

  // Core memoized Master Segment, KPI, chart, & recommendation calculations
  const analytics = useMemo(
    () =>
      computeMemberAnalytics({
        customers: masterDataset.customers,
        invoices: masterDataset.invoices,
        siteFilters: selectedSites,
        startDateISO,
        endDateISO,
        segmentFilters: selectedSegments,
        masterSegments,
      }),
    [
      masterDataset.customers,
      masterDataset.invoices,
      selectedSites,
      startDateISO,
      endDateISO,
      selectedSegments,
      masterSegments,
    ]
  );

  // Search + Sort member profiles for Table
  const searchedAndSortedMembers = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const base = q
      ? analytics.filteredMemberProfiles.filter(
          (m) =>
            m.customerId.toLowerCase().includes(q) ||
            m.customerName.toLowerCase().includes(q) ||
            m.site.toLowerCase().includes(q) ||
            resolveSegmentMeta(m.segment, masterSegments, m.segmentColorHex)
              .label.toLowerCase()
              .includes(q)
        )
      : analytics.filteredMemberProfiles;

    return [...base].sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'customerId':
          cmp = a.customerId.localeCompare(b.customerId);
          break;
        case 'customerName':
          cmp = a.customerName.localeCompare(b.customerName);
          break;
        case 'site':
          cmp = a.site.localeCompare(b.site);
          break;
        case 'registerDateISO':
          cmp = a.registerDateISO.localeCompare(b.registerDateISO);
          break;
        case 'totalPoints':
          cmp = a.totalPoints - b.totalPoints;
          break;
        case 'frequency':
          cmp = a.frequency - b.frequency;
          break;
        case 'totalQty':
          cmp = a.totalQty - b.totalQty;
          break;
        case 'monetary':
          cmp = a.monetary - b.monetary;
          break;
        case 'discountRatioPct':
          cmp = a.discountRatioPct - b.discountRatioPct;
          break;
        case 'lastTransactionISO':
          cmp = (a.lastTransactionISO || '').localeCompare(b.lastTransactionISO || '');
          break;
        case 'segment':
          cmp = a.segment.localeCompare(b.segment);
          break;
      }
      return sortDir === 'asc' ? cmp : -cmp;
    });
  }, [analytics.filteredMemberProfiles, searchQuery, sortField, sortDir, masterSegments]);

  useEffect(() => {
    setCurrentPage(1);
  }, [selectedSites, startDateISO, endDateISO, selectedSegments, searchQuery]);

  const paginatedMembers = useMemo(() => {
    const startIdx = (currentPage - 1) * PAGE_SIZE;
    return searchedAndSortedMembers.slice(startIdx, startIdx + PAGE_SIZE);
  }, [searchedAndSortedMembers, currentPage]);

  const handleSort = (field: SortField) => {
    if (sortField === field) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDir(
        field === 'customerName' || field === 'customerId' || field === 'site' ? 'asc' : 'desc'
      );
    }
  };

  const renderSortIcon = (field: SortField) => {
    if (sortField !== field) {
      return <ArrowUpDown className="w-3 h-3 opacity-40" />;
    }
    return sortDir === 'asc' ? (
      <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-indigo-400" />
    ) : (
      <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-indigo-400" />
    );
  };

  const handleResetFilters = () => {
    setSelectedSites([]);
    setSelectedSegments([]);
    setSearchQuery('');
    setStartDateISO(dataDateBounds.minISO);
    setEndDateISO(dataDateBounds.maxISO);
  };

  const openPeriodPopover = () => {
    setDraftStartISO(startDateISO);
    setDraftEndISO(endDateISO);
    setShowPeriodPopover(true);
  };

  const applyPeriodPopover = () => {
    if (draftStartISO && draftEndISO && draftStartISO > draftEndISO) {
      setStartDateISO(draftEndISO);
      setEndDateISO(draftStartISO);
    } else {
      setStartDateISO(draftStartISO || dataDateBounds.minISO);
      setEndDateISO(draftEndISO || dataDateBounds.maxISO);
    }
    setShowPeriodPopover(false);
  };

  const openMasterSegmentModal = () => {
    setDraftSegments(masterSegments.map((r) => ({ ...r })));
    setShowMasterSegmentModal(true);
  };

  const handleSaveMasterSegments = async () => {
    const cleaned = draftSegments.filter((r) => r.groupSegment.trim().length > 0);
    if (cleaned.length === 0) {
      pushToast('Minimal harus ada 1 Group Segment di Master Segment.', 'warning');
      return;
    }
    setIsSavingSegments(true);
    try {
      const res = await saveMasterSegmentRules(cleaned);
      const updated = loadMasterSegmentRules();
      setMasterSegments(updated);
      setSelectedSegments((prev) =>
        prev.filter((s) => updated.some((r) => r.groupSegment === s))
      );
      setShowMasterSegmentModal(false);
      pushToast(
        res.syncedToDb
          ? `Master Segment (${updated.length} kriteria) tersimpan ke database & otomatis diterapkan ke seluruh member.`
          : `Master Segment (${updated.length} kriteria) tersimpan & otomatis diterapkan ke seluruh member.`,
        'success'
      );
    } finally {
      setIsSavingSegments(false);
    }
  };

  const siteFilterSummaryText =
    selectedSites.length === 0
      ? 'Semua Toko'
      : selectedSites.length <= 2
        ? selectedSites.join(', ')
        : `${selectedSites.length} Toko Dipilih`;

  const segmentFilterSummaryText =
    selectedSegments.length === 0
      ? 'Semua Segmen'
      : selectedSegments.length <= 2
        ? selectedSegments.join(', ')
        : `${selectedSegments.length} Segmen Dipilih`;

  const handleExportXLSX = async () => {
    if (!canExport) {
      pushToast('Akun Anda tidak memiliki izin export laporan.', 'warning');
      return;
    }
    const info = `Toko: ${siteFilterSummaryText} | Periode: ${startDateISO} s/d ${endDateISO} | Segmen: ${segmentFilterSummaryText}`;
    await exportMemberReportXLSX(searchedAndSortedMembers, analytics.kpis, info);
    pushToast('Laporan Report Member (.xlsx) berhasil diunduh.', 'success');
  };

  const handleExportCSV = () => {
    if (!canExport) {
      pushToast('Akun Anda tidak memiliki izin export laporan.', 'warning');
      return;
    }
    exportMemberReportCSV(searchedAndSortedMembers);
    pushToast('Daftar Member RFM (.csv) berhasil diunduh.', 'success');
  };

  const { kpis } = analytics;

  const memberCompPeriods = useMemo(
    () => resolveCrmPeriodsFromDateISO(endDateISO || dataDateBounds.maxISO),
    [endDateISO, dataDateBounds.maxISO]
  );

  const memberPeriodComparison = useMemo(() => {
    const selectedSet =
      selectedSites.length > 0
        ? new Set(selectedSites.map((s) => s.trim().toLowerCase()))
        : null;
    const matchSite = (site: string) => {
      if (!selectedSet) return true;
      const norm = site.trim().toLowerCase().replace(/^outlet\s+/i, '');
      for (const s of selectedSet) {
        if (s === norm || s.replace(/^outlet\s+/i, '') === norm) return true;
      }
      return false;
    };

    const isNonMbr = (cid: string) => {
      const u = (cid || '').trim().toUpperCase();
      return !u || u === 'NONMEMBER' || u === 'NON-MEMBER' || u === 'NON MEMBER' || u === 'UMUM';
    };

    const computeMonthMetrics = (ym: string) => {
      let memberSales = 0;
      let nonMemberSales = 0;
      const memberOrderSet = new Set<string>();
      const allOrderSet = new Set<string>();
      const memberOrdersByCust = new Map<string, number>();

      for (let i = 0; i < masterDataset.invoices.length; i++) {
        const line = masterDataset.invoices[i];
        if (!line.dateISO || line.dateISO.slice(0, 7) !== ym) continue;
        if (!matchSite(line.site)) continue;
        const orderKey = `${line.site}::${line.orderNo}`;
        allOrderSet.add(orderKey);
        if (isNonMbr(line.customerId)) {
          nonMemberSales += line.total;
        } else {
          memberSales += line.total;
          if (!memberOrderSet.has(orderKey)) {
            memberOrderSet.add(orderKey);
            const cid = line.customerId.trim().toUpperCase();
            memberOrdersByCust.set(cid, (memberOrdersByCust.get(cid) ?? 0) + 1);
          }
        }
      }

      const totalSales = memberSales + nonMemberSales;
      const memberContributionPct = totalSales > 0 ? (memberSales / totalSales) * 100 : 0;
      const memberOrders = memberOrderSet.size;
      const activeMembers = memberOrdersByCust.size;
      const memberAbs = memberOrders > 0 ? memberSales / memberOrders : 0;
      let repeatMembers = 0;
      memberOrdersByCust.forEach((cnt) => {
        if (cnt >= 2) repeatMembers += 1;
      });
      const repeatRatePct = activeMembers > 0 ? (repeatMembers / activeMembers) * 100 : 0;

      const newMembers = masterDataset.customers.filter((c) => {
        if (!matchSite(c.site)) return false;
        const regYM = (c.registerDateISO || c.registerPeriod || '').slice(0, 7);
        return regYM === ym;
      }).length;

      return {
        memberSales,
        totalSales,
        memberContributionPct,
        memberOrders,
        activeMembers,
        memberAbs,
        newMembers,
        repeatMembers,
        repeatRatePct,
      };
    };

    const ly = computeMonthMetrics(memberCompPeriods.lyKey);
    const m2 = computeMonthMetrics(memberCompPeriods.m2Key);
    const m1 = computeMonthMetrics(memberCompPeriods.m1Key);
    const curr = computeMonthMetrics(memberCompPeriods.currKey);

    const rows: CrmComparisonMetricRow[] = [
      {
        id: 'member-sales',
        label: 'Net Sales Member',
        subLabel: 'Total omzet dari transaksi member',
        format: 'idr',
        ly: ly.memberSales,
        m2: m2.memberSales,
        m1: m1.memberSales,
        curr: curr.memberSales,
        highlight: true,
      },
      {
        id: 'total-sales',
        label: 'Total Net Sales (Member + Non-Member)',
        format: 'idr',
        ly: ly.totalSales,
        m2: m2.totalSales,
        m1: m1.totalSales,
        curr: curr.totalSales,
      },
      {
        id: 'member-contrib',
        label: 'Kontribusi Sales Member (%)',
        format: 'pct',
        ly: ly.memberContributionPct,
        m2: m2.memberContributionPct,
        m1: m1.memberContributionPct,
        curr: curr.memberContributionPct,
      },
      {
        id: 'member-orders',
        label: 'Total Struk Transaksi Member',
        format: 'int',
        ly: ly.memberOrders,
        m2: m2.memberOrders,
        m1: m1.memberOrders,
        curr: curr.memberOrders,
      },
      {
        id: 'active-members',
        label: 'Member Aktif Bertransaksi',
        format: 'int',
        ly: ly.activeMembers,
        m2: m2.activeMembers,
        m1: m1.activeMembers,
        curr: curr.activeMembers,
      },
      {
        id: 'member-abs',
        label: 'Average Basket Size (ABS / APC Member)',
        format: 'idr',
        ly: ly.memberAbs,
        m2: m2.memberAbs,
        m1: m1.memberAbs,
        curr: curr.memberAbs,
      },
      {
        id: 'new-members',
        label: 'New Member Acquisition',
        subLabel: 'Registrasi baru pada bulan terkait',
        format: 'int',
        ly: ly.newMembers,
        m2: m2.newMembers,
        m1: m1.newMembers,
        curr: curr.newMembers,
      },
      {
        id: 'repeat-members',
        label: 'Member Repeat (≥2x Belanja)',
        format: 'int',
        ly: ly.repeatMembers,
        m2: m2.repeatMembers,
        m1: m1.repeatMembers,
        curr: curr.repeatMembers,
      },
      {
        id: 'repeat-rate',
        label: 'Repeat Rate (%)',
        format: 'pct',
        ly: ly.repeatRatePct,
        m2: m2.repeatRatePct,
        m1: m1.repeatRatePct,
        curr: curr.repeatRatePct,
      },
    ];

    return { ly, m2, m1, curr, rows };
  }, [masterDataset.invoices, masterDataset.customers, selectedSites, memberCompPeriods]);

  const execHandlers = {
    data: executiveTables,
    overrides: reportOverrides,
    onUpdateStdTarget: (site: string, val: number) =>
      updateOverrides((prev) => ({
        ...prev,
        stdTargetBySite: { ...prev.stdTargetBySite, [site]: val },
      })),
    onUpdateDailyTarget: (site: string, val: number) =>
      updateOverrides((prev) => ({
        ...prev,
        dailyNewMemberTargetBySite: { ...prev.dailyNewMemberTargetBySite, [site]: val },
      })),
    onUpdateVoucherCost: (val: number) =>
      updateOverrides((prev) => ({
        ...prev,
        voucherAmountActual: val,
      })),
    onResetOverrides: () => {
      const fresh: MemberReportOverrides = {
        stdTargetBySite: {},
        dailyNewMemberTargetBySite: {},
        voucherAmountActual: 80000,
      };
      saveMemberReportOverrides(fresh);
      setReportOverrides(fresh);
      pushToast('Target & JML VOC dikembalikan ke nilai default.', 'info');
    },
  };

  const kpiCardsContent = (
    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3.5">
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
            Member Sales Contribution
          </span>
          <span className="p-1.5 rounded-lg bg-[#FAF5E4] dark:bg-emerald-950/50 text-[#7A6A22] dark:text-emerald-400">
            <Percent className="w-4 h-4" />
          </span>
        </div>
        <div>
          <p className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white">
            {kpis.memberContributionPct.toFixed(1)}%
          </p>
          <div className="mt-1.5 h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden flex">
            <div
              className="h-full bg-emerald-500"
              style={{ width: `${Math.min(100, kpis.memberContributionPct)}%` }}
            />
            <div
              className="h-full bg-amber-500"
              style={{ width: `${Math.min(100, kpis.nonMemberContributionPct)}%` }}
            />
          </div>
        </div>
        <p className="text-[11px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
          Member {formatCompactIDR(kpis.memberSales)} vs Non-Member{' '}
          {formatCompactIDR(kpis.nonMemberSales)}
        </p>
        <CrmKpiDeltaStrip
          curr={memberPeriodComparison.curr.memberSales}
          m1={memberPeriodComparison.m1.memberSales}
          ly={memberPeriodComparison.ly.memberSales}
          m1Label={memberCompPeriods.m1Label}
          lyLabel={memberCompPeriods.lyLabel}
        />
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
            Active Member Rate
          </span>
          <span className="p-1.5 rounded-lg bg-[#FAF5E4] dark:bg-indigo-950/50 text-[#7A6A22] dark:text-indigo-400">
            <Users className="w-4 h-4" />
          </span>
        </div>
        <div>
          <p className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white">
            {kpis.activeMemberRatePct.toFixed(1)}%
          </p>
          <p className="text-[11px] font-medium text-emerald-700 dark:text-emerald-400 mt-1">
            {kpis.activeMemberCount.toLocaleString('id-ID')} bertransaksi
          </p>
        </div>
        <p className="text-[11px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
          Dari total {kpis.totalRegisteredMembers.toLocaleString('id-ID')} member terdaftar
        </p>
        <CrmKpiDeltaStrip
          curr={memberPeriodComparison.curr.activeMembers}
          m1={memberPeriodComparison.m1.activeMembers}
          ly={memberPeriodComparison.ly.activeMembers}
          m1Label={memberCompPeriods.m1Label}
          lyLabel={memberCompPeriods.lyLabel}
        />
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
            Average Basket Size (ABS)
          </span>
          <span className="p-1.5 rounded-lg bg-[#FAF5E4] dark:bg-sky-950/50 text-[#7A6A22] dark:text-sky-400">
            <ShoppingBag className="w-4 h-4" />
          </span>
        </div>
        <div>
          <p className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white">
            {formatCompactIDR(kpis.memberAbs)}
          </p>
          <p
            className={`text-[11px] font-mono-num font-semibold mt-1 ${
              kpis.absDeltaPct >= 0
                ? 'text-emerald-700 dark:text-emerald-400'
                : 'text-amber-700 dark:text-amber-400'
            }`}
          >
            {kpis.absDeltaPct >= 0 ? '+' : ''}
            {kpis.absDeltaPct.toFixed(1)}% vs Non-Member
          </p>
        </div>
        <p className="text-[11px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
          Non-Member ABS: {formatCompactIDR(kpis.nonMemberAbs)} ({kpis.nonMemberOrderCount} struk)
        </p>
        <CrmKpiDeltaStrip
          curr={memberPeriodComparison.curr.memberAbs}
          m1={memberPeriodComparison.m1.memberAbs}
          ly={memberPeriodComparison.ly.memberAbs}
          m1Label={memberCompPeriods.m1Label}
          lyLabel={memberCompPeriods.lyLabel}
        />
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
            New Member Acquisition
          </span>
          <span className="p-1.5 rounded-lg bg-[#FAF5E4] dark:bg-amber-950/50 text-[#7A6A22] dark:text-amber-400">
            <UserPlus className="w-4 h-4" />
          </span>
        </div>
        <div>
          <p className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white">
            {kpis.newMemberAcquisition.toLocaleString('id-ID')}
          </p>
          <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-300 mt-1">
            Member baru terdaftar
          </p>
        </div>
        <p className="text-[11px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
          Berdasarkan Register Date periode ini
        </p>
        <CrmKpiDeltaStrip
          curr={memberPeriodComparison.curr.newMembers}
          m1={memberPeriodComparison.m1.newMembers}
          ly={memberPeriodComparison.ly.newMembers}
          m1Label={memberCompPeriods.m1Label}
          lyLabel={memberCompPeriods.lyLabel}
        />
      </div>

      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-col justify-between gap-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
            Total Outstanding Points
          </span>
          <span className="p-1.5 rounded-lg bg-[#FAF5E4] dark:bg-purple-950/50 text-[#7A6A22] dark:text-purple-400">
            <Coins className="w-4 h-4" />
          </span>
        </div>
        <div>
          <p className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white">
            {kpis.totalOutstandingPoints.toLocaleString('id-ID')}
          </p>
          <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-300 mt-1">
            {kpis.highPointMembersCount.toLocaleString('id-ID')} member &gt;500 poin
          </p>
        </div>
        <p className="text-[11px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400">
          Potensi point burning: {kpis.highPointSum.toLocaleString('id-ID')} pts
        </p>
      </div>
    </div>
  );

  const handleToggleChartSegment = (seg: string | null) => {
    if (seg === null) {
      setSelectedSegments([]);
      return;
    }
    setSelectedSegments((prev) =>
      prev.includes(seg) ? prev.filter((x) => x !== seg) : [...prev, seg]
    );
  };

  const chartsGridContent = (
    <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
      <RfmSegmentationChart
        breakdown={analytics.rfmBreakdown}
        activeSegments={selectedSegments}
        onToggleSegment={handleToggleChartSegment}
      />
      <MemberTrendChart
        trend={analytics.salesTrend}
        granularity={analytics.trendGranularity}
      />
      <TopDepartmentFamilyChart
        topDepartmentsBySegment={analytics.topDepartmentsBySegment}
        topFamiliesBySegment={analytics.topFamiliesBySegment}
        globalSegments={selectedSegments}
        availableSegments={masterSegments.map((r) => r.groupSegment)}
      />
      <DiscountSensitivityChart tiers={analytics.discountSensitivity} />
    </div>
  );

  const recommendationsContent = (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
      <div>
        <div className="flex items-center gap-2">
          <Lightbulb className="w-4 h-4 text-[#7A6A22] dark:text-amber-400" />
          <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
            Rekomendasi Program Marketing
          </h2>
        </div>
        <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
          Actionable insights otomatis dari poin aktif, recency &gt;60 hari, porsi NONMEMBER, dan pasangan produk per struk
        </p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-3.5">
        {analytics.recommendations.map((rec) => {
          const Icon =
            rec.id === 'point-burning'
              ? Flame
              : rec.id === 'win-back'
                ? RefreshCw
                : rec.id === 'instant-signup'
                  ? Award
                  : Sparkles;
          const statusBadgeClass =
            rec.priority === 'high'
              ? 'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800/70'
              : rec.priority === 'medium'
                ? 'bg-indigo-50 text-indigo-800 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800/70'
                : 'bg-emerald-50 text-emerald-800 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70';

          return (
            <div
              key={rec.id}
              className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/75 dark:bg-slate-800/40 p-4 flex flex-col justify-between gap-3"
            >
              <div className="space-y-2">
                <div className="flex items-start justify-between gap-2">
                  <div className="inline-flex items-center gap-1.5 text-xs font-bold text-[#5C4E0E] dark:text-white">
                    <Icon className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                    <span>{rec.title}</span>
                  </div>
                  <span
                    className={`text-[10px] font-semibold px-2 py-0.5 rounded-md border shrink-0 ${statusBadgeClass}`}
                  >
                    {rec.statusTag}
                  </span>
                </div>

                <p className="font-mono-num text-xs font-bold text-[#7A6A22] dark:text-indigo-300">
                  {rec.metricHighlight}
                </p>
                <p className="text-xs text-[#5C4E0E] dark:text-slate-300 leading-relaxed">
                  {rec.summary}
                </p>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 leading-relaxed border-t border-[#EFE9D4] dark:border-slate-700/70 pt-2">
                  <strong>Aksi:</strong> {rec.suggestedAction}
                </p>
              </div>

              {rec.filterSegment && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedSegments([rec.filterSegment!]);
                    pushToast(
                      `Tabel difilter ke segmen ${resolveSegmentMeta(rec.filterSegment!, masterSegments).label}.`,
                      'info'
                    );
                  }}
                  className="w-full py-1.5 px-3 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
                >
                  Filter Target {resolveSegmentMeta(rec.filterSegment, masterSegments).shortLabel}
                </button>
              )}
            </div>
          );
        })}
      </div>
    </section>
  );

  const memberDetailTableContent = (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
            Daftar Detail Member &amp; Aksi Campaign
          </h2>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Klik header kolom untuk mengurutkan atau <strong>Detail &amp; Campaign</strong> untuk riwayat produk &amp; simulasi pesan
          </p>
        </div>

        <div className="flex items-center gap-2 w-full sm:w-auto">
          <div className="relative flex-1 sm:w-72">
            <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari Customer ID, Nama, Site..."
              aria-label="Cari member"
              className="w-full pl-8 pr-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
            />
          </div>
          <TableRefreshButton size="xs" />
        </div>
      </div>

      <div className="max-h-[540px] overflow-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
        <table className="w-full text-left border-separate border-spacing-0 text-xs">
          <thead>
            <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100">
              {(
                [
                  { key: 'customerId', label: 'Customer ID', align: 'left' },
                  { key: 'customerName', label: 'Customer Name', align: 'left' },
                  { key: 'site', label: 'Site', align: 'left' },
                  { key: 'registerDateISO', label: 'Register Date', align: 'left' },
                  { key: 'totalPoints', label: 'Total Points', align: 'right' },
                  { key: 'frequency', label: 'Frekuensi', align: 'right' },
                  { key: 'totalQty', label: 'Total Qty', align: 'right' },
                  { key: 'monetary', label: 'Total Spend (Rp)', align: 'right' },
                  { key: 'discountRatioPct', label: 'Rasio Diskon', align: 'right' },
                  { key: 'lastTransactionISO', label: 'Last Transaction', align: 'left' },
                  { key: 'segment', label: 'Group Segment', align: 'left' },
                ] as Array<{ key: SortField; label: string; align: 'left' | 'right' }>
              ).map((col) => {
                const isFrozenId = col.key === 'customerId';
                const isFrozenName = col.key === 'customerName';
                const stickyHeaderClass = isFrozenId
                  ? 'sticky top-0 left-0 z-30 w-[124px] min-w-[124px] max-w-[124px] border-b border-r border-[#E8E2CC] dark:border-slate-700'
                  : isFrozenName
                    ? 'sticky top-0 left-[124px] z-30 w-[210px] min-w-[210px] max-w-[210px] border-b border-r border-[#DED5B8] dark:border-slate-700 shadow-[4px_0_8px_-4px_rgba(0,0,0,0.22)]'
                    : 'sticky top-0 z-20 border-b border-[#E8E2CC] dark:border-slate-700';

                return (
                  <th
                    key={col.key}
                    className={`px-3 py-2.5 font-bold whitespace-nowrap bg-[#FAF5E4] dark:bg-slate-800 ${stickyHeaderClass}`}
                  >
                    <button
                      type="button"
                      onClick={() => handleSort(col.key)}
                      className={`inline-flex items-center gap-1 hover:text-[#7A6A22] dark:hover:text-indigo-300 transition-colors ${
                        col.align === 'right' ? 'ml-auto flex-row-reverse' : ''
                      }`}
                    >
                      <span>{col.label}</span>
                      {renderSortIcon(col.key)}
                    </button>
                  </th>
                );
              })}
              <th className="sticky top-0 z-20 px-3 py-2.5 font-bold text-center whitespace-nowrap bg-[#FAF5E4] dark:bg-slate-800 border-b border-[#E8E2CC] dark:border-slate-700">
                Aksi
              </th>
            </tr>
          </thead>
          <tbody>
            {paginatedMembers.length === 0 ? (
              <tr>
                <td
                  colSpan={12}
                  className="px-4 py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                >
                  Tidak ada member yang cocok dengan filter atau kata kunci pencarian saat ini.
                </td>
              </tr>
            ) : (
              paginatedMembers.map((m) => {
                const segMeta = resolveSegmentMeta(m.segment, masterSegments, m.segmentColorHex);
                return (
                  <tr
                    key={m.customerId}
                    className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors"
                  >
                    <td className="sticky left-0 z-10 w-[124px] min-w-[124px] max-w-[124px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap truncate">
                      {m.customerId}
                    </td>
                    <td
                      title={m.customerName}
                      className="sticky left-[124px] z-10 w-[210px] min-w-[210px] max-w-[210px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#DED5B8] dark:border-slate-700 shadow-[4px_0_8px_-4px_rgba(0,0,0,0.16)] px-3 py-2.5 font-semibold text-[#5C4E0E] dark:text-white whitespace-nowrap"
                    >
                      <div className="truncate">{m.customerName}</div>
                      <div className="text-[10px] font-normal text-[#7A6A22] dark:text-slate-400 truncate">
                        {m.sensitivity}
                      </div>
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 text-[#7A6A22] dark:text-slate-300 whitespace-nowrap">
                      {m.site}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                      {formatDateID(m.registerDateISO)}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-right font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap">
                      {m.totalPoints.toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-right font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap">
                      {m.frequency}x
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-right font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
                      {Math.round(m.totalQty).toLocaleString('id-ID')}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-right font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      {formatIDR(m.monetary)}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-right text-[#7A6A22] dark:text-slate-300 whitespace-nowrap">
                      {m.discountRatioPct.toFixed(1)}%
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                      {m.lastTransactionISO ? formatDateID(m.lastTransactionISO) : '-'}
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 whitespace-nowrap">
                      <span
                        className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md border text-[11px] font-semibold"
                        style={{
                          borderColor: `${segMeta.colorHex}55`,
                          backgroundColor: `${segMeta.colorHex}18`,
                          color: segMeta.colorHex,
                        }}
                      >
                        <span
                          className="w-1.5 h-1.5 rounded-full shrink-0"
                          style={{ backgroundColor: segMeta.colorHex }}
                        />
                        {segMeta.label}
                      </span>
                    </td>
                    <td className="border-b border-[#EFE9D4] dark:border-slate-800 px-3 py-2.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => setSelectedMember(m)}
                        className="px-2.5 py-1.5 rounded-lg bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-indigo-950/60 dark:hover:bg-[#F9A602] text-[#5C4E0E] dark:text-indigo-200 dark:hover:text-white border border-[#E8E2CC] dark:border-indigo-800/60 text-[11px] font-semibold transition-colors whitespace-nowrap"
                      >
                        Detail &amp; Campaign
                      </button>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      <TablePagination
        currentPage={currentPage}
        totalItems={searchedAndSortedMembers.length}
        pageSize={PAGE_SIZE}
        onPageChange={setCurrentPage}
        unitLabel="member"
      />
    </section>
  );

  const memberSlides: ReportSlideItem[] = [
    {
      id: 'cont-mbr',
      title: `Cont. MBR Terhadap STD & NS (${executiveTables.currMonthShortLabel})`,
      subtitle: 'Kontribusi Existing Member, New Member, dan Non Member per outlet',
      content: <ReportMemberExecutiveTables {...execHandlers} visibleSection="cont-mbr" />,
    },
    {
      id: 'growth-new-mbr-ot',
      title: `Pertumbuhan New Member / OT (${executiveTables.currMonthShortLabel})`,
      subtitle: 'Perbandingan STD Growth, New Member Growth, dan pencapaian target harian per outlet',
      content: <ReportMemberExecutiveTables {...execHandlers} visibleSection="new-mbr-ot" />,
    },
    {
      id: 'growth-new-mbr-voucher',
      title: 'Pertumbuhan New Member by Voucher',
      subtitle: 'Performa 1st & 2nd transaction member baru, APC, NS New MBR, SPD, dan CR Voucher',
      content: <ReportMemberExecutiveTables {...execHandlers} visibleSection="new-mbr-voucher" />,
    },
    {
      id: 'freq-repeat',
      title: 'Frekuensi Belanja & Repeat Rate',
      subtitle: 'Cohort 3 bulan terakhir (Existing vs New Member) dan tren Repeat Rate bulanan',
      content: <ReportMemberExecutiveTables {...execHandlers} visibleSection="freq-repeat" />,
    },
    {
      id: 'freq-mom',
      title: `Perbandingan Frekuensi Belanja & APC (${executiveTables.prevMonthShortLabel} vs ${executiveTables.currMonthShortLabel})`,
      subtitle: 'Distribusi frekuensi belanja member dan pertumbuhan MoM per kelompok',
      content: <ReportMemberExecutiveTables {...execHandlers} visibleSection="freq-mom" />,
    },
    {
      id: 'member-kpis',
      title: 'KPI Utama Membership & RFM',
      subtitle: 'Kontribusi penjualan member, Active Member Rate, ABS, Akuisisi Baru, dan Poin',
      content: kpiCardsContent,
    },
    {
      id: 'member-charts',
      title: 'Visualisasi Analisa Member',
      subtitle: 'Segmentasi RFM, tren penjualan member, top department/family, dan sensitivitas diskon',
      content: chartsGridContent,
    },
    {
      id: 'member-recommendations',
      title: 'Rekomendasi Program Marketing',
      subtitle: 'Rencana aksi campaign berbasis poin, recency, dan peluang akuisisi member',
      content: recommendationsContent,
    },
    {
      id: 'member-table',
      title: 'Daftar Detail Member & Aksi Campaign',
      subtitle: `${searchedAndSortedMembers.length.toLocaleString('id-ID')} profil member sesuai filter aktif`,
      content: memberDetailTableContent,
    },
  ];

  return (
    <div className="space-y-5">
      {/* Simple & Professional Page Header */}
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Report Member
          </h1>
          <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Analisa kontribusi member, segmentasi RFM, sensitivitas promo, &amp; retensi pelanggan
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <TableRefreshButton />
          <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
          <button
            type="button"
            onClick={handleExportXLSX}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export Excel
          </button>
          <button
            type="button"
            onClick={handleExportCSV}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export CSV
          </button>
        </div>
      </div>

      {/* Filter Bar */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
        <div className="flex flex-col xl:flex-row xl:items-end justify-between gap-3">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-[1.1fr_1.15fr_1.15fr_auto] gap-3 flex-1 items-end">
            {/* 1. Multi-select TOKO (Checkbox + OK / Batal) */}
            <div>
              <label className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1.5">
                <Store className="w-3.5 h-3.5" />
                Toko
              </label>
              <MultiSelectCheckboxPopover
                title="Filter Toko"
                placeholderAll="Semua Toko"
                searchPlaceholder="Cari nama toko..."
                icon={<Store className="w-3.5 h-3.5 shrink-0 text-[#7A6A22] dark:text-indigo-400" />}
                options={analytics.availableSites.map((site) => ({
                  value: site,
                  label: site,
                }))}
                selectedValues={selectedSites}
                onApply={setSelectedSites}
              />
            </div>

            {/* 2. Single PERIODE Button (1 Window Date Range + OK / Batal) */}
            <div className="relative" ref={periodPopoverRef}>
              <label className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1.5">
                <Calendar className="w-3.5 h-3.5" />
                Periode
              </label>
              <button
                type="button"
                onClick={() =>
                  showPeriodPopover ? setShowPeriodPopover(false) : openPeriodPopover()
                }
                className="w-full flex items-center justify-between gap-2 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700/80 text-xs font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors"
              >
                <span className="inline-flex items-center gap-1.5 min-w-0 truncate">
                  <Calendar className="w-3.5 h-3.5 shrink-0 text-[#7A6A22] dark:text-indigo-400" />
                  <span className="truncate">
                    {formatCompactDateRangeLabel(startDateISO, endDateISO)}
                  </span>
                </span>
                <ChevronDown
                  className={`w-3.5 h-3.5 shrink-0 opacity-70 transition-transform ${
                    showPeriodPopover ? 'rotate-180' : ''
                  }`}
                />
              </button>

              {showPeriodPopover && (
                <div className="absolute left-0 top-full mt-1.5 z-50 w-80 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden">
                  <div className="flex items-center justify-between px-3.5 py-2.5 border-b border-[#EFE9D4] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/70">
                    <span className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                      Pilih Periode Analisa
                    </span>
                    <button
                      type="button"
                      onClick={() => setShowPeriodPopover(false)}
                      className="p-0.5 rounded text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>

                  <div className="p-3.5 grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
                        Tanggal Mulai
                      </label>
                      <input
                        type="date"
                        value={draftStartISO}
                        onChange={(e) => setDraftStartISO(e.target.value)}
                        className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1">
                        Tanggal Akhir
                      </label>
                      <input
                        type="date"
                        value={draftEndISO}
                        onChange={(e) => setDraftEndISO(e.target.value)}
                        className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
                      />
                    </div>
                  </div>

                  <div className="flex items-center justify-end gap-2 px-3.5 py-2.5 border-t border-[#EFE9D4] dark:border-slate-800 bg-[#FAF5E4]/40 dark:bg-slate-900">
                    <button
                      type="button"
                      onClick={() => setShowPeriodPopover(false)}
                      className="px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 transition-colors"
                    >
                      Batal
                    </button>
                    <button
                      type="button"
                      onClick={applyPeriodPopover}
                      className="px-4 py-1.5 rounded-lg bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                    >
                      OK
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* 3. Multi-select SEGMEN RFM (Checkbox + OK / Batal) */}
            <div>
              <label className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 mb-1.5">
                <Filter className="w-3.5 h-3.5" />
                Segmen RFM
              </label>
              <MultiSelectCheckboxPopover
                title="Filter Segmen RFM"
                placeholderAll="Semua Segmen"
                searchPlaceholder="Cari segmen..."
                icon={<Filter className="w-3.5 h-3.5 shrink-0 text-[#7A6A22] dark:text-indigo-400" />}
                options={analytics.rfmBreakdown.map((seg) => ({
                  value: seg.segment,
                  label: seg.label,
                  count: seg.count,
                  colorHex: seg.colorHex,
                }))}
                selectedValues={selectedSegments}
                onApply={setSelectedSegments}
              />
            </div>

            {/* 4. Tombol Master Segment tepat di sebelah kanan tombol Segmen RFM */}
            <div className="flex items-end gap-2">
              <button
                type="button"
                onClick={openMasterSegmentModal}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-indigo-300 dark:border-indigo-700 bg-indigo-50 hover:bg-indigo-100 dark:bg-indigo-950/60 dark:hover:bg-indigo-900/70 text-xs font-semibold text-indigo-800 dark:text-indigo-200 transition-colors whitespace-nowrap"
                title="Atur kriteria otomatis Group Segment (Frekuensi / Bulan / Tahun, Total Qty, Net Sales)"
              >
                <SlidersHorizontal className="w-3.5 h-3.5" />
                Master Segment ({masterSegments.length})
              </button>

              <button
                type="button"
                onClick={handleResetFilters}
                className="inline-flex items-center gap-1 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset
              </button>
            </div>
          </div>
        </div>
      </div>

      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="Report Member"
        reportSubtitle={`Toko: ${siteFilterSummaryText} · Periode ${formatDateID(startDateISO)} — ${formatDateID(endDateISO)}`}
        presentationSlides={memberSlides}
      >
        {/* 3-Month + LY Membership Summary Comparison Table */}
        <CrmPeriodComparisonTable
          title="Perbandingan Tren 3 Bulan & LY — Performa Membership"
          subtitle={`Pembanding pertumbuhan bulanan (${memberCompPeriods.m2Label} → ${memberCompPeriods.m1Label} → ${memberCompPeriods.currLabel}) dan tahun lalu (${memberCompPeriods.lyLabel}) · ${siteFilterSummaryText}`}
          periods={memberCompPeriods}
          rows={memberPeriodComparison.rows}
        />

        {/* 4 New Executive Member Report Tables (Positioned immediately after Filter Bar) */}
        <ReportMemberExecutiveTables {...execHandlers} />

        {/* Existing Reports Moved Below (5 KPI Cards, 4 Charts, Recommendations, Member Table) */}
        {kpiCardsContent}
        {chartsGridContent}
        {recommendationsContent}
        {memberDetailTableContent}
      </ReportSlideDeck>

      <ReportMemberModal
        member={selectedMember}
        onClose={() => setSelectedMember(null)}
        onNotify={(msg, type = 'info') => pushToast(msg, type)}
      />

      {/* Modal Master Segment (Tabel Kriteria Segmentasi Otomatis per Member) */}
      {showMasterSegmentModal && (
        <div
          className="fixed inset-0 z-[100] bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl">
            <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/80 dark:bg-slate-900 flex items-start justify-between gap-3">
              <div>
                <div className="flex items-center gap-2">
                  <SlidersHorizontal className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
                  <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                    Master Segment Member
                  </h3>
                </div>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                  Atur kriteria <strong>Group Segment</strong> berdasarkan Frekuensi Belanja
                  (per Bulan atau per Tahun), Total Qty Belanja, dan Net Sales Belanja. Urutan
                  baris paling atas menjadi prioritas evaluasi tertinggi dan diterapkan otomatis
                  ke setiap member.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowMasterSegmentModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-3">
              <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100">
                      <th className="px-2.5 py-2.5 text-center border-b border-[#E8E2CC] dark:border-slate-700 w-14">
                        Prioritas
                      </th>
                      <th className="px-3 py-2.5 text-left border-b border-[#E8E2CC] dark:border-slate-700 min-w-[180px]">
                        Group Segment
                      </th>
                      <th className="px-3 py-2.5 text-left border-b border-[#E8E2CC] dark:border-slate-700 min-w-[185px]">
                        Frekuensi Belanja (/ Bln / Thn)
                      </th>
                      <th className="px-3 py-2.5 text-right border-b border-[#E8E2CC] dark:border-slate-700 min-w-[130px]">
                        Total Qty Belanja (≥)
                      </th>
                      <th className="px-3 py-2.5 text-right border-b border-[#E8E2CC] dark:border-slate-700 min-w-[165px]">
                        Net Sales Belanja (≥ Rp)
                      </th>
                      <th className="px-2.5 py-2.5 text-center border-b border-[#E8E2CC] dark:border-slate-700 w-16">
                        Aksi
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                    {draftSegments.map((rule, idx) => (
                      <tr
                        key={rule.id}
                        className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40"
                      >
                        <td className="px-2 py-2 text-center">
                          <div className="inline-flex items-center gap-0.5">
                            <button
                              type="button"
                              disabled={idx === 0}
                              onClick={() =>
                                setDraftSegments((prev) => {
                                  const next = [...prev];
                                  [next[idx - 1], next[idx]] = [next[idx], next[idx - 1]];
                                  return next;
                                })
                              }
                              className="p-1 rounded hover:bg-[#FAF5E4] dark:hover:bg-slate-700 disabled:opacity-30"
                              title="Naikkan prioritas"
                            >
                              <ArrowUp className="w-3 h-3" />
                            </button>
                            <button
                              type="button"
                              disabled={idx === draftSegments.length - 1}
                              onClick={() =>
                                setDraftSegments((prev) => {
                                  const next = [...prev];
                                  [next[idx], next[idx + 1]] = [next[idx + 1], next[idx]];
                                  return next;
                                })
                              }
                              className="p-1 rounded hover:bg-[#FAF5E4] dark:hover:bg-slate-700 disabled:opacity-30"
                              title="Turunkan prioritas"
                            >
                              <ArrowDown className="w-3 h-3" />
                            </button>
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <div className="flex items-center gap-2">
                            <input
                              type="color"
                              value={rule.colorHex}
                              onChange={(e) =>
                                setDraftSegments((prev) =>
                                  prev.map((r, i) =>
                                    i === idx ? { ...r, colorHex: e.target.value } : r
                                  )
                                )
                              }
                              className="w-6 h-6 rounded border-0 bg-transparent cursor-pointer shrink-0"
                              title="Warna badge segment"
                            />
                            <input
                              type="text"
                              value={rule.groupSegment}
                              onChange={(e) =>
                                setDraftSegments((prev) =>
                                  prev.map((r, i) =>
                                    i === idx ? { ...r, groupSegment: e.target.value } : r
                                  )
                                )
                              }
                              placeholder="Nama Group Segment..."
                              className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-white outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
                            />
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <div className="flex items-center gap-1.5">
                            <span className="text-[11px] font-bold text-[#7A6A22] dark:text-slate-400">
                              ≥
                            </span>
                            <input
                              type="number"
                              min={0}
                              step="0.5"
                              value={rule.minFrequency}
                              onChange={(e) =>
                                setDraftSegments((prev) =>
                                  prev.map((r, i) =>
                                    i === idx
                                      ? { ...r, minFrequency: Math.max(0, Number(e.target.value) || 0) }
                                      : r
                                  )
                                )
                              }
                              className="w-16 px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-white outline-none"
                            />
                            <select
                              value={rule.freqPeriod}
                              onChange={(e) =>
                                setDraftSegments((prev) =>
                                  prev.map((r, i) =>
                                    i === idx
                                      ? { ...r, freqPeriod: e.target.value as SegmentFreqPeriod }
                                      : r
                                  )
                                )
                              }
                              className="px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 outline-none"
                            >
                              <option value="month">/ Bulan</option>
                              <option value="year">/ Tahun</option>
                            </select>
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            min={0}
                            value={rule.minTotalQty}
                            onChange={(e) =>
                              setDraftSegments((prev) =>
                                prev.map((r, i) =>
                                  i === idx
                                    ? { ...r, minTotalQty: Math.max(0, Number(e.target.value) || 0) }
                                    : r
                                )
                              )
                            }
                            className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-white outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            min={0}
                            step={50000}
                            value={rule.minNetSales}
                            onChange={(e) =>
                              setDraftSegments((prev) =>
                                prev.map((r, i) =>
                                  i === idx
                                    ? { ...r, minNetSales: Math.max(0, Number(e.target.value) || 0) }
                                    : r
                                )
                              )
                            }
                            className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-white outline-none"
                          />
                        </td>
                        <td className="px-2.5 py-2 text-center">
                          <button
                            type="button"
                            disabled={draftSegments.length <= 1}
                            onClick={() =>
                              setDraftSegments((prev) => prev.filter((_, i) => i !== idx))
                            }
                            className="p-1.5 rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/50 disabled:opacity-30 transition-colors"
                            title="Hapus baris segment"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() =>
                      setDraftSegments((prev) => [
                        ...prev,
                        {
                          id: `seg-${Date.now()}`,
                          groupSegment: `Segment Baru ${prev.length + 1}`,
                          minFrequency: 1,
                          freqPeriod: 'month',
                          minTotalQty: 1,
                          minNetSales: 100_000,
                          colorHex:
                            SEGMENT_COLOR_PALETTE[prev.length % SEGMENT_COLOR_PALETTE.length],
                        },
                      ])
                    }
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Tambah Group Segment
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setDraftSegments(DEFAULT_MASTER_SEGMENT_RULES.map((r) => ({ ...r })))
                    }
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Reset Default
                  </button>
                </div>

                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Tip: Baris dengan nilai <code>0</code> semua berfungsi sebagai segmen fallback /
                  0 transaksi.
                </p>
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/40 dark:bg-slate-900 flex items-center justify-end gap-2">
              <button
                type="button"
                disabled={isSavingSegments}
                onClick={() => setShowMasterSegmentModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={isSavingSegments}
                onClick={() => void handleSaveMasterSegments()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 disabled:opacity-50 text-white text-xs font-semibold"
              >
                <Save className="w-3.5 h-3.5" />
                {isSavingSegments ? 'Menyimpan...' : 'Simpan & Terapkan ke Member'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
