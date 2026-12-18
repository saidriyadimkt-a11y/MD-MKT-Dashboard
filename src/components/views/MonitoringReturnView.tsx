import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowUpDown,
  BarChart3,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Clock,
  FileSpreadsheet,
  Filter,
  Layers,
  PackageX,
  RotateCcw,
  Search,
  Trash2,
  TrendingUp,
  Upload,
  Users,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  RETURN_MONITORING_UPDATED_EVENT,
  ReturnMonitoringStoreData,
  ReturnRecord,
  ReturnStatusGroup,
  classifyReturnStatusGroup,
  hydrateReturnMonitoringFromApi,
  isReturnMusnah,
  isSlaOverdue,
  parseReturnExcelBuffer,
  readReturnMonitoringStore,
  writeReturnMonitoringStore,
} from '../../utils/returnMonitoringStorage';
import { formatDateID } from '../../utils/formatters';
import { getTodayISO } from '../../utils/currentDate';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { ExcelFilterPopover, ExcelFilterOption } from '../common/ExcelFilterPopover';
import {
  ExcelHeaderFilter,
  ExcelSortState,
  FREEZE_TD_LEFT,
  FREEZE_TD_LEFT_EDGE,
  FREEZE_TH_BASE,
  FREEZE_TH_CORNER_LEFT,
  FreezeTableContainer,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';

const EMPTY_DATE_TOKEN = '__EMPTY_DATE__';
type ReturnFilterKey = 'year' | 'month' | 'origin' | 'supplier' | 'issue' | 'status' | 'pic' | 'sla';
type DetailColKey =
  | 'entryDateISO'
  | 'itemCode'
  | 'itemName'
  | 'itemOrigin'
  | 'supplier'
  | 'qty'
  | 'hpp'
  | 'rpReturn'
  | 'issue'
  | 'detailIssue'
  | 'roNumber'
  | 'planReturnDate'
  | 'actualReturnDate'
  | 'status'
  | 'currentPic'
  | 'agingDays'
  | 'sla'
  | 'notes';

function formatDisplayDate(val: string): string {
  if (!val) return '-';
  if (/^\d{4}-\d{2}-\d{2}$/.test(val)) return formatDateID(val);
  return val;
}

function formatFilterPillLabel(
  prefix: string,
  selected: string[],
  options: ExcelFilterOption[]
): string {
  if (selected.length === 0) return `${prefix}: Semua`;
  if (selected.length === 1) {
    const found = options.find((o) => o.value === selected[0]);
    return `${prefix}: ${found?.label ?? selected[0]}`;
  }
  return `${prefix} (${selected.length})`;
}

interface EnrichedReturnRecord extends ReturnRecord {
  hpp: number;
  hasHpp: boolean;
  rpReturn: number;
  statusGroup: ReturnStatusGroup;
  isMusnah: boolean;
  overdue: boolean;
}

const MONTH_NAMES = [
  { value: '01', label: 'Januari', short: 'Jan' },
  { value: '02', label: 'Februari', short: 'Feb' },
  { value: '03', label: 'Maret', short: 'Mar' },
  { value: '04', label: 'April', short: 'Apr' },
  { value: '05', label: 'Mei', short: 'Mei' },
  { value: '06', label: 'Juni', short: 'Jun' },
  { value: '07', label: 'Juli', short: 'Jul' },
  { value: '08', label: 'Agustus', short: 'Ags' },
  { value: '09', label: 'September', short: 'Sep' },
  { value: '10', label: 'Oktober', short: 'Okt' },
  { value: '11', label: 'November', short: 'Nov' },
  { value: '12', label: 'Desember', short: 'Des' },
];

function formatCommaInt(value: number): string {
  return Math.round(Number(value) || 0).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function formatWholeIDR(value: number): string {
  const rounded = Math.round(Number(value) || 0);
  if (rounded < 0) {
    return `-Rp ${Math.abs(rounded).toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
  }
  return `Rp ${rounded.toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
}

function formatShortIDR(value: number): string {
  const v = Math.abs(Number(value) || 0);
  if (v === 0) return '-';
  const sign = value < 0 ? '-' : '';
  if (v >= 1_000_000_000) return `${sign}${(v / 1_000_000_000).toFixed(1)}M`;
  if (v >= 1_000_000) return `${sign}${(v / 1_000_000).toFixed(1)}Jt`;
  if (v >= 1_000) return `${sign}${Math.round(v / 1_000)}rb`;
  return `${sign}${Math.round(v)}`;
}

function formatPct(value: number): string {
  return `${(Number(value) || 0).toFixed(2)}%`;
}

function getGroupBadgeMeta(group: ReturnStatusGroup, musnah: boolean) {
  if (musnah) {
    return {
      label: 'Release · Musnah',
      cls: 'bg-slate-200 text-slate-900 border-slate-300 dark:bg-slate-800 dark:text-slate-200 dark:border-slate-600',
    };
  }
  switch (group) {
    case 'release':
      return {
        label: 'Sudah Release',
        cls: 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700/70',
      };
    case 'process':
      return {
        label: 'Masih Proses',
        cls: 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70',
      };
    case 'pending':
      return {
        label: 'Belum Diproses',
        cls: 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700/70',
      };
  }
}

export const MonitoringReturnView: React.FC = () => {
  const { products, dailyPerfRecords, transactions, pushToast } = useRetailStore();
  const todayISO = useMemo(() => getTodayISO(), []);
  const importInputRef = useRef<HTMLInputElement | null>(null);

  const [store, setStore] = useState<ReturnMonitoringStoreData>(() => readReturnMonitoringStore());
  const [isImporting, setIsImporting] = useState(false);

  // Global Filters (Excel Multi-Select Popovers: empty array = Semua)
  const [selectedYears, setSelectedYears] = useState<string[]>([]);
  const [selectedMonths, setSelectedMonths] = useState<string[]>([]);
  const [selectedOrigins, setSelectedOrigins] = useState<string[]>([]);
  const [selectedSuppliers, setSelectedSuppliers] = useState<string[]>([]);
  const [selectedIssues, setSelectedIssues] = useState<string[]>([]);
  const [selectedStatuses, setSelectedStatuses] = useState<string[]>([]);
  const [selectedPics, setSelectedPics] = useState<string[]>([]);
  const [openFilterKey, setOpenFilterKey] = useState<ReturnFilterKey | null>(null);

  // Tab 2 (Supplier) sorting, column filter & Expand/Collapse tree (Supplier -> Item -> Issue)
  const [supSortKey, setSupSortKey] = useState<'supplier' | 'rpReturn' | 'qty' | 'cases' | 'avgAging'>('rpReturn');
  const [supSortDir, setSupSortDir] = useState<'asc' | 'desc'>('desc');
  const [supTreeFilterValues, setSupTreeFilterValues] = useState<string[]>([]);
  const [expandedSuppliers, setExpandedSuppliers] = useState<Set<string>>(() => new Set());
  const [expandedSupplierItems, setExpandedSupplierItems] = useState<Set<string>>(() => new Set());

  // Tab 4 (Detail) local search, SLA filter, per-column Excel filter & sort, pagination
  const [detailSearch, setDetailSearch] = useState('');
  const [selectedSlas, setSelectedSlas] = useState<string[]>([]);
  const [detailSort, setDetailSort] = useState<ExcelSortState>({ col: 'agingDays', dir: 'desc' });
  const [detailColFilters, setDetailColFilters] = useState<Partial<Record<DetailColKey, string[]>>>({});
  const [detailPage, setDetailPage] = useState(1);
  const [detailPageSize, setDetailPageSize] = useState(25);

  // Delete per period modal
  const [deleteModalOpen, setDeleteModalOpen] = useState(false);
  const [delPeriod, setDelPeriod] = useState<string>('all');

  useEffect(() => {
    setStore(readReturnMonitoringStore());
    void hydrateReturnMonitoringFromApi().then((loaded) => setStore(loaded));
    const onUpdated = () => setStore(readReturnMonitoringStore());
    window.addEventListener(RETURN_MONITORING_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(RETURN_MONITORING_UPDATED_EVENT, onUpdated);
  }, []);

  // Build HPP lookup map from Master Produk / Master Harga
  const productHppLookup = useMemo(() => {
    const map = new Map<string, { costPrice: number; dailyCostByDate?: Record<string, number> }>();
    for (const p of products) {
      const code = String(p.itemCode || '').trim();
      const sku = String(p.sku || '').trim();
      const entry = {
        costPrice: Number(p.costPrice) || 0,
        dailyCostByDate: p.dailyCostByDate,
      };
      if (code) map.set(code, entry);
      if (sku && !map.has(sku)) map.set(sku, entry);
    }
    return map;
  }, [products]);

  // Build Monthly Net Sales (NS DPP) lookup map from Master > Sales
  const monthlyNsLookup = useMemo(() => {
    const perfByMonth = new Map<string, number>();
    for (const r of dailyPerfRecords) {
      if (!r.dateISO || r.dateISO.length < 7) continue;
      const ym = r.dateISO.slice(0, 7);
      perfByMonth.set(ym, (perfByMonth.get(ym) ?? 0) + (Number(r.spdActual) || 0));
    }
    const txByMonth = new Map<string, number>();
    for (const tx of transactions) {
      if (tx.status === 'Retur') continue;
      if (!tx.dateISO || tx.dateISO.length < 7) continue;
      const ym = tx.dateISO.slice(0, 7);
      txByMonth.set(ym, (txByMonth.get(ym) ?? 0) + (Number(tx.totalDpp) || 0));
    }

    const merged = new Map<string, number>();
    const allMonths = new Set<string>([...perfByMonth.keys(), ...txByMonth.keys()]);
    for (const ym of allMonths) {
      const pVal = perfByMonth.get(ym) ?? 0;
      const tVal = txByMonth.get(ym) ?? 0;
      merged.set(ym, pVal > 0 ? pVal : tVal);
    }
    return merged;
  }, [dailyPerfRecords, transactions]);

  // Enrich all return records with HPP, Rp Return, Status Group
  const enrichedRecords = useMemo<EnrichedReturnRecord[]>(() => {
    return store.records.map((rec) => {
      const key = String(rec.itemCode || '').trim();
      const prod = productHppLookup.get(key);
      let hpp = 0;
      if (prod) {
        if (prod.dailyCostByDate && rec.entryDateISO && prod.dailyCostByDate[rec.entryDateISO] > 0) {
          hpp = prod.dailyCostByDate[rec.entryDateISO];
        } else if (prod.dailyCostByDate) {
          const dates = Object.keys(prod.dailyCostByDate).sort();
          for (let i = dates.length - 1; i >= 0; i--) {
            if (prod.dailyCostByDate[dates[i]] > 0) {
              hpp = prod.dailyCostByDate[dates[i]];
              break;
            }
          }
        }
        if (hpp <= 0 && prod.costPrice > 0) {
          hpp = prod.costPrice;
        }
      }
      const hasHpp = hpp > 0;
      const rpReturn = Math.round(rec.qty * hpp);
      const statusGroup = classifyReturnStatusGroup(rec.status);
      const musnah = isReturnMusnah(rec.status, rec.roNumber, rec.actualReturnDate);
      const overdue = isSlaOverdue(rec.sla);
      const safeAgingDays =
        !rec.entryDateISO && rec.agingDays > 30000 ? 0 : Math.max(0, Math.round(rec.agingDays || 0));
      return {
        ...rec,
        agingDays: safeAgingDays,
        hpp,
        hasHpp,
        rpReturn,
        statusGroup,
        isMusnah: musnah,
        overdue,
      };
    });
  }, [store.records, productHppLookup]);

  // Global filter options with live item counts (Excel Popover format)
  const filterOptions = useMemo(() => {
    const yearCounts = new Map<string, number>();
    const monthCounts = new Map<string, number>();
    const originCounts = new Map<string, number>();
    const supplierCounts = new Map<string, number>();
    const issueCounts = new Map<string, number>();
    const picCounts = new Map<string, number>();
    const periods = new Set<string>();
    let relCount = 0;
    let procCount = 0;
    let pendCount = 0;
    let musnahCount = 0;
    let overdueCount = 0;
    let onSlaCount = 0;

    for (const r of enrichedRecords) {
      const yKey = r.entryDateISO?.length >= 4 ? r.entryDateISO.slice(0, 4) : EMPTY_DATE_TOKEN;
      const mKey = r.entryDateISO?.length >= 7 ? r.entryDateISO.slice(5, 7) : EMPTY_DATE_TOKEN;
      yearCounts.set(yKey, (yearCounts.get(yKey) ?? 0) + 1);
      monthCounts.set(mKey, (monthCounts.get(mKey) ?? 0) + 1);
      if (r.entryDateISO?.length >= 7) periods.add(r.entryDateISO.slice(0, 7));
      if (r.itemOrigin) originCounts.set(r.itemOrigin, (originCounts.get(r.itemOrigin) ?? 0) + 1);
      if (r.supplier) supplierCounts.set(r.supplier, (supplierCounts.get(r.supplier) ?? 0) + 1);
      if (r.issue) issueCounts.set(r.issue, (issueCounts.get(r.issue) ?? 0) + 1);
      if (r.currentPic) picCounts.set(r.currentPic, (picCounts.get(r.currentPic) ?? 0) + 1);
      if (r.statusGroup === 'release') relCount += 1;
      else if (r.statusGroup === 'process') procCount += 1;
      else pendCount += 1;
      if (r.isMusnah) musnahCount += 1;
      if (r.overdue) overdueCount += 1;
      else onSlaCount += 1;
    }

    const yearOpts: ExcelFilterOption[] = Array.from(yearCounts.entries())
      .sort(([a], [b]) => {
        if (a === EMPTY_DATE_TOKEN) return 1;
        if (b === EMPTY_DATE_TOKEN) return -1;
        return b.localeCompare(a);
      })
      .map(([val, cnt]) => ({
        value: val,
        label: val === EMPTY_DATE_TOKEN ? '(Tanpa Tanggal)' : val,
        rightText: cnt,
      }));

    const monthOpts: ExcelFilterOption[] = MONTH_NAMES.map((m) => ({
      value: m.value,
      label: m.label,
      searchText: `${m.label} ${m.short} ${m.value}`,
      rightText: monthCounts.get(m.value) ?? 0,
    }));
    if ((monthCounts.get(EMPTY_DATE_TOKEN) ?? 0) > 0) {
      monthOpts.push({
        value: EMPTY_DATE_TOKEN,
        label: '(Tanpa Tanggal)',
        rightText: monthCounts.get(EMPTY_DATE_TOKEN) ?? 0,
      });
    }

    const toSortedOpts = (map: Map<string, number>): ExcelFilterOption[] =>
      Array.from(map.entries())
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([val, cnt]) => ({ value: val, label: val, rightText: cnt }));

    const statusOpts: ExcelFilterOption[] = [
      { value: 'release', label: 'Sudah Release', rightText: relCount },
      { value: 'process', label: 'Masih Proses', rightText: procCount },
      { value: 'pending', label: 'Belum Diproses', rightText: pendCount },
      { value: 'musnah', label: 'Musnah', rightText: musnahCount },
    ];

    const slaOpts: ExcelFilterOption[] = [
      { value: 'onsla', label: 'On SLA / Sesuai Jadwal', rightText: onSlaCount },
      { value: 'overdue', label: 'Overdue / Lewat Waktu', rightText: overdueCount },
    ];

    return {
      years: yearOpts,
      months: monthOpts,
      origins: toSortedOpts(originCounts),
      suppliers: toSortedOpts(supplierCounts),
      issues: toSortedOpts(issueCounts),
      statuses: statusOpts,
      pics: toSortedOpts(picCounts),
      slas: slaOpts,
      periods: Array.from(periods).sort().reverse(),
    };
  }, [enrichedRecords]);

  const hasActiveTopFilters =
    selectedYears.length > 0 ||
    selectedMonths.length > 0 ||
    selectedOrigins.length > 0 ||
    selectedStatuses.length > 0;

  const hasActiveSupplierFilters =
    selectedSuppliers.length > 0 ||
    selectedIssues.length > 0 ||
    selectedPics.length > 0 ||
    supTreeFilterValues.length > 0;

  const resetTopFilters = () => {
    setSelectedYears([]);
    setSelectedMonths([]);
    setSelectedOrigins([]);
    setSelectedStatuses([]);
    setDetailPage(1);
    setOpenFilterKey(null);
  };

  const resetSupplierFilters = () => {
    setSelectedSuppliers([]);
    setSelectedIssues([]);
    setSelectedPics([]);
    setSupTreeFilterValues([]);
    setDetailPage(1);
    setOpenFilterKey(null);
  };

  const resetAllGlobalFilters = () => {
    setSelectedYears([]);
    setSelectedMonths([]);
    setSelectedOrigins([]);
    setSelectedSuppliers([]);
    setSelectedIssues([]);
    setSelectedStatuses([]);
    setSelectedPics([]);
    setSupTreeFilterValues([]);
    setDetailColFilters({});
    setDetailPage(1);
    setOpenFilterKey(null);
  };

  // Filtered records (Multi-Select Sets)
  const filteredRecords = useMemo(() => {
    const yearSet = selectedYears.length > 0 ? new Set(selectedYears) : null;
    const monthSet = selectedMonths.length > 0 ? new Set(selectedMonths) : null;
    const originSet = selectedOrigins.length > 0 ? new Set(selectedOrigins) : null;
    const supplierSet = selectedSuppliers.length > 0 ? new Set(selectedSuppliers) : null;
    const issueSet = selectedIssues.length > 0 ? new Set(selectedIssues) : null;
    const statusSet = selectedStatuses.length > 0 ? new Set(selectedStatuses) : null;
    const picSet = selectedPics.length > 0 ? new Set(selectedPics) : null;

    return enrichedRecords.filter((r) => {
      if (yearSet) {
        const yKey = r.entryDateISO?.length >= 4 ? r.entryDateISO.slice(0, 4) : EMPTY_DATE_TOKEN;
        if (!yearSet.has(yKey)) return false;
      }
      if (monthSet) {
        const mKey = r.entryDateISO?.length >= 7 ? r.entryDateISO.slice(5, 7) : EMPTY_DATE_TOKEN;
        if (!monthSet.has(mKey)) return false;
      }
      if (originSet && !originSet.has(r.itemOrigin)) return false;
      if (supplierSet && !supplierSet.has(r.supplier)) return false;
      if (issueSet && !issueSet.has(r.issue)) return false;
      if (picSet && !picSet.has(r.currentPic)) return false;
      if (statusSet) {
        const matchGroup = statusSet.has(r.statusGroup);
        const matchMusnah = statusSet.has('musnah') && r.isMusnah;
        if (!matchGroup && !matchMusnah) return false;
      }
      return true;
    });
  }, [
    enrichedRecords,
    selectedYears,
    selectedMonths,
    selectedOrigins,
    selectedSuppliers,
    selectedIssues,
    selectedStatuses,
    selectedPics,
  ]);

  // Dominant/selected NS reference years (aligned between KPI #3 and Table 1)
  const activeNsYears = useMemo(() => {
    const explicit = selectedYears.filter((y) => /^\d{4}$/.test(y));
    if (explicit.length > 0) return explicit;
    const counts = new Map<string, number>();
    for (const r of filteredRecords) {
      if (r.entryDateISO?.length >= 4) {
        const y = r.entryDateISO.slice(0, 4);
        counts.set(y, (counts.get(y) ?? 0) + 1);
      }
    }
    if (counts.size === 0) return [todayISO.slice(0, 4)];
    const dominant = Array.from(counts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    return [dominant];
  }, [selectedYears, filteredRecords, todayISO]);

  // Active Period NS DPP total
  const activePeriodNs = useMemo(() => {
    const yearSet = new Set(activeNsYears);
    const monthSet =
      selectedMonths.length > 0
        ? new Set(selectedMonths.filter((m) => /^\d{2}$/.test(m)))
        : null;
    let total = 0;
    for (const [ym, ns] of monthlyNsLookup.entries()) {
      const y = ym.slice(0, 4);
      const m = ym.slice(5, 7);
      if (!yearSet.has(y)) continue;
      if (monthSet && !monthSet.has(m)) continue;
      total += ns;
    }
    return total;
  }, [monthlyNsLookup, activeNsYears, selectedMonths]);

  // 6 Summary KPIs
  const kpiSummary = useMemo(() => {
    let totalQty = 0;
    let totalRp = 0;
    let noHppCount = 0;
    let musnahQty = 0;
    let musnahRp = 0;

    let relCases = 0;
    let relQty = 0;
    let relRp = 0;

    let procCases = 0;
    let procQty = 0;
    let procRp = 0;

    let pendCases = 0;
    let pendQty = 0;
    let pendRp = 0;
    let pendAgingSum = 0;

    for (const r of filteredRecords) {
      totalQty += r.qty;
      totalRp += r.rpReturn;
      if (!r.hasHpp) noHppCount += 1;
      if (r.isMusnah) {
        musnahQty += r.qty;
        musnahRp += r.rpReturn;
      }
      if (r.statusGroup === 'release') {
        relCases += 1;
        relQty += r.qty;
        relRp += r.rpReturn;
      } else if (r.statusGroup === 'process') {
        procCases += 1;
        procQty += r.qty;
        procRp += r.rpReturn;
      } else {
        pendCases += 1;
        pendQty += r.qty;
        pendRp += r.rpReturn;
        pendAgingSum += r.agingDays;
      }
    }

    const totalCases = filteredRecords.length;
    const nsRatioPct = activePeriodNs > 0 ? (totalRp / activePeriodNs) * 100 : 0;
    const relPct = totalCases > 0 ? (relCases / totalCases) * 100 : 0;
    const procPct = totalCases > 0 ? (procCases / totalCases) * 100 : 0;
    const pendAvgAging = pendCases > 0 ? Math.round(pendAgingSum / pendCases) : 0;

    return {
      totalCases,
      totalQty,
      totalRp,
      noHppCount,
      musnahQty,
      musnahRp,
      nsRatioPct,
      relCases,
      relQty,
      relRp,
      relPct,
      procCases,
      procQty,
      procRp,
      procPct,
      pendCases,
      pendQty,
      pendRp,
      pendAvgAging,
    };
  }, [filteredRecords, activePeriodNs]);

  // Tab 1: Monthly Recap (Jan - Dec + optional Tanpa Tanggal row so totals match 100%)
  const monthlyRecap = useMemo(() => {
    const computeBucket = (
      monthVal: string,
      label: string,
      short: string,
      ns: number,
      matcher: (r: EnrichedReturnRecord) => boolean
    ) => {
      let cases = 0;
      let qty = 0;
      let rp = 0;
      let relCases = 0;
      let relQty = 0;
      let relRp = 0;
      let procCases = 0;
      let procQty = 0;
      let procRp = 0;
      let pendCases = 0;
      let pendQty = 0;
      let pendRp = 0;
      let musnahQty = 0;
      let musnahRp = 0;

      for (const r of filteredRecords) {
        if (!matcher(r)) continue;
        cases += 1;
        qty += r.qty;
        rp += r.rpReturn;
        if (r.isMusnah) {
          musnahQty += r.qty;
          musnahRp += r.rpReturn;
        }
        if (r.statusGroup === 'release') {
          relCases += 1;
          relQty += r.qty;
          relRp += r.rpReturn;
        } else if (r.statusGroup === 'process') {
          procCases += 1;
          procQty += r.qty;
          procRp += r.rpReturn;
        } else {
          pendCases += 1;
          pendQty += r.qty;
          pendRp += r.rpReturn;
        }
      }

      return {
        monthVal,
        label,
        short,
        cases,
        qty,
        rp,
        ns,
        vsNsPct: ns > 0 ? (rp / ns) * 100 : 0,
        relCases,
        relQty,
        relRp,
        procCases,
        procQty,
        procRp,
        pendCases,
        pendQty,
        pendRp,
        musnahQty,
        musnahRp,
      };
    };

    const chartRows = MONTH_NAMES.map((m) => {
      let ns = 0;
      for (const yr of activeNsYears) {
        ns += monthlyNsLookup.get(`${yr}-${m.value}`) ?? 0;
      }
      return computeBucket(
        m.value,
        m.label,
        m.short,
        ns,
        (r) => r.entryDateISO.length >= 7 && r.entryDateISO.slice(5, 7) === m.value
      );
    });

    const noDateBucket = computeBucket(
      EMPTY_DATE_TOKEN,
      'Tanpa Tanggal',
      '-',
      0,
      (r) => !r.entryDateISO || r.entryDateISO.length < 7
    );

    const rows = noDateBucket.cases > 0 ? [...chartRows, noDateBucket] : chartRows;

    const totals = rows.reduce(
      (acc, r) => ({
        cases: acc.cases + r.cases,
        qty: acc.qty + r.qty,
        rp: acc.rp + r.rp,
        ns: acc.ns + r.ns,
        relCases: acc.relCases + r.relCases,
        relQty: acc.relQty + r.relQty,
        relRp: acc.relRp + r.relRp,
        procCases: acc.procCases + r.procCases,
        procQty: acc.procQty + r.procQty,
        procRp: acc.procRp + r.procRp,
        pendCases: acc.pendCases + r.pendCases,
        pendQty: acc.pendQty + r.pendQty,
        pendRp: acc.pendRp + r.pendRp,
        musnahQty: acc.musnahQty + r.musnahQty,
        musnahRp: acc.musnahRp + r.musnahRp,
      }),
      {
        cases: 0,
        qty: 0,
        rp: 0,
        ns: 0,
        relCases: 0,
        relQty: 0,
        relRp: 0,
        procCases: 0,
        procQty: 0,
        procRp: 0,
        pendCases: 0,
        pendQty: 0,
        pendRp: 0,
        musnahQty: 0,
        musnahRp: 0,
      }
    );

    const maxRp = Math.max(1, ...chartRows.map((r) => r.rp));
    return { rows, chartRows, totals, maxRp };
  }, [filteredRecords, monthlyNsLookup, activeNsYears]);

  const getSupplierTreeFilterOptions = useMemo(
    () => () => {
      const counts = new Map<
        string,
        { supplier: string; itemCode: string; itemName: string; issue: string; details: Set<string>; count: number }
      >();
      for (const r of filteredRecords) {
        const key = `${r.supplier}:::${r.itemCode || '-'}:::${r.itemName || '-'}:::${r.issue}`;
        const prev = counts.get(key);
        if (prev) {
          prev.count += 1;
          if (r.detailIssue) prev.details.add(r.detailIssue);
        } else {
          counts.set(key, {
            supplier: r.supplier,
            itemCode: r.itemCode || '-',
            itemName: r.itemName || r.itemCode || '-',
            issue: r.issue,
            details: new Set(r.detailIssue ? [r.detailIssue] : []),
            count: 1,
          });
        }
      }
      return Array.from(counts.entries())
        .map(([value, info]) => ({
          value,
          label: `${info.supplier} — ${info.itemName}`,
          subLabel: `${info.itemCode} · ${info.issue}`,
          rightText: info.count,
          searchText: `${info.supplier} ${info.itemCode} ${info.itemName} ${info.issue} ${Array.from(info.details).join(' ')}`,
        }))
        .sort((a, b) => a.label.localeCompare(b.label, 'id'));
    },
    [filteredRecords]
  );

  // Tab 2: Supplier Recap with 3-level Expand/Collapse Tree (Supplier -> Item -> Issue)
  const supplierRecap = useMemo(() => {
    interface AggBucket {
      cases: number;
      qty: number;
      rpReturn: number;
      release: number;
      process: number;
      pending: number;
      musnah: number;
      agingSum: number;
    }
    interface IssueNode extends AggBucket {
      issue: string;
      detailSamples: Set<string>;
      sharePct: number;
      avgAging: number;
    }
    interface ItemNode extends AggBucket {
      itemKey: string;
      itemCode: string;
      itemName: string;
      issueMap: Map<string, Omit<IssueNode, 'sharePct' | 'avgAging'>>;
      issues: IssueNode[];
      sharePct: number;
      avgAging: number;
    }
    interface SupplierNode extends AggBucket {
      supplier: string;
      itemMap: Map<string, Omit<ItemNode, 'issues' | 'sharePct' | 'avgAging'>>;
      items: ItemNode[];
      sharePct: number;
      avgAging: number;
    }

    const addToBucket = (b: AggBucket, r: EnrichedReturnRecord) => {
      b.cases += 1;
      b.qty += r.qty;
      b.rpReturn += r.rpReturn;
      b.agingSum += r.agingDays;
      if (r.isMusnah) b.musnah += 1;
      if (r.statusGroup === 'release') b.release += 1;
      else if (r.statusGroup === 'process') b.process += 1;
      else b.pending += 1;
    };

    const treeFilterSet = supTreeFilterValues.length > 0 ? new Set(supTreeFilterValues) : null;
    const map = new Map<string, Omit<SupplierNode, 'items' | 'sharePct' | 'avgAging'>>();
    const totals: AggBucket = {
      cases: 0,
      qty: 0,
      rpReturn: 0,
      release: 0,
      process: 0,
      pending: 0,
      musnah: 0,
      agingSum: 0,
    };

    for (const r of filteredRecords) {
      if (treeFilterSet) {
        const leafKey = `${r.supplier}:::${r.itemCode || '-'}:::${r.itemName || '-'}:::${r.issue}`;
        if (!treeFilterSet.has(leafKey)) continue;
      }
      addToBucket(totals, r);
      let sEntry = map.get(r.supplier);
      if (!sEntry) {
        sEntry = {
          supplier: r.supplier,
          cases: 0,
          qty: 0,
          rpReturn: 0,
          release: 0,
          process: 0,
          pending: 0,
          musnah: 0,
          agingSum: 0,
          itemMap: new Map(),
        };
        map.set(r.supplier, sEntry);
      }
      addToBucket(sEntry, r);

      const itemKey = `${r.itemCode || '-'}::${r.itemName || '-'}`;
      let iEntry = sEntry.itemMap.get(itemKey);
      if (!iEntry) {
        iEntry = {
          itemKey,
          itemCode: r.itemCode || '-',
          itemName: r.itemName || r.itemCode || '-',
          cases: 0,
          qty: 0,
          rpReturn: 0,
          release: 0,
          process: 0,
          pending: 0,
          musnah: 0,
          agingSum: 0,
          issueMap: new Map(),
        };
        sEntry.itemMap.set(itemKey, iEntry);
      }
      addToBucket(iEntry, r);

      let issEntry = iEntry.issueMap.get(r.issue);
      if (!issEntry) {
        issEntry = {
          issue: r.issue,
          detailSamples: new Set<string>(),
          cases: 0,
          qty: 0,
          rpReturn: 0,
          release: 0,
          process: 0,
          pending: 0,
          musnah: 0,
          agingSum: 0,
        };
        iEntry.issueMap.set(r.issue, issEntry);
      }
      addToBucket(issEntry, r);
      if (r.detailIssue) issEntry.detailSamples.add(r.detailIssue);
    }

    const grandRp = totals.rpReturn;
    const mult = supSortDir === 'asc' ? 1 : -1;
    const sortByKey = <T extends { cases: number; qty: number; rpReturn: number; avgAging: number }>(
      a: T,
      b: T,
      getName: (x: T) => string
    ) => {
      if (supSortKey === 'supplier') {
        return getName(a).localeCompare(getName(b), 'id') * mult;
      }
      return (a[supSortKey] - b[supSortKey]) * mult;
    };

    const rows: SupplierNode[] = Array.from(map.values()).map((s) => {
      const items: ItemNode[] = Array.from(s.itemMap.values()).map((it) => {
        const issues: IssueNode[] = Array.from(it.issueMap.values()).map((iss) => ({
          ...iss,
          sharePct: grandRp > 0 ? (iss.rpReturn / grandRp) * 100 : 0,
          avgAging: iss.cases > 0 ? Math.round(iss.agingSum / iss.cases) : 0,
        }));
        issues.sort((a, b) => sortByKey(a, b, (x) => x.issue));
        return {
          ...it,
          issues,
          sharePct: grandRp > 0 ? (it.rpReturn / grandRp) * 100 : 0,
          avgAging: it.cases > 0 ? Math.round(it.agingSum / it.cases) : 0,
        };
      });
      items.sort((a, b) => sortByKey(a, b, (x) => x.itemName));
      return {
        ...s,
        items,
        sharePct: grandRp > 0 ? (s.rpReturn / grandRp) * 100 : 0,
        avgAging: s.cases > 0 ? Math.round(s.agingSum / s.cases) : 0,
      };
    });

    rows.sort((a, b) => sortByKey(a, b, (x) => x.supplier));

    return { rows, grandRp, totals };
  }, [filteredRecords, supTreeFilterValues, supSortKey, supSortDir]);

  const toggleExpandSupplier = (supplier: string) => {
    setExpandedSuppliers((prev) => {
      const next = new Set(prev);
      if (next.has(supplier)) next.delete(supplier);
      else next.add(supplier);
      return next;
    });
  };

  const toggleExpandSupplierItem = (nodeKey: string) => {
    setExpandedSupplierItems((prev) => {
      const next = new Set(prev);
      if (next.has(nodeKey)) next.delete(nodeKey);
      else next.add(nodeKey);
      return next;
    });
  };

  const expandAllSuppliers = () => {
    const allSups = new Set<string>();
    const allItems = new Set<string>();
    for (const s of supplierRecap.rows) {
      allSups.add(s.supplier);
      for (const it of s.items) {
        allItems.add(`${s.supplier}:::${it.itemKey}`);
      }
    }
    setExpandedSuppliers(allSups);
    setExpandedSupplierItems(allItems);
  };

  const collapseAllSuppliers = () => {
    setExpandedSuppliers(new Set());
    setExpandedSupplierItems(new Set());
  };

  // Tab 3: Issue & Item Origin Recap
  const issueAndOriginRecap = useMemo(() => {
    const issueMap = new Map<string, { issue: string; cases: number; qty: number; rpReturn: number }>();
    const originMap = new Map<
      string,
      {
        origin: string;
        cases: number;
        qty: number;
        rpReturn: number;
        release: number;
        process: number;
        pending: number;
      }
    >();

    let totalRp = 0;
    for (const r of filteredRecords) {
      totalRp += r.rpReturn;
      const iEntry = issueMap.get(r.issue) ?? { issue: r.issue, cases: 0, qty: 0, rpReturn: 0 };
      iEntry.cases += 1;
      iEntry.qty += r.qty;
      iEntry.rpReturn += r.rpReturn;
      issueMap.set(r.issue, iEntry);

      const oEntry = originMap.get(r.itemOrigin) ?? {
        origin: r.itemOrigin,
        cases: 0,
        qty: 0,
        rpReturn: 0,
        release: 0,
        process: 0,
        pending: 0,
      };
      oEntry.cases += 1;
      oEntry.qty += r.qty;
      oEntry.rpReturn += r.rpReturn;
      if (r.statusGroup === 'release') oEntry.release += 1;
      else if (r.statusGroup === 'process') oEntry.process += 1;
      else oEntry.pending += 1;
      originMap.set(r.itemOrigin, oEntry);
    }

    const issueRows = Array.from(issueMap.values())
      .map((i) => ({
        ...i,
        sharePct: totalRp > 0 ? (i.rpReturn / totalRp) * 100 : 0,
      }))
      .sort((a, b) => b.rpReturn - a.rpReturn || b.qty - a.qty);

    const originRows = Array.from(originMap.values()).sort(
      (a, b) => b.rpReturn - a.rpReturn || b.qty - a.qty
    );

    const maxIssueRp = Math.max(1, ...issueRows.map((i) => i.rpReturn));
    return { issueRows, originRows, maxIssueRp, totalRp };
  }, [filteredRecords]);

  // Tab 4: Detail Rows (Search + SLA + Excel Column Filters & Sorting)
  const getDetailRawValue = (r: EnrichedReturnRecord, col: DetailColKey): string | number | null => {
    switch (col) {
      case 'entryDateISO':
        return r.entryDateISO || '';
      case 'itemCode':
        return r.itemCode || '';
      case 'itemName':
        return r.itemName || '';
      case 'itemOrigin':
        return r.itemOrigin || '';
      case 'supplier':
        return r.supplier || '';
      case 'qty':
        return r.qty;
      case 'hpp':
        return r.hasHpp ? r.hpp : null;
      case 'rpReturn':
        return r.rpReturn;
      case 'issue':
        return r.issue || '';
      case 'detailIssue':
        return r.detailIssue || '';
      case 'roNumber':
        return r.roNumber || '';
      case 'planReturnDate':
        return r.planReturnDate || '';
      case 'actualReturnDate':
        return r.actualReturnDate || '';
      case 'status':
        return r.status || '';
      case 'currentPic':
        return r.currentPic || '';
      case 'agingDays':
        return r.agingDays;
      case 'sla':
        return r.sla || 'On SLA';
      case 'notes':
        return r.notes || '';
    }
  };

  const detailBaseRows = useMemo(() => {
    const q = detailSearch.trim().toLowerCase();
    const slaSet = selectedSlas.length > 0 ? new Set(selectedSlas) : null;
    return filteredRecords.filter((r) => {
      if (slaSet) {
        const key = r.overdue ? 'overdue' : 'onsla';
        if (!slaSet.has(key)) return false;
      }
      if (q) {
        const hit =
          r.itemCode.toLowerCase().includes(q) ||
          r.itemName.toLowerCase().includes(q) ||
          r.supplier.toLowerCase().includes(q) ||
          r.roNumber.toLowerCase().includes(q) ||
          r.detailIssue.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [filteredRecords, selectedSlas, detailSearch]);

  const activeDetailColFilterEntries = useMemo(
    () =>
      (Object.entries(detailColFilters) as [DetailColKey, string[] | undefined][]).filter(
        ([, vals]) => Boolean(vals && vals.length > 0)
      ) as [DetailColKey, string[]][],
    [detailColFilters]
  );

  const hasActiveDetailFilters =
    activeDetailColFilterEntries.length > 0 ||
    selectedSlas.length > 0 ||
    detailSearch.trim().length > 0;

  const resetDetailFilters = () => {
    setDetailColFilters({});
    setSelectedSlas([]);
    setDetailSearch('');
    setDetailPage(1);
  };

  const handleApplyDetailColFilter = (col: DetailColKey, nextValues: string[], isAll: boolean) => {
    setDetailColFilters((prev) => {
      const next = { ...prev };
      if (isAll || nextValues.length === 0) {
        delete next[col];
      } else {
        next[col] = nextValues;
      }
      return next;
    });
    setDetailPage(1);
  };

  const buildDetailColOptions = (
    col: DetailColKey,
    opts?: { isNumeric?: boolean; formatLabel?: (raw: string | number) => string }
  ): ExcelFilterOption[] => {
    const otherFilters = activeDetailColFilterEntries.filter(([k]) => k !== col);
    const source =
      otherFilters.length === 0
        ? detailBaseRows
        : detailBaseRows.filter((r) =>
            otherFilters.every(([k, vals]) => matchColumnFilterValue(getDetailRawValue(r, k), vals))
          );
    return buildColumnFilterOptions(source, (r) => getDetailRawValue(r, col), opts);
  };

  const detailRows = useMemo(() => {
    const list =
      activeDetailColFilterEntries.length === 0
        ? [...detailBaseRows]
        : detailBaseRows.filter((r) =>
            activeDetailColFilterEntries.every(([col, vals]) =>
              matchColumnFilterValue(getDetailRawValue(r, col), vals)
            )
          );

    if (detailSort) {
      const col = detailSort.col as DetailColKey;
      const mult = detailSort.dir === 'asc' ? 1 : -1;
      const isNumCol = col === 'qty' || col === 'hpp' || col === 'rpReturn' || col === 'agingDays';
      list.sort((a, b) => {
        const av = getDetailRawValue(a, col);
        const bv = getDetailRawValue(b, col);
        if (isNumCol) {
          const an = av === null ? -Infinity : Number(av);
          const bn = bv === null ? -Infinity : Number(bv);
          return (an - bn) * mult;
        }
        return String(av ?? '').localeCompare(String(bv ?? ''), 'id', { numeric: true }) * mult;
      });
    }

    return list;
  }, [detailBaseRows, activeDetailColFilterEntries, detailSort]);

  const detailTotalPages = Math.max(1, Math.ceil(detailRows.length / detailPageSize));
  const safeDetailPage = Math.min(detailPage, detailTotalPages);
  const paginatedDetailRows = useMemo(() => {
    const start = (safeDetailPage - 1) * detailPageSize;
    return detailRows.slice(start, start + detailPageSize);
  }, [detailRows, safeDetailPage, detailPageSize]);

  // ==================== HANDLERS ====================

  const handleImportReturnFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setIsImporting(true);
    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseReturnExcelBuffer(buffer);
      if (parsed.length === 0) {
        pushToast('Tidak ditemukan baris data valid di file Return Monitoring.', 'warning');
        return;
      }

      // Preserve 100% of all parsed rows from the imported Monitoring Return sheet
      // without dropping intra-file rows or leaving stale records from older uploads.
      await writeReturnMonitoringStore({
        version: 1,
        seeded: false,
        records: parsed,
      });
      setStore(readReturnMonitoringStore());
      resetAllGlobalFilters();
      setSelectedSlas([]);
      pushToast(
        `Berhasil import ${formatCommaInt(parsed.length)} baris data Return Monitoring.`,
        'success'
      );
    } catch (err) {
      console.error('[MonitoringReturn] Gagal import Excel:', err);
      pushToast('Gagal membaca file Excel/CSV Return Monitoring.', 'warning');
    } finally {
      setIsImporting(false);
    }
  };

  const handleDeletePerPeriod = async () => {
    const cur = readReturnMonitoringStore();
    const nextRecords =
      delPeriod === 'all'
        ? []
        : cur.records.filter((r) => !r.entryDateISO.startsWith(delPeriod));

    await writeReturnMonitoringStore({
      version: 1,
      seeded: false,
      records: nextRecords,
    });
    setStore(readReturnMonitoringStore());
    setDeleteModalOpen(false);
    pushToast(
      delPeriod === 'all'
        ? 'Seluruh data Monitoring Return berhasil dihapus.'
        : `Data Monitoring Return periode ${delPeriod} berhasil dihapus.`,
      'info'
    );
  };

  const handleExportExcel = () => {
    if (filteredRecords.length === 0) {
      pushToast('Tidak ada data return untuk diekspor.', 'info');
      return;
    }
    const wb = XLSX.utils.book_new();
    const monthlySheet = monthlyRecap.rows.map((r) => ({
      Bulan: r.label,
      'Jumlah Kasus': r.cases,
      'Qty Return': r.qty,
      'Rp Return': r.rp,
      'Net Sales (NS)': r.ns,
      '% Return vs NS': Number(r.vsNsPct.toFixed(2)),
      'Release Kasus': r.relCases,
      'Release Qty': r.relQty,
      'Release Rp': r.relRp,
      'Proses Kasus': r.procCases,
      'Proses Qty': r.procQty,
      'Proses Rp': r.procRp,
      'Belum Kasus': r.pendCases,
      'Belum Qty': r.pendQty,
      'Belum Rp': r.pendRp,
      'Musnah Qty': r.musnahQty,
      'Musnah Rp': r.musnahRp,
    }));
    const supplierSheet = supplierRecap.rows.map((s) => ({
      Supplier: s.supplier,
      'Jumlah Kasus': s.cases,
      'Qty Return': s.qty,
      'Rp Return': s.rpReturn,
      'Kontribusi %': Number(s.sharePct.toFixed(2)),
      'Sudah Release': s.release,
      'Masih Proses': s.process,
      'Belum Diproses': s.pending,
      Musnah: s.musnah,
      'Avg Aging (Hari)': s.avgAging,
    }));
    const detailSheet = detailRows.map((d) => ({
      'Entry Date': d.entryDateISO,
      'Item Code': d.itemCode,
      'Item Name': d.itemName,
      'Item Origin': d.itemOrigin,
      Supplier: d.supplier,
      Qty: d.qty,
      HPP: d.hpp,
      'Rp Return': d.rpReturn,
      Issue: d.issue,
      'Detail Issue': d.detailIssue,
      'RO Number': d.roNumber,
      'Plan Return': d.planReturnDate,
      'Actual Return': d.actualReturnDate,
      Status: d.status,
      'Kelompok Status': getGroupBadgeMeta(d.statusGroup, d.isMusnah).label,
      'Current PIC': d.currentPic,
      'Aging (Hari)': d.agingDays,
      SLA: d.sla,
      Notes: d.notes,
    }));

    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthlySheet), 'Rekap Bulanan');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(supplierSheet), 'Per Supplier');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detailSheet), 'Detail Item');
    XLSX.writeFile(wb, `Monitoring_Return_${todayISO}.xlsx`);
    pushToast('Report Monitoring Return berhasil diekspor ke Excel (.xlsx).', 'success');
  };

  return (
    <div className="space-y-3.5">
      {/* Sticky Single-Row Clean Header + Inline Filters + Minimalist Action Buttons */}
      <div className="sticky top-[52px] z-[29] bg-white/95 dark:bg-[#151C2C]/95 backdrop-blur-sm rounded-xl border border-[#E8E2CC] dark:border-[#263044] px-3 py-2 shadow-sm">
        <div className="flex items-center gap-2 overflow-x-auto no-scrollbar">
          {/* Title & Compact Count Badge */}
          <div className="flex items-center gap-2 shrink-0">
            <div className="w-7 h-7 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-[#263044] flex items-center justify-center shrink-0">
              <RotateCcw className="w-3.5 h-3.5 text-[#5C4E0E] dark:text-[#F59E0B]" />
            </div>
            <h1 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white tracking-tight whitespace-nowrap">
              Monitoring Return
            </h1>
            <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-semibold font-mono-num bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-indigo-950/60 dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/50 whitespace-nowrap">
              {formatCommaInt(filteredRecords.length)} Kasus · {formatCommaInt(kpiSummary.totalQty)} pcs
            </span>
            {kpiSummary.noHppCount > 0 && (
              <span
                title={`${kpiSummary.noHppCount} item return belum memiliki HPP di Master Harga/Produk`}
                className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-amber-100 text-amber-900 dark:bg-amber-950/60 dark:text-amber-300 border border-amber-300 dark:border-amber-700 whitespace-nowrap"
              >
                <AlertTriangle className="w-2.5 h-2.5" />
                <span>{kpiSummary.noHppCount}</span>
              </span>
            )}
          </div>

          <div className="h-4 w-px bg-[#E8E2CC] dark:bg-[#263044] shrink-0" />

          {/* Compact Inline Excel-Style Top Filters (Tahun, Bulan, Origin) */}
          <div className="flex items-center gap-1.5 shrink-0">
            <Filter className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
            {(
              [
                {
                  key: 'year' as ReturnFilterKey,
                  prefix: 'Tahun',
                  options: filterOptions.years,
                  selected: selectedYears,
                  setSelected: setSelectedYears,
                  searchPlaceholder: 'Cari tahun...',
                },
                {
                  key: 'month' as ReturnFilterKey,
                  prefix: 'Bulan',
                  options: filterOptions.months,
                  selected: selectedMonths,
                  setSelected: setSelectedMonths,
                  searchPlaceholder: 'Cari bulan...',
                },
                {
                  key: 'origin' as ReturnFilterKey,
                  prefix: 'Origin',
                  options: filterOptions.origins,
                  selected: selectedOrigins,
                  setSelected: setSelectedOrigins,
                  searchPlaceholder: 'Cari origin / toko...',
                },
                {
                  key: 'status' as ReturnFilterKey,
                  prefix: 'Status',
                  options: filterOptions.statuses,
                  selected: selectedStatuses,
                  setSelected: setSelectedStatuses,
                  searchPlaceholder: 'Cari status...',
                },
              ] as const
            ).map((f) => {
              const isOpen = openFilterKey === f.key;
              const isActive = f.selected.length > 0;
              const pillLabel = formatFilterPillLabel(f.prefix, f.selected, f.options);
              return (
                <div key={f.key} className="relative shrink-0">
                  <button
                    type="button"
                    onClick={() => setOpenFilterKey((prev) => (prev === f.key ? null : f.key))}
                    title={pillLabel}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap cursor-pointer ${
                      isOpen || isActive
                        ? 'border-[#5C4E0E] dark:border-[#F59E0B] bg-[#DDD5B8]/60 dark:bg-[#F59E0B]/15 text-[#5C4E0E] dark:text-[#FACC15] font-semibold'
                        : 'border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC]/80 dark:bg-[#0B1021] text-[#5C4E0E] dark:text-slate-300 hover:border-[#C9BE98] dark:hover:border-slate-500 font-medium'
                    }`}
                  >
                    <span className="max-w-[125px] truncate">{pillLabel}</span>
                    <ChevronDown
                      className={`w-3 h-3 shrink-0 transition-transform ${
                        isOpen ? 'rotate-180' : ''
                      }`}
                    />
                  </button>
                  {isOpen && (
                    <ExcelFilterPopover
                      options={f.options}
                      selectedValues={f.selected}
                      emptyMeansAll={true}
                      searchPlaceholder={f.searchPlaceholder}
                      onApply={(nextValues, isAllSelected) => {
                        f.setSelected(isAllSelected ? [] : nextValues);
                        setDetailPage(1);
                        setOpenFilterKey(null);
                      }}
                      onCancel={() => setOpenFilterKey(null)}
                    />
                  )}
                </div>
              );
            })}

            {hasActiveTopFilters && (
              <button
                type="button"
                onClick={resetTopFilters}
                title="Reset filter periode, origin & status"
                className="inline-flex items-center gap-0.5 px-2 py-1 rounded-xl text-[11px] font-semibold text-[#5C4E0E] dark:text-[#F59E0B] hover:bg-[#DDD5B8]/50 dark:hover:bg-[#F59E0B]/15 transition-colors whitespace-nowrap cursor-pointer shrink-0"
              >
                <X className="w-3 h-3" />
                <span>Reset</span>
              </button>
            )}
          </div>

          {/* Minimalist Icon + Tiny Label Actions (Far Right) */}
          <div className="flex items-center gap-1.5 ml-auto shrink-0">
            <input
              ref={importInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={(e) => void handleImportReturnFile(e)}
              className="hidden"
            />
            <TableRefreshButton size="xs" />
            <button
              type="button"
              disabled={isImporting}
              onClick={() => importInputRef.current?.click()}
              title="Import Data Return (.xlsx / .csv)"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F59E0B] dark:hover:bg-amber-400 text-white dark:text-slate-950 text-[11px] font-bold transition-colors shadow-xs disabled:opacity-50 whitespace-nowrap cursor-pointer"
            >
              <Upload className="w-3 h-3 shrink-0" />
              <span>{isImporting ? '...' : 'Import'}</span>
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              title="Export Excel (.xlsx)"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC] dark:bg-[#0B1021] text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer"
            >
              <FileSpreadsheet className="w-3 h-3 shrink-0" />
              <span>Export</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setDelPeriod(filterOptions.periods[0] || 'all');
                setDeleteModalOpen(true);
              }}
              title="Hapus Data per Periode"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-rose-200 dark:border-rose-800/70 bg-rose-50/70 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 hover:bg-rose-100 dark:hover:bg-rose-950/60 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer"
            >
              <Trash2 className="w-3 h-3 shrink-0" />
              <span>Hapus</span>
            </button>
          </div>
        </div>
      </div>

      {/* 6 KPI Summary Cards */}
      <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-3">
        {[
          {
            label: 'Total Return (Qty & Kasus)',
            val: `${formatCommaInt(kpiSummary.totalQty)} pcs`,
            sub: `${formatCommaInt(kpiSummary.totalCases)} kasus/SKU`,
            icon: <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
          },
          {
            label: 'Total Rp Return',
            val: formatWholeIDR(kpiSummary.totalRp),
            sub: `Musnah: ${formatWholeIDR(kpiSummary.musnahRp)}`,
            icon: <PackageX className="w-4 h-4 text-rose-600 dark:text-rose-400" />,
          },
          {
            label: 'Rasio Return vs NS (%)',
            val: formatPct(kpiSummary.nsRatioPct),
            sub: `NS: ${formatWholeIDR(activePeriodNs)}`,
            icon: <TrendingUp className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
          },
          {
            label: 'Sudah Release',
            val: `${formatCommaInt(kpiSummary.relCases)} (${kpiSummary.relPct.toFixed(1)}%)`,
            sub: `${formatCommaInt(kpiSummary.relQty)} pcs · ${formatWholeIDR(kpiSummary.relRp)}`,
            icon: <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
          },
          {
            label: 'Masih Proses',
            val: `${formatCommaInt(kpiSummary.procCases)} (${kpiSummary.procPct.toFixed(1)}%)`,
            sub: `${formatCommaInt(kpiSummary.procQty)} pcs · ${formatWholeIDR(kpiSummary.procRp)}`,
            icon: <Clock className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
          },
          {
            label: 'Belum Diproses',
            val: `${formatCommaInt(kpiSummary.pendCases)} Kasus`,
            sub: `${formatCommaInt(kpiSummary.pendQty)} pcs · Avg Aging ${kpiSummary.pendAvgAging} hr`,
            icon: <AlertTriangle className="w-4 h-4 text-rose-600 dark:text-rose-400" />,
          },
        ].map((card) => (
          <div
            key={card.label}
            className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex flex-col justify-between gap-1.5"
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                {card.label}
              </span>
              <span className="w-7 h-7 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                {card.icon}
              </span>
            </div>
            <div className="text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white truncate">
              {card.val}
            </div>
            <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
              {card.sub}
            </div>
          </div>
        ))}
      </div>

      {/* ==================== 1. REKAP BULANAN (QTY, RP, NS & STATUS) ==================== */}
      <div className="space-y-4">
          {/* Trend Grouped Bar Chart: Rp Return, Sudah Release, Masih Proses, Belum Proses */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
            <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
              <div className="flex items-center gap-2">
                <BarChart3 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                  Tren Bulanan Return
                </h2>
              </div>
              <div className="flex flex-wrap items-center gap-3 text-[11px] font-semibold">
                <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200">
                  <span className="w-2.5 h-2.5 rounded-xs bg-sky-600 dark:bg-sky-400" />
                  Rp Return
                </span>
                <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200">
                  <span className="w-2.5 h-2.5 rounded-xs bg-emerald-600 dark:bg-emerald-400" />
                  Sudah Release
                </span>
                <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200">
                  <span className="w-2.5 h-2.5 rounded-xs bg-amber-500 dark:bg-amber-400" />
                  Masih Proses
                </span>
                <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200">
                  <span className="w-2.5 h-2.5 rounded-xs bg-rose-600 dark:bg-rose-400" />
                  Belum Proses
                </span>
              </div>
            </div>

            <div className="flex items-stretch gap-2 pt-3">
              {/* Y-Axis Scale */}
              <div className="hidden sm:flex flex-col justify-between text-right pr-1 pb-5 text-[10px] font-mono-num text-[#7A6A22]/80 dark:text-slate-400 shrink-0 w-12">
                <span>{formatShortIDR(monthlyRecap.maxRp)}</span>
                <span>{formatShortIDR(monthlyRecap.maxRp * 0.5)}</span>
                <span>0</span>
              </div>

              {/* 12-Month Grouped Bars */}
              <div className="relative flex-1 min-w-0">
                {/* Horizontal Reference Gridlines */}
                <div className="pointer-events-none absolute inset-x-0 top-5 bottom-5 flex flex-col justify-between">
                  <div className="border-t border-dashed border-[#E8E2CC] dark:border-slate-800" />
                  <div className="border-t border-dashed border-[#E8E2CC] dark:border-slate-800" />
                  <div className="border-t border-[#E8E2CC] dark:border-slate-700" />
                </div>

                <div className="relative grid grid-cols-12 gap-1.5 sm:gap-2 items-end h-48">
                  {monthlyRecap.chartRows.map((r, idx) => {
                    const maxVal = monthlyRecap.maxRp;
                    const barHeight = (val: number) =>
                      val > 0 ? Math.max(4, Math.round((val / maxVal) * 100)) : 0;

                    const totalH = barHeight(r.rp);
                    const relH = barHeight(r.relRp);
                    const procH = barHeight(r.procRp);
                    const pendH = barHeight(r.pendRp);

                    const tooltipAlign =
                      idx <= 1
                        ? 'left-0'
                        : idx >= 10
                        ? 'right-0'
                        : 'left-1/2 -translate-x-1/2';

                    return (
                      <div
                        key={r.monthVal}
                        className="group relative flex flex-col items-center h-full justify-end"
                      >
                        {/* Top Compact Total Label */}
                        <div className="h-5 flex items-end justify-center pb-0.5 text-[9px] font-mono-num font-bold text-[#5C4E0E] dark:text-sky-300 whitespace-nowrap">
                          {formatShortIDR(r.rp)}
                        </div>

                        {/* 4 Grouped Bars Area */}
                        <div className="w-full flex-1 flex items-end justify-center gap-[2px] sm:gap-[3px] px-0.5 rounded-t-lg group-hover:bg-[#FDF9EC]/80 dark:group-hover:bg-slate-800/40 transition-colors">
                          <div
                            className="flex-1 max-w-[12px] rounded-t-sm bg-sky-600 dark:bg-sky-400 transition-all"
                            style={{
                              height: `${totalH > 0 ? totalH : 2}%`,
                              opacity: totalH > 0 ? 1 : 0.18,
                            }}
                          />
                          <div
                            className="flex-1 max-w-[12px] rounded-t-sm bg-emerald-600 dark:bg-emerald-400 transition-all"
                            style={{
                              height: `${relH > 0 ? relH : 2}%`,
                              opacity: relH > 0 ? 1 : 0.18,
                            }}
                          />
                          <div
                            className="flex-1 max-w-[12px] rounded-t-sm bg-amber-500 dark:bg-amber-400 transition-all"
                            style={{
                              height: `${procH > 0 ? procH : 2}%`,
                              opacity: procH > 0 ? 1 : 0.18,
                            }}
                          />
                          <div
                            className="flex-1 max-w-[12px] rounded-t-sm bg-rose-600 dark:bg-rose-400 transition-all"
                            style={{
                              height: `${pendH > 0 ? pendH : 2}%`,
                              opacity: pendH > 0 ? 1 : 0.18,
                            }}
                          />
                        </div>

                        {/* Month X-Axis Label */}
                        <div className="h-5 flex items-center justify-center text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300">
                          {r.short}
                        </div>

                        {/* Interactive Hover Tooltip */}
                        <div
                          className={`pointer-events-none opacity-0 group-hover:opacity-100 transition-opacity duration-150 absolute bottom-full mb-1.5 ${tooltipAlign} z-30 w-56 rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-white dark:bg-[#0B1021] shadow-xl p-2.5 text-[11px]`}
                        >
                          <div className="font-bold text-[#5C4E0E] dark:text-white border-b border-[#E8E2CC] dark:border-slate-800 pb-1 mb-1.5 flex items-center justify-between">
                            <span>{r.label}</span>
                            <span className="font-mono-num text-[10px] text-[#7A6A22] dark:text-slate-400">
                              {formatCommaInt(r.cases)} kasus · {formatCommaInt(r.qty)} pcs
                            </span>
                          </div>
                          <div className="space-y-1 font-mono-num">
                            <div className="flex items-center justify-between gap-2">
                              <span className="inline-flex items-center gap-1.5 text-slate-600 dark:text-slate-300 font-sans">
                                <span className="w-2 h-2 rounded-xs bg-sky-600 dark:bg-sky-400" />
                                Rp Return
                              </span>
                              <span className="font-bold text-[#5C4E0E] dark:text-sky-300">
                                {formatWholeIDR(r.rp)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-2">
                              <span className="inline-flex items-center gap-1.5 text-slate-600 dark:text-slate-300 font-sans">
                                <span className="w-2 h-2 rounded-xs bg-emerald-600 dark:bg-emerald-400" />
                                Sudah Release
                              </span>
                              <span className="font-semibold text-emerald-700 dark:text-emerald-400">
                                {formatWholeIDR(r.relRp)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-2">
                              <span className="inline-flex items-center gap-1.5 text-slate-600 dark:text-slate-300 font-sans">
                                <span className="w-2 h-2 rounded-xs bg-amber-500 dark:bg-amber-400" />
                                Masih Proses
                              </span>
                              <span className="font-semibold text-amber-700 dark:text-amber-300">
                                {formatWholeIDR(r.procRp)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-2">
                              <span className="inline-flex items-center gap-1.5 text-slate-600 dark:text-slate-300 font-sans">
                                <span className="w-2 h-2 rounded-xs bg-rose-600 dark:bg-rose-400" />
                                Belum Proses
                              </span>
                              <span className="font-semibold text-rose-600 dark:text-rose-400">
                                {formatWholeIDR(r.pendRp)}
                              </span>
                            </div>
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden isolate">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <BarChart3 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                1. Rekap Bulanan (Qty, Rp, NS &amp; Status)
              </h2>
            </div>
            <div className="p-3">
              <FreezeTableContainer maxHeightClass="max-h-[480px]">
                <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[1520px]">
                  <thead>
                    {/* Group Header Row 1 */}
                    <tr className="whitespace-nowrap">
                      <th
                        rowSpan={2}
                        className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[135px] min-w-[135px] max-w-[135px] py-2 px-3.5 align-middle shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                      >
                        Bulan
                      </th>
                      <th rowSpan={2} className={`${FREEZE_TH_BASE} py-2 px-2.5 text-right align-middle`}>
                        Kasus
                      </th>
                      <th rowSpan={2} className={`${FREEZE_TH_BASE} py-2 px-2.5 text-right align-middle`}>
                        Qty Return
                      </th>
                      <th rowSpan={2} className={`${FREEZE_TH_BASE} py-2 px-2.5 text-right align-middle`}>
                        Rp Return
                      </th>
                      <th rowSpan={2} className={`${FREEZE_TH_BASE} py-2 px-2.5 text-right align-middle`}>
                        Net Sales (NS)
                      </th>
                      <th
                        rowSpan={2}
                        className={`${FREEZE_TH_BASE} py-2 px-2.5 text-right align-middle border-r-2 border-r-[#C9BE98] dark:border-r-[#334155]`}
                      >
                        % vs NS
                      </th>
                      <th
                        colSpan={3}
                        className="sticky top-0 z-30 h-[30px] px-2.5 py-1.5 text-center font-bold uppercase tracking-wider text-[10px] bg-[#DCE9DD] dark:bg-[#102420] text-emerald-900 dark:text-emerald-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]"
                      >
                        Sudah Release
                      </th>
                      <th
                        colSpan={3}
                        className="sticky top-0 z-30 h-[30px] px-2.5 py-1.5 text-center font-bold uppercase tracking-wider text-[10px] bg-[#EFE3C6] dark:bg-[#251E12] text-amber-900 dark:text-amber-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]"
                      >
                        Masih Proses
                      </th>
                      <th
                        colSpan={3}
                        className="sticky top-0 z-30 h-[30px] px-2.5 py-1.5 text-center font-bold uppercase tracking-wider text-[10px] bg-[#F1DADA] dark:bg-[#27151D] text-rose-900 dark:text-rose-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]"
                      >
                        Belum Diproses
                      </th>
                      <th
                        colSpan={2}
                        className="sticky top-0 z-30 h-[30px] px-2.5 py-1.5 text-center font-bold uppercase tracking-wider text-[10px] bg-[#E3DFD3] dark:bg-[#1A2234] text-slate-800 dark:text-slate-200 border-b border-[#C9BE98] dark:border-[#263044]"
                      >
                        Musnah
                      </th>
                    </tr>
                    {/* Sub-Column Header Row 2 */}
                    <tr className="whitespace-nowrap">
                      {/* Sudah Release */}
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#E7F1E8] dark:bg-[#122925] text-emerald-800 dark:text-emerald-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Kasus
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#E7F1E8] dark:bg-[#122925] text-emerald-800 dark:text-emerald-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Qty
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#E7F1E8] dark:bg-[#122925] text-emerald-800 dark:text-emerald-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        Rp
                      </th>
                      {/* Masih Proses */}
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F5ECDA] dark:bg-[#2A2215] text-amber-900 dark:text-amber-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Kasus
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F5ECDA] dark:bg-[#2A2215] text-amber-900 dark:text-amber-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Qty
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F5ECDA] dark:bg-[#2A2215] text-amber-900 dark:text-amber-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        Rp
                      </th>
                      {/* Belum Diproses */}
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F7E6E6] dark:bg-[#2C1821] text-rose-900 dark:text-rose-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Kasus
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F7E6E6] dark:bg-[#2C1821] text-rose-900 dark:text-rose-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Qty
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#F7E6E6] dark:bg-[#2C1821] text-rose-900 dark:text-rose-300 border-b border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        Rp
                      </th>
                      {/* Musnah */}
                      <th className="sticky top-[30px] z-30 py-1.5 px-2.5 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#ECE9DF] dark:bg-[#1E273B] text-slate-700 dark:text-slate-300 border-b border-r border-[#C9BE98] dark:border-[#263044]">
                        Qty
                      </th>
                      <th className="sticky top-[30px] z-30 py-1.5 px-3 text-right font-semibold text-[10px] uppercase tracking-wider bg-[#ECE9DF] dark:bg-[#1E273B] text-slate-700 dark:text-slate-300 border-b border-[#C9BE98] dark:border-[#263044]">
                        Rp
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {monthlyRecap.rows.map((r) => (
                      <tr
                        key={r.monthVal}
                        className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                      >
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[135px] min-w-[135px] max-w-[135px] py-2 px-3.5 font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap`}
                        >
                          {r.label}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.cases)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.qty)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(r.rp)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(r.ns)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-bold text-sky-700 dark:text-sky-300 border-b border-r-2 border-[#E8E2CC] dark:border-[#1E293B] border-r-[#C9BE98] dark:border-r-[#334155]">
                          {formatPct(r.vsNsPct)}
                        </td>
                        {/* Sudah Release */}
                        <td className="py-2 px-2.5 text-right font-mono-num text-emerald-700 dark:text-emerald-400 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.relCases)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num text-emerald-700 dark:text-emerald-400 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.relQty)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-emerald-700 dark:text-emerald-400 whitespace-nowrap border-b border-r-2 border-[#E8E2CC] dark:border-[#1E293B] border-r-[#C9BE98] dark:border-r-[#334155]">
                          {formatWholeIDR(r.relRp)}
                        </td>
                        {/* Masih Proses */}
                        <td className="py-2 px-2.5 text-right font-mono-num text-amber-700 dark:text-amber-300 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.procCases)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num text-amber-700 dark:text-amber-300 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.procQty)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-amber-700 dark:text-amber-300 whitespace-nowrap border-b border-r-2 border-[#E8E2CC] dark:border-[#1E293B] border-r-[#C9BE98] dark:border-r-[#334155]">
                          {formatWholeIDR(r.procRp)}
                        </td>
                        {/* Belum Diproses */}
                        <td className="py-2 px-2.5 text-right font-mono-num text-rose-600 dark:text-rose-400 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.pendCases)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num text-rose-600 dark:text-rose-400 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.pendQty)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono-num font-semibold text-rose-600 dark:text-rose-400 whitespace-nowrap border-b border-r-2 border-[#E8E2CC] dark:border-[#1E293B] border-r-[#C9BE98] dark:border-r-[#334155]">
                          {formatWholeIDR(r.pendRp)}
                        </td>
                        {/* Musnah */}
                        <td className="py-2 px-2.5 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(r.musnahQty)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-700 dark:text-slate-300 whitespace-nowrap border-b border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(r.musnahRp)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="sticky bottom-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      <td className="sticky left-0 z-40 w-[135px] min-w-[135px] max-w-[135px] py-2.5 px-3.5 bg-[#DDD5B8] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                        Grand Total
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.cases)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.qty)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatWholeIDR(monthlyRecap.totals.rp)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatWholeIDR(monthlyRecap.totals.ns)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        {formatPct(
                          monthlyRecap.totals.ns > 0
                            ? (monthlyRecap.totals.rp / monthlyRecap.totals.ns) * 100
                            : 0
                        )}
                      </td>
                      {/* Sudah Release Totals */}
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-emerald-800 dark:text-emerald-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.relCases)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-emerald-800 dark:text-emerald-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.relQty)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-emerald-800 dark:text-emerald-300 border-t-2 border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        {formatWholeIDR(monthlyRecap.totals.relRp)}
                      </td>
                      {/* Masih Proses Totals */}
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-amber-900 dark:text-amber-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.procCases)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-amber-900 dark:text-amber-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.procQty)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-amber-900 dark:text-amber-300 border-t-2 border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        {formatWholeIDR(monthlyRecap.totals.procRp)}
                      </td>
                      {/* Belum Diproses Totals */}
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-rose-700 dark:text-rose-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.pendCases)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-rose-700 dark:text-rose-300 border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.pendQty)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-rose-700 dark:text-rose-300 border-t-2 border-r-2 border-[#C9BE98] dark:border-[#263044] border-r-[#C9BE98] dark:border-r-[#334155]">
                        {formatWholeIDR(monthlyRecap.totals.pendRp)}
                      </td>
                      {/* Musnah Totals */}
                      <td className="py-2.5 px-2.5 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(monthlyRecap.totals.musnahQty)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-[#C9BE98] dark:border-[#263044]">
                        {formatWholeIDR(monthlyRecap.totals.musnahRp)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </FreezeTableContainer>
            </div>
          </div>
      </div>

      {/* ==================== 2. REPORT PER SUPPLIER ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden isolate">
        <div className="px-4 py-2.5 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between gap-2 overflow-x-auto no-scrollbar">
          <div className="flex items-center gap-2 shrink-0">
            <Users className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602] shrink-0" />
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
              2. Report per Supplier
            </h2>
            <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200 whitespace-nowrap">
              {supplierRecap.rows.length} Supplier
            </span>
            <div className="inline-flex items-center gap-1 ml-1">
              <button
                type="button"
                onClick={expandAllSuppliers}
                title="Buka semua Supplier, Item & Issue"
                className="px-1.5 py-0.5 rounded-md border border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC]/80 dark:bg-[#0B1021] text-[10px] font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 transition-colors whitespace-nowrap cursor-pointer"
              >
                Buka Semua
              </button>
              <button
                type="button"
                onClick={collapseAllSuppliers}
                title="Tutup semua"
                className="px-1.5 py-0.5 rounded-md border border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC]/80 dark:bg-[#0B1021] text-[10px] font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 transition-colors whitespace-nowrap cursor-pointer"
              >
                Tutup
              </button>
            </div>
          </div>

          {/* 3 Excel Filter Pills (Supplier, Issue, PIC) — Right-Aligned Same Single Row */}
          <div className="flex items-center gap-1.5 ml-auto shrink-0">
            {(
              [
                {
                  key: 'supplier' as ReturnFilterKey,
                  prefix: 'Supplier',
                  options: filterOptions.suppliers,
                  selected: selectedSuppliers,
                  setSelected: setSelectedSuppliers,
                  searchPlaceholder: 'Cari supplier...',
                },
                {
                  key: 'issue' as ReturnFilterKey,
                  prefix: 'Issue',
                  options: filterOptions.issues,
                  selected: selectedIssues,
                  setSelected: setSelectedIssues,
                  searchPlaceholder: 'Cari issue...',
                },
                {
                  key: 'pic' as ReturnFilterKey,
                  prefix: 'PIC',
                  options: filterOptions.pics,
                  selected: selectedPics,
                  setSelected: setSelectedPics,
                  searchPlaceholder: 'Cari PIC...',
                },
              ] as const
            ).map((f) => {
              const isOpen = openFilterKey === f.key;
              const isActive = f.selected.length > 0;
              const pillLabel = formatFilterPillLabel(f.prefix, f.selected, f.options);
              return (
                <div key={f.key} className="relative shrink-0">
                  <button
                    type="button"
                    onClick={() => setOpenFilterKey((prev) => (prev === f.key ? null : f.key))}
                    title={pillLabel}
                    className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-xl border text-[11px] leading-5 transition-colors whitespace-nowrap cursor-pointer ${
                      isOpen || isActive
                        ? 'border-[#5C4E0E] dark:border-[#F59E0B] bg-[#DDD5B8]/60 dark:bg-[#F59E0B]/15 text-[#5C4E0E] dark:text-[#FACC15] font-semibold'
                        : 'border-[#E8E2CC] dark:border-[#263044] bg-[#FDF9EC]/80 dark:bg-[#0B1021] text-[#5C4E0E] dark:text-slate-300 hover:border-[#C9BE98] dark:hover:border-slate-500 font-medium'
                    }`}
                  >
                    <span className="max-w-[125px] truncate">{pillLabel}</span>
                    <ChevronDown
                      className={`w-3 h-3 shrink-0 transition-transform ${
                        isOpen ? 'rotate-180' : ''
                      }`}
                    />
                  </button>
                  {isOpen && (
                    <ExcelFilterPopover
                      options={f.options}
                      selectedValues={f.selected}
                      emptyMeansAll={true}
                      searchPlaceholder={f.searchPlaceholder}
                      className="absolute right-0 top-full mt-1.5 z-50"
                      onApply={(nextValues, isAllSelected) => {
                        f.setSelected(isAllSelected ? [] : nextValues);
                        setDetailPage(1);
                        setOpenFilterKey(null);
                      }}
                      onCancel={() => setOpenFilterKey(null)}
                    />
                  )}
                </div>
              );
            })}

            {hasActiveSupplierFilters && (
              <button
                type="button"
                onClick={resetSupplierFilters}
                title="Reset filter Supplier, Issue & PIC"
                className="inline-flex items-center gap-0.5 px-2 py-0.5 rounded-xl text-[11px] font-semibold text-[#5C4E0E] dark:text-[#F59E0B] hover:bg-[#DDD5B8]/50 dark:hover:bg-[#F59E0B]/15 transition-colors whitespace-nowrap cursor-pointer shrink-0"
              >
                <X className="w-3 h-3" />
                <span>Reset</span>
              </button>
            )}
          </div>
        </div>
        <div className="p-3">
          <FreezeTableContainer maxHeightClass="max-h-[500px]">
            <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[1040px]">
              <thead>
                <tr className="whitespace-nowrap">
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[290px] min-w-[290px] max-w-[290px] py-2 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                  >
                    <ExcelHeaderFilter
                      label="Supplier / Item / Issue"
                      colKey="supplier"
                      align="left"
                      widthClass="w-96"
                      searchPlaceholder="Cari supplier, item, SKU, atau issue..."
                      getOptions={getSupplierTreeFilterOptions}
                      selectedValues={supTreeFilterValues}
                      onApplyFilter={(nextValues, isAll) => {
                        setSupTreeFilterValues(isAll ? [] : nextValues);
                      }}
                      sortState={
                        supSortKey === 'supplier'
                          ? { col: 'supplier', dir: supSortDir }
                          : null
                      }
                      onSortChange={(nextSort: ExcelSortState) => {
                        if (!nextSort) {
                          setSupSortKey('rpReturn');
                          setSupSortDir('desc');
                        } else {
                          setSupSortKey('supplier');
                          setSupSortDir(nextSort.dir);
                        }
                      }}
                    />
                  </th>
                  {(
                    [
                      { key: 'cases', label: 'Jumlah Kasus' },
                      { key: 'qty', label: 'Qty Return' },
                      { key: 'rpReturn', label: 'Rp Return' },
                    ] as const
                  ).map((col) => (
                    <th
                      key={col.key}
                      onClick={() => {
                        if (supSortKey === col.key) setSupSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                        else {
                          setSupSortKey(col.key);
                          setSupSortDir('desc');
                        }
                      }}
                      className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right cursor-pointer select-none`}
                    >
                      <span className="inline-flex items-center gap-1">
                        <span>{col.label}</span>
                        <ArrowUpDown className="w-3 h-3 opacity-50" />
                      </span>
                    </th>
                  ))}
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Kontribusi (%)</th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Sudah Release</th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Masih Proses</th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Belum Diproses</th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Musnah</th>
                  <th
                    onClick={() => {
                      if (supSortKey === 'avgAging') setSupSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setSupSortKey('avgAging');
                        setSupSortDir('desc');
                      }
                    }}
                    className={`${FREEZE_TH_BASE} py-2.5 px-3.5 text-right cursor-pointer select-none`}
                  >
                    <span className="inline-flex items-center gap-1">
                      <span>Avg Aging (Hari)</span>
                      <ArrowUpDown className="w-3 h-3 opacity-50" />
                    </span>
                  </th>
                </tr>
              </thead>
              <tbody>
                {supplierRecap.rows.map((s) => {
                  const isSupOpen = expandedSuppliers.has(s.supplier);
                  return (
                    <React.Fragment key={s.supplier}>
                      {/* Level 1: Supplier */}
                      <tr
                        onClick={() => toggleExpandSupplier(s.supplier)}
                        className="group cursor-pointer bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                      >
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[290px] min-w-[290px] max-w-[290px] py-2.5 px-3`}
                          title={s.supplier}
                        >
                          <div className="flex items-center gap-1.5 min-w-0">
                            {isSupOpen ? (
                              <ChevronDown className="w-3.5 h-3.5 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
                            )}
                            <span className="font-bold text-[#5C4E0E] dark:text-[#F59E0B] truncate">
                              {s.supplier}
                            </span>
                            <span className="ml-auto px-1.5 py-0.2 rounded-full text-[9px] font-mono-num font-semibold bg-[#EFE8CF] text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-300 shrink-0">
                              {s.items.length} item
                            </span>
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.cases)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.qty)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(s.rpReturn)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatPct(s.sharePct)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.release)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num text-amber-700 dark:text-amber-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.process)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num text-rose-600 dark:text-rose-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.pending)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(s.musnah)}
                        </td>
                        <td className="py-2.5 px-3.5 text-right font-mono-num font-semibold border-b border-[#E8E2CC] dark:border-[#1E293B]">
                          {s.avgAging} hr
                        </td>
                      </tr>

                      {/* Level 2: Item (within Supplier) */}
                      {isSupOpen &&
                        s.items.map((it) => {
                          const itemNodeKey = `${s.supplier}:::${it.itemKey}`;
                          const isItemOpen = expandedSupplierItems.has(itemNodeKey);
                          return (
                            <React.Fragment key={itemNodeKey}>
                              <tr
                                onClick={() => toggleExpandSupplierItem(itemNodeKey)}
                                className="group cursor-pointer bg-[#FAF6EA] dark:bg-[#0E1528] hover:bg-[#F3ECD6] dark:hover:bg-[#17213A] transition-colors"
                              >
                                <td
                                  className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[290px] min-w-[290px] max-w-[290px] py-2 pl-7 pr-3 bg-[#FAF6EA] dark:bg-[#0E1528] group-hover:bg-[#F3ECD6] dark:group-hover:bg-[#17213A]`}
                                  title={`${it.itemCode} — ${it.itemName}`}
                                >
                                  <div className="flex items-center gap-1.5 min-w-0">
                                    {isItemOpen ? (
                                      <ChevronDown className="w-3 h-3 text-[#5C4E0E] dark:text-sky-400 shrink-0" />
                                    ) : (
                                      <ChevronRight className="w-3 h-3 text-[#7A6A22] dark:text-slate-400 shrink-0" />
                                    )}
                                    <div className="min-w-0 flex-1">
                                      <div className="font-semibold text-[11px] text-[#5C4E0E] dark:text-slate-100 truncate">
                                        {it.itemName}
                                      </div>
                                      <div className="text-[9px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                                        {it.itemCode}
                                      </div>
                                    </div>
                                    <span className="px-1.5 py-0.2 rounded-full text-[9px] font-mono-num bg-[#E8E2CC]/80 text-[#5C4E0E] dark:bg-slate-800/90 dark:text-slate-300 shrink-0">
                                      {it.issues.length} issue
                                    </span>
                                  </div>
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.cases)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.qty)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatWholeIDR(it.rpReturn)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] text-slate-600 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatPct(it.sharePct)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] text-emerald-700 dark:text-emerald-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.release)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] text-amber-700 dark:text-amber-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.process)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] text-rose-600 dark:text-rose-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.pending)}
                                </td>
                                <td className="py-2 px-3 text-right font-mono-num text-[11px] border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                  {formatCommaInt(it.musnah)}
                                </td>
                                <td className="py-2 px-3.5 text-right font-mono-num text-[11px] border-b border-[#E8E2CC] dark:border-[#1E293B]">
                                  {it.avgAging} hr
                                </td>
                              </tr>

                              {/* Level 3: Issue (within Item) */}
                              {isItemOpen &&
                                it.issues.map((iss) => {
                                  const detailPreview = Array.from(iss.detailSamples)
                                    .slice(0, 2)
                                    .join(', ');
                                  return (
                                    <tr
                                      key={`${itemNodeKey}:::${iss.issue}`}
                                      className="group bg-[#F5EFE0]/70 dark:bg-[#090F1E] hover:bg-[#EFE7D2] dark:hover:bg-[#131C31] transition-colors"
                                    >
                                      <td
                                        className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[290px] min-w-[290px] max-w-[290px] py-1.5 pl-12 pr-3 bg-[#F5EFE0] dark:bg-[#090F1E] group-hover:bg-[#EFE7D2] dark:group-hover:bg-[#131C31]`}
                                        title={detailPreview ? `${iss.issue}: ${detailPreview}` : iss.issue}
                                      >
                                        <div className="flex items-center gap-1.5 min-w-0">
                                          <span className="w-1.5 h-1.5 rounded-full bg-[#5C4E0E] dark:bg-[#F59E0B] shrink-0" />
                                          <span className="px-1.5 py-0.2 rounded text-[10px] font-bold bg-[#DDD5B8]/80 text-[#5C4E0E] dark:bg-slate-800 dark:text-amber-300 shrink-0">
                                            {iss.issue}
                                          </span>
                                          {detailPreview && (
                                            <span className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate">
                                              {detailPreview}
                                            </span>
                                          )}
                                        </div>
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-slate-600 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.cases)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-slate-600 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.qty)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatWholeIDR(iss.rpReturn)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-slate-500 dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatPct(iss.sharePct)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-emerald-700/90 dark:text-emerald-400/90 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.release)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-amber-700/90 dark:text-amber-300/90 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.process)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-rose-600/90 dark:text-rose-400/90 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.pending)}
                                      </td>
                                      <td className="py-1.5 px-3 text-right font-mono-num text-[11px] text-slate-600 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                                        {formatCommaInt(iss.musnah)}
                                      </td>
                                      <td className="py-1.5 px-3.5 text-right font-mono-num text-[11px] text-slate-600 dark:text-slate-300 border-b border-[#E8E2CC] dark:border-[#1E293B]">
                                        {iss.avgAging} hr
                                      </td>
                                    </tr>
                                  );
                                })}
                            </React.Fragment>
                          );
                        })}
                    </React.Fragment>
                  );
                })}
              </tbody>
              <tfoot className="sticky bottom-0 z-20">
                <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                  <td className="sticky left-0 z-40 w-[290px] min-w-[290px] max-w-[290px] py-2.5 px-3.5 bg-[#DDD5B8] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                    Grand Total
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.cases)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.qty)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatWholeIDR(supplierRecap.grandRp)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    100.00%
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.release)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.process)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.pending)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                    {formatCommaInt(supplierRecap.totals.musnah)}
                  </td>
                  <td className="py-2.5 px-3.5 text-right font-mono-num border-t-2 border-[#C9BE98] dark:border-[#263044]">
                    -
                  </td>
                </tr>
              </tfoot>
            </table>
          </FreezeTableContainer>
        </div>
      </div>

      {/* ==================== 3. ANALISA ISSUE & ITEM ORIGIN ==================== */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Left: Rekap per Issue */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden isolate">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                3A. Rekap per Issue
              </h2>
            </div>
            <div className="p-3">
              <FreezeTableContainer maxHeightClass="max-h-[400px]">
                <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[480px]">
                  <thead>
                    <tr className="whitespace-nowrap">
                      <th
                        className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[155px] min-w-[155px] max-w-[155px] py-2.5 px-3.5 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                      >
                        Issue
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Kasus</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Qty</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Rp Return</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3.5 text-right`}>% Share</th>
                    </tr>
                  </thead>
                  <tbody>
                    {issueAndOriginRecap.issueRows.map((i) => {
                      const barW = Math.max(4, Math.round((i.rpReturn / issueAndOriginRecap.maxIssueRp) * 100));
                      return (
                        <tr
                          key={i.issue}
                          className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                        >
                          <td
                            className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[155px] min-w-[155px] max-w-[155px] py-2.5 px-3.5`}
                          >
                            <div className="font-bold text-[#5C4E0E] dark:text-white truncate">{i.issue}</div>
                            <div className="w-full h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 mt-1 overflow-hidden">
                              <div
                                className="h-full rounded-full bg-[#5C4E0E] dark:bg-[#F59E0B]"
                                style={{ width: `${barW}%` }}
                              />
                            </div>
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                            {formatCommaInt(i.cases)}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                            {formatCommaInt(i.qty)}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                            {formatWholeIDR(i.rpReturn)}
                          </td>
                          <td className="py-2.5 px-3.5 text-right font-mono-num font-semibold border-b border-[#E8E2CC] dark:border-[#1E293B]">
                            {formatPct(i.sharePct)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot className="sticky bottom-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      <td className="sticky left-0 z-40 w-[155px] min-w-[155px] max-w-[155px] py-2.5 px-3.5 bg-[#DDD5B8] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                        Grand Total
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(kpiSummary.totalCases)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(kpiSummary.totalQty)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatWholeIDR(issueAndOriginRecap.totalRp)}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-mono-num border-t-2 border-[#C9BE98] dark:border-[#263044]">
                        100.00%
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </FreezeTableContainer>
            </div>
          </div>

          {/* Right: Rekap per Item Origin / Toko */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden isolate">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                3B. Rekap per Item Origin / Toko
              </h2>
            </div>
            <div className="p-3">
              <FreezeTableContainer maxHeightClass="max-h-[400px]">
                <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[500px]">
                  <thead>
                    <tr className="whitespace-nowrap">
                      <th
                        className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[145px] min-w-[145px] max-w-[145px] py-2.5 px-3.5 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                      >
                        Item Origin
                      </th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Kasus</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Qty</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3 text-right`}>Rp Return</th>
                      <th className={`${FREEZE_TH_BASE} py-2.5 px-3.5 text-right`}>
                        Release / Proses / Belum
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {issueAndOriginRecap.originRows.map((o) => (
                      <tr
                        key={o.origin}
                        className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                      >
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[145px] min-w-[145px] max-w-[145px] py-2.5 px-3.5 font-bold text-[#5C4E0E] dark:text-white truncate`}
                        >
                          {o.origin}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(o.cases)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(o.qty)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(o.rpReturn)}
                        </td>
                        <td className="py-2.5 px-3.5 text-right font-mono-num whitespace-nowrap border-b border-[#E8E2CC] dark:border-[#1E293B]">
                          <span className="text-emerald-700 dark:text-emerald-400">{o.release}</span>
                          {' / '}
                          <span className="text-amber-700 dark:text-amber-300">{o.process}</span>
                          {' / '}
                          <span className="text-rose-600 dark:text-rose-400">{o.pending}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot className="sticky bottom-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-[#151C2C] font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      <td className="sticky left-0 z-40 w-[145px] min-w-[145px] max-w-[145px] py-2.5 px-3.5 bg-[#DDD5B8] dark:bg-[#151C2C] border-t-2 border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]">
                        Grand Total
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(kpiSummary.totalCases)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatCommaInt(kpiSummary.totalQty)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num border-t-2 border-r border-[#C9BE98] dark:border-[#263044]">
                        {formatWholeIDR(issueAndOriginRecap.totalRp)}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-mono-num border-t-2 border-[#C9BE98] dark:border-[#263044]">
                        {kpiSummary.relCases} / {kpiSummary.procCases} / {kpiSummary.pendCases}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </FreezeTableContainer>
            </div>
          </div>
      </div>

      {/* ==================== 4. DETAIL ITEM, STATUS, AGING & SLA ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden isolate">
          <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex items-center gap-2">
              <Search className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                4. Detail Item, Status, Aging &amp; SLA
              </h2>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
                {formatCommaInt(detailRows.length)} Item
              </span>
              {hasActiveDetailFilters && (
                <button
                  type="button"
                  onClick={resetDetailFilters}
                  className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-[11px] font-semibold text-[#5C4E0E] dark:text-[#F59E0B] hover:bg-[#FDF9EC] dark:hover:bg-slate-800 transition-colors cursor-pointer"
                >
                  <X className="w-3 h-3" />
                  <span>Reset Filter</span>
                </button>
              )}
            </div>
            <div className="flex flex-wrap items-center gap-2 flex-1 justify-end min-w-0">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={detailSearch}
                  onChange={(e) => {
                    setDetailSearch(e.target.value);
                    setDetailPage(1);
                  }}
                  placeholder="Cari Item Code, Nama, Supplier, RO..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100"
                />
              </div>

              <div className="relative shrink-0">
                <button
                  type="button"
                  onClick={() => setOpenFilterKey((prev) => (prev === 'sla' ? null : 'sla'))}
                  className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border text-xs transition-colors whitespace-nowrap cursor-pointer ${
                    openFilterKey === 'sla' || selectedSlas.length > 0
                      ? 'border-[#5C4E0E] dark:border-[#F59E0B] bg-[#DDD5B8]/60 dark:bg-[#F59E0B]/15 text-[#5C4E0E] dark:text-[#FACC15] font-semibold'
                      : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold'
                  }`}
                >
                  <span>{formatFilterPillLabel('SLA', selectedSlas, filterOptions.slas)}</span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 transition-transform ${
                      openFilterKey === 'sla' ? 'rotate-180' : ''
                    }`}
                  />
                </button>
                {openFilterKey === 'sla' && (
                  <ExcelFilterPopover
                    options={filterOptions.slas}
                    selectedValues={selectedSlas}
                    emptyMeansAll={true}
                    searchPlaceholder="Cari SLA..."
                    onApply={(nextValues, isAllSelected) => {
                      setSelectedSlas(isAllSelected ? [] : nextValues);
                      setDetailPage(1);
                      setOpenFilterKey(null);
                    }}
                    onCancel={() => setOpenFilterKey(null)}
                  />
                )}
              </div>
            </div>

            <select
              value={detailPageSize}
              onChange={(e) => {
                setDetailPageSize(Number(e.target.value));
                setDetailPage(1);
              }}
              className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num"
            >
              <option value={25}>25 / hal</option>
              <option value={50}>50 / hal</option>
              <option value={100}>100 / hal</option>
            </select>
          </div>

          <div className="p-3">
            <FreezeTableContainer maxHeightClass="max-h-[520px]">
              <table className="w-full text-left border-separate border-spacing-0 text-xs min-w-[1960px]">
                <thead>
                  <tr className="whitespace-nowrap">
                    <th
                      className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[124px] min-w-[124px] max-w-[124px] py-2.5 px-2.5`}
                    >
                      <ExcelHeaderFilter
                        label="Entry Date"
                        colKey="entryDateISO"
                        getOptions={() =>
                          buildDetailColOptions('entryDateISO', {
                            formatLabel: (v) => formatDisplayDate(String(v)),
                          })
                        }
                        selectedValues={detailColFilters.entryDateISO ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('entryDateISO', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari tanggal entry..."
                      />
                    </th>
                    <th
                      className={`${FREEZE_TH_CORNER_LEFT} left-[124px] w-[122px] min-w-[122px] max-w-[122px] py-2.5 px-2.5`}
                    >
                      <ExcelHeaderFilter
                        label="Item Code"
                        colKey="itemCode"
                        getOptions={() => buildDetailColOptions('itemCode')}
                        selectedValues={detailColFilters.itemCode ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('itemCode', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari Item Code..."
                      />
                    </th>
                    <th
                      className={`${FREEZE_TH_CORNER_LEFT} left-[246px] w-[220px] min-w-[220px] max-w-[220px] py-2.5 px-2.5 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                    >
                      <ExcelHeaderFilter
                        label="Item Name"
                        colKey="itemName"
                        getOptions={() => buildDetailColOptions('itemName')}
                        selectedValues={detailColFilters.itemName ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('itemName', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari nama item..."
                        widthClass="w-96"
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[115px]`}>
                      <ExcelHeaderFilter
                        label="Origin"
                        colKey="itemOrigin"
                        getOptions={() => buildDetailColOptions('itemOrigin')}
                        selectedValues={detailColFilters.itemOrigin ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('itemOrigin', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari origin..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[160px]`}>
                      <ExcelHeaderFilter
                        label="Supplier"
                        colKey="supplier"
                        getOptions={() => buildDetailColOptions('supplier')}
                        selectedValues={detailColFilters.supplier ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('supplier', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari supplier..."
                        widthClass="w-96"
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 text-right min-w-[82px]`}>
                      <ExcelHeaderFilter
                        label="Qty"
                        colKey="qty"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildDetailColOptions('qty', {
                            isNumeric: true,
                            formatLabel: (v) => formatCommaInt(Number(v)),
                          })
                        }
                        selectedValues={detailColFilters.qty ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('qty', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari Qty..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 text-right min-w-[110px]`}>
                      <ExcelHeaderFilter
                        label="HPP"
                        colKey="hpp"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildDetailColOptions('hpp', {
                            isNumeric: true,
                            formatLabel: (v) => formatWholeIDR(Number(v)),
                          })
                        }
                        selectedValues={detailColFilters.hpp ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('hpp', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari HPP..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 text-right min-w-[125px]`}>
                      <ExcelHeaderFilter
                        label="Rp Return"
                        colKey="rpReturn"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildDetailColOptions('rpReturn', {
                            isNumeric: true,
                            formatLabel: (v) => formatWholeIDR(Number(v)),
                          })
                        }
                        selectedValues={detailColFilters.rpReturn ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('rpReturn', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari Rp Return..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[105px]`}>
                      <ExcelHeaderFilter
                        label="Issue"
                        colKey="issue"
                        getOptions={() => buildDetailColOptions('issue')}
                        selectedValues={detailColFilters.issue ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('issue', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari issue..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[170px]`}>
                      <ExcelHeaderFilter
                        label="Detail Issue"
                        colKey="detailIssue"
                        getOptions={() => buildDetailColOptions('detailIssue')}
                        selectedValues={detailColFilters.detailIssue ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('detailIssue', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari detail issue..."
                        widthClass="w-96"
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[125px]`}>
                      <ExcelHeaderFilter
                        label="RO Number"
                        colKey="roNumber"
                        getOptions={() => buildDetailColOptions('roNumber')}
                        selectedValues={detailColFilters.roNumber ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('roNumber', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari RO Number..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[120px]`}>
                      <ExcelHeaderFilter
                        label="Plan Return"
                        colKey="planReturnDate"
                        getOptions={() =>
                          buildDetailColOptions('planReturnDate', {
                            formatLabel: (v) => formatDisplayDate(String(v)),
                          })
                        }
                        selectedValues={detailColFilters.planReturnDate ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('planReturnDate', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari plan return..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[125px]`}>
                      <ExcelHeaderFilter
                        label="Actual Return"
                        colKey="actualReturnDate"
                        getOptions={() =>
                          buildDetailColOptions('actualReturnDate', {
                            formatLabel: (v) => formatDisplayDate(String(v)),
                          })
                        }
                        selectedValues={detailColFilters.actualReturnDate ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('actualReturnDate', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari actual return..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[165px]`}>
                      <ExcelHeaderFilter
                        label="Status"
                        colKey="status"
                        getOptions={() => buildDetailColOptions('status')}
                        selectedValues={detailColFilters.status ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('status', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari status..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 min-w-[90px]`}>
                      <ExcelHeaderFilter
                        label="PIC"
                        colKey="currentPic"
                        getOptions={() => buildDetailColOptions('currentPic')}
                        selectedValues={detailColFilters.currentPic ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('currentPic', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari PIC..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 text-right min-w-[96px]`}>
                      <ExcelHeaderFilter
                        label="Aging"
                        colKey="agingDays"
                        align="right"
                        isNumeric
                        getOptions={() =>
                          buildDetailColOptions('agingDays', {
                            isNumeric: true,
                            formatLabel: (v) => `${Number(v)} hr`,
                          })
                        }
                        selectedValues={detailColFilters.agingDays ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('agingDays', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari aging (hari)..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-2.5 text-center min-w-[115px]`}>
                      <ExcelHeaderFilter
                        label="SLA"
                        colKey="sla"
                        align="center"
                        getOptions={() => buildDetailColOptions('sla')}
                        selectedValues={detailColFilters.sla ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('sla', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari SLA..."
                      />
                    </th>
                    <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[175px]`}>
                      <ExcelHeaderFilter
                        label="Notes"
                        colKey="notes"
                        getOptions={() => buildDetailColOptions('notes')}
                        selectedValues={detailColFilters.notes ?? []}
                        onApplyFilter={(vals, isAll) =>
                          handleApplyDetailColFilter('notes', vals, isAll)
                        }
                        sortState={detailSort}
                        onSortChange={(next) => {
                          setDetailSort(next);
                          setDetailPage(1);
                        }}
                        searchPlaceholder="Cari notes..."
                        widthClass="w-96"
                      />
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {paginatedDetailRows.map((d) => {
                    const grpMeta = getGroupBadgeMeta(d.statusGroup, d.isMusnah);
                    const overdueStickyBg = d.overdue
                      ? 'bg-[#FFF5F5] dark:bg-[#1E121B] group-hover:bg-[#FFEAEA] dark:group-hover:bg-[#281623]'
                      : '';
                    return (
                      <tr
                        key={d.id}
                        className={`group transition-colors ${
                          d.overdue
                            ? 'bg-[#FFF5F5] dark:bg-[#1E121B] hover:bg-[#FFEAEA] dark:hover:bg-[#281623]'
                            : 'bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C]'
                        }`}
                      >
                        <td
                          className={`${FREEZE_TD_LEFT} left-0 w-[124px] min-w-[124px] max-w-[124px] py-2 px-2.5 whitespace-nowrap font-mono-num ${overdueStickyBg}`}
                        >
                          {formatDisplayDate(d.entryDateISO)}
                        </td>
                        <td
                          className={`${FREEZE_TD_LEFT} left-[124px] w-[122px] min-w-[122px] max-w-[122px] py-2 px-2.5 font-mono-num text-[#7A6A22] dark:text-[#F59E0B] whitespace-nowrap truncate ${overdueStickyBg}`}
                        >
                          {d.itemCode}
                        </td>
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-[246px] w-[220px] min-w-[220px] max-w-[220px] py-2 px-2.5 font-semibold text-[#5C4E0E] dark:text-white truncate ${overdueStickyBg}`}
                          title={d.itemName}
                        >
                          {d.itemName}
                        </td>
                        <td className="py-2 px-3 whitespace-nowrap font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.itemOrigin}
                        </td>
                        <td className="py-2 px-3 min-w-[150px] border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.supplier}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-bold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatCommaInt(d.qty)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.hasHpp ? formatWholeIDR(d.hpp) : '-'}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatWholeIDR(d.rpReturn)}
                        </td>
                        <td className="py-2 px-3 whitespace-nowrap font-bold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.issue}
                        </td>
                        <td className="py-2 px-3 min-w-[170px] text-slate-600 dark:text-slate-300 border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.detailIssue || '-'}
                        </td>
                        <td className="py-2 px-3 font-mono-num whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.roNumber || '-'}
                        </td>
                        <td className="py-2 px-3 font-mono-num whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatDisplayDate(d.planReturnDate)}
                        </td>
                        <td className="py-2 px-3 font-mono-num whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {formatDisplayDate(d.actualReturnDate)}
                        </td>
                        <td className="py-2 px-3 whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          <div className="font-semibold text-[#5C4E0E] dark:text-slate-100">{d.status}</div>
                          <span
                            className={`inline-flex items-center px-1.5 py-0.2 rounded-full text-[9px] font-bold border mt-0.5 ${grpMeta.cls}`}
                          >
                            {grpMeta.label}
                          </span>
                        </td>
                        <td className="py-2 px-3 whitespace-nowrap font-semibold border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.currentPic}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-bold whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.agingDays} hr
                        </td>
                        <td className="py-2 px-3 text-center whitespace-nowrap border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${
                              d.overdue
                                ? 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700'
                                : 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700'
                            }`}
                          >
                            {d.sla || 'On SLA'}
                          </span>
                        </td>
                        <td className="py-2 px-3.5 min-w-[170px] text-slate-600 dark:text-slate-300 border-b border-[#E8E2CC] dark:border-[#1E293B]">
                          {d.notes || '-'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </FreezeTableContainer>
          </div>

          <div className="px-4 py-2.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between text-xs text-[#7A6A22] dark:text-slate-400">
            <div className="font-mono-num">
              Halaman {safeDetailPage} dari {detailTotalPages} · {formatCommaInt(detailRows.length)} item
            </div>
            <div className="inline-flex items-center gap-1.5">
              <button
                type="button"
                disabled={safeDetailPage <= 1}
                onClick={() => setDetailPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <button
                type="button"
                disabled={safeDetailPage >= detailTotalPages}
                onClick={() => setDetailPage((p) => Math.min(detailTotalPages, p + 1))}
                className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>

      {/* ==================== MODAL: HAPUS DATA PER PERIODE ==================== */}
      {deleteModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-md shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800">
              <div className="flex items-center gap-2">
                <Trash2 className="w-4 h-4 text-rose-600 dark:text-rose-400" />
                <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  Hapus Data Monitoring Return
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setDeleteModalOpen(false)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-4 text-xs">
              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                  Pilih Periode yang Akan Dihapus
                </label>
                <select
                  value={delPeriod}
                  onChange={(e) => setDelPeriod(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num font-semibold"
                >
                  <option value="all">Semua Data Return ({store.records.length} baris)</option>
                  {filterOptions.periods.map((p) => (
                    <option key={p} value={p}>
                      Periode {p}
                    </option>
                  ))}
                </select>
              </div>
              <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setDeleteModalOpen(false)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="button"
                  onClick={() => void handleDeletePerPeriod()}
                  className="px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white font-bold"
                >
                  Hapus Data
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
