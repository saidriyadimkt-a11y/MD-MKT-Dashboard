import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowUpDown,
  BarChart3,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Clock,
  FileSpreadsheet,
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

  // Global Filters
  const [yearFilter, setYearFilter] = useState<string>(() => todayISO.slice(0, 4));
  const [monthFilter, setMonthFilter] = useState<string>('all');
  const [originFilter, setOriginFilter] = useState<string>('all');
  const [supplierFilter, setSupplierFilter] = useState<string>('all');
  const [issueFilter, setIssueFilter] = useState<string>('all');
  const [statusGroupFilter, setStatusGroupFilter] = useState<string>('all');
  const [picFilter, setPicFilter] = useState<string>('all');

  // Tab 2 (Supplier) sorting
  const [supSortKey, setSupSortKey] = useState<'rpReturn' | 'qty' | 'cases' | 'avgAging'>('rpReturn');
  const [supSortDir, setSupSortDir] = useState<'asc' | 'desc'>('desc');

  // Tab 4 (Detail) local search, SLA filter, sort, pagination
  const [detailSearch, setDetailSearch] = useState('');
  const [slaFilter, setSlaFilter] = useState<'all' | 'overdue' | 'onsla'>('all');
  const [detailSortKey, setDetailSortKey] = useState<
    'entryDateISO' | 'itemCode' | 'qty' | 'rpReturn' | 'agingDays'
  >('agingDays');
  const [detailSortDir, setDetailSortDir] = useState<'asc' | 'desc'>('desc');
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
      const musnah = isReturnMusnah(rec.status);
      const overdue = isSlaOverdue(rec.sla);
      return {
        ...rec,
        hpp,
        hasHpp,
        rpReturn,
        statusGroup,
        isMusnah: musnah,
        overdue,
      };
    });
  }, [store.records, productHppLookup]);

  // Global filter dropdown options
  const filterOptions = useMemo(() => {
    const years = new Set<string>([todayISO.slice(0, 4)]);
    const origins = new Set<string>();
    const suppliers = new Set<string>();
    const issues = new Set<string>();
    const pics = new Set<string>();
    const periods = new Set<string>();

    for (const r of enrichedRecords) {
      if (r.entryDateISO?.length >= 4) years.add(r.entryDateISO.slice(0, 4));
      if (r.entryDateISO?.length >= 7) periods.add(r.entryDateISO.slice(0, 7));
      if (r.itemOrigin) origins.add(r.itemOrigin);
      if (r.supplier) suppliers.add(r.supplier);
      if (r.issue) issues.add(r.issue);
      if (r.currentPic) pics.add(r.currentPic);
    }

    return {
      years: Array.from(years).sort((a, b) => b.localeCompare(a)),
      origins: Array.from(origins).sort(),
      suppliers: Array.from(suppliers).sort(),
      issues: Array.from(issues).sort(),
      pics: Array.from(pics).sort(),
      periods: Array.from(periods).sort().reverse(),
    };
  }, [enrichedRecords, todayISO]);

  // Filtered records
  const filteredRecords = useMemo(() => {
    return enrichedRecords.filter((r) => {
      if (yearFilter !== 'all' && !r.entryDateISO.startsWith(yearFilter)) return false;
      if (monthFilter !== 'all' && r.entryDateISO.slice(5, 7) !== monthFilter) return false;
      if (originFilter !== 'all' && r.itemOrigin !== originFilter) return false;
      if (supplierFilter !== 'all' && r.supplier !== supplierFilter) return false;
      if (issueFilter !== 'all' && r.issue !== issueFilter) return false;
      if (picFilter !== 'all' && r.currentPic !== picFilter) return false;
      if (statusGroupFilter === 'musnah') {
        if (!r.isMusnah) return false;
      } else if (statusGroupFilter !== 'all' && r.statusGroup !== statusGroupFilter) {
        return false;
      }
      return true;
    });
  }, [
    enrichedRecords,
    yearFilter,
    monthFilter,
    originFilter,
    supplierFilter,
    issueFilter,
    picFilter,
    statusGroupFilter,
  ]);

  // Active Period NS DPP total
  const activePeriodNs = useMemo(() => {
    let total = 0;
    for (const [ym, ns] of monthlyNsLookup.entries()) {
      if (yearFilter !== 'all' && !ym.startsWith(yearFilter)) continue;
      if (monthFilter !== 'all' && ym.slice(5, 7) !== monthFilter) continue;
      total += ns;
    }
    return total;
  }, [monthlyNsLookup, yearFilter, monthFilter]);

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

  // Tab 1: Monthly Recap (Jan - Dec)
  const monthlyRecap = useMemo(() => {
    const targetYear = yearFilter === 'all' ? todayISO.slice(0, 4) : yearFilter;
    const rows = MONTH_NAMES.map((m) => {
      const ym = `${targetYear}-${m.value}`;
      const ns = monthlyNsLookup.get(ym) ?? 0;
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
        if (r.entryDateISO.slice(5, 7) !== m.value) continue;
        if (yearFilter !== 'all' && !r.entryDateISO.startsWith(yearFilter)) continue;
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
        monthVal: m.value,
        label: m.label,
        short: m.short,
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
    });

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

    const maxRp = Math.max(1, ...rows.map((r) => r.rp));
    return { rows, totals, maxRp };
  }, [filteredRecords, monthlyNsLookup, yearFilter, todayISO]);

  // Tab 2: Supplier Recap
  const supplierRecap = useMemo(() => {
    const map = new Map<
      string,
      {
        supplier: string;
        cases: number;
        qty: number;
        rpReturn: number;
        release: number;
        process: number;
        pending: number;
        musnah: number;
        agingSum: number;
      }
    >();

    let grandRp = 0;
    for (const r of filteredRecords) {
      grandRp += r.rpReturn;
      const entry = map.get(r.supplier) ?? {
        supplier: r.supplier,
        cases: 0,
        qty: 0,
        rpReturn: 0,
        release: 0,
        process: 0,
        pending: 0,
        musnah: 0,
        agingSum: 0,
      };
      entry.cases += 1;
      entry.qty += r.qty;
      entry.rpReturn += r.rpReturn;
      entry.agingSum += r.agingDays;
      if (r.isMusnah) entry.musnah += 1;
      if (r.statusGroup === 'release') entry.release += 1;
      else if (r.statusGroup === 'process') entry.process += 1;
      else entry.pending += 1;
      map.set(r.supplier, entry);
    }

    const rows = Array.from(map.values()).map((e) => ({
      ...e,
      sharePct: grandRp > 0 ? (e.rpReturn / grandRp) * 100 : 0,
      avgAging: e.cases > 0 ? Math.round(e.agingSum / e.cases) : 0,
    }));

    const mult = supSortDir === 'asc' ? 1 : -1;
    rows.sort((a, b) => (a[supSortKey] - b[supSortKey]) * mult);

    return { rows, grandRp };
  }, [filteredRecords, supSortKey, supSortDir]);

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

  // Tab 4: Detail Rows
  const detailRows = useMemo(() => {
    const q = detailSearch.trim().toLowerCase();
    const list = filteredRecords.filter((r) => {
      if (slaFilter === 'overdue' && !r.overdue) return false;
      if (slaFilter === 'onsla' && r.overdue) return false;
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

    const mult = detailSortDir === 'asc' ? 1 : -1;
    list.sort((a, b) => {
      const av = a[detailSortKey];
      const bv = b[detailSortKey];
      if (typeof av === 'number' && typeof bv === 'number') {
        return (av - bv) * mult;
      }
      return String(av).localeCompare(String(bv)) * mult;
    });

    return list;
  }, [filteredRecords, slaFilter, detailSearch, detailSortKey, detailSortDir]);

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

      const cur = readReturnMonitoringStore();
      // Merge or replace: avoid exact duplicates (entryDateISO + itemCode + itemOrigin + qty)
      const existingNonSeed = cur.seeded && cur.records.every((r) => r.id.startsWith('ret-seed-'))
        ? []
        : cur.records;

      const seen = new Set(
        existingNonSeed.map(
          (r) => `${r.entryDateISO}::${r.itemCode}::${r.itemOrigin}::${r.qty}::${r.status}`
        )
      );
      const uniqueNew = parsed.filter((r) => {
        const key = `${r.entryDateISO}::${r.itemCode}::${r.itemOrigin}::${r.qty}::${r.status}`;
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      });

      const merged = [...uniqueNew, ...existingNonSeed];
      await writeReturnMonitoringStore({
        version: 1,
        seeded: false,
        records: merged,
      });
      setStore(readReturnMonitoringStore());
      setYearFilter('all');
      setMonthFilter('all');
      pushToast(
        `Berhasil import ${parsed.length} baris Return Monitoring (${uniqueNew.length} data baru ditambahkan).`,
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
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Header (Icon + Title + Badge + Actions — No Subtitles) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 sm:px-5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
            <RotateCcw className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />
          </div>
          <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight truncate">
            Monitoring Return
          </h1>
          <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-indigo-950/60 dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/50 whitespace-nowrap">
            {formatCommaInt(filteredRecords.length)} Kasus · {formatCommaInt(kpiSummary.totalQty)} pcs
          </span>
          {kpiSummary.noHppCount > 0 && (
            <span
              title="Jumlah item return yang belum memiliki HPP di Master Harga/Produk"
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-100 text-amber-900 dark:bg-amber-950/60 dark:text-amber-300 border border-amber-300 dark:border-amber-700 whitespace-nowrap"
            >
              <AlertTriangle className="w-3 h-3" />
              <span>{kpiSummary.noHppCount} Item Tanpa HPP</span>
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input
            ref={importInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={(e) => void handleImportReturnFile(e)}
            className="hidden"
          />
          <TableRefreshButton size="sm" />
          <button
            type="button"
            disabled={isImporting}
            onClick={() => importInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors shadow-xs disabled:opacity-50"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>{isImporting ? 'Mengimport...' : '+ Import Data Return (.xlsx / .csv)'}</span>
          </button>
          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-xs font-bold transition-colors"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Export Excel (.xlsx)</span>
          </button>
          <button
            type="button"
            onClick={() => {
              setDelPeriod(filterOptions.periods[0] || 'all');
              setDeleteModalOpen(true);
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-rose-200 dark:border-rose-800/70 bg-rose-50/70 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 hover:bg-rose-100 dark:hover:bg-rose-950/60 text-xs font-bold transition-colors"
          >
            <Trash2 className="w-3.5 h-3.5" />
            <span>Hapus Data per Periode</span>
          </button>
        </div>
      </div>

      {/* Global Filter Bar */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-wrap items-center gap-2">
        <select
          value={yearFilter}
          onChange={(e) => setYearFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold"
        >
          <option value="all">Semua Tahun</option>
          {filterOptions.years.map((y) => (
            <option key={y} value={y}>
              {y}
            </option>
          ))}
        </select>

        <select
          value={monthFilter}
          onChange={(e) => setMonthFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
        >
          <option value="all">Semua Bulan</option>
          {MONTH_NAMES.map((m) => (
            <option key={m.value} value={m.value}>
              {m.label}
            </option>
          ))}
        </select>

        <select
          value={originFilter}
          onChange={(e) => setOriginFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
        >
          <option value="all">Origin / Toko: Semua</option>
          {filterOptions.origins.map((o) => (
            <option key={o} value={o}>
              {o}
            </option>
          ))}
        </select>

        <select
          value={supplierFilter}
          onChange={(e) => setSupplierFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium max-w-[200px]"
        >
          <option value="all">Supplier: Semua</option>
          {filterOptions.suppliers.map((s) => (
            <option key={s} value={s}>
              {s}
            </option>
          ))}
        </select>

        <select
          value={issueFilter}
          onChange={(e) => setIssueFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
        >
          <option value="all">Issue: Semua</option>
          {filterOptions.issues.map((i) => (
            <option key={i} value={i}>
              {i}
            </option>
          ))}
        </select>

        <select
          value={statusGroupFilter}
          onChange={(e) => setStatusGroupFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
        >
          <option value="all">Status: Semua</option>
          <option value="release">Sudah Release</option>
          <option value="process">Masih Proses</option>
          <option value="pending">Belum Diproses</option>
          <option value="musnah">Musnah (Write-Off)</option>
        </select>

        <select
          value={picFilter}
          onChange={(e) => setPicFilter(e.target.value)}
          className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
        >
          <option value="all">PIC: Semua</option>
          {filterOptions.pics.map((p) => (
            <option key={p} value={p}>
              {p}
            </option>
          ))}
        </select>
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
          {/* Trend Bar Chart */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
            <div className="flex items-center justify-between mb-3">
              <div className="flex items-center gap-2">
                <BarChart3 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                  Tren Bulanan Rp Return &amp; % Terhadap Net Sales
                </h2>
              </div>
            </div>
            <div className="grid grid-cols-12 gap-2 items-end h-40 pt-4">
              {monthlyRecap.rows.map((r) => {
                const heightPct = Math.max(4, Math.round((r.rp / monthlyRecap.maxRp) * 100));
                return (
                  <div key={r.monthVal} className="flex flex-col items-center gap-1 h-full justify-end">
                    <div className="text-[9px] font-mono-num font-bold text-[#7A6A22] dark:text-amber-300">
                      {r.vsNsPct > 0 ? `${r.vsNsPct.toFixed(2)}%` : '-'}
                    </div>
                    <div
                      title={`${r.label}: ${formatWholeIDR(r.rp)} (${formatCommaInt(r.qty)} pcs)`}
                      className="w-full max-w-[34px] rounded-t-lg bg-[#5C4E0E] dark:bg-[#F9A602] transition-all"
                      style={{ height: `${r.rp > 0 ? heightPct : 3}%`, opacity: r.rp > 0 ? 1 : 0.2 }}
                    />
                    <div className="text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300">
                      {r.short}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <BarChart3 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                1. Rekap Bulanan (Qty, Rp, NS &amp; Status)
              </h2>
            </div>
            <div className="overflow-x-auto max-h-[520px]">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                  <tr>
                    <th className="py-2.5 px-3.5">Bulan</th>
                    <th className="py-2.5 px-3 text-right">Kasus</th>
                    <th className="py-2.5 px-3 text-right">Qty Return</th>
                    <th className="py-2.5 px-3 text-right">Rp Return</th>
                    <th className="py-2.5 px-3 text-right">Net Sales (NS)</th>
                    <th className="py-2.5 px-3 text-right">% vs NS</th>
                    <th className="py-2.5 px-3 text-right">Sudah Release (K / Q / Rp)</th>
                    <th className="py-2.5 px-3 text-right">Masih Proses (K / Q / Rp)</th>
                    <th className="py-2.5 px-3 text-right">Belum Diproses (K / Q / Rp)</th>
                    <th className="py-2.5 px-3.5 text-right">Musnah (Qty / Rp)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {monthlyRecap.rows.map((r) => (
                    <tr key={r.monthVal} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                      <td className="py-2 px-3.5 font-bold text-[#5C4E0E] dark:text-white">{r.label}</td>
                      <td className="py-2 px-3 text-right font-mono-num">{formatCommaInt(r.cases)}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-semibold">
                        {formatCommaInt(r.qty)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                        {formatWholeIDR(r.rp)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {formatWholeIDR(r.ns)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold text-sky-700 dark:text-sky-300">
                        {formatPct(r.vsNsPct)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                        {r.relCases} / {formatCommaInt(r.relQty)} / {formatWholeIDR(r.relRp)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-amber-700 dark:text-amber-300 whitespace-nowrap">
                        {r.procCases} / {formatCommaInt(r.procQty)} / {formatWholeIDR(r.procRp)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-rose-600 dark:text-rose-400 whitespace-nowrap">
                        {r.pendCases} / {formatCommaInt(r.pendQty)} / {formatWholeIDR(r.pendRp)}
                      </td>
                      <td className="py-2 px-3.5 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                        {formatCommaInt(r.musnahQty)} / {formatWholeIDR(r.musnahRp)}
                      </td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                    <td className="py-2.5 px-3.5">Grand Total</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatCommaInt(monthlyRecap.totals.cases)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatCommaInt(monthlyRecap.totals.qty)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatWholeIDR(monthlyRecap.totals.rp)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatWholeIDR(monthlyRecap.totals.ns)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatPct(
                        monthlyRecap.totals.ns > 0
                          ? (monthlyRecap.totals.rp / monthlyRecap.totals.ns) * 100
                          : 0
                      )}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {monthlyRecap.totals.relCases} / {formatCommaInt(monthlyRecap.totals.relQty)} /{' '}
                      {formatWholeIDR(monthlyRecap.totals.relRp)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {monthlyRecap.totals.procCases} / {formatCommaInt(monthlyRecap.totals.procQty)} /{' '}
                      {formatWholeIDR(monthlyRecap.totals.procRp)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {monthlyRecap.totals.pendCases} / {formatCommaInt(monthlyRecap.totals.pendQty)} /{' '}
                      {formatWholeIDR(monthlyRecap.totals.pendRp)}
                    </td>
                    <td className="py-2.5 px-3.5 text-right font-mono-num">
                      {formatCommaInt(monthlyRecap.totals.musnahQty)} /{' '}
                      {formatWholeIDR(monthlyRecap.totals.musnahRp)}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
      </div>

      {/* ==================== 2. REPORT PER SUPPLIER ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Users className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              2. Report per Supplier
            </h2>
            <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
              {supplierRecap.rows.length} Supplier
            </span>
          </div>
          {supplierFilter !== 'all' && (
            <button
              type="button"
              onClick={() => setSupplierFilter('all')}
              className="text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602] hover:underline"
            >
              Reset Filter Supplier ({supplierFilter})
            </button>
          )}
        </div>
        <div className="overflow-x-auto max-h-[560px]">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                <tr>
                  <th className="py-2.5 px-3.5">Supplier</th>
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
                      className="py-2.5 px-3 text-right cursor-pointer select-none"
                    >
                      <span className="inline-flex items-center gap-1">
                        <span>{col.label}</span>
                        <ArrowUpDown className="w-3 h-3 opacity-50" />
                      </span>
                    </th>
                  ))}
                  <th className="py-2.5 px-3 text-right">Kontribusi (%)</th>
                  <th className="py-2.5 px-3 text-right">Sudah Release</th>
                  <th className="py-2.5 px-3 text-right">Masih Proses</th>
                  <th className="py-2.5 px-3 text-right">Belum Diproses</th>
                  <th className="py-2.5 px-3 text-right">Musnah</th>
                  <th
                    onClick={() => {
                      if (supSortKey === 'avgAging') setSupSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setSupSortKey('avgAging');
                        setSupSortDir('desc');
                      }
                    }}
                    className="py-2.5 px-3.5 text-right cursor-pointer select-none"
                  >
                    <span className="inline-flex items-center gap-1">
                      <span>Avg Aging (Hari)</span>
                      <ArrowUpDown className="w-3 h-3 opacity-50" />
                    </span>
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {supplierRecap.rows.map((s) => (
                  <tr
                    key={s.supplier}
                    onClick={() => {
                      setSupplierFilter((prev) => (prev === s.supplier ? 'all' : s.supplier));
                      setDetailPage(1);
                    }}
                    className={`cursor-pointer transition-colors ${
                      supplierFilter === s.supplier
                        ? 'bg-[#DDD5B8]/50 dark:bg-indigo-950/50'
                        : 'hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40'
                    }`}
                  >
                    <td className="py-2.5 px-3.5 font-bold text-[#5C4E0E] dark:text-[#F9A602] hover:underline">
                      {s.supplier}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(s.cases)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                      {formatCommaInt(s.qty)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      {formatWholeIDR(s.rpReturn)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatPct(s.sharePct)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                      {formatCommaInt(s.release)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-amber-700 dark:text-amber-300">
                      {formatCommaInt(s.process)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-rose-600 dark:text-rose-400">
                      {formatCommaInt(s.pending)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(s.musnah)}</td>
                    <td className="py-2.5 px-3.5 text-right font-mono-num font-semibold">
                      {s.avgAging} hr
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700">
                  <td className="py-2.5 px-3.5">Grand Total</td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(kpiSummary.totalCases)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(kpiSummary.totalQty)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(supplierRecap.grandRp)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">100.00%</td>
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.relCases)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.procCases)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.pendCases)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(supplierRecap.rows.reduce((s, r) => s + r.musnah, 0))}
                  </td>
                  <td className="py-2.5 px-3.5 text-right font-mono-num">-</td>
                </tr>
              </tfoot>
            </table>
          </div>
      </div>

      {/* ==================== 3. ANALISA ISSUE & ITEM ORIGIN ==================== */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Left: Rekap per Issue */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                3A. Rekap per Issue
              </h2>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-[#DDD5B8]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700">
                  <tr>
                    <th className="py-2.5 px-3.5">Issue</th>
                    <th className="py-2.5 px-3 text-right">Kasus</th>
                    <th className="py-2.5 px-3 text-right">Qty</th>
                    <th className="py-2.5 px-3 text-right">Rp Return</th>
                    <th className="py-2.5 px-3.5 text-right">% Share</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {issueAndOriginRecap.issueRows.map((i) => {
                    const barW = Math.max(4, Math.round((i.rpReturn / issueAndOriginRecap.maxIssueRp) * 100));
                    return (
                      <tr key={i.issue} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                        <td className="py-2.5 px-3.5 min-w-[140px]">
                          <div className="font-bold text-[#5C4E0E] dark:text-white">{i.issue}</div>
                          <div className="w-full h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 mt-1 overflow-hidden">
                            <div
                              className="h-full rounded-full bg-[#5C4E0E] dark:bg-[#F9A602]"
                              style={{ width: `${barW}%` }}
                            />
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(i.cases)}</td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                          {formatCommaInt(i.qty)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                          {formatWholeIDR(i.rpReturn)}
                        </td>
                        <td className="py-2.5 px-3.5 text-right font-mono-num font-semibold">
                          {formatPct(i.sharePct)}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot>
                  <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700">
                    <td className="py-2.5 px-3.5">Grand Total</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.totalCases)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.totalQty)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatWholeIDR(issueAndOriginRecap.totalRp)}
                    </td>
                    <td className="py-2.5 px-3.5 text-right font-mono-num">100.00%</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>

          {/* Right: Rekap per Item Origin / Toko */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                3B. Rekap per Item Origin / Toko
              </h2>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-[#DDD5B8]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700">
                  <tr>
                    <th className="py-2.5 px-3.5">Item Origin</th>
                    <th className="py-2.5 px-3 text-right">Kasus</th>
                    <th className="py-2.5 px-3 text-right">Qty</th>
                    <th className="py-2.5 px-3 text-right">Rp Return</th>
                    <th className="py-2.5 px-3.5 text-right">Release / Proses / Belum</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {issueAndOriginRecap.originRows.map((o) => (
                    <tr key={o.origin} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                      <td className="py-2.5 px-3.5 font-bold text-[#5C4E0E] dark:text-white">{o.origin}</td>
                      <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(o.cases)}</td>
                      <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                        {formatCommaInt(o.qty)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                        {formatWholeIDR(o.rpReturn)}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-mono-num whitespace-nowrap">
                        <span className="text-emerald-700 dark:text-emerald-400">{o.release}</span>
                        {' / '}
                        <span className="text-amber-700 dark:text-amber-300">{o.process}</span>
                        {' / '}
                        <span className="text-rose-600 dark:text-rose-400">{o.pending}</span>
                      </td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700">
                    <td className="py-2.5 px-3.5">Grand Total</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.totalCases)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(kpiSummary.totalQty)}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatWholeIDR(issueAndOriginRecap.totalRp)}
                    </td>
                    <td className="py-2.5 px-3.5 text-right font-mono-num">
                      {kpiSummary.relCases} / {kpiSummary.procCases} / {kpiSummary.pendCases}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
      </div>

      {/* ==================== 4. DETAIL ITEM, STATUS, AGING & SLA ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex items-center gap-2">
              <Search className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                4. Detail Item, Status, Aging &amp; SLA
              </h2>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
                {formatCommaInt(detailRows.length)} Item
              </span>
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

              <select
                value={slaFilter}
                onChange={(e) => {
                  setSlaFilter(e.target.value as 'all' | 'overdue' | 'onsla');
                  setDetailPage(1);
                }}
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Semua SLA</option>
                <option value="overdue">Overdue / Lewat Waktu</option>
                <option value="onsla">On SLA</option>
              </select>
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

          <div className="overflow-x-auto max-h-[540px]">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                <tr>
                  <th
                    onClick={() => {
                      if (detailSortKey === 'entryDateISO') setDetailSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setDetailSortKey('entryDateISO');
                        setDetailSortDir('desc');
                      }
                    }}
                    className="py-2.5 px-3 cursor-pointer"
                  >
                    Entry Date
                  </th>
                  <th className="py-2.5 px-3">Item Code</th>
                  <th className="py-2.5 px-3">Item Name</th>
                  <th className="py-2.5 px-3">Origin</th>
                  <th className="py-2.5 px-3">Supplier</th>
                  <th
                    onClick={() => {
                      if (detailSortKey === 'qty') setDetailSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setDetailSortKey('qty');
                        setDetailSortDir('desc');
                      }
                    }}
                    className="py-2.5 px-3 text-right cursor-pointer"
                  >
                    Qty
                  </th>
                  <th className="py-2.5 px-3 text-right">HPP</th>
                  <th
                    onClick={() => {
                      if (detailSortKey === 'rpReturn') setDetailSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setDetailSortKey('rpReturn');
                        setDetailSortDir('desc');
                      }
                    }}
                    className="py-2.5 px-3 text-right cursor-pointer"
                  >
                    Rp Return
                  </th>
                  <th className="py-2.5 px-3">Issue</th>
                  <th className="py-2.5 px-3">Detail Issue</th>
                  <th className="py-2.5 px-3">RO Number</th>
                  <th className="py-2.5 px-3">Plan Return</th>
                  <th className="py-2.5 px-3">Actual Return</th>
                  <th className="py-2.5 px-3">Status</th>
                  <th className="py-2.5 px-3">PIC</th>
                  <th
                    onClick={() => {
                      if (detailSortKey === 'agingDays') setDetailSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
                      else {
                        setDetailSortKey('agingDays');
                        setDetailSortDir('desc');
                      }
                    }}
                    className="py-2.5 px-3 text-right cursor-pointer"
                  >
                    Aging
                  </th>
                  <th className="py-2.5 px-3 text-center">SLA</th>
                  <th className="py-2.5 px-3.5">Notes</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {paginatedDetailRows.map((d) => {
                  const grpMeta = getGroupBadgeMeta(d.statusGroup, d.isMusnah);
                  return (
                    <tr
                      key={d.id}
                      className={`transition-colors ${
                        d.overdue
                          ? 'bg-rose-50/35 dark:bg-rose-950/15 hover:bg-rose-50/70 dark:hover:bg-rose-950/30'
                          : 'hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40'
                      }`}
                    >
                      <td className="py-2 px-3 whitespace-nowrap font-mono-num">
                        {d.entryDateISO ? formatDateID(d.entryDateISO) : '-'}
                      </td>
                      <td className="py-2 px-3 font-mono-num text-[#7A6A22] dark:text-amber-300 whitespace-nowrap">
                        {d.itemCode}
                      </td>
                      <td className="py-2 px-3 font-semibold text-[#5C4E0E] dark:text-white min-w-[190px]">
                        {d.itemName}
                      </td>
                      <td className="py-2 px-3 whitespace-nowrap font-semibold">{d.itemOrigin}</td>
                      <td className="py-2 px-3 min-w-[150px]">{d.supplier}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        {formatCommaInt(d.qty)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {d.hasHpp ? formatWholeIDR(d.hpp) : '-'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                        {formatWholeIDR(d.rpReturn)}
                      </td>
                      <td className="py-2 px-3 whitespace-nowrap font-bold">{d.issue}</td>
                      <td className="py-2 px-3 min-w-[170px] text-slate-600 dark:text-slate-300">
                        {d.detailIssue || '-'}
                      </td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">{d.roNumber || '-'}</td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">
                        {d.planReturnDate ? formatDateID(d.planReturnDate) : '-'}
                      </td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">
                        {d.actualReturnDate ? formatDateID(d.actualReturnDate) : '-'}
                      </td>
                      <td className="py-2 px-3 whitespace-nowrap">
                        <div className="font-semibold text-[#5C4E0E] dark:text-slate-100">{d.status}</div>
                        <span
                          className={`inline-flex items-center px-1.5 py-0.2 rounded-full text-[9px] font-bold border mt-0.5 ${grpMeta.cls}`}
                        >
                          {grpMeta.label}
                        </span>
                      </td>
                      <td className="py-2 px-3 whitespace-nowrap font-semibold">{d.currentPic}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold whitespace-nowrap">
                        {d.agingDays} hr
                      </td>
                      <td className="py-2 px-3 text-center whitespace-nowrap">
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
                      <td className="py-2 px-3.5 min-w-[170px] text-slate-600 dark:text-slate-300">
                        {d.notes || '-'}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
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
