import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Calendar,
  CalendarCheck2,
  CheckCircle2,
  ChevronDown,
  Clock,
  Download,
  FileBarChart2,
  FileSpreadsheet,
  Filter,
  Loader2,
  PackageCheck,
  Pencil,
  RefreshCw,
  ShoppingCart,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { formatDateID, formatIDR, formatNumber, formatPercent } from '../../utils/formatters';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { TablePagination } from '../common/TablePagination';
import {
  DAY_NAME_ID_LIST,
  JwpScheduleRow,
  PO_SYNC_EVENT,
  PoKendalaNotesMap,
  PoMonitoringSupplierRow,
  PurchaseOrderLine,
  ReceiveOrderLine,
  computePoMonitoring,
  computePoReportAnalytics,
  downloadJwpTemplateXlsx,
  exportJsonToXlsx,
  generateJwpOccurrencesForRange,
  getMonthDateRange,
  getTodayLocalISO,
  getWeekDateRangeContaining,
  getWeekOfMonth,
  loadPurchaseOrderStore,
  parseDmyTimestampMs,
  parseJwpFile,
  parsePurchaseOrderFile,
  parseReceiveOrderFile,
  saveJwpRows,
  saveKendalaNotes,
  savePurchaseOrders,
  saveReceiveOrders,
} from '../../utils/purchaseOrderEngine';

export type PurchaseOrderViewMode = 'jwp' | 'monitoring' | 'report';

const MONTHS_ID = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
] as const;

const PAGE_SIZE = 50;

interface FilterPillConfig {
  key: string;
  label: string;
  shortLabel: string;
  options: ExcelFilterOption[];
  selected: string[];
  widthClass?: string;
}

const StandardizedFilterStrip: React.FC<{
  pills: FilterPillConfig[];
  openKey: string | null;
  onToggleOpen: (key: string | null) => void;
  onApply: (key: string, nextValues: string[], isAll: boolean) => void;
  onResetAll: () => void;
}> = ({ pills, openKey, onToggleOpen, onApply, onResetAll }) => {
  const hasAnyActive = pills.some((p) => p.selected.length > 0);
  return (
    <div className="no-print px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800/90 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-2">
      <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
        <Filter className="w-3 h-3 text-[#F9A602]" />
        <span>Filter:</span>
      </span>

      {pills.map((pill) => {
        const isActive = pill.selected.length > 0;
        const isOpen = openKey === pill.key;
        const singleLabel =
          pill.selected.length === 1
            ? pill.options.find((o) => o.value === pill.selected[0])?.label ?? pill.selected[0]
            : '';
        const displayLabel =
          pill.selected.length === 1
            ? `${pill.shortLabel}: ${singleLabel}`
            : pill.selected.length > 1
              ? `${pill.shortLabel} (${pill.selected.length})`
              : `${pill.label}: Semua`;

        return (
          <div key={pill.key} className="relative">
            <button
              type="button"
              onClick={() => onToggleOpen(isOpen ? null : pill.key)}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[220px] ${
                isActive || isOpen
                  ? 'border-[#F9A602] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300 font-semibold'
                  : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
              }`}
              title={`Filter ${pill.label} (${pill.options.length} pilihan)`}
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
                key={pill.key}
                className="absolute left-0 top-full mt-1.5 z-50"
                widthClass={pill.widthClass ?? 'w-72'}
                options={pill.options}
                selectedValues={pill.selected}
                emptyMeansAll
                onApply={(nextValues, isAll) => {
                  onApply(pill.key, nextValues, isAll);
                  onToggleOpen(null);
                }}
                onCancel={() => onToggleOpen(null)}
              />
            )}
          </div>
        );
      })}

      {hasAnyActive && (
        <button
          type="button"
          onClick={onResetAll}
          className="inline-flex items-center gap-1 ml-1 text-xs font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline whitespace-nowrap shrink-0"
        >
          <X className="w-3.5 h-3.5" />
          <span>Reset Filter</span>
        </button>
      )}
    </div>
  );
};

export const PurchaseOrderView: React.FC<{ mode: PurchaseOrderViewMode }> = ({ mode }) => {
  const { pushToast } = useRetailStore();

  // Auto-open to current real-time date/period whenever window opens
  const todayISO = useMemo(() => getTodayLocalISO(), []);
  const nowYear = Number(todayISO.slice(0, 4)) || new Date().getFullYear();
  const nowMonth = Number(todayISO.slice(5, 7)) || new Date().getMonth() + 1;

  const [selectedYear, setSelectedYear] = useState<number>(nowYear);
  const [selectedMonth, setSelectedMonth] = useState<number>(nowMonth);
  const [jwpScope, setJwpScope] = useState<'recap' | 'month' | 'week' | 'today' | 'master'>('month');
  const [reportSubTab, setReportSubTab] = useState<'supplier' | 'po' | 'ro'>('supplier');
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');

  const [jwpRows, setJwpRows] = useState<JwpScheduleRow[]>([]);
  const [poLines, setPoLines] = useState<PurchaseOrderLine[]>([]);
  const [roLines, setRoLines] = useState<ReceiveOrderLine[]>([]);
  const [kendalaNotes, setKendalaNotes] = useState<PoKendalaNotesMap>({});
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [isImporting, setIsImporting] = useState<boolean>(false);

  // Filter states per view
  const [openFilterKey, setOpenFilterKey] = useState<string | null>(null);
  const [filters, setFilters] = useState<Record<string, string[]>>({});
  const [page, setPage] = useState<number>(1);

  // Manual Kendala Edit Modal
  const [editingKendala, setEditingKendala] = useState<{
    supplierRow: PoMonitoringSupplierRow;
    extraCount: number;
    note: string;
  } | null>(null);

  const jwpFileInputRef = useRef<HTMLInputElement | null>(null);
  const poFileInputRef = useRef<HTMLInputElement | null>(null);
  const roFileInputRef = useRef<HTMLInputElement | null>(null);

  const hydrate = useCallback(async () => {
    setIsLoading(true);
    try {
      const store = await loadPurchaseOrderStore();
      setJwpRows(store.jwp);
      setPoLines(store.po);
      setRoLines(store.ro);
      setKendalaNotes(store.kendala);
    } finally {
      setIsLoading(false);
    }
  }, []);

  useEffect(() => {
    void hydrate();
    const onUpdated = () => void hydrate();
    window.addEventListener(PO_SYNC_EVENT, onUpdated);
    return () => window.removeEventListener(PO_SYNC_EVENT, onUpdated);
  }, [hydrate]);

  // Reset filters & page when switching submenu/tab/period
  useEffect(() => {
    setFilters({});
    setOpenFilterKey(null);
    setPage(1);
  }, [mode, reportSubTab, jwpScope, selectedYear, selectedMonth]);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const periodLabel = `${MONTHS_ID[selectedMonth - 1]} ${selectedYear}`;

  const activeRange = useMemo(() => {
    if (mode === 'jwp') {
      if (jwpScope === 'today') return { startISO: todayISO, endISO: todayISO };
      if (jwpScope === 'week') return getWeekDateRangeContaining(todayISO);
    }
    return getMonthDateRange(selectedYear, selectedMonth);
  }, [mode, jwpScope, todayISO, selectedYear, selectedMonth]);

  const availableYears = useMemo(() => {
    const set = new Set<number>([nowYear - 1, nowYear, nowYear + 1, selectedYear]);
    poLines.forEach((l) => {
      const y = Number(l.dateISO.slice(0, 4));
      if (y >= 2020 && y <= 2035) set.add(y);
    });
    roLines.forEach((l) => {
      const y = Number(l.dateISO.slice(0, 4));
      if (y >= 2020 && y <= 2035) set.add(y);
    });
    return Array.from(set).sort((a, b) => b - a);
  }, [nowYear, selectedYear, poLines, roLines]);

  // Quick-jump chips for months that have imported PO or RO data
  const importedMonths = useMemo(() => {
    const s = new Set<string>();
    poLines.forEach((l) => {
      if (l.dateISO.length >= 7) s.add(l.dateISO.slice(0, 7));
    });
    roLines.forEach((l) => {
      if (l.dateISO.length >= 7) s.add(l.dateISO.slice(0, 7));
    });
    return Array.from(s).sort((a, b) => b.localeCompare(a)).slice(0, 6);
  }, [poLines, roLines]);

  // ==================== IMPORT HANDLERS ====================

  const handleImportJwp = async (file?: File) => {
    if (!file) return;
    setIsImporting(true);
    try {
      const parsed = await parseJwpFile(file);
      if (parsed.rows.length === 0) {
        pushToast('Tidak ada baris jadwal JWP yang terbaca dari file.', 'warning');
        return;
      }
      let nextRows: JwpScheduleRow[];
      if (importMode === 'replace') {
        nextRows = parsed.rows;
      } else {
        const map = new Map<string, JwpScheduleRow>();
        jwpRows.forEach((r) => map.set(r.id, r));
        parsed.rows.forEach((r) => {
          const prev = map.get(r.id);
          if (!prev) {
            map.set(r.id, r);
          } else {
            map.set(r.id, {
              ...prev,
              ...r,
              scheduledDatesByMonth:
                prev.scheduledDatesByMonth || r.scheduledDatesByMonth
                  ? {
                      ...(prev.scheduledDatesByMonth ?? {}),
                      ...(r.scheduledDatesByMonth ?? {}),
                    }
                  : undefined,
              targetPoByMonth:
                prev.targetPoByMonth || r.targetPoByMonth
                  ? {
                      ...(prev.targetPoByMonth ?? {}),
                      ...(r.targetPoByMonth ?? {}),
                    }
                  : undefined,
            });
          }
        });
        nextRows = Array.from(map.values()).sort((a, b) => a.no - b.no);
      }
      await saveJwpRows(nextRows);
      setJwpRows(nextRows);
      if (parsed.detectedPeriodKey && /^\d{4}-\d{2}$/.test(parsed.detectedPeriodKey)) {
        const yr = Number(parsed.detectedPeriodKey.slice(0, 4));
        const mo = Number(parsed.detectedPeriodKey.slice(5, 7));
        if (yr >= 2020 && mo >= 1 && mo <= 12) {
          setSelectedYear(yr);
          setSelectedMonth(mo);
        }
      }
      if (parsed.format === 'monthly-recap') {
        setJwpScope('recap');
      }
      pushToast(
        parsed.format === 'monthly-recap'
          ? `Import Rekap Jadwal PO Bulanan berhasil: ${parsed.rows.length.toLocaleString('id-ID')} supplier dimuat${parsed.detectedPeriodKey ? ` (${parsed.detectedPeriodKey})` : ''}.`
          : `Import JWP berhasil: ${parsed.rows.length.toLocaleString('id-ID')} jadwal supplier dimuat (${importMode === 'replace' ? 'Replace' : 'Merge'}).`,
        'success'
      );
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal mengimpor file JWP.', 'warning');
    } finally {
      setIsImporting(false);
      if (jwpFileInputRef.current) jwpFileInputRef.current.value = '';
    }
  };

  const handleImportPo = async (file?: File) => {
    if (!file) return;
    setIsImporting(true);
    try {
      const parsed = await parsePurchaseOrderFile(file);
      if (parsed.rows.length === 0) {
        pushToast('Tidak ada baris Purchase Order yang terbaca dari file.', 'warning');
        return;
      }
      let nextRows: PurchaseOrderLine[];
      if (importMode === 'replace') {
        nextRows = parsed.rows;
      } else {
        const map = new Map<string, PurchaseOrderLine>();
        poLines.forEach((r) => map.set(r.id, r));
        parsed.rows.forEach((r) => map.set(r.id, r));
        nextRows = Array.from(map.values());
      }
      await savePurchaseOrders(nextRows);
      setPoLines(nextRows);
      const uniquePo = new Set(parsed.rows.map((r) => r.orderNo)).size;
      pushToast(
        `Import Report PO berhasil: ${parsed.rows.length.toLocaleString('id-ID')} baris (${uniquePo.toLocaleString('id-ID')} No. PO).`,
        'success'
      );
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal mengimpor file Purchase Orders.', 'warning');
    } finally {
      setIsImporting(false);
      if (poFileInputRef.current) poFileInputRef.current.value = '';
    }
  };

  const handleImportRo = async (file?: File) => {
    if (!file) return;
    setIsImporting(true);
    try {
      const parsed = await parseReceiveOrderFile(file);
      if (parsed.rows.length === 0) {
        pushToast('Tidak ada baris Receive Order yang terbaca dari file.', 'warning');
        return;
      }
      let nextRows: ReceiveOrderLine[];
      if (importMode === 'replace') {
        nextRows = parsed.rows;
      } else {
        const map = new Map<string, ReceiveOrderLine>();
        roLines.forEach((r) => map.set(r.id, r));
        parsed.rows.forEach((r) => map.set(r.id, r));
        nextRows = Array.from(map.values());
      }
      await saveReceiveOrders(nextRows);
      setRoLines(nextRows);
      const uniqueRo = new Set(parsed.rows.map((r) => r.receiveOrderNo)).size;
      pushToast(
        `Import Receive Order (RO) berhasil: ${parsed.rows.length.toLocaleString('id-ID')} baris (${uniqueRo.toLocaleString('id-ID')} No. RO).`,
        'success'
      );
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal mengimpor file Receive Orders.', 'warning');
    } finally {
      setIsImporting(false);
      if (roFileInputRef.current) roFileInputRef.current.value = '';
    }
  };

  const handleSaveManualKendala = async () => {
    if (!editingKendala) return;
    const noteKey = `${periodKey}::${editingKendala.supplierRow.key}`;
    const next: PoKendalaNotesMap = { ...kendalaNotes };
    if (editingKendala.extraCount <= 0 && !editingKendala.note.trim()) {
      delete next[noteKey];
    } else {
      next[noteKey] = {
        extraKendalaCount: Math.max(0, Math.round(editingKendala.extraCount)),
        note: editingKendala.note.trim(),
        updatedAtISO: new Date().toISOString(),
      };
    }
    await saveKendalaNotes(next);
    setKendalaNotes(next);
    setEditingKendala(null);
    pushToast('Catatan & jumlah kendala monitoring berhasil disimpan.', 'success');
  };

  const applyFilter = (key: string, nextValues: string[], isAll: boolean) => {
    setFilters((prev) => ({ ...prev, [key]: isAll ? [] : nextValues }));
    setPage(1);
  };

  // ==================== COMPUTED DATA PER SUBMENU ====================

  // 1. JWP Occurrences
  const jwpOccurrences = useMemo(
    () =>
      generateJwpOccurrencesForRange({
        jwpRows,
        poLines,
        startISO: activeRange.startISO,
        endISO: activeRange.endISO,
        todayISO,
      }),
    [jwpRows, poLines, activeRange.startISO, activeRange.endISO, todayISO]
  );

  const jwpTodayCount = useMemo(
    () =>
      generateJwpOccurrencesForRange({
        jwpRows,
        poLines,
        startISO: todayISO,
        endISO: todayISO,
        todayISO,
      }).length,
    [jwpRows, poLines, todayISO]
  );

  const jwpWeekCount = useMemo(() => {
    const wk = getWeekDateRangeContaining(todayISO);
    return generateJwpOccurrencesForRange({
      jwpRows,
      poLines,
      startISO: wk.startISO,
      endISO: wk.endISO,
      todayISO,
    }).length;
  }, [jwpRows, poLines, todayISO]);

  // Calendar metadata & exact scheduled dates per JWP supplier for the Rekap Bulanan 1..31 grid
  const recapCalendarDays = useMemo(() => {
    const SHORT_WD = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'] as const;
    const lastDay = new Date(Date.UTC(selectedYear, selectedMonth, 0)).getUTCDate();
    const mm = String(selectedMonth).padStart(2, '0');
    const out: Array<{ day: number; iso: string; weekdayShort: string; isSunday: boolean }> = [];
    for (let d = 1; d <= lastDay; d++) {
      const dt = new Date(Date.UTC(selectedYear, selectedMonth - 1, d));
      const dow = dt.getUTCDay();
      out.push({
        day: d,
        iso: `${selectedYear}-${mm}-${String(d).padStart(2, '0')}`,
        weekdayShort: SHORT_WD[dow],
        isSunday: dow === 0,
      });
    }
    return out;
  }, [selectedYear, selectedMonth]);

  const recapMonthOccurrences = useMemo(() => {
    const rng = getMonthDateRange(selectedYear, selectedMonth);
    return generateJwpOccurrencesForRange({
      jwpRows,
      poLines,
      startISO: rng.startISO,
      endISO: rng.endISO,
      todayISO,
    });
  }, [jwpRows, poLines, selectedYear, selectedMonth, todayISO]);

  const recapScheduledByRowId = useMemo(() => {
    const map = new Map<string, Set<string>>();
    for (let i = 0; i < recapMonthOccurrences.length; i++) {
      const o = recapMonthOccurrences[i];
      let set = map.get(o.jwpRow.id);
      if (!set) {
        set = new Set<string>();
        map.set(o.jwpRow.id, set);
      }
      set.add(o.scheduledDateISO);
    }
    return map;
  }, [recapMonthOccurrences]);

  // 2. Monitoring Analytics
  const monitoringData = useMemo(
    () =>
      computePoMonitoring({
        jwpRows,
        poLines,
        roLines,
        kendalaNotes,
        periodKey,
        startISO: activeRange.startISO,
        endISO: activeRange.endISO,
        todayISO,
      }),
    [jwpRows, poLines, roLines, kendalaNotes, periodKey, activeRange.startISO, activeRange.endISO, todayISO]
  );

  // 3. Report Analytics
  const reportData = useMemo(
    () =>
      computePoReportAnalytics({
        jwpRows,
        poLines,
        roLines,
        startISO: activeRange.startISO,
        endISO: activeRange.endISO,
      }),
    [jwpRows, poLines, roLines, activeRange.startISO, activeRange.endISO]
  );

  // ==================== FILTERED LISTS & PILL CONFIGS ====================

  const uniqueSorted = (vals: string[]) =>
    Array.from(new Set(vals.filter((v) => v && v.trim()))).sort((a, b) => a.localeCompare(b, 'id'));

  const jwpFilteredOccurrences = useMemo(() => {
    return jwpOccurrences.filter((o) => {
      if (filters.pic?.length && !filters.pic.includes(o.jwpRow.pic)) return false;
      if (filters.hariPo?.length && !filters.hariPo.includes(o.jwpRow.hariPo)) return false;
      if (filters.minggu?.length && !filters.minggu.includes(`Minggu ${o.weekOfMonth}`)) return false;
      if (filters.status?.length && !filters.status.includes(o.status)) return false;
      if (filters.supplier?.length && !filters.supplier.includes(o.jwpRow.supplier)) return false;
      return true;
    });
  }, [jwpOccurrences, filters]);

  const jwpFilteredMaster = useMemo(() => {
    return jwpRows.filter((r) => {
      if (filters.pic?.length && !filters.pic.includes(r.pic)) return false;
      if (filters.hariPo?.length && !filters.hariPo.includes(r.hariPo)) return false;
      if (filters.minggu?.length && !filters.minggu.includes(r.mingguKe)) return false;
      if (filters.supplier?.length && !filters.supplier.includes(r.supplier)) return false;
      return true;
    });
  }, [jwpRows, filters]);

  const jwpFilterPills: FilterPillConfig[] = useMemo(() => {
    if (jwpScope === 'master') {
      return [
        {
          key: 'pic',
          label: 'PIC',
          shortLabel: 'PIC',
          options: uniqueSorted(jwpRows.map((r) => r.pic)).map((v) => ({ value: v, label: v })),
          selected: filters.pic ?? [],
          widthClass: 'w-56',
        },
        {
          key: 'hariPo',
          label: 'Hari PO',
          shortLabel: 'Hari PO',
          options: DAY_NAME_ID_LIST.filter((d) => jwpRows.some((r) => r.hariPo === d)).map((v) => ({
            value: v,
            label: v,
          })),
          selected: filters.hariPo ?? [],
          widthClass: 'w-52',
        },
        {
          key: 'minggu',
          label: 'Minggu ke-',
          shortLabel: 'Minggu',
          options: uniqueSorted(jwpRows.map((r) => r.mingguKe)).map((v) => ({
            value: v,
            label: `Minggu ${v}`,
          })),
          selected: filters.minggu ?? [],
          widthClass: 'w-52',
        },
        {
          key: 'supplier',
          label: 'Supplier',
          shortLabel: 'Supplier',
          options: uniqueSorted(jwpRows.map((r) => r.supplier)).map((v) => ({ value: v, label: v })),
          selected: filters.supplier ?? [],
          widthClass: 'w-80',
        },
      ];
    }
    return [
      {
        key: 'pic',
        label: 'PIC',
        shortLabel: 'PIC',
        options: uniqueSorted(jwpOccurrences.map((o) => o.jwpRow.pic)).map((v) => ({ value: v, label: v })),
        selected: filters.pic ?? [],
        widthClass: 'w-56',
      },
      {
        key: 'hariPo',
        label: 'Hari PO',
        shortLabel: 'Hari PO',
        options: DAY_NAME_ID_LIST.filter((d) => jwpOccurrences.some((o) => o.jwpRow.hariPo === d)).map(
          (v) => ({ value: v, label: v })
        ),
        selected: filters.hariPo ?? [],
        widthClass: 'w-52',
      },
      {
        key: 'minggu',
        label: 'Minggu ke-',
        shortLabel: 'Minggu',
        options: uniqueSorted(jwpOccurrences.map((o) => `Minggu ${o.weekOfMonth}`)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.minggu ?? [],
        widthClass: 'w-52',
      },
      {
        key: 'status',
        label: 'Status PO',
        shortLabel: 'Status',
        options: uniqueSorted(jwpOccurrences.map((o) => o.status)).map((v) => ({ value: v, label: v })),
        selected: filters.status ?? [],
        widthClass: 'w-64',
      },
      {
        key: 'supplier',
        label: 'Supplier',
        shortLabel: 'Supplier',
        options: uniqueSorted(jwpOccurrences.map((o) => o.jwpRow.supplier)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.supplier ?? [],
        widthClass: 'w-80',
      },
    ];
  }, [jwpScope, jwpRows, jwpOccurrences, filters]);

  const monFilteredSuppliers = useMemo(() => {
    return monitoringData.supplierRows.filter((r) => {
      if (filters.pic?.length && !filters.pic.includes(r.pic)) return false;
      if (filters.status?.length && !filters.status.includes(r.statusLabel)) return false;
      if (filters.kendala?.length) {
        const hasK = r.totalKendala > 0 ? 'Ada Kendala' : 'Tanpa Kendala';
        if (!filters.kendala.includes(hasK)) return false;
      }
      if (filters.supplier?.length && !filters.supplier.includes(r.supplier)) return false;
      return true;
    });
  }, [monitoringData.supplierRows, filters]);

  const monFilterPills: FilterPillConfig[] = useMemo(
    () => [
      {
        key: 'pic',
        label: 'PIC',
        shortLabel: 'PIC',
        options: uniqueSorted(monitoringData.supplierRows.map((r) => r.pic)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.pic ?? [],
        widthClass: 'w-56',
      },
      {
        key: 'status',
        label: 'Status',
        shortLabel: 'Status',
        options: uniqueSorted(monitoringData.supplierRows.map((r) => r.statusLabel)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.status ?? [],
        widthClass: 'w-56',
      },
      {
        key: 'kendala',
        label: 'Kendala',
        shortLabel: 'Kendala',
        options: [
          { value: 'Ada Kendala', label: 'Ada Kendala' },
          { value: 'Tanpa Kendala', label: 'Tanpa Kendala' },
        ],
        selected: filters.kendala ?? [],
        widthClass: 'w-56',
      },
      {
        key: 'supplier',
        label: 'Supplier',
        shortLabel: 'Supplier',
        options: uniqueSorted(monitoringData.supplierRows.map((r) => r.supplier)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.supplier ?? [],
        widthClass: 'w-80',
      },
    ],
    [monitoringData.supplierRows, filters]
  );

  const reportFilteredSuppliers = useMemo(() => {
    return reportData.supplierSummaries.filter((r) => {
      if (filters.pic?.length && !filters.pic.includes(r.pic)) return false;
      if (filters.supplier?.length && !filters.supplier.includes(r.supplier)) return false;
      return true;
    });
  }, [reportData.supplierSummaries, filters]);

  const reportFilteredPo = useMemo(() => {
    return reportData.scopedPoLines.filter((r) => {
      if (filters.supplier?.length && !filters.supplier.includes(r.supplierName)) return false;
      if (filters.status?.length && !filters.status.includes(r.status)) return false;
      if (filters.postedBy?.length && !filters.postedBy.includes(r.postedBy)) return false;
      if (filters.item?.length && !filters.item.includes(`${r.itemCode} — ${r.itemName}`)) return false;
      return true;
    });
  }, [reportData.scopedPoLines, filters]);

  const reportFilteredRo = useMemo(() => {
    return reportData.scopedRoLines.filter((r) => {
      if (filters.supplier?.length && !filters.supplier.includes(r.supplierName)) return false;
      if (filters.status?.length && !filters.status.includes(r.status)) return false;
      if (filters.postedBy?.length && !filters.postedBy.includes(r.postedBy)) return false;
      if (filters.item?.length && !filters.item.includes(`${r.itemCode} — ${r.itemName}`)) return false;
      return true;
    });
  }, [reportData.scopedRoLines, filters]);

  const reportFilterPills: FilterPillConfig[] = useMemo(() => {
    if (reportSubTab === 'supplier') {
      return [
        {
          key: 'pic',
          label: 'PIC',
          shortLabel: 'PIC',
          options: uniqueSorted(reportData.supplierSummaries.map((r) => r.pic)).map((v) => ({
            value: v,
            label: v,
          })),
          selected: filters.pic ?? [],
          widthClass: 'w-56',
        },
        {
          key: 'supplier',
          label: 'Supplier',
          shortLabel: 'Supplier',
          options: uniqueSorted(reportData.supplierSummaries.map((r) => r.supplier)).map((v) => ({
            value: v,
            label: v,
          })),
          selected: filters.supplier ?? [],
          widthClass: 'w-80',
        },
      ];
    }
    const src = reportSubTab === 'po' ? reportData.scopedPoLines : reportData.scopedRoLines;
    return [
      {
        key: 'supplier',
        label: 'Supplier',
        shortLabel: 'Supplier',
        options: uniqueSorted(src.map((r) => r.supplierName)).map((v) => ({ value: v, label: v })),
        selected: filters.supplier ?? [],
        widthClass: 'w-80',
      },
      {
        key: 'status',
        label: 'Status',
        shortLabel: 'Status',
        options: uniqueSorted(src.map((r) => r.status)).map((v) => ({ value: v, label: v })),
        selected: filters.status ?? [],
        widthClass: 'w-52',
      },
      {
        key: 'postedBy',
        label: 'Posted By',
        shortLabel: 'User',
        options: uniqueSorted(src.map((r) => r.postedBy)).map((v) => ({ value: v, label: v })),
        selected: filters.postedBy ?? [],
        widthClass: 'w-56',
      },
      {
        key: 'item',
        label: 'Item',
        shortLabel: 'Item',
        options: uniqueSorted(src.map((r) => `${r.itemCode} — ${r.itemName}`)).map((v) => ({
          value: v,
          label: v,
        })),
        selected: filters.item ?? [],
        widthClass: 'w-80',
      },
    ];
  }, [reportSubTab, reportData, filters]);

  // ==================== EXPORT HANDLERS ====================

  const handleExportCurrentView = () => {
    if (mode === 'jwp') {
      if (jwpScope === 'recap') {
        exportJsonToXlsx(
          jwpFilteredMaster.map((r) => {
            const set = recapScheduledByRowId.get(r.id);
            const rowObj: Record<string, string | number> = {
              No: r.no,
              Supplier: r.supplier,
              'PIC Staf': r.pic,
              'Hari PO': r.hariPo,
              'Jam PO': r.jamPo || '',
              'Frek/bln': r.frekPerBulan ?? '',
              Siklus: r.siklus || `tiap ${r.periodeMinggu} mg (ke-${r.mingguKe})`,
            };
            recapCalendarDays.forEach((cd) => {
              rowObj[`${cd.weekdayShort} ${cd.day}`] = set?.has(cd.iso) ? '●' : '';
            });
            rowObj['Total Target PO'] =
              r.targetPoByMonth?.[periodKey] !== undefined
                ? r.targetPoByMonth[periodKey]
                : set?.size ?? 0;
            return rowObj;
          }),
          'Rekap_Jadwal_PO',
          `Rekap_Jadwal_PO_${periodKey}.xlsx`
        );
      } else if (jwpScope === 'master') {
        exportJsonToXlsx(
          jwpFilteredMaster.map((r) => ({
            No: r.no,
            Supplier: r.supplier,
            PIC: r.pic,
            'Hari PO': r.hariPo,
            'Jam PO': r.jamPo || '',
            'Frek/bln': r.frekPerBulan ?? '',
            Siklus: r.siklus || '',
            'Hari Kirim': r.hariKirim,
            'Lead Time': r.leadTime,
            'Periode (minggu)': r.periodeMinggu,
            'Minggu ke-': r.mingguKe,
            Keterangan: r.keterangan,
          })),
          'Master_JWP',
          `Master_JWP_${periodKey}.xlsx`
        );
      } else {
        exportJsonToXlsx(
          jwpFilteredOccurrences.map((o, idx) => ({
            No: idx + 1,
            'Tanggal PO': o.scheduledDateISO,
            'Minggu ke-': o.weekOfMonth,
            'Hari PO': o.jwpRow.hariPo,
            Supplier: o.jwpRow.supplier,
            PIC: o.jwpRow.pic,
            'Hari Kirim': o.jwpRow.hariKirim,
            'Lead Time (Hari)': o.jwpRow.leadTime,
            'Est. Tgl Kirim': o.estDeliveryDateISO,
            'Periode (Mgg)': o.jwpRow.periodeMinggu,
            'Status PO': o.status,
            'No. PO Aktual': o.matchedPoNos.join(', '),
            Keterangan: o.jwpRow.keterangan,
          })),
          'Jadwal_PO',
          `JWP_Jadwal_PO_${periodKey}.xlsx`
        );
      }
      return;
    }

    if (mode === 'monitoring') {
      exportJsonToXlsx(
        monFilteredSuppliers.map((r, idx) => ({
          No: idx + 1,
          Supplier: r.supplier,
          PIC: r.pic,
          'Hari PO': r.hariPo,
          'Target PO': r.targetPo,
          'Actual PO': r.actualPo,
          'Pencapaian PO%': Number(r.pencapaianPoPct.toFixed(1)),
          'RO Diterima': r.roCount,
          'Service Level%': Number(r.serviceLevelPct.toFixed(1)),
          'Total Kendala': r.totalKendala,
          'Detail Kendala': r.kendalaDetails.join('; '),
          'Catatan Kendala': r.manualNote,
          'Nilai PO (Rp)': Math.round(r.totalPoAmount),
          'Nilai RO (Rp)': Math.round(r.totalRoAmount),
        })),
        'Monitoring_PO',
        `Monitoring_PO_${periodKey}.xlsx`
      );
      return;
    }

    if (reportSubTab === 'supplier') {
      exportJsonToXlsx(
        reportFilteredSuppliers.map((r, idx) => ({
          No: idx + 1,
          Supplier: r.supplier,
          PIC: r.pic,
          'Jml PO': r.poCount,
          'Jml RO': r.roCount,
          'PO Qty': r.poQty,
          'RO Qty': r.roQty,
          'Return Qty': r.returnQty,
          'Balance Qty': r.balanceQty,
          'Fill Rate Qty%': Number(r.fillRateQtyPct.toFixed(1)),
          'Service Level%': Number(r.avgServiceLevelPct.toFixed(1)),
          'Total Amount PO': Math.round(r.totalPoAmount),
          'RO Amount': Math.round(r.totalRoAmount),
          'Balance Amount': Math.round(r.balanceAmount),
          'Lead Time JWP (Hr)': r.leadTimeJwp ?? '-',
          'Lead Time Aktual (Hr)': r.avgActualLeadTimeDays !== null ? Number(r.avgActualLeadTimeDays.toFixed(1)) : '-',
          'Avg Unloading (Mnt)': r.avgUnloadingMinutes !== null ? Number(r.avgUnloadingMinutes.toFixed(1)) : '-',
        })),
        'Report_PO_Supplier',
        `Report_PO_Supplier_${periodKey}.xlsx`
      );
    } else if (reportSubTab === 'po') {
      exportJsonToXlsx(
        reportFilteredPo.map((r) => ({
          Date: r.dateISO,
          'Order No.': r.orderNo,
          'Supplier ID': r.supplierId,
          'Supplier Name': r.supplierName,
          'Item Code': r.itemCode,
          'Item Name': r.itemName,
          Qty: r.qty,
          'RO Qty': r.roQty,
          'Balance Qty': r.balanceQty,
          'Service Level%': r.serviceLevelPct,
          UOM: r.uom,
          Price: r.price,
          'Total Amount': r.totalAmount,
          'RO Amount': r.roAmount,
          'Balance Amount': r.balanceAmount,
          Status: r.status,
          'Posted by': r.postedBy,
          'Authorized by': r.authorizedBy,
        })),
        'Detail_PO',
        `Detail_Purchase_Orders_${periodKey}.xlsx`
      );
    } else {
      exportJsonToXlsx(
        reportFilteredRo.map((r) => ({
          Date: r.dateISO,
          'Receive Order No.': r.receiveOrderNo,
          'Purchase Order No.': r.purchaseOrderNo,
          'Delivery Order No.': r.deliveryOrderNo,
          'Supplier ID': r.supplierId,
          'Supplier Name': r.supplierName,
          'Item Code': r.itemCode,
          'Item Name': r.itemName,
          Qty: r.qty,
          'Pack UOM': r.packUom,
          Status: r.status,
          'Unloading Time': r.unloadingTime,
          'Finish Unloading Time': r.finishUnloadingTime,
          'Posted by': r.postedBy,
          'RN Closed by': r.rnClosedBy,
        })),
        'Detail_RO',
        `Detail_Receive_Orders_${periodKey}.xlsx`
      );
    }
  };

  // ==================== HEADER META ====================
  const headerMeta =
    mode === 'jwp'
      ? {
          title: 'JWP (Jadwal PO)',
          subtitle: `Daftar supplier yang harus di-PO sesuai periode aktif (${periodLabel}) — otomatis membuka periode saat ini (${formatDateID(todayISO)}, Minggu ke-${getWeekOfMonth(todayISO)}).`,
          icon: CalendarCheck2,
        }
      : mode === 'monitoring'
        ? {
            title: 'Monitoring Purchase Order',
            subtitle: `Import Report PO & Receive Order (RO) serta pantau Target PO, Actual PO, Pencapaian PO%, dan Total Kendala periode ${periodLabel}.`,
            icon: ShoppingCart,
          }
        : {
            title: 'Report Purchase Order & Receive Order',
            subtitle: `Analisa realisasi PO vs RO, Service Level, Fill Rate, Lead Time aktual, dan durasi Unloading periode ${periodLabel}.`,
            icon: FileBarChart2,
          };

  const HeaderIcon = headerMeta.icon;

  return (
    <div className="space-y-4">
      {/* Hidden File Inputs */}
      <input
        ref={jwpFileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv,.tsv"
        className="hidden"
        onChange={(e) => void handleImportJwp(e.target.files?.[0])}
      />
      <input
        ref={poFileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv,.tsv"
        className="hidden"
        onChange={(e) => void handleImportPo(e.target.files?.[0])}
      />
      <input
        ref={roFileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv,.tsv"
        className="hidden"
        onChange={(e) => void handleImportRo(e.target.files?.[0])}
      />

      {/* Top Header & Action Bar */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-3.5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-[#FAF5E4] dark:bg-indigo-950/60 border border-[#E8E2CC] dark:border-indigo-500/30 text-[#5C4E0E] dark:text-indigo-300 flex items-center justify-center shrink-0">
              <HeaderIcon className="w-5 h-5" />
            </div>
            <div>
              <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                {headerMeta.title}
              </h1>
            </div>
          </div>

          {/* Right Toolbar: Period Selector + Import / Export Buttons */}
          <div className="flex flex-wrap items-center gap-2 no-print">
            {/* Unified Period Calendar Picker */}
            {(() => {
              const { startDate, endDate } = monthYearToRangeISO(selectedYear, selectedMonth);
              return (
                <SingleCalendarRangePicker
                  startDate={startDate}
                  endDate={endDate}
                  onChangeRange={(_, endISO) => {
                    const { year, month } = extractYearMonthFromISO(endISO);
                    setSelectedYear(year);
                    setSelectedMonth(month);
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}

            {/* Merge / Replace toggle for Import modes */}
            {(mode === 'jwp' || mode === 'monitoring') && (
              <div className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-slate-200 dark:border-slate-700 text-[11px]">
                {(['merge', 'replace'] as const).map((m) => (
                  <button
                    key={m}
                    type="button"
                    onClick={() => setImportMode(m)}
                    className={`px-2 py-1 rounded-lg font-semibold transition-colors ${
                      importMode === m
                        ? 'bg-white dark:bg-slate-700 text-slate-900 dark:text-white shadow-2xs'
                        : 'text-slate-500 dark:text-slate-400'
                    }`}
                  >
                    {m === 'merge' ? 'Merge' : 'Replace'}
                  </button>
                ))}
              </div>
            )}

            {/* Import Buttons */}
            {mode === 'jwp' && (
              <>
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => jwpFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 disabled:opacity-60 text-white text-xs font-semibold transition-colors cursor-pointer"
                >
                  {isImporting ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Upload className="w-3.5 h-3.5" />}
                  <span>Import File JWP</span>
                </button>
                <button
                  type="button"
                  onClick={downloadJwpTemplateXlsx}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>Template JWP</span>
                </button>
              </>
            )}

            {mode === 'monitoring' && (
              <>
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => poFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 disabled:opacity-60 text-white text-xs font-semibold transition-colors cursor-pointer"
                >
                  {isImporting ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Upload className="w-3.5 h-3.5" />}
                  <span>Import Report PO</span>
                </button>
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => roFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white text-xs font-semibold transition-colors cursor-pointer"
                >
                  {isImporting ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Upload className="w-3.5 h-3.5" />}
                  <span>Import Receive Order (RO)</span>
                </button>
              </>
            )}

            <button
              type="button"
              onClick={handleExportCurrentView}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Excel</span>
            </button>
          </div>
        </div>

        {/* Quick Period Jump Chips (Current Month + Months with Imported PO/RO) */}
        <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-[#F2ECD8] dark:border-slate-800 text-xs">
          <div className="flex flex-wrap items-center gap-1.5">
            {mode === 'jwp' && (
              <>
                {(
                  [
                    { id: 'recap', label: `Rekap Bulanan (${jwpRows.length})` },
                    { id: 'month', label: `Bulan ${MONTHS_ID[selectedMonth - 1]} (${jwpOccurrences.length})` },
                    { id: 'today', label: `Harus PO Hari Ini (${jwpTodayCount})` },
                    { id: 'week', label: `Minggu Ini (${jwpWeekCount})` },
                    { id: 'master', label: `Master JWP (${jwpRows.length})` },
                  ] as const
                ).map((s) => (
                  <button
                    key={s.id}
                    type="button"
                    onClick={() => setJwpScope(s.id)}
                    className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors ${
                      jwpScope === s.id
                        ? 'bg-[#F9A602] text-white'
                        : 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-700'
                    }`}
                  >
                    {s.label}
                  </button>
                ))}
              </>
            )}

            {(mode === 'monitoring' || mode === 'report') && importedMonths.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5">
                <span className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">
                  Bulan Data PO/RO Tersedia:
                </span>
                {importedMonths.map((ym) => {
                  const [yStr, mStr] = ym.split('-');
                  const yNum = Number(yStr);
                  const mNum = Number(mStr);
                  const active = yNum === selectedYear && mNum === selectedMonth;
                  return (
                    <button
                      key={ym}
                      type="button"
                      onClick={() => {
                        setSelectedYear(yNum);
                        setSelectedMonth(mNum);
                      }}
                      className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition-colors ${
                        active
                          ? 'bg-[#F9A602] text-white'
                          : 'bg-indigo-50 dark:bg-slate-800 text-[#F9A602] dark:text-indigo-300 hover:bg-indigo-100 dark:hover:bg-slate-700'
                      }`}
                    >
                      {MONTHS_ID[mNum - 1]?.slice(0, 3)} {yNum}
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          <div className="flex items-center gap-3 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            <span>Master JWP: <strong>{jwpRows.length}</strong></span>
            <span>Baris PO: <strong>{poLines.length.toLocaleString('id-ID')}</strong></span>
            <span>Baris RO: <strong>{roLines.length.toLocaleString('id-ID')}</strong></span>
            <button
              type="button"
              onClick={() => void hydrate()}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 font-sans font-semibold transition-colors cursor-pointer"
              title="Refresh data PO, RO, & JWP dari database"
            >
              <RefreshCw className={`w-3 h-3 text-[#7A6A22] dark:text-indigo-400 ${isLoading ? 'animate-spin' : ''}`} />
              <span>{isLoading ? 'Memuat...' : 'Refresh'}</span>
            </button>
          </div>
        </div>
      </div>

      {/* ==================== MODE 1: JWP (JADWAL PO) ==================== */}
      {mode === 'jwp' && (
        <>
          {/* JWP KPI Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Total Jadwal PO ({jwpScope === 'today' ? 'Hari Ini' : jwpScope === 'week' ? 'Minggu Ini' : periodLabel})
              </div>
              <div className="text-2xl font-bold font-mono-num text-slate-900 dark:text-white mt-1">
                {formatNumber(jwpFilteredOccurrences.length, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Dari {formatNumber(jwpRows.length, 0)} supplier di Master JWP
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Harus PO Hari Ini ({formatDateID(todayISO)})
              </div>
              <div className="text-2xl font-bold font-mono-num text-[#F9A602] dark:text-indigo-400 mt-1">
                {formatNumber(jwpTodayCount, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Minggu ke-{getWeekOfMonth(todayISO)} · {formatNumber(jwpWeekCount, 0)} jadwal minggu ini
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Sudah Realisasi PO
              </div>
              <div className="text-2xl font-bold font-mono-num text-slate-900 dark:text-emerald-400 mt-1">
                {formatNumber(jwpFilteredOccurrences.filter((o) => o.status === 'Sudah PO').length, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Cocok otomatis dengan data Report PO
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Terlewat / Belum PO
              </div>
              <div className="text-2xl font-bold font-mono-num text-red-600 dark:text-rose-400 mt-1">
                {formatNumber(
                  jwpFilteredOccurrences.filter((o) => o.status === 'Terlewat / Belum PO').length,
                  0
                )}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Jadwal PO lewat hari ini tanpa No. PO
              </div>
            </div>
          </div>

          {/* JWP Table Card */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
            <StandardizedFilterStrip
              pills={jwpFilterPills}
              openKey={openFilterKey}
              onToggleOpen={setOpenFilterKey}
              onApply={applyFilter}
              onResetAll={() => {
                setFilters({});
                setPage(1);
              }}
            />

            <div className="overflow-auto max-h-[62vh]">
              {jwpScope === 'recap' ? (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#1B365D] dark:bg-slate-800 text-white font-bold text-[11px]">
                      <th rowSpan={2} className="sticky left-0 z-30 bg-[#1B365D] dark:bg-slate-800 py-2 px-2.5 border-b border-r border-slate-600/50 text-center w-10">
                        No
                      </th>
                      <th rowSpan={2} className="sticky left-10 z-30 bg-[#1B365D] dark:bg-slate-800 py-2 px-3 border-b border-r border-slate-600/50 min-w-[180px]">
                        Supplier
                      </th>
                      <th rowSpan={2} className="py-2 px-2.5 border-b border-r border-slate-600/50 whitespace-nowrap">
                        PIC Staf
                      </th>
                      <th rowSpan={2} className="py-2 px-2.5 border-b border-r border-slate-600/50 whitespace-nowrap">
                        Hari PO
                      </th>
                      <th rowSpan={2} className="py-2 px-2 border-b border-r border-slate-600/50 text-center whitespace-nowrap">
                        Jam PO
                      </th>
                      <th rowSpan={2} className="py-2 px-2 border-b border-r border-slate-600/50 text-right whitespace-nowrap">
                        Frek/bln
                      </th>
                      <th rowSpan={2} className="py-2 px-2.5 border-b border-r border-slate-600/50 whitespace-nowrap">
                        Siklus
                      </th>
                      {recapCalendarDays.map((cd) => (
                        <th
                          key={`wd-${cd.day}`}
                          className={`py-1 px-1 text-center border-b border-r border-slate-600/40 min-w-[28px] text-[10px] ${
                            cd.isSunday ? 'bg-red-700 text-white' : 'bg-[#1B365D] dark:bg-slate-800 text-slate-100'
                          }`}
                        >
                          {cd.weekdayShort}
                        </th>
                      ))}
                      <th rowSpan={2} className="py-2 px-2.5 border-b border-l border-slate-600/50 text-center whitespace-nowrap">
                        Total Target PO
                      </th>
                    </tr>
                    <tr className="bg-[#23477A] dark:bg-slate-900 text-white font-mono-num text-[11px]">
                      {recapCalendarDays.map((cd) => (
                        <th
                          key={`dn-${cd.day}`}
                          className={`py-1 px-1 text-center border-b border-r border-slate-600/40 ${
                            cd.isSunday
                              ? 'bg-red-800/90 text-white'
                              : cd.iso === todayISO
                                ? 'bg-[#F9A602] text-white font-bold'
                                : ''
                          }`}
                        >
                          {cd.day}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {jwpFilteredMaster.length === 0 ? (
                      <tr>
                        <td colSpan={8 + recapCalendarDays.length} className="py-10 text-center text-slate-400">
                          Belum ada data Rekap Jadwal PO Bulanan. Klik <strong>Import File JWP</strong> untuk mengunggah file REKAP JADWAL PO BULANAN.
                        </td>
                      </tr>
                    ) : (
                      jwpFilteredMaster.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => {
                        const scheduledSet = recapScheduledByRowId.get(r.id);
                        const totalTarget =
                          r.targetPoByMonth?.[periodKey] !== undefined
                            ? r.targetPoByMonth[periodKey]
                            : scheduledSet?.size ?? 0;
                        return (
                          <tr key={r.id} className="hover:bg-slate-50/90 dark:hover:bg-slate-800/50">
                            <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 py-1.5 px-2.5 text-center font-mono-num text-slate-700 dark:text-slate-300 border-r border-slate-100 dark:border-slate-800">
                              {r.no}
                            </td>
                            <td className="sticky left-10 z-10 bg-white dark:bg-slate-900 py-1.5 px-3 font-semibold text-slate-900 dark:text-white border-r border-slate-100 dark:border-slate-800 whitespace-nowrap">
                              {r.supplier}
                            </td>
                            <td className="py-1.5 px-2.5 font-semibold text-[#F9A602] dark:text-indigo-300 whitespace-nowrap">
                              {r.pic}
                            </td>
                            <td className="py-1.5 px-2.5 text-slate-800 dark:text-slate-200 whitespace-nowrap">
                              {r.hariPo}
                            </td>
                            <td className="py-1.5 px-2 text-center font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                              {r.jamPo || '-'}
                            </td>
                            <td className="py-1.5 px-2 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                              {r.frekPerBulan !== undefined
                                ? r.frekPerBulan.toLocaleString('id-ID', {
                                    minimumFractionDigits: 2,
                                    maximumFractionDigits: 2,
                                  })
                                : '-'}
                            </td>
                            <td className="py-1.5 px-2.5 text-slate-700 dark:text-slate-300 whitespace-nowrap">
                              {r.siklus || `tiap ${r.periodeMinggu} mg (ke-${r.mingguKe})`}
                            </td>
                            {recapCalendarDays.map((cd) => {
                              const hasDot = scheduledSet?.has(cd.iso) ?? false;
                              return (
                                <td
                                  key={`${r.id}-${cd.day}`}
                                  className={`py-1.5 px-1 text-center border-l border-slate-100 dark:border-slate-800 ${
                                    hasDot
                                      ? 'bg-sky-100 dark:bg-sky-900/50 text-sky-900 dark:text-sky-200 font-bold'
                                      : cd.isSunday
                                        ? 'bg-rose-50/40 dark:bg-rose-950/20'
                                        : ''
                                  }`}
                                  title={hasDot ? `${r.supplier} · PO ${formatDateID(cd.iso)}` : undefined}
                                >
                                  {hasDot ? '●' : ''}
                                </td>
                              );
                            })}
                            <td className="py-1.5 px-2.5 text-center font-mono-num font-bold bg-sky-50/70 dark:bg-slate-800/80 text-slate-900 dark:text-white border-l border-slate-200 dark:border-slate-700">
                              {totalTarget}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              ) : jwpScope === 'master' ? (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 w-12">No</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">PIC</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Hari PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Jam PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Frek/bln</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Siklus</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Hari Kirim</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Lead Time</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Periode (Mgg)</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Minggu ke-</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Keterangan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {jwpFilteredMaster.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="py-10 text-center text-slate-400">
                          Belum ada data Master JWP. Klik tombol <strong>Import File JWP</strong> untuk mengunggah file jadwal PO.
                        </td>
                      </tr>
                    ) : (
                      jwpFilteredMaster.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => (
                        <tr key={r.id} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/50">
                          <td className="py-2 px-3 font-mono-num text-slate-900 dark:text-slate-300">{r.no}</td>
                          <td className="py-2 px-3 font-semibold text-slate-900 dark:text-white">{r.supplier}</td>
                          <td className="py-2 px-3 font-semibold text-[#F9A602] dark:text-indigo-300">{r.pic}</td>
                          <td className="py-2 px-3 text-slate-800 dark:text-slate-200">{r.hariPo}</td>
                          <td className="py-2 px-3 text-center font-mono-num text-slate-700 dark:text-slate-300">{r.jamPo || '-'}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-700 dark:text-slate-300">
                            {r.frekPerBulan !== undefined ? r.frekPerBulan.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '-'}
                          </td>
                          <td className="py-2 px-3 text-slate-700 dark:text-slate-300 whitespace-nowrap">{r.siklus || '-'}</td>
                          <td className="py-2 px-3 text-slate-700 dark:text-slate-300">{r.hariKirim || '-'}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{r.leadTime} hr</td>
                          <td className="py-2 px-3 text-center font-mono-num text-slate-900 dark:text-slate-200">{r.periodeMinggu}</td>
                          <td className="py-2 px-3 text-center font-mono-num text-slate-900 dark:text-slate-200">{r.mingguKe}</td>
                          <td className="py-2 px-3 text-slate-600 dark:text-slate-400 max-w-xs truncate" title={r.keterangan}>
                            {r.keterangan || '-'}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              ) : (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Tanggal PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center whitespace-nowrap">Minggu ke-</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Hari PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">PIC</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Hari Kirim</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Lead Time</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Est. Kirim</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center whitespace-nowrap">Status PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">No. PO Aktual</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Keterangan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {jwpFilteredOccurrences.length === 0 ? (
                      <tr>
                        <td colSpan={11} className="py-10 text-center text-slate-400">
                          {jwpRows.length === 0
                            ? 'Belum ada data jadwal JWP. Silakan klik "Import File JWP" di atas.'
                            : 'Tidak ada jadwal supplier yang harus di-PO pada periode & filter yang dipilih.'}
                        </td>
                      </tr>
                    ) : (
                      jwpFilteredOccurrences
                        .slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE)
                        .map((o) => {
                          const isTodayRow = o.scheduledDateISO === todayISO;
                          return (
                            <tr
                              key={o.occurrenceId}
                              className={`transition-colors ${
                                isTodayRow
                                  ? 'bg-indigo-50/70 dark:bg-indigo-950/30 hover:bg-indigo-100/70'
                                  : 'hover:bg-slate-50/80 dark:hover:bg-slate-800/40'
                              }`}
                            >
                              <td className="py-2 px-3 font-mono-num font-semibold text-slate-900 dark:text-slate-100 whitespace-nowrap">
                                {formatDateID(o.scheduledDateISO)}
                                {isTodayRow && (
                                  <span className="ml-1.5 px-1.5 py-0.5 rounded bg-[#F9A602] text-white text-[9px] font-bold">
                                    HARI INI
                                  </span>
                                )}
                              </td>
                              <td className="py-2 px-3 text-center font-mono-num text-slate-900 dark:text-slate-200">
                                Mgg {o.weekOfMonth}
                              </td>
                              <td className="py-2 px-3 text-slate-800 dark:text-slate-200 whitespace-nowrap">
                                {o.jwpRow.hariPo}
                              </td>
                              <td className="py-2 px-3 font-semibold text-slate-900 dark:text-white">
                                {o.jwpRow.supplier}
                              </td>
                              <td className="py-2 px-3 font-semibold text-[#F9A602] dark:text-indigo-300 whitespace-nowrap">
                                {o.jwpRow.pic}
                              </td>
                              <td className="py-2 px-3 text-slate-700 dark:text-slate-300 whitespace-nowrap">
                                {o.jwpRow.hariKirim}
                              </td>
                              <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200 whitespace-nowrap">
                                {o.jwpRow.leadTime} hr
                              </td>
                              <td className="py-2 px-3 font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                                {formatDateID(o.estDeliveryDateISO)}
                              </td>
                              <td className="py-2 px-3 text-center whitespace-nowrap">
                                <span
                                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold ${
                                    o.status === 'Sudah PO'
                                      ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                                      : o.status === 'Harus PO Hari Ini'
                                        ? 'bg-indigo-100 text-[#F9A602] dark:bg-indigo-950/70 dark:text-indigo-300'
                                        : o.status === 'Terlewat / Belum PO'
                                          ? 'bg-rose-50 text-red-600 dark:bg-rose-950/60 dark:text-rose-300'
                                          : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300'
                                  }`}
                                >
                                  {o.status}
                                </span>
                              </td>
                              <td className="py-2 px-3 font-mono-num text-[11px] text-slate-700 dark:text-slate-300 whitespace-nowrap">
                                {o.matchedPoNos.length > 0 ? o.matchedPoNos.join(', ') : '-'}
                              </td>
                              <td className="py-2 px-3 text-slate-600 dark:text-slate-400 max-w-xs truncate" title={o.jwpRow.keterangan}>
                                {o.jwpRow.keterangan || '-'}
                              </td>
                            </tr>
                          );
                        })
                    )}
                  </tbody>
                </table>
              )}
            </div>

            <div className="px-4 py-2 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
              {jwpRows.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    if (window.confirm('Hapus seluruh data Master JWP?')) {
                      void saveJwpRows([]);
                      setJwpRows([]);
                    }
                  }}
                  className="inline-flex items-center gap-1 text-[11px] font-semibold text-rose-600 hover:underline"
                >
                  <Trash2 className="w-3 h-3" />
                  <span>Kosongkan Master JWP</span>
                </button>
              )}
              <TablePagination
                currentPage={page}
                totalItems={
                  jwpScope === 'master' || jwpScope === 'recap'
                    ? jwpFilteredMaster.length
                    : jwpFilteredOccurrences.length
                }
                pageSize={PAGE_SIZE}
                onPageChange={setPage}
                unitLabel="jadwal"
              />
            </div>
          </div>
        </>
      )}

      {/* ==================== MODE 2: MONITORING PO ==================== */}
      {mode === 'monitoring' && (
        <>
          {/* 4 Requested Monitoring KPI Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Target PO ({periodLabel})
              </div>
              <div className="text-2xl font-bold font-mono-num text-slate-900 dark:text-white mt-1">
                {formatNumber(monitoringData.totals.targetPo, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Sesuai jadwal JWP periode aktif
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Actual PO
              </div>
              <div className="text-2xl font-bold font-mono-num text-slate-900 dark:text-emerald-400 mt-1">
                {formatNumber(monitoringData.totals.actualPo, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                {formatNumber(monitoringData.totals.totalRoDocs, 0)} Receive Order (RO) tercatat
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Pencapaian PO%
              </div>
              <div
                className={`text-2xl font-bold font-mono-num mt-1 ${
                  monitoringData.totals.pencapaianPoPct < 80 && monitoringData.totals.targetPo > 0
                    ? 'text-red-600 dark:text-rose-400'
                    : 'text-slate-900 dark:text-emerald-400'
                }`}
              >
                {formatPercent(monitoringData.totals.pencapaianPoPct, false, 1)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Avg Service Level: {formatPercent(monitoringData.totals.avgServiceLevelPct, false, 1)}
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                Total Kendala
              </div>
              <div
                className={`text-2xl font-bold font-mono-num mt-1 ${
                  monitoringData.totals.totalKendala > 0
                    ? 'text-red-600 dark:text-rose-400'
                    : 'text-slate-900 dark:text-emerald-400'
                }`}
              >
                {formatNumber(monitoringData.totals.totalKendala, 0)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Belum PO, telat, SL &lt;100%, balance/retur &amp; manual
              </div>
            </div>
          </div>

          {/* Table 1: Rekap Monitoring per PIC (Exact requested columns!) */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
            <div className="px-4 py-2.5 bg-[#FAF5E4] dark:bg-slate-800/80 border-b border-[#E8E2CC] dark:border-slate-700 flex items-center justify-between">
              <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100 uppercase tracking-wide">
                Ringkasan Monitoring PO per PIC — {periodLabel}
              </span>
              <span className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                {monitoringData.picRows.length} PIC
              </span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">PIC</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Jml Supplier</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Target PO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Actual PO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Pencapaian PO%</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Total Kendala</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Avg Service Level%</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Total Nilai PO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Total Nilai RO</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {monitoringData.picRows.length === 0 ? (
                    <tr>
                      <td colSpan={9} className="py-8 text-center text-slate-400">
                        Belum ada data monitoring untuk {periodLabel}. Import file JWP, Report PO, atau Receive Order terlebih dahulu.
                      </td>
                    </tr>
                  ) : (
                    monitoringData.picRows.map((p) => (
                      <tr key={p.pic} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                        <td className="py-2 px-3 font-bold text-slate-900 dark:text-white">{p.pic}</td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{p.supplierCount}</td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900 dark:text-slate-100">{formatNumber(p.targetPo, 0)}</td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900 dark:text-emerald-400">{formatNumber(p.actualPo, 0)}</td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-bold ${
                            p.targetPo > 0 && p.pencapaianPoPct < 80
                              ? 'text-red-600 dark:text-rose-400'
                              : 'text-slate-900 dark:text-emerald-400'
                          }`}
                        >
                          {formatPercent(p.pencapaianPoPct, false, 1)}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-bold ${
                            p.totalKendala > 0
                              ? 'text-red-600 dark:text-rose-400'
                              : 'text-slate-900 dark:text-slate-300'
                          }`}
                        >
                          {formatNumber(p.totalKendala, 0)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">
                          {formatPercent(p.avgServiceLevelPct, false, 1)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">
                          {formatIDR(p.totalPoAmount)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">
                          {formatIDR(p.totalRoAmount)}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
                {monitoringData.picRows.length > 0 && (
                  <tfoot>
                    <tr className="bg-[#DDD5B8]/70 dark:bg-slate-800 font-bold border-t-2 border-slate-300 dark:border-slate-600">
                      <td className="py-2.5 px-3 text-slate-900 dark:text-white">Grand Total</td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-white">
                        {monitoringData.supplierRows.length}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-white">
                        {formatNumber(monitoringData.totals.targetPo, 0)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-emerald-400">
                        {formatNumber(monitoringData.totals.actualPo, 0)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-emerald-400">
                        {formatPercent(monitoringData.totals.pencapaianPoPct, false, 1)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-mono-num ${
                          monitoringData.totals.totalKendala > 0
                            ? 'text-red-600 dark:text-rose-400'
                            : 'text-slate-900 dark:text-white'
                        }`}
                      >
                        {formatNumber(monitoringData.totals.totalKendala, 0)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-white">
                        {formatPercent(monitoringData.totals.avgServiceLevelPct, false, 1)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-white">
                        {formatIDR(monitoringData.totals.totalPoAmount)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-900 dark:text-white">
                        {formatIDR(monitoringData.totals.totalRoAmount)}
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>

          {/* Table 2: Detail Monitoring per Supplier */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
            <StandardizedFilterStrip
              pills={monFilterPills}
              openKey={openFilterKey}
              onToggleOpen={setOpenFilterKey}
              onApply={applyFilter}
              onResetAll={() => {
                setFilters({});
                setPage(1);
              }}
            />

            <div className="overflow-auto max-h-[60vh]">
              <table className="w-full text-left border-separate border-spacing-0 text-xs">
                <thead className="sticky top-0 z-20">
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">PIC</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Target PO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Actual PO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Pencapaian PO%</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Jml RO</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Service Level%</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Total Kendala</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Rincian &amp; Catatan Kendala</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Status</th>
                    <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {monFilteredSuppliers.length === 0 ? (
                    <tr>
                      <td colSpan={11} className="py-10 text-center text-slate-400">
                        Belum ada data supplier untuk periode &amp; filter ini.
                      </td>
                    </tr>
                  ) : (
                    monFilteredSuppliers.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => (
                      <tr key={r.key} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                        <td className="py-2 px-3">
                          <div className="font-semibold text-slate-900 dark:text-white">{r.supplier}</div>
                          {r.poNos.length > 0 && (
                            <div className="text-[10px] font-mono-num text-slate-400 truncate max-w-[220px]" title={r.poNos.join(', ')}>
                              {r.poNos.slice(0, 2).join(', ')}
                              {r.poNos.length > 2 ? ` +${r.poNos.length - 2}` : ''}
                            </div>
                          )}
                        </td>
                        <td className="py-2 px-3 font-semibold text-[#F9A602] dark:text-indigo-300 whitespace-nowrap">{r.pic}</td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900 dark:text-slate-100">{r.targetPo}</td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900 dark:text-emerald-400">{r.actualPo}</td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-bold ${
                            r.targetPo > 0 && r.pencapaianPoPct < 80
                              ? 'text-red-600 dark:text-rose-400'
                              : 'text-slate-900 dark:text-emerald-400'
                          }`}
                        >
                          {formatPercent(r.pencapaianPoPct, false, 1)}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{r.roCount}</td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">
                          {r.actualPo > 0 ? formatPercent(r.serviceLevelPct, false, 1) : '-'}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-bold ${
                            r.totalKendala > 0
                              ? 'text-red-600 dark:text-rose-400'
                              : 'text-slate-900 dark:text-slate-300'
                          }`}
                        >
                          {r.totalKendala}
                        </td>
                        <td className="py-2 px-3 max-w-xs">
                          {r.kendalaDetails.length > 0 && (
                            <div className="flex flex-wrap gap-1">
                              {r.kendalaDetails.map((d) => (
                                <span
                                  key={d}
                                  className="px-1.5 py-0.5 rounded bg-rose-50 dark:bg-rose-950/60 text-red-600 dark:text-rose-300 text-[10px] font-medium"
                                >
                                  {d}
                                </span>
                              ))}
                            </div>
                          )}
                          {r.manualNote && (
                            <div className="text-[11px] text-slate-600 dark:text-slate-300 mt-0.5 truncate" title={r.manualNote}>
                              Catatan: {r.manualNote}
                            </div>
                          )}
                          {r.kendalaDetails.length === 0 && !r.manualNote && (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                        <td className="py-2 px-3 text-center whitespace-nowrap">
                          <span
                            className={`px-2 py-0.5 rounded-full text-[10px] font-bold ${
                              r.statusLabel === 'Tercapai'
                                ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                                : r.statusLabel === 'Sebagian'
                                  ? 'bg-amber-50 text-amber-700 dark:bg-amber-950/60 dark:text-amber-300'
                                  : r.statusLabel === 'Belum PO'
                                    ? 'bg-rose-50 text-red-600 dark:bg-rose-950/60 dark:text-rose-300'
                                    : 'bg-indigo-50 text-[#F9A602] dark:bg-indigo-950/60 dark:text-indigo-300'
                            }`}
                          >
                            {r.statusLabel}
                          </span>
                        </td>
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setEditingKendala({
                                supplierRow: r,
                                extraCount: r.manualKendalaCount,
                                note: r.manualNote,
                              })
                            }
                            className="p-1 rounded-lg text-slate-500 hover:text-[#F9A602] hover:bg-indigo-50 dark:hover:bg-indigo-950/50"
                            title="Input / Edit Kendala Manual"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            <div className="px-4 py-2 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-3">
                {poLines.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      if (window.confirm('Hapus seluruh data Purchase Order yang diimport?')) {
                        void savePurchaseOrders([]);
                        setPoLines([]);
                      }
                    }}
                    className="inline-flex items-center gap-1 text-[11px] font-semibold text-rose-600 hover:underline"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>Hapus Data PO</span>
                  </button>
                )}
                {roLines.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      if (window.confirm('Hapus seluruh data Receive Order (RO) yang diimport?')) {
                        void saveReceiveOrders([]);
                        setRoLines([]);
                      }
                    }}
                    className="inline-flex items-center gap-1 text-[11px] font-semibold text-rose-600 hover:underline"
                  >
                    <Trash2 className="w-3 h-3" />
                    <span>Hapus Data RO</span>
                  </button>
                )}
              </div>
              <TablePagination
                currentPage={page}
                totalItems={monFilteredSuppliers.length}
                pageSize={PAGE_SIZE}
                onPageChange={setPage}
                unitLabel="supplier"
              />
            </div>
          </div>
        </>
      )}

      {/* ==================== MODE 3: REPORT PO & RO ==================== */}
      {mode === 'report' && (
        <>
          {/* Report KPI Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                <span>Total Nilai PO</span>
                <ShoppingCart className="w-3.5 h-3.5" />
              </div>
              <div className="text-lg sm:text-xl font-bold font-mono-num text-slate-900 dark:text-white mt-1">
                {formatIDR(reportData.kpis.totalPoAmount)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                {formatNumber(reportData.kpis.uniquePoCount, 0)} No. PO · {formatNumber(reportData.scopedPoLines.length, 0)} baris item
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                <span>Total Nilai RO</span>
                <PackageCheck className="w-3.5 h-3.5" />
              </div>
              <div className="text-lg sm:text-xl font-bold font-mono-num text-slate-900 dark:text-emerald-400 mt-1">
                {formatIDR(reportData.kpis.totalRoAmount)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                {formatNumber(reportData.kpis.uniqueRoCount, 0)} No. RO · Balance: {formatIDR(reportData.kpis.balanceAmount)}
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                <span>Service Level &amp; Fill Rate</span>
                <CheckCircle2 className="w-3.5 h-3.5" />
              </div>
              <div className="text-lg sm:text-xl font-bold font-mono-num text-slate-900 dark:text-emerald-400 mt-1">
                {formatPercent(reportData.kpis.avgServiceLevelPct, false, 1)}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Fill Rate Qty: {formatPercent(reportData.kpis.fillRateQtyPct, false, 1)}
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="flex items-center justify-between text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 uppercase">
                <span>Lead Time &amp; Unloading</span>
                <Clock className="w-3.5 h-3.5" />
              </div>
              <div className="text-lg sm:text-xl font-bold font-mono-num text-slate-900 dark:text-indigo-300 mt-1">
                {reportData.kpis.avgActualLeadTimeDays !== null
                  ? `${reportData.kpis.avgActualLeadTimeDays.toFixed(1)} hari`
                  : '-'}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                Avg Unloading:{' '}
                {reportData.kpis.avgUnloadingMinutes !== null
                  ? `${reportData.kpis.avgUnloadingMinutes.toFixed(1)} menit`
                  : '-'}
              </div>
            </div>
          </div>

          {/* Sub-tabs for Report */}
          <div className="flex flex-wrap items-center gap-2">
            {(
              [
                { id: 'supplier', label: `Rekap per Supplier (${reportData.supplierSummaries.length})` },
                { id: 'po', label: `Detail Purchase Orders (${reportData.scopedPoLines.length})` },
                { id: 'ro', label: `Detail Receive Orders (${reportData.scopedRoLines.length})` },
              ] as const
            ).map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setReportSubTab(t.id)}
                className={`px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors ${
                  reportSubTab === t.id
                    ? 'bg-[#F9A602] text-white shadow-xs'
                    : 'bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                }`}
              >
                {t.label}
              </button>
            ))}
          </div>

          {/* Report Table Card */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden">
            <StandardizedFilterStrip
              pills={reportFilterPills}
              openKey={openFilterKey}
              onToggleOpen={setOpenFilterKey}
              onApply={applyFilter}
              onResetAll={() => {
                setFilters({});
                setPage(1);
              }}
            />

            <div className="overflow-auto max-h-[62vh]">
              {reportSubTab === 'supplier' && (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">PIC</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">PO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">RO</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">PO Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">RO Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Balance Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">SL%</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Total PO Rp</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">RO Rp</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">LT (JWP/Act)</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Unload</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {reportFilteredSuppliers.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="py-10 text-center text-slate-400">
                          Belum ada data PO / RO untuk periode {periodLabel}. Silakan import di menu Monitoring.
                        </td>
                      </tr>
                    ) : (
                      reportFilteredSuppliers.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => (
                        <tr key={r.supplier} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                          <td className="py-2 px-3 font-semibold text-slate-900 dark:text-white">{r.supplier}</td>
                          <td className="py-2 px-3 text-[#F9A602] dark:text-indigo-300 font-semibold">{r.pic}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{r.poCount}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{r.roCount}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatNumber(r.poQty, 0)}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatNumber(r.roQty, 0)}</td>
                          <td
                            className={`py-2 px-3 text-right font-mono-num font-semibold ${
                              r.balanceQty > 0 ? 'text-red-600 dark:text-rose-400' : 'text-slate-900 dark:text-slate-300'
                            }`}
                          >
                            {formatNumber(r.balanceQty, 0)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-emerald-400">
                            {formatPercent(r.avgServiceLevelPct, false, 1)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-100">{formatIDR(r.totalPoAmount)}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatIDR(r.totalRoAmount)}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                            {r.leadTimeJwp !== null ? `${r.leadTimeJwp}h` : '-'} /{' '}
                            {r.avgActualLeadTimeDays !== null ? `${r.avgActualLeadTimeDays.toFixed(1)}h` : '-'}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-700 dark:text-slate-300 whitespace-nowrap">
                            {r.avgUnloadingMinutes !== null ? `${r.avgUnloadingMinutes.toFixed(0)}m` : '-'}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}

              {reportSubTab === 'po' && (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Tanggal</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Order No.</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Item</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">RO Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Bal Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">SL%</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Total Amount</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">RO Amount</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Status</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Posted / Auth</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {reportFilteredPo.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="py-10 text-center text-slate-400">
                          Tidak ada detail Purchase Order pada periode {periodLabel}.
                        </td>
                      </tr>
                    ) : (
                      reportFilteredPo.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => (
                        <tr key={r.id} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                          <td className="py-2 px-3 font-mono-num whitespace-nowrap text-slate-900 dark:text-slate-200">{formatDateID(r.dateISO)}</td>
                          <td className="py-2 px-3 font-mono-num font-semibold text-[#F9A602] dark:text-indigo-300 whitespace-nowrap">{r.orderNo}</td>
                          <td className="py-2 px-3 font-medium text-slate-900 dark:text-white">{r.supplierName}</td>
                          <td className="py-2 px-3">
                            <div className="font-medium text-slate-900 dark:text-slate-100">{r.itemName}</div>
                            <div className="text-[10px] font-mono-num text-slate-400">{r.itemCode} · {r.uom}</div>
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatNumber(r.qty, 0)}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatNumber(r.roQty, 0)}</td>
                          <td className={`py-2 px-3 text-right font-mono-num ${r.balanceQty > 0 ? 'text-red-600 dark:text-rose-400 font-bold' : 'text-slate-900 dark:text-slate-300'}`}>
                            {formatNumber(r.balanceQty, 0)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num font-bold text-slate-900 dark:text-emerald-400">
                            {formatPercent(r.serviceLevelPct, false, 1)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-100">{formatIDR(r.totalAmount)}</td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200">{formatIDR(r.roAmount)}</td>
                          <td className="py-2 px-3 text-center whitespace-nowrap">
                            <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                              {r.status}
                            </span>
                          </td>
                          <td className="py-2 px-3 text-[11px] text-slate-600 dark:text-slate-400 whitespace-nowrap">
                            {r.postedBy || '-'} / {r.authorizedBy || '-'}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}

              {reportSubTab === 'ro' && (
                <table className="w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Tanggal</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Receive Order No.</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Purchase Order No.</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Supplier</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700">Item</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right">Qty</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-center">Status</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 text-right whitespace-nowrap">Durasi Unload</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Unloading By</th>
                      <th className="py-2.5 px-3 border-b border-slate-200 dark:border-slate-700 whitespace-nowrap">Posted / Closed</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {reportFilteredRo.length === 0 ? (
                      <tr>
                        <td colSpan={10} className="py-10 text-center text-slate-400">
                          Tidak ada detail Receive Order pada periode {periodLabel}.
                        </td>
                      </tr>
                    ) : (
                      reportFilteredRo.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map((r) => {
                        const uStart = parseDmyTimestampMs(r.unloadingTime);
                        const uEnd = parseDmyTimestampMs(r.finishUnloadingTime);
                        const unloadMin =
                          uStart !== null && uEnd !== null && uEnd >= uStart
                            ? (uEnd - uStart) / 60000
                            : null;
                        return (
                          <tr key={r.id} className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40">
                            <td className="py-2 px-3 font-mono-num whitespace-nowrap text-slate-900 dark:text-slate-200">{formatDateID(r.dateISO)}</td>
                            <td className="py-2 px-3 font-mono-num font-semibold text-emerald-700 dark:text-emerald-400 whitespace-nowrap">{r.receiveOrderNo}</td>
                            <td className="py-2 px-3 font-mono-num text-[#F9A602] dark:text-indigo-300 whitespace-nowrap">{r.purchaseOrderNo}</td>
                            <td className="py-2 px-3 font-medium text-slate-900 dark:text-white">{r.supplierName}</td>
                            <td className="py-2 px-3">
                              <div className="font-medium text-slate-900 dark:text-slate-100">{r.itemName}</div>
                              <div className="text-[10px] font-mono-num text-slate-400">{r.itemCode} · {r.packUom}</div>
                            </td>
                            <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900 dark:text-slate-100">{formatNumber(r.qty, 0)}</td>
                            <td className="py-2 px-3 text-center whitespace-nowrap">
                              <span className="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300">
                                {r.status}
                              </span>
                            </td>
                            <td className="py-2 px-3 text-right font-mono-num text-slate-900 dark:text-slate-200 whitespace-nowrap">
                              {unloadMin !== null ? `${unloadMin.toFixed(1)} mnt` : '-'}
                            </td>
                            <td className="py-2 px-3 text-slate-700 dark:text-slate-300 whitespace-nowrap">{r.unloadingBy || '-'}</td>
                            <td className="py-2 px-3 text-[11px] text-slate-600 dark:text-slate-400 whitespace-nowrap">
                              {r.postedBy || '-'} / {r.rnClosedBy || '-'}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              )}
            </div>

            <div className="px-4 py-2 border-t border-slate-100 dark:border-slate-800">
              <TablePagination
                currentPage={page}
                totalItems={
                  reportSubTab === 'supplier'
                    ? reportFilteredSuppliers.length
                    : reportSubTab === 'po'
                      ? reportFilteredPo.length
                      : reportFilteredRo.length
                }
                pageSize={PAGE_SIZE}
                onPageChange={setPage}
                unitLabel="baris"
              />
            </div>
          </div>
        </>
      )}

      {/* Modal Input Kendala Manual (Monitoring) */}
      {editingKendala && (
        <div
          className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4"
          onClick={() => setEditingKendala(null)}
        >
          <div
            className="w-full max-w-md rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl p-5 space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                  <AlertTriangle className="w-4 h-4 text-amber-500" />
                  <span>Catat Kendala PO — {editingKendala.supplierRow.supplier}</span>
                </h3>
                <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                  Periode {periodLabel} · Kendala otomatis terdeteksi: {editingKendala.supplierRow.autoKendalaCount}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingKendala(null)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1">
                  Tambahan Jumlah Kendala Manual
                </label>
                <input
                  type="number"
                  min={0}
                  value={editingKendala.extraCount}
                  onChange={(e) =>
                    setEditingKendala((prev) =>
                      prev ? { ...prev, extraCount: Math.max(0, Number(e.target.value) || 0) } : null
                    )
                  }
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs font-mono-num"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1">
                  Catatan Kendala (Contoh: stok supplier kosong, harga naik, pengiriman ditunda)
                </label>
                <textarea
                  rows={3}
                  value={editingKendala.note}
                  onChange={(e) =>
                    setEditingKendala((prev) => (prev ? { ...prev, note: e.target.value } : null))
                  }
                  placeholder="Tulis detail kendala operasional PO/RO..."
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs"
                />
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setEditingKendala(null)}
                className="px-3.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={() => void handleSaveManualKendala()}
                className="px-4 py-1.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold"
              >
                Simpan Kendala
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
