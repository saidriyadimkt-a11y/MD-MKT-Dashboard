import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CalendarCog,
  CalendarRange,
  Check,
  ChevronLeft,
  ChevronRight,
  Download,
  Edit3,
  FileSpreadsheet,
  Filter,
  FlaskConical,
  RefreshCw,
  Search,
  Sparkles,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  MasterKalenderCachedPayload,
  useMasterSubmenuCache,
} from '../../context/MasterCacheContext';
import { HijriCalendarEntry } from '../../types/retail';
import { MasterSkeletonLoader } from '../common/MasterSkeletonLoader';
import { MasterRefreshButton } from '../common/MasterRefreshButton';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import {
  ExcelHeaderFilter,
  ExcelSortState,
  FREEZE_TD_LEFT_EDGE,
  FREEZE_TD_RIGHT,
  FREEZE_TH_BASE,
  FREEZE_TH_CORNER_LEFT,
  FREEZE_TH_CORNER_RIGHT,
  FreezeTableContainer,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import {
  HIJRI_MONTH_NAMES,
  SEASONAL_EVENT_OPTIONS,
  addDaysUTCISO,
  calcAnnualShiftDays,
  downloadHijriCalendarTemplateXLSX,
  exportHijriCalendarCSV,
  exportHijriCalendarXLSX,
  formatHijriString,
  formatMasehiDisplay,
  masehiToHijri,
  parseHijriCalendarImportRows,
  resolveMappedLyDate,
  shiftGregorianYearISO,
} from '../../utils/hijriCalendar';
import { formatDateID, formatIDR } from '../../utils/formatters';

const MASEHI_MONTH_LABELS_ID = [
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
];

function getEventBadgeClass(eventName: string): string {
  switch (eventName) {
    case 'Ramadan':
      return 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 border-amber-200 dark:border-amber-800/70';
    case 'Idul Fitri':
      return 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800/70';
    case 'Pre-Ramadan':
      return 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/60 dark:text-indigo-300 border-indigo-200 dark:border-indigo-800/70';
    case 'Haji':
    case 'Idul Adha':
      return 'bg-sky-100 text-sky-800 dark:bg-sky-950/60 dark:text-sky-300 border-sky-200 dark:border-sky-800/70';
    case 'Tahun Baru Hijriyah':
      return 'bg-violet-100 text-violet-800 dark:bg-violet-950/60 dark:text-violet-300 border-violet-200 dark:border-violet-800/70';
    default:
      return 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300 border-slate-200 dark:border-slate-700';
  }
}

export const MasterKalenderView: React.FC = () => {
  const {
    hijriCalendar,
    hijriCalendarMap,
    transactions,
    dailyPerfRecords,
    accessibleBranches,
    dateBounds,
    currentUser,
    generateHijriCalendar,
    updateHijriCalendarEntry,
    adjustHijriCalendarOffset,
    importHijriCalendarEntries,
    pushToast,
  } = useRetailStore();

  const canEdit = currentUser?.permissions.canEditMaster ?? false;
  const canImport = currentUser?.permissions.canImport ?? false;
  const canExport = currentUser?.permissions.canExport ?? false;

  const {
    isInitialLoading,
    isRefreshing,
    lastFetchedAtISO,
    refresh,
    setCachedData,
  } = useMasterSubmenuCache<MasterKalenderCachedPayload>('mst-kalender');

  // Generator state
  const [genStartYear, setGenStartYear] = useState<number>(2023);
  const [genEndYear, setGenEndYear] = useState<number>(2028);
  const [genOffsetDays, setGenOffsetDays] = useState<number>(0);
  const [preserveManual, setPreserveManual] = useState<boolean>(true);

  // Import Excel/CSV state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');
  const [importPreview, setImportPreview] = useState<{
    fileName: string;
    entries: HijriCalendarEntry[];
    skippedRows: number;
  } | null>(null);

  // Lookup Sales Simulator state
  const [simMode, setSimMode] = useState<'single' | 'range'>('range');
  const [simSingleDate, setSimSingleDate] = useState<string>('2027-01-01');
  const [simRangeStart, setSimRangeStart] = useState<string>('2027-01-01');
  const [simRangeEnd, setSimRangeEnd] = useState<string>('2027-01-31');

  // Table Filters & Pagination
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [filterYear, setFilterYear] = useState<string>('all');
  const [filterMonthMasehi, setFilterMonthMasehi] = useState<string>('all');
  const [filterMonthHijri, setFilterMonthHijri] = useState<string[]>([]);
  const [filterEvent, setFilterEvent] = useState<string[]>([]);
  const [filterFlag, setFilterFlag] = useState<string[]>([]);
  const [calColFilters, setCalColFilters] = useState<Record<string, string[]>>({});
  const [calSort, setCalSort] = useState<ExcelSortState>(null);
  const [pageSize, setPageSize] = useState<number>(50);
  const [currentPage, setCurrentPage] = useState<number>(1);

  // Inline Editing state
  const [editingISO, setEditingISO] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<{
    hijriDay: number;
    hijriMonth: number;
    hijriYear: number;
    lyMasehiISO: string;
    eventMusiman: string;
  } | null>(null);

  const summaryStats = useMemo(() => {
    const totalDays = hijriCalendar.length;
    const minMasehi = hijriCalendar[0]?.masehiISO.slice(0, 4) ?? '-';
    const maxMasehi = hijriCalendar[hijriCalendar.length - 1]?.masehiISO.slice(0, 4) ?? '-';
    const hijriYears = hijriCalendar.map((e) => e.hijriYear);
    const minHijri = hijriYears.length > 0 ? Math.min(...hijriYears) : 1444;
    const maxHijri = hijriYears.length > 0 ? Math.max(...hijriYears) : 1450;
    const manualCount = hijriCalendar.filter((e) => e.isManualOverride).length;
    const edgeCaseCount = hijriCalendar.filter((e) => e.isEdgeCase29).length;
    return {
      totalDays,
      masehiSpan: `${minMasehi}–${maxMasehi}`,
      hijriSpan: `${minHijri}–${maxHijri} H`,
      manualCount,
      edgeCaseCount,
    };
  }, [hijriCalendar]);

  const availableMasehiYears = useMemo(() => {
    const yrs = new Set<string>();
    hijriCalendar.forEach((e) => yrs.add(e.masehiISO.slice(0, 4)));
    return Array.from(yrs).sort();
  }, [hijriCalendar]);

  const getCalendarStatusLabel = (e: HijriCalendarEntry): string =>
    e.isEdgeCase29 ? '30→29 Otomatis' : e.isManualOverride ? 'Manual / Import' : 'Ummul Qura';

  const baseFilteredEntries = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return hijriCalendar.filter((e) => {
      if (filterYear !== 'all' && e.masehiISO.slice(0, 4) !== filterYear) return false;
      if (filterMonthMasehi !== 'all' && e.masehiISO.slice(5, 7) !== filterMonthMasehi) {
        return false;
      }
      if (filterMonthHijri.length > 0 && !filterMonthHijri.includes(String(e.hijriMonth))) {
        return false;
      }
      if (filterEvent.length > 0 && !filterEvent.includes(e.eventMusiman)) return false;
      if (filterFlag.length > 0) {
        const matchEdge = filterFlag.includes('edge29') && Boolean(e.isEdgeCase29);
        const matchManual = filterFlag.includes('manual') && Boolean(e.isManualOverride);
        if (!matchEdge && !matchManual) return false;
      }

      if (q) {
        const mDisp = formatMasehiDisplay(e.masehiISO).toLowerCase();
        const lyDisp = formatMasehiDisplay(e.lyMasehiISO).toLowerCase();
        return (
          e.masehiISO.includes(q) ||
          mDisp.includes(q) ||
          e.hijriFormatted.toLowerCase().includes(q) ||
          e.hijriMonthName.toLowerCase().includes(q) ||
          e.lyMasehiISO.includes(q) ||
          lyDisp.includes(q) ||
          e.eventMusiman.toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [
    hijriCalendar,
    searchTerm,
    filterYear,
    filterMonthMasehi,
    filterMonthHijri,
    filterEvent,
    filterFlag,
  ]);

  const filteredEntries = useMemo(() => {
    const rows = baseFilteredEntries.filter((e) => {
      if (!matchColumnFilterValue(e.masehiISO, calColFilters.masehi)) return false;
      if (!matchColumnFilterValue(e.hijriFormatted, calColFilters.hijri)) return false;
      if (!matchColumnFilterValue(`Hari ${e.hijriDay} · ${e.hijriMonthName}`, calColFilters.hariBulan)) {
        return false;
      }
      if (!matchColumnFilterValue(e.lyMasehiISO, calColFilters.lyMasehi)) return false;
      if (!matchColumnFilterValue(e.diffDays, calColFilters.diffDays)) return false;
      if (!matchColumnFilterValue(e.eventMusiman, calColFilters.event)) return false;
      if (!matchColumnFilterValue(getCalendarStatusLabel(e), calColFilters.status)) return false;
      return true;
    });

    if (!calSort) return rows;
    const mult = calSort.dir === 'asc' ? 1 : -1;
    return [...rows].sort((a, b) => {
      if (calSort.col === 'masehi') return a.masehiISO.localeCompare(b.masehiISO) * mult;
      if (calSort.col === 'hijri') {
        const ak = a.hijriYear * 10000 + a.hijriMonth * 100 + a.hijriDay;
        const bk = b.hijriYear * 10000 + b.hijriMonth * 100 + b.hijriDay;
        return (ak - bk) * mult;
      }
      if (calSort.col === 'hariBulan') {
        const ak = a.hijriMonth * 100 + a.hijriDay;
        const bk = b.hijriMonth * 100 + b.hijriDay;
        return (ak - bk) * mult;
      }
      if (calSort.col === 'lyMasehi') return a.lyMasehiISO.localeCompare(b.lyMasehiISO) * mult;
      if (calSort.col === 'diffDays') return (a.diffDays - b.diffDays) * mult;
      if (calSort.col === 'event') return a.eventMusiman.localeCompare(b.eventMusiman, 'id') * mult;
      if (calSort.col === 'status') {
        return getCalendarStatusLabel(a).localeCompare(getCalendarStatusLabel(b), 'id') * mult;
      }
      return 0;
    });
  }, [baseFilteredEntries, calColFilters, calSort]);

  const hasActiveCalHeaderFilters = useMemo(
    () => Object.values(calColFilters).some((v) => v && v.length > 0) || calSort !== null,
    [calColFilters, calSort]
  );

  const setCalColFilter = (col: string, vals: string[], isAll: boolean) => {
    setCalColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
    setCurrentPage(1);
  };

  const totalPages = Math.max(1, Math.ceil(filteredEntries.length / pageSize));
  const safePage = Math.min(currentPage, totalPages);
  const pagedEntries = useMemo(() => {
    const startIdx = (safePage - 1) * pageSize;
    return filteredEntries.slice(startIdx, startIdx + pageSize);
  }, [filteredEntries, safePage, pageSize]);

  // Lookup Sales Simulator Computation
  const simulationResult = useMemo(() => {
    const startISO = simMode === 'single' ? simSingleDate : simRangeStart;
    const rawEndISO = simMode === 'single' ? simSingleDate : simRangeEnd;
    const endISO = rawEndISO >= startISO ? rawEndISO : startISO;

    const tyDates: string[] = [];
    let cur = startISO;
    let guard = 0;
    while (cur <= endISO && guard < 366) {
      tyDates.push(cur);
      cur = addDaysUTCISO(cur, 1);
      guard++;
    }

    const mappedRows = tyDates.map((iso) => {
      const hit = hijriCalendarMap.get(iso);
      if (hit) return hit;
      const h = masehiToHijri(iso, 0);
      const ly = resolveMappedLyDate(iso, hijriCalendarMap, 'hijriyah');
      return {
        masehiISO: iso,
        ...h,
        lyMasehiISO: ly,
        diffDays: calcAnnualShiftDays(iso, ly),
        eventMusiman: 'Reguler',
      };
    });

    const firstRow = mappedRows[0];
    const lastRow = mappedRows[mappedRows.length - 1];

    const lyHijriDates = mappedRows.map((r) => r.lyMasehiISO).sort();
    const lyHijriSet = new Set(lyHijriDates);
    const lyMasehiDates = tyDates.map((d) => shiftGregorianYearISO(d, -1)).sort();
    const lyMasehiSet = new Set(lyMasehiDates);
    const tyDateSet = new Set(tyDates);

    const lyStart = lyHijriDates[0] ?? '';
    const lyEnd = lyHijriDates[lyHijriDates.length - 1] ?? '';
    const firstLyHijri = firstRow ? masehiToHijri(lyStart, 0) : null;
    const lastLyHijri = lastRow ? masehiToHijri(lyEnd, 0) : null;

    const avgShift =
      mappedRows.length > 0
        ? Math.round(
            (mappedRows.reduce((s, r) => s + r.diffDays, 0) / mappedRows.length) * 10
          ) / 10
        : -11;

    const events = Array.from(
      new Set(mappedRows.map((r) => r.eventMusiman).filter((ev) => ev && ev !== 'Reguler'))
    );

    const branchIdSet = new Set(accessibleBranches.map((b) => b.id));
    const sumSalesForSet = (dateSet: Set<string>): { ns: number; tx: number } => {
      const perfHits = dailyPerfRecords.filter(
        (r) =>
          (r.spdActual > 0 || r.stdActual > 0 || r.apcActual > 0) &&
          branchIdSet.has(r.branchId) &&
          dateSet.has(r.dateISO)
      );
      if (perfHits.length > 0) {
        return {
          ns: perfHits.reduce((s, r) => s + r.spdActual, 0),
          tx: Math.round(perfHits.reduce((s, r) => s + r.stdActual, 0)),
        };
      }
      const txHits = transactions.filter(
        (t) =>
          t.status !== 'Retur' && branchIdSet.has(t.branchId) && dateSet.has(t.dateISO)
      );
      return {
        ns: txHits.reduce((s, t) => s + (t.totalDpp > 0 ? t.totalDpp : t.totalAmount), 0),
        tx: txHits.length,
      };
    };

    return {
      dayCount: tyDates.length,
      tyStartISO: startISO,
      tyEndISO: endISO,
      tyHijriStart: firstRow?.hijriFormatted ?? '-',
      tyHijriEnd: lastRow?.hijriFormatted ?? '-',
      lyHijriStartISO: lyStart,
      lyHijriEndISO: lyEnd,
      lyHijriStartText: firstLyHijri?.hijriFormatted ?? '-',
      lyHijriEndText: lastLyHijri?.hijriFormatted ?? '-',
      lyMasehiStartISO: lyMasehiDates[0] ?? '',
      lyMasehiEndISO: lyMasehiDates[lyMasehiDates.length - 1] ?? '',
      avgShift,
      events,
      tySales: sumSalesForSet(tyDateSet),
      lyHijriSales: sumSalesForSet(lyHijriSet),
      lyMasehiSales: sumSalesForSet(lyMasehiSet),
    };
  }, [
    simMode,
    simSingleDate,
    simRangeStart,
    simRangeEnd,
    hijriCalendarMap,
    accessibleBranches,
    dailyPerfRecords,
    transactions,
  ]);

  const handleImportFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const XLSX = await import('xlsx');
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: false });
      const firstSheet = wb.SheetNames[0];
      if (!firstSheet) {
        pushToast('File Excel/CSV tidak memiliki sheet data.', 'warning');
        return;
      }
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[firstSheet], {
        header: 1,
        defval: '',
        raw: true,
      });
      const parsed = parseHijriCalendarImportRows(rows);
      if (parsed.entries.length === 0) {
        pushToast(
          'Tidak ditemukan baris valid. Pastikan terdapat kolom Tanggal (Masehi), Tanggal (Hijriyah), dan Pembanding LY.',
          'warning'
        );
        return;
      }
      setImportPreview({
        fileName: file.name,
        entries: parsed.entries,
        skippedRows: parsed.skippedRows,
      });
    } catch {
      pushToast('Gagal membaca file Excel/CSV Kalender Pembanding.', 'warning');
    }
  };

  const handleConfirmImport = () => {
    if (!importPreview) return;
    importHijriCalendarEntries(importPreview.entries, importMode);
    setCachedData({ entryCount: hijriCalendar.length });
    setImportPreview(null);
    setCurrentPage(1);
  };

  const startInlineEdit = (entry: HijriCalendarEntry) => {
    setEditingISO(entry.masehiISO);
    setEditDraft({
      hijriDay: entry.hijriDay,
      hijriMonth: entry.hijriMonth,
      hijriYear: entry.hijriYear,
      lyMasehiISO: entry.lyMasehiISO,
      eventMusiman: entry.eventMusiman,
    });
  };

  const saveInlineEdit = (entry: HijriCalendarEntry) => {
    if (!editDraft) return;
    const clampedDay = Math.max(1, Math.min(30, Math.round(editDraft.hijriDay || 1)));
    const clampedMonth = Math.max(1, Math.min(12, Math.round(editDraft.hijriMonth || 1)));
    const clampedYear = Math.max(1350, Math.min(1600, Math.round(editDraft.hijriYear || 1447)));
    const monthName = HIJRI_MONTH_NAMES[clampedMonth - 1] ?? entry.hijriMonthName;

    updateHijriCalendarEntry({
      ...entry,
      hijriDay: clampedDay,
      hijriMonth: clampedMonth,
      hijriMonthName: monthName,
      hijriYear: clampedYear,
      hijriFormatted: formatHijriString(clampedDay, clampedMonth, clampedYear),
      lyMasehiISO: editDraft.lyMasehiISO || entry.lyMasehiISO,
      eventMusiman: editDraft.eventMusiman || 'Reguler',
      isEdgeCase29: false,
      isManualOverride: true,
    });
    setCachedData({ entryCount: hijriCalendar.length });
    setEditingISO(null);
    setEditDraft(null);
  };

  if (isInitialLoading) {
    return (
      <MasterSkeletonLoader
        variant="master-kalender"
        label="Memuat Master Kalender Pembanding..."
      />
    );
  }

  return (
    <div className="space-y-5">
      {/* Header & Import/Export Actions */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold text-slate-900 dark:text-white tracking-tight">
            Master Kalender Pembanding (Masehi - Hijriyah)
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <MasterRefreshButton
            isRefreshing={isRefreshing}
            lastFetchedAtISO={lastFetchedAtISO}
            onRefresh={refresh}
          />
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleImportFileChange}
            className="hidden"
          />

          <button
            type="button"
            onClick={downloadHijriCalendarTemplateXLSX}
            className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
            <span>Template Excel</span>
          </button>

          {canImport && (
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#F9A602] hover:bg-indigo-600 text-white text-xs font-semibold transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Import Excel / CSV</span>
            </button>
          )}

          {canExport && (
            <>
              <button
                type="button"
                onClick={() => {
                  exportHijriCalendarXLSX(hijriCalendar);
                  pushToast('Master Kalender berhasil diekspor ke Excel (.xlsx)');
                }}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5 text-[#F9A602]" />
                <span>Export Excel</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  exportHijriCalendarCSV(hijriCalendar);
                  pushToast('Master Kalender berhasil diekspor ke CSV');
                }}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5 text-slate-500" />
                <span>Export CSV</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Import Preview Confirmation Banner */}
      {importPreview && (
        <div className="bg-indigo-50/80 dark:bg-indigo-950/35 border border-indigo-200 dark:border-indigo-800/70 rounded-2xl p-4 sm:p-5 space-y-3">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <div className="text-sm font-bold text-indigo-950 dark:text-indigo-100">
                Pratinjau Import Kalender: {importPreview.fileName}
              </div>
              <p className="text-xs text-indigo-800/80 dark:text-indigo-300 mt-0.5 font-mono-num">
                {importPreview.entries.length.toLocaleString('id-ID')} baris valid siap diproses
                {importPreview.skippedRows > 0
                  ? ` · ${importPreview.skippedRows} baris dilewati`
                  : ''}
                {importPreview.entries.length > 0
                  ? ` · Rentang ${importPreview.entries[0].masehiISO} s.d. ${
                      importPreview.entries[importPreview.entries.length - 1].masehiISO
                    }`
                  : ''}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center p-1 rounded-xl bg-white dark:bg-slate-900 border border-indigo-200 dark:border-indigo-800 text-xs">
                <button
                  type="button"
                  onClick={() => setImportMode('merge')}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                    importMode === 'merge'
                      ? 'bg-[#F9A602] text-white'
                      : 'text-slate-600 dark:text-slate-300'
                  }`}
                >
                  Gabung (Merge)
                </button>
                <button
                  type="button"
                  onClick={() => setImportMode('replace')}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                    importMode === 'replace'
                      ? 'bg-rose-600 text-white'
                      : 'text-slate-600 dark:text-slate-300'
                  }`}
                >
                  Timpa Semua
                </button>
              </div>

              <button
                type="button"
                onClick={handleConfirmImport}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors"
              >
                <Check className="w-3.5 h-3.5" />
                <span>Simpan ke Master Kalender</span>
              </button>
              <button
                type="button"
                onClick={() => setImportPreview(null)}
                className="inline-flex items-center gap-1 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-600 dark:text-slate-300"
              >
                <X className="w-3.5 h-3.5" />
                <span>Batal</span>
              </button>
            </div>
          </div>

          <div className="overflow-x-auto bg-white dark:bg-slate-900 rounded-xl border border-indigo-100 dark:border-slate-800">
            <table className="w-full text-left text-xs border-collapse">
              <thead>
                <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-800/70 text-[11px] font-semibold text-slate-500 dark:text-slate-400">
                  <th className="py-2 px-3">Tanggal Masehi</th>
                  <th className="py-2 px-3">Tanggal Hijriyah</th>
                  <th className="py-2 px-3">Pembanding LY (Masehi)</th>
                  <th className="py-2 px-3 text-right">Selisih Hari</th>
                  <th className="py-2 px-3">Event Musiman</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {importPreview.entries.slice(0, 5).map((row) => (
                  <tr key={row.masehiISO}>
                    <td className="py-1.5 px-3 font-mono-num">
                      {row.masehiISO} ({formatMasehiDisplay(row.masehiISO)})
                    </td>
                    <td className="py-1.5 px-3 font-mono-num">{row.hijriFormatted}</td>
                    <td className="py-1.5 px-3 font-mono-num">
                      {row.lyMasehiISO} ({formatMasehiDisplay(row.lyMasehiISO)})
                    </td>
                    <td className="py-1.5 px-3 text-right font-mono-num">{row.diffDays} hr</td>
                    <td className="py-1.5 px-3">{row.eventMusiman}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Summary Metric Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Total Hari Terpetakan
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.totalDays.toLocaleString('id-ID')}
            <span className="text-sm font-normal text-slate-400"> hari</span>
          </div>
          <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
            Primary Key: Tanggal_Masehi (YYYY-MM-DD)
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Cakupan Tahun Kalender
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.masehiSpan}
          </div>
          <div className="mt-1 text-[11px] text-[#F9A602] dark:text-indigo-400 font-semibold font-mono-num">
            Setara {summaryStats.hijriSpan} (Ummul Qura)
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Koreksi Manual / Import
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-slate-900 dark:text-white font-mono-num">
            {summaryStats.manualCount.toLocaleString('id-ID')}
          </div>
          <button
            type="button"
            onClick={() => {
              setFilterFlag(
                filterFlag.length === 1 && filterFlag[0] === 'manual' ? [] : ['manual']
              );
              setCurrentPage(1);
            }}
            className="mt-1 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline"
          >
            {filterFlag.length === 1 && filterFlag[0] === 'manual'
              ? 'Tampilkan semua baris'
              : 'Filter baris manual/import'}
          </button>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4">
          <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
            Edge Case Bulan 29 vs 30 Hari
          </div>
          <div className="mt-1.5 font-display text-2xl font-bold text-amber-600 dark:text-amber-400 font-mono-num">
            {summaryStats.edgeCaseCount.toLocaleString('id-ID')}
          </div>
          <button
            type="button"
            onClick={() => {
              setFilterFlag(
                filterFlag.length === 1 && filterFlag[0] === 'edge29' ? [] : ['edge29']
              );
              setCurrentPage(1);
            }}
            className="mt-1 text-[11px] font-semibold text-amber-600 dark:text-amber-400 hover:underline"
          >
            {filterFlag.length === 1 && filterFlag[0] === 'edge29'
              ? 'Tampilkan semua baris'
              : 'Tinjau tanggal 30 → 29 otomatis'}
          </button>
        </div>
      </div>

      {/* Generator Otomatis + Simulasi Lookup Sales */}
      <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-stretch">
        {/* Generator Otomatis */}
        <div className="xl:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 flex flex-col justify-between gap-4">
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 flex items-center justify-center shrink-0">
                  <CalendarCog className="w-4.5 h-4.5" />
                </div>
                <h2 className="text-sm sm:text-base font-bold text-slate-900 dark:text-white">
                  Generator Kalender Otomatis
                </h2>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                  Dari Tahun Masehi
                </label>
                <input
                  type="number"
                  min={2015}
                  max={2035}
                  value={genStartYear}
                  onChange={(e) => setGenStartYear(Number(e.target.value) || 2023)}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs font-mono-num text-slate-900 dark:text-white"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                  Sampai Tahun Masehi
                </label>
                <input
                  type="number"
                  min={2015}
                  max={2035}
                  value={genEndYear}
                  onChange={(e) => setGenEndYear(Number(e.target.value) || 2028)}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs font-mono-num text-slate-900 dark:text-white"
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1.5">
                Penyesuaian Offset Global (Sidang Isbat)
              </label>
              <div className="grid grid-cols-3 gap-1.5 p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                {[
                  { val: -1, label: '-1 Hari' },
                  { val: 0, label: '0 (Standar)' },
                  { val: 1, label: '+1 Hari' },
                ].map((opt) => (
                  <button
                    key={opt.val}
                    type="button"
                    onClick={() => setGenOffsetDays(opt.val)}
                    className={`py-1.5 px-2 rounded-lg font-semibold transition-colors ${
                      genOffsetDays === opt.val
                        ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                        : 'text-slate-600 dark:text-slate-300 hover:text-slate-900'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            <label className="flex items-center gap-2 text-xs text-slate-600 dark:text-slate-300 cursor-pointer">
              <input
                type="checkbox"
                checked={preserveManual}
                onChange={(e) => setPreserveManual(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 dark:border-slate-600 text-[#F9A602]"
              />
              <span>Pertahankan baris yang sudah diedit manual / diimport</span>
            </label>
          </div>

          <button
            type="button"
            disabled={!canEdit}
            onClick={() => {
              generateHijriCalendar(genStartYear, genEndYear, genOffsetDays, preserveManual);
              setCurrentPage(1);
            }}
            className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 disabled:opacity-50 text-white text-xs sm:text-sm font-semibold transition-colors"
          >
            <Sparkles className="w-4 h-4" />
            <span>Generate Master Kalender ({Math.min(genStartYear, genEndYear)}–{Math.max(genStartYear, genEndYear)})</span>
          </button>
        </div>

        {/* Simulasi Lookup Sales (Preview) */}
        <div className="xl:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 flex flex-col justify-between gap-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-emerald-50 dark:bg-emerald-950/60 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                <FlaskConical className="w-4.5 h-4.5" />
              </div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900 dark:text-white">
                Simulasi Lookup Sales (Preview Relasi TY vs LY)
              </h2>
            </div>

            <div className="flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
              <button
                type="button"
                onClick={() => setSimMode('single')}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                  simMode === 'single'
                    ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                    : 'text-slate-600 dark:text-slate-300'
                }`}
              >
                1 Tanggal
              </button>
              <button
                type="button"
                onClick={() => setSimMode('range')}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                  simMode === 'range'
                    ? 'bg-white dark:bg-slate-900 text-[#F9A602] shadow-xs'
                    : 'text-slate-600 dark:text-slate-300'
                }`}
              >
                Rentang / Bulan
              </button>
            </div>
          </div>

          <div className="flex flex-wrap items-end gap-2.5">
            {simMode === 'single' ? (
              <div className="flex-1 min-w-[200px]">
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                  Pilih Tanggal Masehi (TY)
                </label>
                <SingleCalendarRangePicker
                  mode="single"
                  startDate={simSingleDate}
                  endDate={simSingleDate}
                  onChangeRange={(s) => s && setSimSingleDate(s)}
                  align="left"
                  wrapperClassName="w-full"
                  buttonClassName="w-full inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold font-mono-num text-slate-900 dark:text-white transition-colors cursor-pointer"
                />
              </div>
            ) : (
              <div className="flex-1 min-w-[240px]">
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-300 mb-1">
                  Rentang Tanggal (TY)
                </label>
                <SingleCalendarRangePicker
                  startDate={simRangeStart}
                  endDate={simRangeEnd}
                  onChangeRange={(s, e) => {
                    if (s) setSimRangeStart(s);
                    if (e) setSimRangeEnd(e);
                  }}
                  align="left"
                  wrapperClassName="w-full"
                  buttonClassName="w-full inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold font-mono-num text-slate-900 dark:text-white transition-colors cursor-pointer"
                />
              </div>
            )}

            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setSimMode('range');
                  setSimRangeStart('2027-01-01');
                  setSimRangeEnd('2027-01-31');
                }}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800"
              >
                Jan 2027
              </button>
              <button
                type="button"
                onClick={() => {
                  setSimMode('single');
                  setSimSingleDate('2027-01-01');
                }}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800"
              >
                1 Jan 2027
              </button>
              <button
                type="button"
                onClick={() => {
                  setSimMode('range');
                  setSimRangeStart(dateBounds.startISO);
                  setSimRangeEnd(dateBounds.endISO);
                }}
                className="px-2.5 py-1.5 rounded-lg border border-indigo-200 dark:border-indigo-800 bg-indigo-50/70 dark:bg-indigo-950/40 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400"
              >
                Periode Aktif
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
            <div className="rounded-xl bg-slate-50 dark:bg-slate-800/70 p-3 space-y-1">
              <div className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">
                Periode TY ({simulationResult.dayCount} hari)
              </div>
              <div className="text-xs font-bold text-slate-900 dark:text-white font-mono-num">
                {simMode === 'single'
                  ? formatDateID(simulationResult.tyStartISO)
                  : `${formatDateID(simulationResult.tyStartISO)} – ${formatDateID(simulationResult.tyEndISO)}`}
              </div>
              <div className="text-[11px] text-[#F9A602] dark:text-indigo-400 font-mono-num">
                {simMode === 'single'
                  ? simulationResult.tyHijriStart
                  : `${simulationResult.tyHijriStart} – ${simulationResult.tyHijriEnd}`}
              </div>
              <div className="pt-1 border-t border-slate-200/70 dark:border-slate-700 text-[11px] font-mono-num text-slate-700 dark:text-slate-200">
                TY Sales: <span className="font-bold">{formatIDR(simulationResult.tySales.ns)}</span>
              </div>
            </div>

            <div className="rounded-xl bg-emerald-50/70 dark:bg-emerald-950/30 border border-emerald-200/70 dark:border-emerald-900/50 p-3 space-y-1">
              <div className="text-[11px] font-semibold text-emerald-700 dark:text-emerald-300">
                Pembanding LY (Convert Hijriyah)
              </div>
              <div className="text-xs font-bold text-emerald-950 dark:text-emerald-100 font-mono-num">
                {simMode === 'single'
                  ? formatDateID(simulationResult.lyHijriStartISO)
                  : `${formatDateID(simulationResult.lyHijriStartISO)} – ${formatDateID(simulationResult.lyHijriEndISO)}`}
              </div>
              <div className="text-[11px] text-emerald-700 dark:text-emerald-400 font-mono-num">
                {simMode === 'single'
                  ? simulationResult.lyHijriStartText
                  : `${simulationResult.lyHijriStartText} – ${simulationResult.lyHijriEndText}`}
              </div>
              <div className="pt-1 border-t border-emerald-200/70 dark:border-emerald-800/60 text-[11px] font-mono-num text-emerald-900 dark:text-emerald-200">
                LY Hijriyah:{' '}
                <span className="font-bold">{formatIDR(simulationResult.lyHijriSales.ns)}</span> (
                {simulationResult.lyHijriSales.tx.toLocaleString('id-ID')} trx)
              </div>
            </div>

            <div className="rounded-xl bg-slate-50 dark:bg-slate-800/70 p-3 space-y-1">
              <div className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">
                Pembanding LY (Masehi Standar)
              </div>
              <div className="text-xs font-bold text-slate-900 dark:text-white font-mono-num">
                {simMode === 'single'
                  ? formatDateID(simulationResult.lyMasehiStartISO)
                  : `${formatDateID(simulationResult.lyMasehiStartISO)} – ${formatDateID(simulationResult.lyMasehiEndISO)}`}
              </div>
              <div className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                Selisih rata-rata: <span className="font-semibold">{simulationResult.avgShift} hari/thn</span>
              </div>
              <div className="pt-1 border-t border-slate-200/70 dark:border-slate-700 text-[11px] font-mono-num text-slate-700 dark:text-slate-200">
                LY Masehi:{' '}
                <span className="font-bold">{formatIDR(simulationResult.lyMasehiSales.ns)}</span> (
                {simulationResult.lyMasehiSales.tx.toLocaleString('id-ID')} trx)
              </div>
            </div>
          </div>

          {simulationResult.events.length > 0 && (
            <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
              <span className="text-slate-500 dark:text-slate-400 font-medium">
                Event Musiman Tercakup:
              </span>
              {simulationResult.events.map((ev) => (
                <span
                  key={ev}
                  className={`px-2 py-0.5 rounded-md border font-semibold ${getEventBadgeClass(ev)}`}
                >
                  {ev}
                </span>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Master Kalender Table Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 overflow-hidden">
        {/* Table Toolbar */}
        <div className="p-4 sm:p-5 border-b border-slate-100 dark:border-slate-800 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <CalendarRange className="w-5 h-5 text-[#F9A602] shrink-0" />
              <h2 className="font-display text-base font-bold text-slate-900 dark:text-white">
                Tabel Referensi Kalender Pembanding
              </h2>
              <span className="px-2 py-0.5 rounded-full text-[11px] font-mono-num font-semibold bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300">
                {filteredEntries.length.toLocaleString('id-ID')} / {hijriCalendar.length.toLocaleString('id-ID')} Hari
              </span>
            </div>

            <div className="flex items-center gap-2 text-xs">
              <span className="text-slate-500 dark:text-slate-400">Baris/Hal:</span>
              <select
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setCurrentPage(1);
                }}
                className="px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-semibold text-slate-700 dark:text-slate-200"
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
              </select>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="relative flex-1 min-w-[200px]">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => {
                  setSearchTerm(e.target.value);
                  setCurrentPage(1);
                }}
                placeholder="Cari tanggal (2027-01-01), bulan Hijriyah (Rajab/Ramadan), atau event..."
                className="w-full pl-8 pr-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs text-slate-800 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-[#F9A602]"
              />
            </div>

            {(() => {
              const fallbackYear = Number(availableMasehiYears[0]) || 2026;
              const isAllPeriod = filterYear === 'all' && filterMonthMasehi === 'all';
              const activeYr = filterYear === 'all' ? fallbackYear : Number(filterYear) || fallbackYear;
              const range =
                filterMonthMasehi === 'all'
                  ? yearToRangeISO(activeYr)
                  : monthYearToRangeISO(activeYr, Number(filterMonthMasehi) || 1);
              const label = isAllPeriod
                ? 'Semua Periode Masehi'
                : filterMonthMasehi === 'all'
                  ? `Semua Bulan · ${activeYr}`
                  : filterYear === 'all'
                    ? `${MASEHI_MONTH_LABELS_ID[(Number(filterMonthMasehi) || 1) - 1] ?? filterMonthMasehi} · Semua Tahun`
                    : undefined;
              return (
                <SingleCalendarRangePicker
                  startDate={range.startDate}
                  endDate={range.endDate}
                  displayLabel={label}
                  extraActionLabel="Semua Periode"
                  onExtraAction={() => {
                    setFilterYear('all');
                    setFilterMonthMasehi('all');
                    setCurrentPage(1);
                  }}
                  onChangeRange={(startISO, endISO) => {
                    const s = extractYearMonthFromISO(startISO);
                    const e = extractYearMonthFromISO(endISO);
                    setFilterYear(String(e.year));
                    if (s.year === e.year && s.month === 1 && e.month === 12) {
                      setFilterMonthMasehi('all');
                    } else {
                      setFilterMonthMasehi(String(e.month).padStart(2, '0'));
                    }
                    setCurrentPage(1);
                  }}
                  buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-slate-700 dark:text-slate-200 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                />
              );
            })()}

            <ExcelColumnFilter
              variant="pill"
              label="Bln Hijriyah"
              shortLabel="Hijriyah"
              options={HIJRI_MONTH_NAMES.map((hName, idx) => ({
                value: String(idx + 1),
                label: `${idx + 1}. ${hName}`,
              }))}
              selectedValues={filterMonthHijri}
              onApply={(vals, isAll) => {
                setFilterMonthHijri(isAll ? [] : vals);
                setCurrentPage(1);
              }}
            />

            <ExcelColumnFilter
              variant="pill"
              label="Event"
              shortLabel="Event"
              options={SEASONAL_EVENT_OPTIONS.map((ev) => ({ value: ev, label: ev }))}
              selectedValues={filterEvent}
              onApply={(vals, isAll) => {
                setFilterEvent(isAll ? [] : vals);
                setCurrentPage(1);
              }}
            />

            <ExcelColumnFilter
              variant="pill"
              label="Status"
              shortLabel="Status"
              options={[
                { value: 'edge29', label: 'Edge Case 29/30' },
                { value: 'manual', label: 'Manual / Import' },
              ]}
              selectedValues={filterFlag}
              onApply={(vals, isAll) => {
                setFilterFlag(isAll ? [] : vals);
                setCurrentPage(1);
              }}
            />

            {(searchTerm ||
              filterYear !== 'all' ||
              filterMonthMasehi !== 'all' ||
              filterMonthHijri.length > 0 ||
              filterEvent.length > 0 ||
              filterFlag.length > 0 ||
              hasActiveCalHeaderFilters) && (
              <button
                type="button"
                onClick={() => {
                  setSearchTerm('');
                  setFilterYear('all');
                  setFilterMonthMasehi('all');
                  setFilterMonthHijri([]);
                  setFilterEvent([]);
                  setFilterFlag([]);
                  setCalColFilters({});
                  setCalSort(null);
                  setCurrentPage(1);
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors cursor-pointer"
              >
                <Filter className="w-3 h-3" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>
        </div>

        {/* Freeze Panes Table with Header Excel Filter/Sort */}
        <div className="p-3">
          <FreezeTableContainer maxHeightClass="max-h-[calc(100vh-280px)]">
            <table className="w-full text-left border-separate border-spacing-0 min-w-[1060px]">
              <thead>
                <tr className="text-[11px] uppercase tracking-wider">
                  <th
                    className={`${FREEZE_TH_CORNER_LEFT} left-0 w-[180px] min-w-[180px] max-w-[180px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`}
                  >
                    <ExcelHeaderFilter
                      label="Tanggal_Masehi (PK)"
                      colKey="masehi"
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) => e.masehiISO, {
                          formatLabel: (iso) => `${formatMasehiDisplay(String(iso))} (${iso})`,
                        })
                      }
                      selectedValues={calColFilters.masehi ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('masehi', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari tanggal masehi..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[165px]`}>
                    <ExcelHeaderFilter
                      label="Tanggal_Hijriyah"
                      colKey="hijri"
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) => e.hijriFormatted)
                      }
                      selectedValues={calColFilters.hijri ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('hijri', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari tanggal hijriyah..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[175px]`}>
                    <ExcelHeaderFilter
                      label="Hari & Bulan Hijriyah"
                      colKey="hariBulan"
                      getOptions={() =>
                        buildColumnFilterOptions(
                          baseFilteredEntries,
                          (e) => `Hari ${e.hijriDay} · ${e.hijriMonthName}`
                        )
                      }
                      selectedValues={calColFilters.hariBulan ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('hariBulan', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari hari / bulan..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[180px]`}>
                    <ExcelHeaderFilter
                      label="Tanggal_Pembanding_LY"
                      colKey="lyMasehi"
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) => e.lyMasehiISO, {
                          formatLabel: (iso) => `${formatMasehiDisplay(String(iso))} (${iso})`,
                        })
                      }
                      selectedValues={calColFilters.lyMasehi ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('lyMasehi', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari tanggal LY..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[120px]`}>
                    <ExcelHeaderFilter
                      label="Selisih_Hari"
                      colKey="diffDays"
                      align="right"
                      isNumeric
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) => e.diffDays, {
                          isNumeric: true,
                          formatLabel: (v) => `${Number(v) > 0 ? `+${v}` : v} hr`,
                        })
                      }
                      selectedValues={calColFilters.diffDays ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('diffDays', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari selisih hari..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[145px]`}>
                    <ExcelHeaderFilter
                      label="Event_Musiman"
                      colKey="event"
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) => e.eventMusiman)
                      }
                      selectedValues={calColFilters.event ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('event', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari event..."
                    />
                  </th>
                  <th className={`${FREEZE_TH_BASE} py-2.5 px-3 min-w-[145px]`}>
                    <ExcelHeaderFilter
                      label="Status / Flag"
                      colKey="status"
                      getOptions={() =>
                        buildColumnFilterOptions(baseFilteredEntries, (e) =>
                          getCalendarStatusLabel(e)
                        )
                      }
                      selectedValues={calColFilters.status ?? []}
                      onApplyFilter={(vals, isAll) => setCalColFilter('status', vals, isAll)}
                      sortState={calSort}
                      onSortChange={setCalSort}
                      searchPlaceholder="Cari status..."
                    />
                  </th>
                  {canEdit && (
                    <th
                      className={`${FREEZE_TH_CORNER_RIGHT} w-[180px] min-w-[180px] py-2.5 px-3 text-right`}
                    >
                      Penyesuaian / Edit
                    </th>
                  )}
                </tr>
              </thead>
              <tbody className="text-xs">
                {pagedEntries.length === 0 ? (
                  <tr>
                    <td colSpan={canEdit ? 8 : 7} className="py-10 text-center text-slate-500">
                      Tidak ada baris kalender yang sesuai dengan filter pencarian.
                    </td>
                  </tr>
                ) : (
                  pagedEntries.map((row) => {
                    const isEditing = editingISO === row.masehiISO && editDraft !== null;
                    const edgeBg = row.isEdgeCase29
                      ? 'bg-[#FEF7E0] dark:bg-[#1E1A11]'
                      : 'bg-white dark:bg-[#0B1021]';
                    return (
                      <tr
                        key={row.masehiISO}
                        className={`group transition-colors ${edgeBg} hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C]`}
                      >
                        <td
                          className={`${FREEZE_TD_LEFT_EDGE} left-0 w-[180px] min-w-[180px] max-w-[180px] py-2.5 px-3 whitespace-nowrap ${
                            row.isEdgeCase29 ? 'bg-[#FEF7E0] dark:bg-[#1E1A11]' : ''
                          }`}
                        >
                          <div className="font-mono-num font-bold text-slate-900 dark:text-white">
                            {formatMasehiDisplay(row.masehiISO)}
                          </div>
                          <div className="text-[11px] font-mono-num text-slate-400">
                            {row.masehiISO}
                          </div>
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          {isEditing ? (
                            <div className="flex items-center gap-1">
                              <input
                                type="number"
                                min={1}
                                max={30}
                                value={editDraft.hijriDay}
                                onChange={(e) =>
                                  setEditDraft({ ...editDraft, hijriDay: Number(e.target.value) })
                                }
                                className="w-12 px-1.5 py-1 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 font-mono-num text-xs"
                              />
                              <select
                                value={editDraft.hijriMonth}
                                onChange={(e) =>
                                  setEditDraft({ ...editDraft, hijriMonth: Number(e.target.value) })
                                }
                                className="px-1.5 py-1 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 text-xs"
                              >
                                {HIJRI_MONTH_NAMES.map((mName, idx) => (
                                  <option key={mName} value={idx + 1}>
                                    {mName}
                                  </option>
                                ))}
                              </select>
                              <input
                                type="number"
                                min={1350}
                                max={1600}
                                value={editDraft.hijriYear}
                                onChange={(e) =>
                                  setEditDraft({ ...editDraft, hijriYear: Number(e.target.value) })
                                }
                                className="w-16 px-1.5 py-1 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 font-mono-num text-xs"
                              />
                            </div>
                          ) : (
                            <span className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                              {row.hijriFormatted}
                            </span>
                          )}
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          <span className="font-mono-num font-semibold text-[#F9A602] dark:text-indigo-400">
                            Hari {row.hijriDay}
                          </span>{' '}
                          <span className="text-slate-500 dark:text-slate-400">
                            · {row.hijriMonthName}
                          </span>
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          {isEditing ? (
                            <input
                              type="date"
                              value={editDraft.lyMasehiISO}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, lyMasehiISO: e.target.value })
                              }
                              className="px-2 py-1 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 font-mono-num text-xs"
                            />
                          ) : (
                            <div>
                              <div className="font-mono-num font-semibold text-emerald-700 dark:text-emerald-400">
                                {formatMasehiDisplay(row.lyMasehiISO)}
                              </div>
                              <div className="text-[11px] font-mono-num text-slate-400">
                                {row.lyMasehiISO}
                              </div>
                            </div>
                          )}
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-right whitespace-nowrap font-mono-num">
                          <span className="px-2 py-0.5 rounded-md bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 font-semibold">
                            {row.diffDays > 0 ? `+${row.diffDays}` : row.diffDays} hr
                          </span>
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          {isEditing ? (
                            <select
                              value={editDraft.eventMusiman}
                              onChange={(e) =>
                                setEditDraft({ ...editDraft, eventMusiman: e.target.value })
                              }
                              className="px-2 py-1 rounded-lg border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 text-xs"
                            >
                              {SEASONAL_EVENT_OPTIONS.map((ev) => (
                                <option key={ev} value={ev}>
                                  {ev}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <span
                              className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-semibold ${getEventBadgeClass(
                                row.eventMusiman
                              )}`}
                            >
                              {row.eventMusiman}
                            </span>
                          )}
                        </td>

                        <td className="py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] whitespace-nowrap">
                          {row.isEdgeCase29 ? (
                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 text-[11px] font-semibold">
                              <AlertTriangle className="w-3 h-3" />
                              <span>30→29 Otomatis</span>
                            </span>
                          ) : row.isManualOverride ? (
                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-indigo-100 text-indigo-800 dark:bg-indigo-950/60 dark:text-indigo-300 text-[11px] font-semibold">
                              <span>Manual / Import</span>
                            </span>
                          ) : (
                            <span className="text-[11px] text-slate-400">Ummul Qura</span>
                          )}
                        </td>

                        {canEdit && (
                          <td
                            className={`${FREEZE_TD_RIGHT} w-[180px] min-w-[180px] py-2.5 px-3 text-right whitespace-nowrap ${
                              row.isEdgeCase29 ? 'bg-[#FEF7E0] dark:bg-[#1E1A11]' : ''
                            }`}
                          >
                            {isEditing ? (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => saveInlineEdit(row)}
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold cursor-pointer"
                                >
                                  <Check className="w-3 h-3" />
                                  <span>Simpan</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingISO(null);
                                    setEditDraft(null);
                                  }}
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-slate-600 dark:text-slate-300 cursor-pointer"
                                >
                                  <X className="w-3 h-3" />
                                </button>
                              </div>
                            ) : (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => adjustHijriCalendarOffset(row.masehiISO, -1)}
                                  title="Geser -1 Hari (Sidang Isbat)"
                                  className="px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-mono-num font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                                >
                                  -1 Hr
                                </button>
                                <button
                                  type="button"
                                  onClick={() => adjustHijriCalendarOffset(row.masehiISO, 1)}
                                  title="Geser +1 Hari (Sidang Isbat)"
                                  className="px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px] font-mono-num font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                                >
                                  +1 Hr
                                </button>
                                <button
                                  type="button"
                                  onClick={() => startInlineEdit(row)}
                                  title="Edit baris kalender secara manual"
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-indigo-200 dark:border-indigo-800 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400 hover:bg-indigo-50 dark:hover:bg-indigo-950/50 cursor-pointer"
                                >
                                  <Edit3 className="w-3 h-3" />
                                  <span>Edit</span>
                                </button>
                              </div>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </FreezeTableContainer>
        </div>

        {/* Pagination Footer */}
        <div className="px-4 py-3 border-t border-slate-100 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs">
          <div className="text-slate-500 dark:text-slate-400 font-mono-num">
            Halaman <span className="font-semibold text-slate-800 dark:text-slate-100">{safePage}</span>{' '}
            dari <span className="font-semibold text-slate-800 dark:text-slate-100">{totalPages}</span>{' '}
            · Total {filteredEntries.length.toLocaleString('id-ID')} baris
          </div>

          <div className="flex items-center gap-1.5">
            <button
              type="button"
              disabled={safePage <= 1}
              onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 font-semibold text-slate-700 dark:text-slate-200 disabled:opacity-40 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
              <span>Sebelumnya</span>
            </button>
            <button
              type="button"
              disabled={safePage >= totalPages}
              onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 font-semibold text-slate-700 dark:text-slate-200 disabled:opacity-40 hover:bg-slate-50 dark:hover:bg-slate-800"
            >
              <span>Berikutnya</span>
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
