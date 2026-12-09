import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Calendar,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Filter,
  Layers,
  Loader2,
  Save,
  Search,
  Store,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { TablePagination } from '../common/TablePagination';
import {
  MINOR_MPKM_SYNC_EVENT,
  MinorMpkmItemRecord,
  MinorMpkmPeriodData,
  MinorMpkmSiteColumn,
  MinorMpkmStoreMap,
  MinorMpkmStoreParam,
  ParsedMaxQtyFileResult,
  buildEmptyPeriodData,
  downloadMinorMpkmTemplateXlsx,
  loadMinorMpkmStore,
  makeCustomSiteId,
  makeShortSiteLabel,
  matchSiteToBranch,
  parseMaxQtyDeterminationFile,
  resolveRecordKey,
  saveMinorMpkmStore,
} from '../../utils/minorMpkmEngine';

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

const MONTHS_SHORT_ID = [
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
] as const;

const PAGE_SIZE = 50;

type MetricField = 'minor' | 'mpkm' | 'nPlus' | 'leadTime';

interface ImportQueueItem {
  parsed: ParsedMaxQtyFileResult;
  targetSiteId: string; // branch.id or custom siteId ("site::...")
  targetSiteName: string;
}

function fmtNumCell(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '';
  if (Number.isInteger(val)) return String(val);
  return val.toFixed(2).replace(/\.?0+$/, '');
}

function formatAsqDisplay(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return val.toLocaleString('id-ID', { minimumFractionDigits: 0, maximumFractionDigits: 2 });
}

function tagBadgeClass(tag: string): string {
  const t = tag.trim().toUpperCase();
  if (t === 'A' || t === 'F' || t === 'BS') {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (t === 'B' || t === 'M') {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800';
  }
  if (t === 'H' || t === 'O' || t === 'D' || t === 'N') {
    return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800';
  }
  return 'bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700';
}

export const MinorMpkmView: React.FC = () => {
  const { products, branches, transactions, dateBounds, currentUser, pushToast } = useRetailStore();

  const initialYM = useMemo(() => resolveActiveYearMonth(dateBounds.endISO), [dateBounds.endISO]);
  const [selectedYear, setSelectedYear] = useState<number>(initialYM.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialYM.month);
  const [periodPopoverOpen, setPeriodPopoverOpen] = useState(false);
  const [pickerYear, setPickerYear] = useState<number>(initialYM.year);
  const periodPickerRef = useRef<HTMLDivElement | null>(null);

  const prevGlobalEndRef = useRef(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
      setPickerYear(next.year);
    }
  }, [dateBounds.endISO]);

  // Close period popover on outside click
  useEffect(() => {
    if (!periodPopoverOpen) return;
    const onDown = (e: MouseEvent) => {
      if (periodPickerRef.current && !periodPickerRef.current.contains(e.target as Node)) {
        setPeriodPopoverOpen(false);
      }
    };
    window.addEventListener('mousedown', onDown);
    return () => window.removeEventListener('mousedown', onDown);
  }, [periodPopoverOpen]);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const periodLabel = `${MONTHS_ID[selectedMonth - 1]} ${selectedYear}`;

  const [storeMap, setStoreMap] = useState<MinorMpkmStoreMap>({});
  const [isLoading, setIsLoading] = useState(true);
  const [isDirty, setIsDirty] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  // Import state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [importQueue, setImportQueue] = useState<ImportQueueItem[] | null>(null);
  const [importPeriodYear, setImportPeriodYear] = useState<number>(selectedYear);
  const [importPeriodMonth, setImportPeriodMonth] = useState<number>(selectedMonth);
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');

  // Filter states (AGENTS.md ExcelFilterPopover standard)
  const [searchTerm, setSearchTerm] = useState('');
  const [openFilterKey, setOpenFilterKey] = useState<string | null>(null);
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedSubcategories, setSelectedSubcategories] = useState<string[]>([]);
  const [selectedTags, setSelectedTags] = useState<string[]>([]);
  const [selectedSites, setSelectedSites] = useState<string[]>([]);
  const [selectedStatus, setSelectedStatus] = useState<string[]>([]);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [page, setPage] = useState(1);

  const canImport = currentUser?.permissions.canImport ?? true;
  const canEdit = currentUser?.permissions.canEditMaster ?? true;

  const hydrate = useCallback(async () => {
    setIsLoading(true);
    try {
      const loaded = await loadMinorMpkmStore();
      setStoreMap(loaded);
      setIsDirty(false);
    } finally {
      setIsLoading(false);
    }
  }, []);

  useEffect(() => {
    void hydrate();
    const onSync = () => void hydrate();
    window.addEventListener(MINOR_MPKM_SYNC_EVENT, onSync);
    return () => window.removeEventListener(MINOR_MPKM_SYNC_EVENT, onSync);
  }, [hydrate]);

  const savedPeriodKeys = useMemo(
    () =>
      Object.keys(storeMap)
        .filter((k) => Object.keys(storeMap[k]?.records ?? {}).length > 0)
        .sort((a, b) => b.localeCompare(a)),
    [storeMap]
  );

  const currentPeriodData: MinorMpkmPeriodData = useMemo(
    () => storeMap[periodKey] ?? buildEmptyPeriodData(periodKey),
    [storeMap, periodKey]
  );

  // All store/site columns = active branches + any extra imported ERP sites (e.g. PT. Usaha Utama Bersaudara)
  const allSiteColumns: MinorMpkmSiteColumn[] = useMemo(() => {
    const cols: MinorMpkmSiteColumn[] = [];
    const seenIds = new Set<string>();

    const activeBranches = branches.filter((b) => b.status !== 'nonaktif');
    for (const b of activeBranches) {
      seenIds.add(b.id);
      cols.push({
        siteId: b.id,
        siteName: b.name,
        shortLabel: makeShortSiteLabel(b.name),
        branchId: b.id,
      });
    }

    for (const extra of currentPeriodData.extraSites ?? []) {
      if (!seenIds.has(extra.siteId)) {
        seenIds.add(extra.siteId);
        cols.push(extra);
      }
    }

    return cols;
  }, [branches, currentPeriodData.extraSites]);

  const visibleSiteColumns = useMemo(() => {
    if (selectedSites.length === 0) return allSiteColumns;
    const set = new Set(selectedSites);
    return allSiteColumns.filter((s) => set.has(s.siteId));
  }, [allSiteColumns, selectedSites]);

  // Compute fallback ASQ (Average Daily Sales Qty) from transactions for the selected month/year
  const fallbackAsqByItemKey = useMemo(() => {
    const qtyByKey = new Map<string, number>();
    const daysSet = new Set<string>();
    const prefix = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;

    for (let i = 0; i < transactions.length; i++) {
      const tx = transactions[i];
      if (!tx.dateISO || !tx.dateISO.startsWith(prefix)) continue;
      if (tx.status === 'Retur') continue;
      daysSet.add(tx.dateISO.slice(0, 10));
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const key = resolveRecordKey(it.sku || it.productId);
        if (!key) continue;
        qtyByKey.set(key, (qtyByKey.get(key) ?? 0) + (Number(it.qty) || 0));
      }
    }

    const activeDays = Math.max(1, daysSet.size);
    const out = new Map<string, number>();
    qtyByKey.forEach((totalQty, key) => {
      out.set(key, Math.round((totalQty / activeDays) * 100) / 100);
    });
    return out;
  }, [transactions, selectedYear, selectedMonth]);

  // Unified row list: all master products merged with any imported Minor-MPKM items not in master products
  interface UnifiedRow {
    recordKey: string;
    itemCode: string;
    itemName: string;
    tag: string;
    dept: string;
    subdept: string;
    category: string;
    subcategory: string;
    asq: number | null;
    asqSource: 'import' | 'sales' | 'none';
    bySite: Record<string, MinorMpkmStoreParam>;
    hasData: boolean;
  }

  const unifiedRows: UnifiedRow[] = useMemo(() => {
    const map = new Map<string, UnifiedRow>();
    const periodRecords = currentPeriodData.records ?? {};

    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const code = (p.itemCode || p.sku || '').trim();
      if (!code) continue;
      const key = resolveRecordKey(code);
      const saved = periodRecords[key];
      const bySite = saved?.bySite ?? {};
      const hasAnyParam = Object.values(bySite).some(
        (sp) =>
          sp.minor !== null || sp.mpkm !== null || sp.nPlus !== null || sp.leadTime !== null
      );
      const importedAsq = saved?.asq ?? null;
      const salesAsq = fallbackAsqByItemKey.get(key);
      const asq = importedAsq !== null ? importedAsq : salesAsq !== undefined ? salesAsq : null;
      const asqSource: UnifiedRow['asqSource'] =
        importedAsq !== null ? 'import' : salesAsq !== undefined ? 'sales' : 'none';

      map.set(key, {
        recordKey: key,
        itemCode: code,
        itemName: p.name || saved?.itemName || code,
        tag: (saved?.tag || p.tag || '-').trim().toUpperCase() || '-',
        dept: (p.dept || 'LAINNYA').trim(),
        subdept: (p.subdept || 'LAINNYA').trim(),
        category: (p.category || 'LAINNYA').trim(),
        subcategory: (p.subcategory || 'LAINNYA').trim(),
        asq,
        asqSource,
        bySite,
        hasData: hasAnyParam,
      });
    }

    // Add imported items that don't yet exist in master products
    for (const [key, rec] of Object.entries(periodRecords)) {
      if (map.has(key)) continue;
      const bySite = rec.bySite ?? {};
      const hasAnyParam = Object.values(bySite).some(
        (sp) =>
          sp.minor !== null || sp.mpkm !== null || sp.nPlus !== null || sp.leadTime !== null
      );
      const salesAsq = fallbackAsqByItemKey.get(key);
      const asq = rec.asq !== null ? rec.asq : salesAsq !== undefined ? salesAsq : null;
      map.set(key, {
        recordKey: key,
        itemCode: rec.itemCode,
        itemName: rec.itemName || rec.itemCode,
        tag: (rec.tag || '-').trim().toUpperCase() || '-',
        dept: 'IMPORT',
        subdept: 'IMPORT',
        category: 'IMPORT',
        subcategory: 'IMPORT',
        asq,
        asqSource: rec.asq !== null ? 'import' : salesAsq !== undefined ? 'sales' : 'none',
        bySite,
        hasData: hasAnyParam,
      });
    }

    return Array.from(map.values()).sort((a, b) => {
      if (a.hasData !== b.hasData) return a.hasData ? -1 : 1;
      return a.itemCode.localeCompare(b.itemCode, 'id-ID', { numeric: true });
    });
  }, [products, currentPeriodData.records, fallbackAsqByItemKey]);

  // Cascading Excel filter options
  const deptOptions: ExcelFilterOption[] = useMemo(() => {
    const set = new Set<string>();
    unifiedRows.forEach((r) => set.add(r.dept));
    return Array.from(set)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [unifiedRows]);

  const subdeptOptions: ExcelFilterOption[] = useMemo(() => {
    const deptSet = new Set(selectedDepts);
    const set = new Set<string>();
    unifiedRows.forEach((r) => {
      if (deptSet.size === 0 || deptSet.has(r.dept)) set.add(r.subdept);
    });
    return Array.from(set)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [unifiedRows, selectedDepts]);

  const categoryOptions: ExcelFilterOption[] = useMemo(() => {
    const deptSet = new Set(selectedDepts);
    const subSet = new Set(selectedSubdepts);
    const set = new Set<string>();
    unifiedRows.forEach((r) => {
      if (deptSet.size > 0 && !deptSet.has(r.dept)) return;
      if (subSet.size > 0 && !subSet.has(r.subdept)) return;
      set.add(r.category);
    });
    return Array.from(set)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [unifiedRows, selectedDepts, selectedSubdepts]);

  const subcategoryOptions: ExcelFilterOption[] = useMemo(() => {
    const deptSet = new Set(selectedDepts);
    const subSet = new Set(selectedSubdepts);
    const catSet = new Set(selectedCategories);
    const set = new Set<string>();
    unifiedRows.forEach((r) => {
      if (deptSet.size > 0 && !deptSet.has(r.dept)) return;
      if (subSet.size > 0 && !subSet.has(r.subdept)) return;
      if (catSet.size > 0 && !catSet.has(r.category)) return;
      set.add(r.subcategory);
    });
    return Array.from(set)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [unifiedRows, selectedDepts, selectedSubdepts, selectedCategories]);

  const tagOptions: ExcelFilterOption[] = useMemo(() => {
    const set = new Set<string>();
    unifiedRows.forEach((r) => set.add(r.tag));
    return Array.from(set)
      .sort()
      .map((v) => ({ value: v, label: v }));
  }, [unifiedRows]);

  const siteOptions: ExcelFilterOption[] = useMemo(
    () => allSiteColumns.map((s) => ({ value: s.siteId, label: s.siteName })),
    [allSiteColumns]
  );

  const statusOptions: ExcelFilterOption[] = useMemo(
    () => [
      { value: 'filled', label: 'Sudah Terisi' },
      { value: 'empty', label: 'Belum Terisi' },
    ],
    []
  );

  const itemOptions: ExcelFilterOption[] = useMemo(() => {
    const deptSet = new Set(selectedDepts);
    const subSet = new Set(selectedSubdepts);
    const catSet = new Set(selectedCategories);
    const subcatSet = new Set(selectedSubcategories);
    const tagSet = new Set(selectedTags);
    return unifiedRows
      .filter((r) => {
        if (deptSet.size > 0 && !deptSet.has(r.dept)) return false;
        if (subSet.size > 0 && !subSet.has(r.subdept)) return false;
        if (catSet.size > 0 && !catSet.has(r.category)) return false;
        if (subcatSet.size > 0 && !subcatSet.has(r.subcategory)) return false;
        if (tagSet.size > 0 && !tagSet.has(r.tag)) return false;
        return true;
      })
      .map((r) => ({
        value: r.recordKey,
        label: `${r.itemCode} — ${r.itemName}`,
      }));
  }, [
    unifiedRows,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
  ]);

  const filteredRows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const deptSet = new Set(selectedDepts);
    const subSet = new Set(selectedSubdepts);
    const catSet = new Set(selectedCategories);
    const subcatSet = new Set(selectedSubcategories);
    const tagSet = new Set(selectedTags);
    const statusSet = new Set(selectedStatus);
    const itemSet = new Set(selectedItems);

    return unifiedRows.filter((r) => {
      if (deptSet.size > 0 && !deptSet.has(r.dept)) return false;
      if (subSet.size > 0 && !subSet.has(r.subdept)) return false;
      if (catSet.size > 0 && !catSet.has(r.category)) return false;
      if (subcatSet.size > 0 && !subcatSet.has(r.subcategory)) return false;
      if (tagSet.size > 0 && !tagSet.has(r.tag)) return false;
      if (statusSet.size > 0) {
        const st = r.hasData ? 'filled' : 'empty';
        if (!statusSet.has(st)) return false;
      }
      if (itemSet.size > 0 && !itemSet.has(r.recordKey)) return false;
      if (q) {
        if (
          !r.itemCode.toLowerCase().includes(q) &&
          !r.itemName.toLowerCase().includes(q) &&
          !r.tag.toLowerCase().includes(q)
        ) {
          return false;
        }
      }
      return true;
    });
  }, [
    unifiedRows,
    searchTerm,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
    selectedStatus,
    selectedItems,
  ]);

  useEffect(() => {
    setPage(1);
  }, [
    periodKey,
    searchTerm,
    selectedDepts,
    selectedSubdepts,
    selectedCategories,
    selectedSubcategories,
    selectedTags,
    selectedSites,
    selectedStatus,
    selectedItems,
  ]);

  const paginatedRows = useMemo(
    () => filteredRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filteredRows, page]
  );

  const filledCount = useMemo(
    () => unifiedRows.filter((r) => r.hasData).length,
    [unifiedRows]
  );

  const hasAnyFilter =
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedSubcategories.length > 0 ||
    selectedTags.length > 0 ||
    selectedSites.length > 0 ||
    selectedStatus.length > 0 ||
    selectedItems.length > 0 ||
    searchTerm.trim().length > 0;

  const resetAllFilters = () => {
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedSubcategories([]);
    setSelectedTags([]);
    setSelectedSites([]);
    setSelectedStatus([]);
    setSelectedItems([]);
    setSearchTerm('');
    setOpenFilterKey(null);
  };

  // ==================== INLINE EDIT HANDLER ====================

  const handleCellChange = (
    row: UnifiedRow,
    siteId: string,
    field: MetricField,
    rawStr: string
  ) => {
    if (!canEdit) return;
    const trimmed = rawStr.trim();
    let numVal: number | null = null;
    if (trimmed !== '') {
      const normalized = trimmed.replace(',', '.');
      const parsed = Number(normalized);
      if (!Number.isFinite(parsed) || parsed < 0) return;
      numVal = Math.round(parsed * 100) / 100;
    }

    setStoreMap((prev) => {
      const curPeriod = prev[periodKey] ?? buildEmptyPeriodData(periodKey);
      const prevRec: MinorMpkmItemRecord = curPeriod.records[row.recordKey] ?? {
        itemCode: row.itemCode,
        itemName: row.itemName,
        tag: row.tag === '-' ? '' : row.tag,
        asq: row.asqSource === 'import' ? row.asq : null,
        bySite: {},
      };
      const prevSiteParam: MinorMpkmStoreParam = prevRec.bySite[siteId] ?? {
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
      };
      const nextSiteParam: MinorMpkmStoreParam = {
        ...prevSiteParam,
        [field]: numVal,
      };
      const nextPeriod: MinorMpkmPeriodData = {
        ...curPeriod,
        updatedAtISO: new Date().toISOString(),
        records: {
          ...curPeriod.records,
          [row.recordKey]: {
            ...prevRec,
            bySite: {
              ...prevRec.bySite,
              [siteId]: nextSiteParam,
            },
          },
        },
      };
      return {
        ...prev,
        [periodKey]: nextPeriod,
      };
    });
    setIsDirty(true);
  };

  const handleSaveManual = async () => {
    setIsSaving(true);
    try {
      await saveMinorMpkmStore(storeMap);
      setIsDirty(false);
      pushToast(`Data Minor - MPKM periode ${periodLabel} berhasil disimpan.`, 'success');
    } catch {
      pushToast('Gagal menyimpan data Minor - MPKM.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  const handleClearCurrentPeriod = async () => {
    if (!window.confirm(`Hapus semua data Minor - MPKM untuk periode ${periodLabel}?`)) return;
    const next = { ...storeMap };
    delete next[periodKey];
    setStoreMap(next);
    await saveMinorMpkmStore(next);
    setIsDirty(false);
    pushToast(`Data Minor - MPKM periode ${periodLabel} telah dibersihkan.`, 'info');
  };

  // ==================== IMPORT HANDLERS ====================

  const handleFilesSelected = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    const files = Array.from(fileList);
    setIsImporting(true);
    try {
      const queue: ImportQueueItem[] = [];
      let detectedPeriodKey = '';

      for (const f of files) {
        const parsed = await parseMaxQtyDeterminationFile(f);
        if (parsed.rows.length === 0) continue;
        if (!detectedPeriodKey && parsed.periodKey) detectedPeriodKey = parsed.periodKey;

        const matchedBranch = matchSiteToBranch(parsed.siteName, branches);
        const targetSiteId = matchedBranch
          ? matchedBranch.id
          : makeCustomSiteId(parsed.siteName || 'Toko');
        const targetSiteName = matchedBranch ? matchedBranch.name : parsed.siteName || 'Site Import';

        queue.push({
          parsed,
          targetSiteId,
          targetSiteName,
        });
      }

      if (queue.length === 0) {
        pushToast('Tidak ada baris valid yang terbaca dari file yang dipilih.', 'warning');
        return;
      }

      if (detectedPeriodKey && /^\d{4}-\d{2}$/.test(detectedPeriodKey)) {
        setImportPeriodYear(Number(detectedPeriodKey.slice(0, 4)));
        setImportPeriodMonth(Number(detectedPeriodKey.slice(5, 7)));
      } else {
        setImportPeriodYear(selectedYear);
        setImportPeriodMonth(selectedMonth);
      }

      setImportQueue(queue);
    } catch (err) {
      pushToast(
        err instanceof Error ? err.message : 'Gagal membaca file MAX QTY DETERMINATION.',
        'warning'
      );
    } finally {
      setIsImporting(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleApplyImport = async () => {
    if (!importQueue || importQueue.length === 0) return;
    const targetPeriodKey = `${importPeriodYear}-${String(importPeriodMonth).padStart(2, '0')}`;
    const basePeriod: MinorMpkmPeriodData =
      importMode === 'replace'
        ? buildEmptyPeriodData(targetPeriodKey)
        : {
            ...(storeMap[targetPeriodKey] ?? buildEmptyPeriodData(targetPeriodKey)),
            extraSites: [...(storeMap[targetPeriodKey]?.extraSites ?? [])],
            records: { ...(storeMap[targetPeriodKey]?.records ?? {}) },
          };

    const existingBranchIds = new Set(branches.map((b) => b.id));
    const ensureSiteColumn = (siteId: string, siteName: string) => {
      if (existingBranchIds.has(siteId)) return;
      if (!basePeriod.extraSites.some((s) => s.siteId === siteId)) {
        basePeriod.extraSites.push({
          siteId,
          siteName,
          shortLabel: makeShortSiteLabel(siteName),
        });
      }
    };

    let totalRowsApplied = 0;

    for (const item of importQueue) {
      const { parsed, targetSiteId, targetSiteName } = item;

      if (parsed.format === 'multi-store-template') {
        for (const r of parsed.rows) {
          const key = resolveRecordKey(r.itemCode);
          if (!key) continue;
          const prevRec = basePeriod.records[key] ?? {
            itemCode: r.itemCode,
            itemName: r.itemName,
            tag: r.tag,
            baseUom: r.baseUom,
            asq: r.asq,
            bySite: {},
          };
          const nextBySite = { ...prevRec.bySite };
          for (const [siteNameCol, params] of Object.entries(r.bySiteName ?? {})) {
            const matched = matchSiteToBranch(siteNameCol, branches);
            const sid = matched ? matched.id : makeCustomSiteId(siteNameCol);
            const sname = matched ? matched.name : siteNameCol;
            ensureSiteColumn(sid, sname);
            const oldP = nextBySite[sid] ?? {
              minor: null,
              mpkm: null,
              nPlus: null,
              leadTime: null,
            };
            nextBySite[sid] = {
              minor: params.minor !== null ? params.minor : oldP.minor,
              mpkm: params.mpkm !== null ? params.mpkm : oldP.mpkm,
              nPlus: params.nPlus !== null ? params.nPlus : oldP.nPlus,
              leadTime: params.leadTime !== null ? params.leadTime : oldP.leadTime,
            };
          }
          basePeriod.records[key] = {
            ...prevRec,
            itemName: r.itemName || prevRec.itemName,
            tag: r.tag || prevRec.tag,
            asq: r.asq !== null ? r.asq : prevRec.asq,
            bySite: nextBySite,
          };
          totalRowsApplied++;
        }
      } else {
        ensureSiteColumn(targetSiteId, targetSiteName);
        for (const r of parsed.rows) {
          const key = resolveRecordKey(r.itemCode);
          if (!key) continue;
          const prevRec = basePeriod.records[key] ?? {
            itemCode: r.itemCode,
            itemName: r.itemName,
            tag: r.tag,
            baseUom: r.baseUom,
            asq: r.asq,
            bySite: {},
          };
          const oldP = prevRec.bySite[targetSiteId] ?? {
            minor: null,
            mpkm: null,
            nPlus: null,
            leadTime: null,
          };
          const nextParam: MinorMpkmStoreParam = {
            minor: r.minor !== null ? r.minor : oldP.minor,
            mpkm: r.mpkm !== null ? r.mpkm : oldP.mpkm,
            nPlus: r.nPlus !== null ? r.nPlus : oldP.nPlus,
            leadTime: r.leadTime !== null ? r.leadTime : oldP.leadTime,
            asq: r.asq !== null ? r.asq : oldP.asq,
          };
          basePeriod.records[key] = {
            ...prevRec,
            itemName: r.itemName || prevRec.itemName,
            tag: r.tag || prevRec.tag,
            baseUom: r.baseUom || prevRec.baseUom,
            asq: r.asq !== null ? r.asq : prevRec.asq,
            bySite: {
              ...prevRec.bySite,
              [targetSiteId]: nextParam,
            },
          };
          totalRowsApplied++;
        }
      }
    }

    basePeriod.updatedAtISO = new Date().toISOString();
    basePeriod.lastImportFileName = importQueue.map((q) => q.parsed.fileName).join(', ');

    const nextStore: MinorMpkmStoreMap = {
      ...storeMap,
      [targetPeriodKey]: basePeriod,
    };

    setIsSaving(true);
    try {
      await saveMinorMpkmStore(nextStore);
      setStoreMap(nextStore);
      setIsDirty(false);
      setSelectedYear(importPeriodYear);
      setSelectedMonth(importPeriodMonth);
      setPickerYear(importPeriodYear);
      setImportQueue(null);
      pushToast(
        `Import Minor - MPKM berhasil: ${totalRowsApplied.toLocaleString('id-ID')} baris diterapkan untuk periode ${MONTHS_ID[importPeriodMonth - 1]} ${importPeriodYear}.`,
        'success'
      );
    } catch {
      pushToast('Gagal menyimpan hasil import Minor - MPKM.', 'warning');
    } finally {
      setIsSaving(false);
    }
  };

  // ==================== EXPORT EXCEL ====================

  const handleExportExcel = () => {
    const headers: string[] = ['Item Code', 'Item Name', 'Tag', 'ASQ'];
    visibleSiteColumns.forEach((s) => headers.push(`Minor - ${s.siteName}`));
    visibleSiteColumns.forEach((s) => headers.push(`MPKM - ${s.siteName}`));
    visibleSiteColumns.forEach((s) => headers.push(`N+ - ${s.siteName}`));
    visibleSiteColumns.forEach((s) => headers.push(`Lead Time - ${s.siteName}`));

    const aoa: Array<Array<string | number>> = [headers];
    for (const r of filteredRows) {
      const line: Array<string | number> = [
        r.itemCode,
        r.itemName,
        r.tag,
        r.asq ?? '',
      ];
      visibleSiteColumns.forEach((s) => line.push(r.bySite[s.siteId]?.minor ?? ''));
      visibleSiteColumns.forEach((s) => line.push(r.bySite[s.siteId]?.mpkm ?? ''));
      visibleSiteColumns.forEach((s) => line.push(r.bySite[s.siteId]?.nPlus ?? ''));
      visibleSiteColumns.forEach((s) => line.push(r.bySite[s.siteId]?.leadTime ?? ''));
      aoa.push(line);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `Minor_MPKM_${periodKey}`);
    XLSX.writeFile(wb, `Minor_MPKM_${periodKey}.xlsx`);
  };

  // ==================== RENDER ====================

  const filterPills = [
    {
      key: 'dept',
      label: 'Department',
      shortLabel: 'Dept',
      options: deptOptions,
      selected: selectedDepts,
      onApply: (vals: string[], isAll: boolean) => {
        setSelectedDepts(isAll ? [] : vals);
        setSelectedSubdepts([]);
        setSelectedCategories([]);
        setSelectedSubcategories([]);
        setSelectedItems([]);
      },
    },
    {
      key: 'subdept',
      label: 'Subdepartment',
      shortLabel: 'Subdept',
      options: subdeptOptions,
      selected: selectedSubdepts,
      onApply: (vals: string[], isAll: boolean) => {
        setSelectedSubdepts(isAll ? [] : vals);
        setSelectedCategories([]);
        setSelectedSubcategories([]);
        setSelectedItems([]);
      },
    },
    {
      key: 'category',
      label: 'Category',
      shortLabel: 'Cat',
      options: categoryOptions,
      selected: selectedCategories,
      onApply: (vals: string[], isAll: boolean) => {
        setSelectedCategories(isAll ? [] : vals);
        setSelectedSubcategories([]);
        setSelectedItems([]);
      },
    },
    {
      key: 'subcategory',
      label: 'Subcategory',
      shortLabel: 'Subcat',
      options: subcategoryOptions,
      selected: selectedSubcategories,
      onApply: (vals: string[], isAll: boolean) => {
        setSelectedSubcategories(isAll ? [] : vals);
        setSelectedItems([]);
      },
    },
    {
      key: 'tag',
      label: 'Tag',
      shortLabel: 'Tag',
      options: tagOptions,
      selected: selectedTags,
      onApply: (vals: string[], isAll: boolean) => setSelectedTags(isAll ? [] : vals),
    },
    {
      key: 'site',
      label: 'Toko / Site',
      shortLabel: 'Toko',
      options: siteOptions,
      selected: selectedSites,
      onApply: (vals: string[], isAll: boolean) => setSelectedSites(isAll ? [] : vals),
    },
    {
      key: 'status',
      label: 'Status Data',
      shortLabel: 'Status',
      options: statusOptions,
      selected: selectedStatus,
      onApply: (vals: string[], isAll: boolean) => setSelectedStatus(isAll ? [] : vals),
    },
    {
      key: 'item',
      label: 'Item',
      shortLabel: 'Item',
      options: itemOptions,
      selected: selectedItems,
      widthClass: 'w-80',
      onApply: (vals: string[], isAll: boolean) => setSelectedItems(isAll ? [] : vals),
    },
  ];

  const renderMetricInputs = (row: UnifiedRow, field: MetricField, tintBg: string) =>
    visibleSiteColumns.map((site) => {
      const val = row.bySite[site.siteId]?.[field];
      return (
        <td
          key={`${field}-${site.siteId}`}
          className={`px-1.5 py-1.5 text-right border-l border-[#EFE8D5] dark:border-slate-800/80 ${tintBg}`}
        >
          <input
            type="text"
            inputMode="decimal"
            disabled={!canEdit}
            value={fmtNumCell(val)}
            placeholder="-"
            onChange={(e) => handleCellChange(row, site.siteId, field, e.target.value)}
            className="w-16 px-1.5 py-1 rounded-lg text-right font-mono-num text-xs bg-white/80 dark:bg-slate-900/70 border border-transparent hover:border-[#D4C5A1] dark:hover:border-slate-600 focus:border-[#5E5CE6] dark:focus:border-[#F9A602] focus:bg-white dark:focus:bg-slate-900 text-[#3B2314] dark:text-slate-100 outline-none transition-colors disabled:opacity-60"
          />
        </td>
      );
    });

  return (
    <div className="space-y-5">
      {/* Header Card */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="w-11 h-11 rounded-2xl bg-[#FAF2DD] dark:bg-amber-500/15 border border-[#E6DCC6] dark:border-amber-500/30 flex items-center justify-center shrink-0">
              <Layers className="w-5 h-5 text-[#7A6A22] dark:text-[#F9A602]" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h1 className="font-display text-lg sm:text-xl font-bold text-[#3B2314] dark:text-white">
                  Minor - MPKM per Toko
                </h1>
                {isDirty && (
                  <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-semibold bg-amber-100 text-amber-800 dark:bg-amber-900/50 dark:text-amber-200">
                    Perubahan belum disimpan
                  </span>
                )}
              </div>
              <p className="text-xs text-[#6B4E31] dark:text-slate-400 mt-0.5">
                Pengaturan parameter Minor (Min Order), MPKM (MQD Man), N+, dan Lead Time per toko.
                Mendukung import langsung laporan ERP MAX QTY DETERMINATION.
              </p>
            </div>
          </div>

          {/* Header Actions: Periode (Bulan, Tahun) + Import + Template + Export + Simpan */}
          <div className="flex flex-wrap items-center gap-2">
            {/* Periode (Bulan, Tahun) Selector Button */}
            <div className="relative" ref={periodPickerRef}>
              <button
                type="button"
                onClick={() => {
                  setPickerYear(selectedYear);
                  setPeriodPopoverOpen((v) => !v);
                }}
                className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl border border-[#D9CCA8] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-900 text-[#3B2314] dark:text-slate-100 text-xs font-semibold hover:border-[#7A6A22] dark:hover:border-[#F9A602] transition-colors shadow-sm"
              >
                <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>{periodLabel}</span>
                <ChevronDown
                  className={`w-3.5 h-3.5 opacity-70 transition-transform ${
                    periodPopoverOpen ? 'rotate-180' : ''
                  }`}
                />
              </button>

              {periodPopoverOpen && (
                <div className="absolute right-0 top-full mt-2 w-72 rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-xl p-3.5 z-50 space-y-3">
                  <div className="flex items-center justify-between">
                    <button
                      type="button"
                      onClick={() => setPickerYear((y) => y - 1)}
                      className="p-1.5 rounded-lg hover:bg-[#FAF6EF] dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <span className="font-mono-num text-sm font-bold text-[#3B2314] dark:text-white">
                      {pickerYear}
                    </span>
                    <button
                      type="button"
                      onClick={() => setPickerYear((y) => y + 1)}
                      className="p-1.5 rounded-lg hover:bg-[#FAF6EF] dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>

                  <div className="grid grid-cols-3 gap-1.5">
                    {MONTHS_SHORT_ID.map((mLabel, idx) => {
                      const mNum = idx + 1;
                      const pk = `${pickerYear}-${String(mNum).padStart(2, '0')}`;
                      const isActive = pickerYear === selectedYear && mNum === selectedMonth;
                      const hasSaved = savedPeriodKeys.includes(pk);
                      return (
                        <button
                          key={pk}
                          type="button"
                          onClick={() => {
                            setSelectedYear(pickerYear);
                            setSelectedMonth(mNum);
                            setPeriodPopoverOpen(false);
                          }}
                          className={`relative px-2 py-2 rounded-xl text-xs font-semibold transition-colors ${
                            isActive
                              ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                              : 'bg-[#FAF6EF] dark:bg-slate-800/70 text-[#3B2314] dark:text-slate-200 hover:bg-[#F2E9D3] dark:hover:bg-slate-700'
                          }`}
                        >
                          <span>{mLabel}</span>
                          {hasSaved && (
                            <span
                              className={`absolute top-1 right-1 w-1.5 h-1.5 rounded-full ${
                                isActive ? 'bg-white' : 'bg-emerald-500'
                              }`}
                              title="Ada data tersimpan"
                            />
                          )}
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Import Button */}
            {canImport && (
              <>
                <input
                  ref={fileInputRef}
                  type="file"
                  multiple
                  accept=".xlsx,.xls,.csv"
                  onChange={(e) => void handleFilesSelected(e.target.files)}
                  className="hidden"
                />
                <button
                  type="button"
                  disabled={isImporting}
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm transition-colors disabled:opacity-60"
                >
                  {isImporting ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Upload className="w-3.5 h-3.5" />
                  )}
                  <span>Import</span>
                </button>
              </>
            )}

            <button
              type="button"
              onClick={() => downloadMinorMpkmTemplateXlsx(branches)}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors"
              title="Unduh template multi-toko"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>Template</span>
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors"
            >
              <Download className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
              <span>Export</span>
            </button>

            {canEdit && (
              <button
                type="button"
                disabled={isSaving || !isDirty}
                onClick={() => void handleSaveManual()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white text-xs font-semibold shadow-sm transition-colors disabled:opacity-45"
              >
                {isSaving ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Save className="w-3.5 h-3.5" />
                )}
                <span>Simpan</span>
              </button>
            )}

            {canEdit && filledCount > 0 && (
              <button
                type="button"
                onClick={() => void handleClearCurrentPeriod()}
                className="inline-flex items-center gap-1 px-2.5 py-2 rounded-xl border border-rose-200 dark:border-rose-900/60 text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/40 text-xs font-semibold transition-colors"
                title="Hapus data periode ini"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* KPI Strip */}
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-4 pt-4 border-t border-[#EFE8D5] dark:border-slate-800">
          <div className="rounded-xl bg-[#FAF6EF] dark:bg-slate-900/60 border border-[#EAE0C8] dark:border-slate-800 px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
              Total SKU
            </div>
            <div className="font-mono-num text-lg font-bold text-[#3B2314] dark:text-white mt-0.5">
              {unifiedRows.length.toLocaleString('id-ID')}
            </div>
          </div>
          <div className="rounded-xl bg-[#FAF6EF] dark:bg-slate-900/60 border border-[#EAE0C8] dark:border-slate-800 px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
              SKU Terisi ({periodLabel})
            </div>
            <div className="font-mono-num text-lg font-bold text-emerald-700 dark:text-emerald-400 mt-0.5">
              {filledCount.toLocaleString('id-ID')}
            </div>
          </div>
          <div className="rounded-xl bg-[#FAF6EF] dark:bg-slate-900/60 border border-[#EAE0C8] dark:border-slate-800 px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
              Jumlah Toko / Site
            </div>
            <div className="font-mono-num text-lg font-bold text-[#3B2314] dark:text-white mt-0.5">
              {visibleSiteColumns.length} / {allSiteColumns.length}
            </div>
          </div>
          <div className="rounded-xl bg-[#FAF6EF] dark:bg-slate-900/60 border border-[#EAE0C8] dark:border-slate-800 px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
              Import Terakhir
            </div>
            <div className="text-xs font-semibold text-[#3B2314] dark:text-slate-200 mt-1 truncate">
              {currentPeriodData.lastImportFileName || 'Belum ada import periode ini'}
            </div>
          </div>
        </div>
      </div>

      {/* Import Preview Modal */}
      {importQueue && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 rounded-2xl shadow-2xl max-w-4xl w-full max-h-[90vh] flex flex-col overflow-hidden">
            <div className="px-5 py-4 border-b border-[#EFE8D5] dark:border-slate-800 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5">
                <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                <div>
                  <h2 className="font-display text-base font-bold text-[#3B2314] dark:text-white">
                    Pratinjau Import Minor - MPKM ({importQueue.length} File)
                  </h2>
                  <p className="text-xs text-[#6B4E31] dark:text-slate-400">
                    Pastikan Periode dan Target Toko / Site sudah sesuai sebelum menerapkan data.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setImportQueue(null)}
                className="p-1.5 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-4">
              {/* Target Period & Import Mode */}
              <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-900/70 border border-[#E6DCC6] dark:border-slate-800">
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="font-semibold text-[#3B2314] dark:text-slate-200">
                    Periode Target:
                  </span>
                  <div className="inline-flex items-center gap-1">
                    {MONTHS_SHORT_ID.map((mLbl, idx) => {
                      const mNum = idx + 1;
                      const active = importPeriodMonth === mNum;
                      return (
                        <button
                          key={mLbl}
                          type="button"
                          onClick={() => setImportPeriodMonth(mNum)}
                          className={`px-2 py-1 rounded-lg text-[11px] font-semibold transition-colors ${
                            active
                              ? 'bg-[#5E5CE6] text-white'
                              : 'bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border border-slate-200 dark:border-slate-700'
                          }`}
                        >
                          {mLbl}
                        </button>
                      );
                    })}
                  </div>
                  <div className="inline-flex items-center gap-1 ml-1 bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg px-1.5 py-0.5">
                    <button
                      type="button"
                      onClick={() => setImportPeriodYear((y) => y - 1)}
                      className="p-0.5 hover:text-[#5E5CE6]"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="font-mono-num font-bold text-xs px-1">
                      {importPeriodYear}
                    </span>
                    <button
                      type="button"
                      onClick={() => setImportPeriodYear((y) => y + 1)}
                      className="p-0.5 hover:text-[#5E5CE6]"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                <div className="inline-flex items-center p-0.5 rounded-xl bg-white dark:bg-slate-800 border border-[#E6DCC6] dark:border-slate-700 text-xs">
                  <button
                    type="button"
                    onClick={() => setImportMode('merge')}
                    className={`px-2.5 py-1 rounded-lg font-semibold ${
                      importMode === 'merge'
                        ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                        : 'text-slate-600 dark:text-slate-300'
                    }`}
                  >
                    Gabung / Update
                  </button>
                  <button
                    type="button"
                    onClick={() => setImportMode('replace')}
                    className={`px-2.5 py-1 rounded-lg font-semibold ${
                      importMode === 'replace'
                        ? 'bg-rose-600 text-white'
                        : 'text-slate-600 dark:text-slate-300'
                    }`}
                  >
                    Ganti Periode Ini
                  </button>
                </div>
              </div>

              {/* Per-file Site Mapping */}
              <div className="space-y-3">
                {importQueue.map((item, idx) => {
                  const customId = makeCustomSiteId(item.parsed.siteName || `Site ${idx + 1}`);
                  const customLabel = item.parsed.siteName || `Site ${idx + 1}`;
                  return (
                    <div
                      key={`${item.parsed.fileName}-${idx}`}
                      className="rounded-xl border border-[#E6DCC6] dark:border-slate-700 p-3.5 space-y-2.5 bg-white dark:bg-slate-900/60"
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div>
                          <div className="text-xs font-bold text-[#3B2314] dark:text-white flex items-center gap-2">
                            <span>{item.parsed.fileName}</span>
                            <span className="px-2 py-0.5 rounded-md text-[10px] font-semibold bg-indigo-50 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300">
                              {item.parsed.rows.length.toLocaleString('id-ID')} SKU
                            </span>
                            {item.parsed.periodKey && (
                              <span className="px-2 py-0.5 rounded-md text-[10px] font-mono-num font-semibold bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300">
                                Period: {item.parsed.periodKey}
                              </span>
                            )}
                          </div>
                          {item.parsed.siteName && (
                            <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                              Site terdeteksi di file: <strong>{item.parsed.siteName}</strong>
                            </div>
                          )}
                        </div>

                        {item.parsed.format !== 'multi-store-template' && (
                          <div className="flex items-center gap-2 text-xs">
                            <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                            <span className="font-semibold text-slate-600 dark:text-slate-300">
                              Target Toko:
                            </span>
                            <select
                              value={item.targetSiteId}
                              onChange={(e) => {
                                const val = e.target.value;
                                const foundBranch = branches.find((b) => b.id === val);
                                const nextName = foundBranch ? foundBranch.name : customLabel;
                                setImportQueue((prev) =>
                                  prev
                                    ? prev.map((q, qi) =>
                                        qi === idx
                                          ? { ...q, targetSiteId: val, targetSiteName: nextName }
                                          : q
                                      )
                                    : null
                                );
                              }}
                              className="px-2.5 py-1.5 rounded-lg border border-[#D4C5A1] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-xs font-semibold text-[#3B2314] dark:text-white outline-none"
                            >
                              <option value={customId}>
                                + Kolom Site: {customLabel}
                              </option>
                              {branches.map((b) => (
                                <option key={b.id} value={b.id}>
                                  {b.name} ({b.code})
                                </option>
                              ))}
                            </select>
                          </div>
                        )}
                      </div>

                      {/* Sample preview rows */}
                      <div className="overflow-x-auto rounded-lg border border-slate-100 dark:border-slate-800">
                        <table className="w-full text-left border-collapse text-[11px]">
                          <thead>
                            <tr className="bg-slate-50 dark:bg-slate-800/80 text-slate-500 dark:text-slate-400">
                              <th className="px-2.5 py-1.5">Item Code</th>
                              <th className="px-2.5 py-1.5">Item Name</th>
                              <th className="px-2.5 py-1.5 text-center">Tag</th>
                              <th className="px-2.5 py-1.5 text-right">ASQ</th>
                              <th className="px-2.5 py-1.5 text-right">Minor</th>
                              <th className="px-2.5 py-1.5 text-right">MPKM</th>
                              <th className="px-2.5 py-1.5 text-right">N+</th>
                              <th className="px-2.5 py-1.5 text-right">Lead Time</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                            {item.parsed.rows.slice(0, 5).map((r) => (
                              <tr key={r.itemCode}>
                                <td className="px-2.5 py-1.5 font-mono-num font-semibold">
                                  {r.itemCode}
                                </td>
                                <td className="px-2.5 py-1.5 max-w-[220px] truncate">
                                  {r.itemName}
                                </td>
                                <td className="px-2.5 py-1.5 text-center">{r.tag || '-'}</td>
                                <td className="px-2.5 py-1.5 text-right font-mono-num">
                                  {formatAsqDisplay(r.asq)}
                                </td>
                                <td className="px-2.5 py-1.5 text-right font-mono-num">
                                  {fmtNumCell(r.minor) || '-'}
                                </td>
                                <td className="px-2.5 py-1.5 text-right font-mono-num font-semibold">
                                  {fmtNumCell(r.mpkm) || '-'}
                                </td>
                                <td className="px-2.5 py-1.5 text-right font-mono-num">
                                  {fmtNumCell(r.nPlus) || '-'}
                                </td>
                                <td className="px-2.5 py-1.5 text-right font-mono-num">
                                  {fmtNumCell(r.leadTime) || '-'}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#EFE8D5] dark:border-slate-800 flex items-center justify-end gap-2 bg-[#FAF6EF]/60 dark:bg-slate-900/50">
              <button
                type="button"
                onClick={() => setImportQueue(null)}
                className="px-3.5 py-2 rounded-xl border border-[#D4C5A1] dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={isSaving}
                onClick={() => void handleApplyImport()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#5E5CE6] hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm"
              >
                {isSaving && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                <span>Terapkan Import</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Main Table Card */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 shadow-sm overflow-hidden">
        {/* Standardized Filter Strip (AGENTS.md ExcelFilterPopover standard) */}
        <div className="px-4 py-3 bg-[#FAF6EF]/80 dark:bg-slate-900/70 border-b border-[#E6DCC6] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
              <Filter className="w-3 h-3 text-[#5E5CE6]" />
              <span>Filter:</span>
            </span>

            {filterPills.map((pill) => {
              const isActive = pill.selected.length > 0;
              const isOpen = openFilterKey === pill.key;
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
                    onClick={() => setOpenFilterKey(isOpen ? null : pill.key)}
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[210px] ${
                      isActive || isOpen
                        ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                        : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                    }`}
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
                        pill.onApply(nextValues, isAll);
                        setOpenFilterKey(null);
                      }}
                      onCancel={() => setOpenFilterKey(null)}
                    />
                  )}
                </div>
              );
            })}

            {hasAnyFilter && (
              <button
                type="button"
                onClick={resetAllFilters}
                className="inline-flex items-center gap-1 ml-1 text-xs font-semibold text-[#5E5CE6] dark:text-indigo-400 hover:underline whitespace-nowrap"
              >
                <X className="w-3.5 h-3.5" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>

          {/* Search box */}
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Cari SKU / Item Name / Tag..."
              className="w-full pl-8 pr-7 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-slate-800 dark:text-slate-100 placeholder:text-slate-400 outline-none focus:border-[#5E5CE6]"
            />
            {searchTerm && (
              <button
                type="button"
                onClick={() => setSearchTerm('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* Table */}
        {isLoading ? (
          <div className="py-16 flex items-center justify-center gap-2 text-sm text-slate-500">
            <Loader2 className="w-4 h-4 animate-spin" />
            <span>Memuat data Minor - MPKM...</span>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                {/* Row 1: Group Headers */}
                <tr className="bg-[#F5EFE0] dark:bg-slate-900 border-b border-[#E6DCC6] dark:border-slate-700 text-[#3B2314] dark:text-slate-200">
                  <th
                    rowSpan={2}
                    className="sticky left-0 z-20 bg-[#F5EFE0] dark:bg-slate-900 px-3.5 py-2.5 text-left font-bold whitespace-nowrap min-w-[240px] border-r border-[#E6DCC6] dark:border-slate-700"
                  >
                    Item Name
                  </th>
                  <th
                    rowSpan={2}
                    className="px-2.5 py-2.5 text-center font-bold whitespace-nowrap border-r border-[#E6DCC6] dark:border-slate-700"
                  >
                    Tag
                  </th>
                  <th
                    rowSpan={2}
                    className="px-3 py-2.5 text-right font-bold whitespace-nowrap border-r border-[#E6DCC6] dark:border-slate-700"
                    title="Average Sales Qty"
                  >
                    ASQ
                  </th>

                  <th
                    colSpan={Math.max(1, visibleSiteColumns.length)}
                    className="px-3 py-2 text-center font-bold uppercase tracking-wider text-[11px] bg-indigo-50/80 dark:bg-indigo-950/50 text-indigo-800 dark:text-indigo-200 border-l border-[#E6DCC6] dark:border-slate-700"
                  >
                    Minor (Per Toko)
                  </th>
                  <th
                    colSpan={Math.max(1, visibleSiteColumns.length)}
                    className="px-3 py-2 text-center font-bold uppercase tracking-wider text-[11px] bg-amber-50/90 dark:bg-amber-950/40 text-amber-800 dark:text-amber-200 border-l border-[#E6DCC6] dark:border-slate-700"
                  >
                    MPKM (Per Toko)
                  </th>
                  <th
                    colSpan={Math.max(1, visibleSiteColumns.length)}
                    className="px-3 py-2 text-center font-bold uppercase tracking-wider text-[11px] bg-emerald-50/80 dark:bg-emerald-950/40 text-emerald-800 dark:text-emerald-200 border-l border-[#E6DCC6] dark:border-slate-700"
                  >
                    N+ (Per Toko)
                  </th>
                  <th
                    colSpan={Math.max(1, visibleSiteColumns.length)}
                    className="px-3 py-2 text-center font-bold uppercase tracking-wider text-[11px] bg-sky-50/80 dark:bg-sky-950/40 text-sky-800 dark:text-sky-200 border-l border-[#E6DCC6] dark:border-slate-700"
                  >
                    Lead Time (Per Toko)
                  </th>
                </tr>

                {/* Row 2: Per-Store Subheaders */}
                <tr className="bg-[#FAF6EF] dark:bg-slate-800/90 border-b border-[#E6DCC6] dark:border-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-300">
                  {(['minor', 'mpkm', 'nPlus', 'leadTime'] as MetricField[]).map((grp) =>
                    visibleSiteColumns.map((site) => (
                      <th
                        key={`hdr-${grp}-${site.siteId}`}
                        title={site.siteName}
                        className="px-2 py-2 text-right whitespace-nowrap border-l border-[#EAE0C8] dark:border-slate-700/80 min-w-[78px]"
                      >
                        {site.shortLabel}
                      </th>
                    ))
                  )}
                </tr>
              </thead>

              <tbody className="divide-y divide-[#EFE8D5] dark:divide-slate-800">
                {paginatedRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={3 + visibleSiteColumns.length * 4}
                      className="py-12 text-center text-sm text-slate-500 dark:text-slate-400"
                    >
                      Tidak ada item yang cocok dengan filter saat ini.
                    </td>
                  </tr>
                ) : (
                  paginatedRows.map((row) => (
                    <tr
                      key={row.recordKey}
                      className="hover:bg-[#FDF9EE] dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="sticky left-0 z-10 bg-white dark:bg-[#151C2C] px-3.5 py-2 border-r border-[#EFE8D5] dark:border-slate-800 max-w-[270px]">
                        <div className="font-semibold text-[#3B2314] dark:text-slate-100 truncate">
                          {row.itemName}
                        </div>
                        <div className="text-[10px] font-mono-num text-[#8C6D46] dark:text-slate-400">
                          {row.itemCode}
                        </div>
                      </td>

                      <td className="px-2.5 py-2 text-center border-r border-[#EFE8D5] dark:border-slate-800">
                        <span
                          className={`inline-flex items-center justify-center min-w-[24px] px-1.5 py-0.5 rounded-md border text-[10px] font-bold ${tagBadgeClass(
                            row.tag
                          )}`}
                        >
                          {row.tag}
                        </span>
                      </td>

                      <td
                        className="px-3 py-2 text-right font-mono-num font-semibold text-[#3B2314] dark:text-slate-200 border-r border-[#EFE8D5] dark:border-slate-800 whitespace-nowrap"
                        title={
                          row.asqSource === 'import'
                            ? 'Dari file import MAX QTY DETERMINATION (Avg Sales)'
                            : row.asqSource === 'sales'
                              ? 'Otomatis dari rata-rata qty sales harian periode terpilih'
                              : 'Belum ada data ASQ'
                        }
                      >
                        {formatAsqDisplay(row.asq)}
                      </td>

                      {renderMetricInputs(row, 'minor', 'bg-indigo-50/20 dark:bg-indigo-950/10')}
                      {renderMetricInputs(row, 'mpkm', 'bg-amber-50/25 dark:bg-amber-950/10')}
                      {renderMetricInputs(row, 'nPlus', 'bg-emerald-50/20 dark:bg-emerald-950/10')}
                      {renderMetricInputs(row, 'leadTime', 'bg-sky-50/20 dark:bg-sky-950/10')}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        )}

        {/* Pagination */}
        <TablePagination
          currentPage={page}
          totalItems={filteredRows.length}
          pageSize={PAGE_SIZE}
          onPageChange={setPage}
          unitLabel="item"
        />
      </div>
    </div>
  );
};
