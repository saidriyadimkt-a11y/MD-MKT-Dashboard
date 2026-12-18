import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  CheckCircle2,
  ChevronDown,
  DollarSign,
  Download,
  Filter,
  Headphones,
  RotateCcw,
  Search,
  Share2,
  Tags,
  UploadCloud,
  UserCheck,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  MasterHargaCachedPayload,
  MasterSubmenuCacheKey,
  useMasterCache,
  useMasterSubmenuCache,
} from '../../context/MasterCacheContext';
import { MasterDatasetKind } from '../../data/erpNavigation';
import {
  ParsedMasterHargaResult,
  downloadTemplateXLSX,
} from '../../utils/excelImport';
import { parseSpreadsheetFileOffThread } from '../../utils/excelImportWorkerClient';
import {
  StoredMasterDataset,
  writeStoredMasterDataset,
} from '../../utils/masterSubmenuStorage';
import { getTodayISO, resolveActiveYearMonth } from '../../utils/currentDate';
import { formatIDR } from '../../utils/formatters';
import { TablePagination } from '../common/TablePagination';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { MasterSkeletonLoader } from '../common/MasterSkeletonLoader';
import { MasterRefreshButton } from '../common/MasterRefreshButton';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  ExcelHeaderFilter,
  ExcelSortState,
  FREEZE_TD_LEFT_EDGE,
  FREEZE_TH_BASE,
  FREEZE_TH_CORNER_LEFT,
  FreezeTableContainer,
  buildColumnFilterOptions,
  matchColumnFilterValue,
} from '../common/ExcelHeaderFilter';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import {
  MASTER_WHOLESALE_PRICE_UPDATED_EVENT,
  MasterWholesalePriceEntry,
  MasterWholesalePriceStore,
  buildMasterWholesalePriceLookup,
  hydrateMasterWholesalePrices,
  readMasterWholesalePricesSync,
  resolveLatestPositiveFromDailyMap,
  saveMasterWholesalePrices,
} from '../../utils/wholesalePricing';

type HargaFilterKey =
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'tag'
  | 'dataStatus'
  | 'item';

interface HargaTableFilters {
  dept: string[];
  subdept: string[];
  category: string[];
  subcategory: string[];
  tag: string[];
  dataStatus: string[];
  item: string[];
}

const EMPTY_HARGA_FILTERS: HargaTableFilters = {
  dept: [],
  subdept: [],
  category: [],
  subcategory: [],
  tag: [],
  dataStatus: [],
  item: [],
};

const HARGA_FILTER_META: ReadonlyArray<{
  id: HargaFilterKey;
  label: string;
  shortLabel: string;
}> = [
  { id: 'dept', label: 'Department', shortLabel: 'Dept' },
  { id: 'subdept', label: 'Subdepartment', shortLabel: 'Subdept' },
  { id: 'category', label: 'Category', shortLabel: 'Category' },
  { id: 'subcategory', label: 'Subcategory', shortLabel: 'Subcategory' },
  { id: 'tag', label: 'Tag', shortLabel: 'Tag' },
  { id: 'dataStatus', label: 'Status Harga', shortLabel: 'Status' },
  { id: 'item', label: 'SKU / Produk', shortLabel: 'Produk' },
];

const KIND_TO_CACHE_KEY: Record<MasterDatasetKind, MasterSubmenuCacheKey> = {
  'master-harga': 'mst-harga',
  'master-member': 'mst-member',
  'master-social-media': 'mst-social-media',
  'master-event-cs': 'mst-event-cs',
  'master-tag-product': 'mst-tag-product',
};

const MONTH_OPTIONS: ReadonlyArray<{ value: number; label: string; shortLabel: string }> = [
  { value: 1, label: 'Januari', shortLabel: 'Jan' },
  { value: 2, label: 'Februari', shortLabel: 'Feb' },
  { value: 3, label: 'Maret', shortLabel: 'Mar' },
  { value: 4, label: 'April', shortLabel: 'Apr' },
  { value: 5, label: 'Mei', shortLabel: 'Mei' },
  { value: 6, label: 'Juni', shortLabel: 'Jun' },
  { value: 7, label: 'Juli', shortLabel: 'Jul' },
  { value: 8, label: 'Agustus', shortLabel: 'Agu' },
  { value: 9, label: 'September', shortLabel: 'Sep' },
  { value: 10, label: 'Oktober', shortLabel: 'Okt' },
  { value: 11, label: 'November', shortLabel: 'Nov' },
  { value: 12, label: 'Desember', shortLabel: 'Des' },
];

const formatCompactPrice = (val: number): string => {
  if (!Number.isFinite(val) || val <= 0) return '-';
  const hasDecimals = Math.abs(val - Math.round(val)) > 0.005;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: hasDecimals ? 2 : 0,
    maximumFractionDigits: hasDecimals ? 2 : 0,
  }).format(val);
};

const formatShortHeaderDate = (dateISO: string): string => {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return dateISO;
  const mon = MONTH_OPTIONS[m - 1]?.shortLabel ?? String(m);
  return `${d} ${mon} ${String(y).slice(-2)}`;
};

interface MasterSubmenuImportViewProps {
  kind: MasterDatasetKind;
}

const DATASET_META: Record<
  MasterDatasetKind,
  {
    title: string;
    subtitle: string;
    hintKeywords: string[];
    expectedHint: string;
    icon: React.ComponentType<{ className?: string }>;
  }
> = {
  'master-harga': {
    title: 'Master Data Harga',
    subtitle: 'Import Avg Cost (HPP) & Harga Jual harian per tanggal (mendukung format Matriks Harian maupun ERP PRICE LIST REPORT).',
    hintKeywords: ['ITEM CODE', 'SKU', 'ITEM NAME', 'COGS', 'Unit Price', 'HPP', 'AVG COST', 'Harga Jual', 'Price'],
    expectedHint: 'Format didukung: ERP PRICE LIST REPORT (otomatis baca Export Date, COGS -> HPP, Unit Price -> H.Jual), Matriks Harian (ITEM CODE, ITEM NAME, kolom tanggal), atau tabel SKU/HPP/Harga Jual',
    icon: DollarSign,
  },
  'master-member': {
    title: 'Master Data Member (CUSTOMERS)',
    subtitle: 'Import database pelanggan member untuk sinkronisasi otomatis ke Report Member.',
    hintKeywords: ['Customer ID', 'Customer Name', 'Total Points', 'Register Date', 'Site', 'ID Member'],
    expectedHint: 'Kolom yang didukung: Site, Register Period, Register Date, Customer ID, Customer Name, Total Points',
    icon: UserCheck,
  },
  'master-social-media': {
    title: 'Master Data Social Media',
    subtitle: 'Import daftar akun resmi kanal media sosial (Meta, TikTok, Instagram) beserta PIC.',
    hintKeywords: ['Platform', 'Nama Akun', 'Handle', 'Social'],
    expectedHint: 'Kolom disarankan: Platform, Nama Akun, Handle, Outlet / Scope, PIC, Status',
    icon: Share2,
  },
  'master-event-cs': {
    title: 'Master Data Event & CS',
    subtitle: 'Import master kegiatan event promosi dan kategori penanganan Customer Service (CS).',
    hintKeywords: ['Kode', 'Tipe', 'Nama Event', 'PIC', 'Outlet'],
    expectedHint: 'Kolom disarankan: Kode, Tipe, Nama Event / Kategori CS, Outlet, PIC, Status',
    icon: Headphones,
  },
  'master-tag-product': {
    title: 'Master Data Tag Product',
    subtitle: 'Import pelabelan produk (Best Seller, Fast Moving, Seasonal, New Arrival) per SKU.',
    hintKeywords: ['SKU', 'Item Code', 'Tag Product', 'Tag', 'Prioritas'],
    expectedHint: 'Kolom disarankan: SKU, Product Name, Tag Product, Prioritas, Keterangan',
    icon: Tags,
  },
};

export const MasterSubmenuImportView: React.FC<MasterSubmenuImportViewProps> = ({ kind }) => {
  const {
    products,
    currentUser,
    importMasterPrices,
    recordUploadLog,
    ensureFullProductDailyPrices,
    dateBounds,
    pushToast,
  } = useRetailStore();

  // Hydrate full historical daily HPP/Sell Price maps on demand ONLY when user opens Master > Harga
  useEffect(() => {
    if (kind === 'master-harga') {
      void ensureFullProductDailyPrices();
    }
  }, [kind, ensureFullProductDailyPrices]);

  const meta = DATASET_META[kind];
  const HeaderIcon = meta.icon;
  const canImport = currentUser?.permissions.canImport ?? false;
  const cacheKey = KIND_TO_CACHE_KEY[kind];

  const { invalidateSubmenu } = useMasterCache();
  const {
    data: cachedData,
    isInitialLoading,
    isRefreshing,
    lastFetchedAtISO,
    refresh,
    setCachedData,
  } = useMasterSubmenuCache<StoredMasterDataset | MasterHargaCachedPayload>(cacheKey);

  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');
  const [isParsing, setIsParsing] = useState(false);
  const [parseStage, setParseStage] = useState('');
  const [isDraggingFiles, setIsDraggingFiles] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [page, setPage] = useState(1);
  const PAGE_SIZE = 50;
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Daily Harga table filter states (Year, Month, HPP vs H.Jual Retail vs H.Jual Grosir + Excel-standard cascading multi-select filters)
  const [priceMetricFilter, setPriceMetricFilter] = useState<'hpp' | 'price' | 'grosir'>('hpp');
  const initialActivePeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedYear, setSelectedYear] = useState<number>(initialActivePeriod.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialActivePeriod.month);
  const prevGlobalEndRef = useRef<string>(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
    }
  }, [dateBounds.endISO]);
  const [masterWholesaleStore, setMasterWholesaleStore] = useState<MasterWholesalePriceStore>(() =>
    readMasterWholesalePricesSync()
  );
  const userTouchedPeriodRef = useRef(false);
  const [hargaFilters, setHargaFilters] = useState<HargaTableFilters>(EMPTY_HARGA_FILTERS);
  const [openHargaFilter, setOpenHargaFilter] = useState<HargaFilterKey | null>(null);
  const [hargaPopoverPos, setHargaPopoverPos] = useState<{ top: number; left: number }>({
    top: 0,
    left: 0,
  });
  const hargaFilterPopoverRef = useRef<HTMLDivElement | null>(null);
  const hargaFilterBtnRefs = useRef<Record<HargaFilterKey, HTMLButtonElement | null>>({
    dept: null,
    subdept: null,
    category: null,
    subcategory: null,
    tag: null,
    dataStatus: null,
    item: null,
  });
  const [hargaSort, setHargaSort] = useState<{ col: string; dir: 'asc' | 'desc' } | null>(null);
  const [hargaDateFilters, setHargaDateFilters] = useState<Record<string, string[]>>({});
  const [openHargaColHeader, setOpenHargaColHeader] = useState<{
    col: string;
    top: number;
    left: number;
    triggerEl: HTMLElement | null;
  } | null>(null);
  const hargaColHeaderPopoverRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setHargaDateFilters({});
    setOpenHargaColHeader(null);
  }, [selectedYear, selectedMonth, priceMetricFilter]);

  // Preview states
  const [hargaPreview, setHargaPreview] = useState<{
    fileName: string;
    fileBreakdown: Array<{
      fileName: string;
      rowCount: number;
      coveredDates: string[];
      summaryText: string;
    }>;
    result: ParsedMasterHargaResult;
  } | null>(null);
  const [hargaTargetMetric, setHargaTargetMetric] = useState<'both' | 'hpp' | 'price' | 'grosir'>('hpp');
  const [hargaSnapshotDateISO, setHargaSnapshotDateISO] = useState<string>(() => getTodayISO());

  // Hydrate Master Harga Grosir (daily + latest) when on Master > Harga
  useEffect(() => {
    if (kind !== 'master-harga') return;
    let active = true;
    void hydrateMasterWholesalePrices().then((loaded) => {
      if (active) setMasterWholesaleStore(loaded);
    });
    const onUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterWholesalePriceStore>)?.detail;
      if (detail && Array.isArray(detail.items)) {
        setMasterWholesaleStore(detail);
      } else {
        setMasterWholesaleStore(readMasterWholesalePricesSync());
      }
    };
    window.addEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onUpdated);
    };
  }, [kind]);

  const masterWholesaleLookup = useMemo(
    () => buildMasterWholesalePriceLookup(masterWholesaleStore),
    [masterWholesaleStore]
  );

  const [genericPreview, setGenericPreview] = useState<{
    fileName: string;
    fileBreakdown: Array<{
      fileName: string;
      rowCount: number;
      summaryText: string;
    }>;
    headers: string[];
    rows: Array<Record<string, string>>;
  } | null>(null);

  const storedDataset: StoredMasterDataset = useMemo(() => {
    if (kind === 'master-harga' || !cachedData || !('rows' in cachedData)) {
      return { headers: [], rows: [], updatedAtISO: '' };
    }
    return cachedData;
  }, [kind, cachedData]);

  // Discover available years & latest populated month across all products' daily HPP/Retail/Grosir history
  const { availableYears, latestPopulatedPeriod } = useMemo(() => {
    const yearsSet = new Set<number>([2024, 2025, 2026, 2027]);
    let latestDate = '';
    if (kind === 'master-harga') {
      for (let i = 0; i < products.length; i++) {
        const p = products[i];
        const maps = [p.dailyCostByDate, p.dailySellPriceByDate];
        for (let m = 0; m < maps.length; m++) {
          const rec = maps[m];
          if (!rec) continue;
          const keys = Object.keys(rec);
          for (let k = 0; k < keys.length; k++) {
            const dt = keys[k];
            if (dt.length >= 10) {
              const yr = Number(dt.slice(0, 4));
              if (yr >= 2000 && yr <= 2100) yearsSet.add(yr);
              if (dt > latestDate) latestDate = dt;
            }
          }
        }
      }
      for (let i = 0; i < masterWholesaleStore.items.length; i++) {
        const rec = masterWholesaleStore.items[i].dailyWholesalePriceByDate;
        if (!rec) continue;
        const keys = Object.keys(rec);
        for (let k = 0; k < keys.length; k++) {
          const dt = keys[k];
          if (dt.length >= 10) {
            const yr = Number(dt.slice(0, 4));
            if (yr >= 2000 && yr <= 2100) yearsSet.add(yr);
            if (dt > latestDate) latestDate = dt;
          }
        }
      }
    }
    const sortedYears = Array.from(yearsSet).sort((a, b) => b - a);
    const latest = latestDate
      ? { year: Number(latestDate.slice(0, 4)), month: Number(latestDate.slice(5, 7)) }
      : null;
    return { availableYears: sortedYears, latestPopulatedPeriod: latest };
  }, [kind, products, masterWholesaleStore.items]);

  // Keep user's selected/current month as default instead of overriding with older populated dates
  void latestPopulatedPeriod;

  // Build day columns (1..28/29/30/31) for the selected year & month
  const monthDays = useMemo(() => {
    const totalDays = new Date(Date.UTC(selectedYear, selectedMonth, 0)).getUTCDate();
    const ymPrefix = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
    const shortMonth = MONTH_OPTIONS[selectedMonth - 1]?.shortLabel ?? String(selectedMonth);
    return Array.from({ length: totalDays }, (_, idx) => {
      const day = idx + 1;
      const dateISO = `${ymPrefix}-${String(day).padStart(2, '0')}`;
      return {
        day,
        dateISO,
        label: `${day} ${shortMonth} ${selectedYear}`,
      };
    });
  }, [selectedYear, selectedMonth]);

  // Clear transient previews when switching Master submenu
  useEffect(() => {
    setHargaPreview(null);
    setGenericPreview(null);
    setSearchTerm('');
    setPage(1);
  }, [kind]);

  const processSelectedFiles = async (rawFiles: File[]) => {
    const files = rawFiles.filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (files.length === 0) {
      if (rawFiles.length > 0) {
        pushToast('Format file harus .xlsx, .xls, atau .csv.', 'warning');
      }
      return;
    }

    setIsParsing(true);
    setParseStage(files.length > 1 ? `Menyiapkan ${files.length} file...` : 'Membaca file...');
    const isMulti = files.length > 1;
    const batchLabel = isMulti
      ? `${files.length} file (${files
          .slice(0, 2)
          .map((f) => f.name)
          .join(', ')}${files.length > 2 ? `, +${files.length - 2} lainnya` : ''})`
      : files[0].name;
    const failedFileNames: string[] = [];

    try {
      if (kind === 'master-harga') {
        const mergedBySku = new Map<string, ParsedMasterHargaResult['rows'][number]>();
        const allDates = new Set<string>();
        let detectedFormat: 'daily-matrix' | 'flat' = 'flat';
        let detectedMetric: 'hpp' | 'price' | 'grosir' | 'both' = 'hpp';
        let detectedSite = '';
        let detectedExportDateISO = '';
        let detectedPriceListReport = false;
        const fileBreakdown: Array<{
          fileName: string;
          rowCount: number;
          coveredDates: string[];
          summaryText: string;
        }> = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              { task: 'master-harga' },
              (stage) =>
                setParseStage(isMulti ? `File ${idx + 1}/${files.length} (${file.name}): ${stage}` : stage)
            );
            if (parsed.rows.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            if (parsed.format === 'daily-matrix') detectedFormat = 'daily-matrix';
            if (parsed.reportSite && !detectedSite) detectedSite = parsed.reportSite;
            if (parsed.reportExportDateISO) detectedExportDateISO = parsed.reportExportDateISO;
            if (parsed.isPriceListReport) detectedPriceListReport = true;
            if (
              idx === 0 ||
              parsed.detectedMetric === 'both' ||
              parsed.detectedMetric === 'price' ||
              parsed.detectedMetric === 'grosir'
            ) {
              detectedMetric = parsed.detectedMetric;
            }
            parsed.dates.forEach((dt) => allDates.add(dt));
            parsed.rows.forEach((row) => {
              const key = row.itemCode.trim().toLowerCase();
              const prev = mergedBySku.get(key);
              if (!prev) {
                mergedBySku.set(key, {
                  ...row,
                  dailyValuesByDate: row.dailyValuesByDate ? { ...row.dailyValuesByDate } : undefined,
                  dailyCostByDate: row.dailyCostByDate ? { ...row.dailyCostByDate } : undefined,
                  dailySellPriceByDate: row.dailySellPriceByDate
                    ? { ...row.dailySellPriceByDate }
                    : undefined,
                  dailyWholesalePriceByDate: row.dailyWholesalePriceByDate
                    ? { ...row.dailyWholesalePriceByDate }
                    : undefined,
                });
              } else {
                mergedBySku.set(key, {
                  itemCode: prev.itemCode || row.itemCode,
                  productName: prev.productName || row.productName,
                  costPrice: row.costPrice > 0 ? row.costPrice : prev.costPrice,
                  sellPrice: row.sellPrice > 0 ? row.sellPrice : prev.sellPrice,
                  wholesalePrice:
                    (row.wholesalePrice ?? 0) > 0 ? row.wholesalePrice : prev.wholesalePrice,
                  dailyValuesByDate:
                    prev.dailyValuesByDate || row.dailyValuesByDate
                      ? { ...(prev.dailyValuesByDate ?? {}), ...(row.dailyValuesByDate ?? {}) }
                      : undefined,
                  dailyCostByDate:
                    prev.dailyCostByDate || row.dailyCostByDate
                      ? { ...(prev.dailyCostByDate ?? {}), ...(row.dailyCostByDate ?? {}) }
                      : undefined,
                  dailySellPriceByDate:
                    prev.dailySellPriceByDate || row.dailySellPriceByDate
                      ? { ...(prev.dailySellPriceByDate ?? {}), ...(row.dailySellPriceByDate ?? {}) }
                      : undefined,
                  dailyWholesalePriceByDate:
                    prev.dailyWholesalePriceByDate || row.dailyWholesalePriceByDate
                      ? {
                          ...(prev.dailyWholesalePriceByDate ?? {}),
                          ...(row.dailyWholesalePriceByDate ?? {}),
                        }
                      : undefined,
                });
              }
            });
            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.rows.length,
              coveredDates: parsed.dates,
              summaryText:
                parsed.format === 'daily-matrix'
                  ? `${parsed.rows.length} SKU · ${parsed.dates.length} tanggal`
                  : parsed.isPriceListReport
                    ? `Price List Report (${parsed.rows.length} SKU${parsed.reportExportDateISO ? ` · ${parsed.reportExportDateISO}` : ''})`
                    : `${parsed.rows.length} baris Master Harga`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        const combinedRows = Array.from(mergedBySku.values());
        if (combinedRows.length === 0) {
          pushToast(
            'Tidak ada baris harga valid (ITEM CODE/SKU & nilai COGS/Avg Cost/Unit Price) pada file yang dipilih.',
            'warning'
          );
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati: ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        const sortedDates = Array.from(allDates).sort();
        const resolvedSnapDate =
          detectedExportDateISO ||
          (sortedDates.length > 0 ? sortedDates[sortedDates.length - 1] : '') ||
          getTodayISO();
        setHargaSnapshotDateISO(resolvedSnapDate);
        setHargaTargetMetric(
          detectedMetric === 'both'
            ? 'both'
            : detectedMetric === 'grosir'
              ? 'grosir'
              : detectedMetric === 'price'
                ? 'price'
                : detectedMetric === 'hpp'
                  ? 'hpp'
                  : priceMetricFilter
        );
        setHargaPreview({
          fileName: batchLabel,
          fileBreakdown,
          result: {
            rows: combinedRows,
            format: detectedFormat,
            detectedMetric,
            dates: sortedDates,
            ...(detectedSite ? { reportSite: detectedSite } : {}),
            ...(detectedExportDateISO ? { reportExportDateISO: detectedExportDateISO } : {}),
            ...(detectedPriceListReport ? { isPriceListReport: true } : {}),
          },
        });
      } else {
        const headerSet = new Set<string>();
        const combinedRows: Array<Record<string, string>> = [];
        const fileBreakdown: Array<{
          fileName: string;
          rowCount: number;
          summaryText: string;
        }> = [];

        for (let idx = 0; idx < files.length; idx++) {
          const file = files[idx];
          try {
            const parsed = await parseSpreadsheetFileOffThread(
              file,
              { task: 'generic-master', hintKeywords: meta.hintKeywords },
              (stage) =>
                setParseStage(isMulti ? `File ${idx + 1}/${files.length} (${file.name}): ${stage}` : stage)
            );
            if (parsed.rows.length === 0) {
              failedFileNames.push(file.name);
              continue;
            }
            parsed.headers.forEach((h) => headerSet.add(h));
            for (let i = 0; i < parsed.rows.length; i++) {
              combinedRows.push(parsed.rows[i]);
            }
            fileBreakdown.push({
              fileName: file.name,
              rowCount: parsed.rows.length,
              summaryText: `${parsed.rows.length} baris ${meta.title} diimpor`,
            });
          } catch {
            failedFileNames.push(file.name);
          }
        }

        if (combinedRows.length === 0) {
          pushToast(`Tidak ada baris data yang terbaca pada file ${meta.title}.`, 'warning');
          return;
        }
        if (failedFileNames.length > 0) {
          pushToast(`${failedFileNames.length} file dilewati: ${failedFileNames.slice(0, 3).join(', ')}`, 'warning');
        }
        setGenericPreview({
          fileName: batchLabel,
          fileBreakdown,
          headers: Array.from(headerSet),
          rows: combinedRows,
        });
      }
    } catch {
      pushToast('Gagal membaca file Excel/CSV. Pastikan format kolom sesuai template.', 'warning');
    } finally {
      setIsParsing(false);
      setParseStage('');
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selected = Array.from(e.target.files ?? []);
    if (selected.length === 0) return;
    await processSelectedFiles(selected);
  };

  const handleApplyHargaImport = async () => {
    if (!hargaPreview) return;
    const { result, fileName, fileBreakdown } = hargaPreview;
    const isGrosirImport = hargaTargetMetric === 'grosir';

    const saveWholesaleRowsToStore = async (
      rowsToSave: ParsedMasterHargaResult['rows'],
      fallbackDateISO: string
    ): Promise<number> => {
      const nowISO = new Date().toISOString();
      const map = new Map<string, MasterWholesalePriceEntry>();
      if (importMode === 'merge') {
        masterWholesaleStore.items.forEach((it) => {
          const k = normalizeItemCodeExact(it.itemCode);
          if (k) {
            map.set(k, {
              ...it,
              dailyWholesalePriceByDate: it.dailyWholesalePriceByDate
                ? { ...it.dailyWholesalePriceByDate }
                : undefined,
            });
          }
        });
      }

      let touched = 0;
      for (let i = 0; i < rowsToSave.length; i++) {
        const r = rowsToSave[i];
        const exact = normalizeItemCodeExact(r.itemCode);
        if (!exact) continue;
        const prev = map.get(exact);
        const dailyMerged: Record<string, number> = {
          ...(prev?.dailyWholesalePriceByDate ?? {}),
        };

        const srcDaily = r.dailyValuesByDate ?? r.dailyWholesalePriceByDate ?? r.dailySellPriceByDate;
        if (srcDaily && Object.keys(srcDaily).length > 0) {
          for (const [dt, val] of Object.entries(srcDaily)) {
            const num = Math.round(Number(val) || 0);
            if (dt.length >= 10 && num > 0) {
              dailyMerged[dt.slice(0, 10)] = num;
            }
          }
        } else {
          const flatVal = Math.round(
            Number(r.wholesalePrice || r.sellPrice || r.costPrice) || 0
          );
          if (flatVal > 0) {
            dailyMerged[fallbackDateISO] = flatVal;
          }
        }

        const latestVal =
          resolveLatestPositiveFromDailyMap(dailyMerged) ||
          Math.round(Number(r.wholesalePrice || r.sellPrice || r.costPrice) || 0);
        if (latestVal <= 0) continue;

        map.set(exact, {
          itemCode: r.itemCode,
          itemName: r.productName || prev?.itemName || '',
          wholesalePrice: latestVal,
          dailyWholesalePriceByDate: dailyMerged,
          updatedAtISO: nowISO,
        });
        touched++;
      }

      const saved = await saveMasterWholesalePrices({
        items: Array.from(map.values()),
        updatedAtISO: nowISO,
        fileName,
      });
      setMasterWholesaleStore(saved);
      return touched;
    };

    const defaultFallbackDate =
      hargaSnapshotDateISO && /^\d{4}-\d{2}-\d{2}$/.test(hargaSnapshotDateISO)
        ? hargaSnapshotDateISO
        : result.dates.length > 0
          ? result.dates[result.dates.length - 1]
          : `${selectedYear}-${String(selectedMonth).padStart(2, '0')}-01`;

    // For flat / ERP Price List Report files, bind every row cleanly to the chosen snapshot date (auto-filled from Export Date)
    const effectiveRows =
      result.format === 'flat' && defaultFallbackDate
        ? result.rows.map((r) => {
            const hasExplicitMultiDates =
              (r.dailyCostByDate && Object.keys(r.dailyCostByDate).length > 1) ||
              (r.dailySellPriceByDate && Object.keys(r.dailySellPriceByDate).length > 1);
            if (hasExplicitMultiDates) return r;
            return {
              ...r,
              ...(r.costPrice > 0
                ? { dailyCostByDate: { [defaultFallbackDate]: r.costPrice } }
                : {}),
              ...(r.sellPrice > 0
                ? { dailySellPriceByDate: { [defaultFallbackDate]: r.sellPrice } }
                : {}),
              ...((r.wholesalePrice ?? 0) > 0
                ? {
                    dailyWholesalePriceByDate: {
                      [defaultFallbackDate]: r.wholesalePrice ?? 0,
                    },
                  }
                : {}),
            };
          })
        : result.rows;

    const effectiveCoveredDates =
      result.format === 'flat' && defaultFallbackDate
        ? Array.from(new Set([...(result.dates.length > 1 ? result.dates : []), defaultFallbackDate])).sort()
        : result.dates;

    let updatedCount = 0;
    if (isGrosirImport) {
      updatedCount = await saveWholesaleRowsToStore(effectiveRows, defaultFallbackDate);
      pushToast(
        `${updatedCount.toLocaleString('id-ID')} SKU H.Jual Grosir (${formatShortHeaderDate(defaultFallbackDate)}) berhasil disimpan & tersinkron ke Simulasi Target dan Product View.`,
        'success'
      );
    } else {
      const appliedMetric: 'hpp' | 'price' | 'both' =
        hargaTargetMetric === 'both'
          ? 'both'
          : hargaTargetMetric === 'hpp'
            ? 'hpp'
            : 'price';
      updatedCount = importMasterPrices(effectiveRows, {
        mode: importMode,
        targetMetric: appliedMetric,
      });

      // If a flat file ALSO included a H.Jual Grosir column, persist those too
      const flatGrosirRows = effectiveRows.filter((r) => (r.wholesalePrice ?? 0) > 0);
      if (result.format === 'flat' && flatGrosirRows.length > 0) {
        await saveWholesaleRowsToStore(flatGrosirRows, defaultFallbackDate);
      }
    }

    const metricLabel = isGrosirImport
      ? 'H.Jual Grosir'
      : hargaTargetMetric === 'both'
        ? 'HPP & H.Jual Retail'
        : hargaTargetMetric === 'price'
          ? 'H.Jual Retail'
          : 'HPP (Avg Cost)';

    if (fileBreakdown.length > 0) {
      fileBreakdown.forEach((fb) => {
        const fbDates =
          fb.coveredDates.length > 0 ? fb.coveredDates : effectiveCoveredDates;
        recordUploadLog({
          fileName: fb.fileName,
          importKind: 'master-harga',
          importMode,
          rowCount: fb.rowCount,
          coveredDates: fbDates,
          branchLabels: result.reportSite ? [result.reportSite] : [],
          summaryText:
            result.format === 'daily-matrix'
              ? `${fb.rowCount} SKU ${metricLabel} harian · ${fbDates.length} tanggal (${updatedCount} SKU diperbarui)`
              : `${fb.rowCount} baris ${metricLabel} (${defaultFallbackDate}) · ${updatedCount} SKU diperbarui`,
        });
      });
    } else {
      recordUploadLog({
        fileName,
        importKind: 'master-harga',
        importMode,
        rowCount: effectiveRows.length,
        coveredDates: effectiveCoveredDates,
        branchLabels: result.reportSite ? [result.reportSite] : [],
        summaryText:
          result.format === 'daily-matrix'
            ? `${effectiveRows.length} SKU ${metricLabel} harian · ${effectiveCoveredDates.length} tanggal (${updatedCount} SKU diperbarui)`
            : `${effectiveRows.length} baris ${metricLabel} (${defaultFallbackDate}) · ${updatedCount} SKU diperbarui`,
      });
    }

    // Jump table view directly to uploaded period & metric so user immediately sees results
    if (effectiveCoveredDates.length > 0) {
      const latestUploaded = effectiveCoveredDates[effectiveCoveredDates.length - 1];
      const yr = Number(latestUploaded.slice(0, 4));
      const mo = Number(latestUploaded.slice(5, 7));
      if (yr >= 2000 && mo >= 1 && mo <= 12) {
        userTouchedPeriodRef.current = true;
        setSelectedYear(yr);
        setSelectedMonth(mo);
      }
    }
    if (hargaTargetMetric === 'both') {
      if (priceMetricFilter === 'grosir') setPriceMetricFilter('price');
    } else {
      setPriceMetricFilter(hargaTargetMetric);
    }

    setHargaPreview(null);
    invalidateSubmenu('mst-product');
    invalidateSubmenu('mst-monitoring');
    refresh();
  };

  const handleApplyGenericImport = () => {
    if (!genericPreview || kind === 'master-harga') return;
    const nextHeaders =
      importMode === 'replace' || storedDataset.headers.length === 0
        ? genericPreview.headers
        : Array.from(new Set([...storedDataset.headers, ...genericPreview.headers]));
    const nextRows =
      importMode === 'replace'
        ? genericPreview.rows
        : [...storedDataset.rows, ...genericPreview.rows];

    const nextDataset: StoredMasterDataset = {
      headers: nextHeaders,
      rows: nextRows,
      updatedAtISO: new Date().toISOString(),
    };
    writeStoredMasterDataset(kind, nextDataset);
    setCachedData(nextDataset);
    invalidateSubmenu('mst-monitoring');

    if (genericPreview.fileBreakdown.length > 0) {
      genericPreview.fileBreakdown.forEach((fb) => {
        recordUploadLog({
          fileName: fb.fileName,
          importKind: kind,
          importMode,
          rowCount: fb.rowCount,
          coveredDates: [],
          branchLabels: [],
          summaryText: fb.summaryText,
        });
      });
    } else {
      recordUploadLog({
        fileName: genericPreview.fileName,
        importKind: kind,
        importMode,
        rowCount: genericPreview.rows.length,
        coveredDates: [],
        branchLabels: [],
        summaryText: `${genericPreview.rows.length} baris ${meta.title} diimpor`,
      });
    }
    pushToast(`${genericPreview.rows.length} baris ${meta.title} berhasil diterapkan`);
    setGenericPreview(null);
  };

  // Precompute which products have HPP / H.Jual Retail / H.Jual Grosir entries in the selected month (O(N))
  const monthPricePresenceSet = useMemo(() => {
    const set = new Set<string>();
    if (kind !== 'master-harga') return set;
    const ymPrefix = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}-`;
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (priceMetricFilter === 'grosir') {
        const entry =
          masterWholesaleLookup.get(normalizeItemCodeExact(p.itemCode)) ??
          masterWholesaleLookup.get(normalizeItemCodeExact(p.sku)) ??
          masterWholesaleLookup.get(normalizeItemCodeLoose(p.itemCode));
        const dailyMap = entry?.dailyWholesalePriceByDate;
        if (dailyMap) {
          for (const dt in dailyMap) {
            if (dt.startsWith(ymPrefix) && dailyMap[dt] > 0) {
              set.add(p.id);
              break;
            }
          }
        } else if (entry && entry.wholesalePrice > 0) {
          set.add(p.id);
        }
        continue;
      }
      const map = priceMetricFilter === 'hpp' ? p.dailyCostByDate : p.dailySellPriceByDate;
      if (!map) continue;
      for (const dt in map) {
        if (dt.startsWith(ymPrefix) && map[dt] > 0) {
          set.add(p.id);
          break;
        }
      }
    }
    return set;
  }, [kind, products, selectedYear, selectedMonth, priceMetricFilter, masterWholesaleLookup]);

  const hasActiveDateFilters = useMemo(
    () => Object.values(hargaDateFilters).some((v) => v.length > 0),
    [hargaDateFilters]
  );

  const hasActiveHargaFilter =
    hargaFilters.dept.length > 0 ||
    hargaFilters.subdept.length > 0 ||
    hargaFilters.category.length > 0 ||
    hargaFilters.subcategory.length > 0 ||
    hargaFilters.tag.length > 0 ||
    hargaFilters.dataStatus.length > 0 ||
    hargaFilters.item.length > 0 ||
    hasActiveDateFilters ||
    hargaSort !== null;

  const getProductMetricValForDate = React.useCallback(
    (p: (typeof products)[number], dateISO: string, isFirstDay: boolean): number => {
      if (priceMetricFilter === 'grosir') {
        const wholesaleEntry =
          masterWholesaleLookup.get(normalizeItemCodeExact(p.itemCode)) ??
          masterWholesaleLookup.get(normalizeItemCodeExact(p.sku)) ??
          masterWholesaleLookup.get(normalizeItemCodeLoose(p.itemCode));
        const dailyMap = wholesaleEntry?.dailyWholesalePriceByDate;
        if (dailyMap && dailyMap[dateISO] !== undefined) return dailyMap[dateISO];
        if (!dailyMap && isFirstDay && wholesaleEntry && wholesaleEntry.wholesalePrice > 0) {
          return wholesaleEntry.wholesalePrice;
        }
        return 0;
      }
      const dailyMap = priceMetricFilter === 'hpp' ? p.dailyCostByDate : p.dailySellPriceByDate;
      return dailyMap?.[dateISO] ?? 0;
    },
    [priceMetricFilter, masterWholesaleLookup]
  );

  const openHargaColHeaderPopover = (col: string, btn: HTMLElement) => {
    setOpenHargaFilter(null);
    if (openHargaColHeader?.col === col) {
      setOpenHargaColHeader(null);
      return;
    }
    const rect = btn.getBoundingClientRect();
    const popW = 320;
    const left = Math.max(12, Math.min(rect.left, window.innerWidth - popW - 12));
    setOpenHargaColHeader({ col, top: rect.bottom + 4, left, triggerEl: btn });
  };

  // Keep fixed-position Excel filter popover anchored on scroll/resize
  useEffect(() => {
    if (!openHargaFilter) return;
    const syncPos = () => {
      const btn = hargaFilterBtnRefs.current[openHargaFilter];
      if (!btn) return;
      const rect = btn.getBoundingClientRect();
      if (rect.bottom < 0 || rect.top > window.innerHeight) {
        setOpenHargaFilter(null);
        return;
      }
      const left = Math.max(12, Math.min(rect.left, window.innerWidth - 300));
      setHargaPopoverPos({ top: rect.bottom + 4, left });
    };
    window.addEventListener('scroll', syncPos, true);
    window.addEventListener('resize', syncPos);
    return () => {
      window.removeEventListener('scroll', syncPos, true);
      window.removeEventListener('resize', syncPos);
    };
  }, [openHargaFilter]);

  const toggleHargaFilterPopover = (key: HargaFilterKey) => {
    if (openHargaFilter === key) {
      setOpenHargaFilter(null);
      return;
    }
    const btn = hargaFilterBtnRefs.current[key];
    if (btn) {
      const rect = btn.getBoundingClientRect();
      const left = Math.max(12, Math.min(rect.left, window.innerWidth - 300));
      setHargaPopoverPos({ top: rect.bottom + 4, left });
    }
    setOpenHargaFilter(key);
  };

  const handleApplyHargaFilter = (
    key: HargaFilterKey,
    nextValues: string[],
    isAllSelected: boolean
  ) => {
    const resolved = isAllSelected || nextValues.length === 0 ? [] : nextValues;
    setHargaFilters((prev) => {
      const next: HargaTableFilters = { ...prev, [key]: resolved };
      // Cascade clear child hierarchy selections when parent changes
      if (key === 'dept') {
        next.subdept = [];
        next.category = [];
        next.subcategory = [];
        next.item = [];
      } else if (key === 'subdept') {
        next.category = [];
        next.subcategory = [];
        next.item = [];
      } else if (key === 'category') {
        next.subcategory = [];
        next.item = [];
      } else if (key === 'subcategory') {
        next.item = [];
      }
      return next;
    });
    setOpenHargaFilter(null);
  };

  // Cascading distinct options for Daftar Harga Produk Excel filters
  const hargaFilterOptions = useMemo<Record<HargaFilterKey, ExcelFilterOption[]>>(() => {
    if (kind !== 'master-harga') {
      return {
        dept: [],
        subdept: [],
        category: [],
        subcategory: [],
        tag: [],
        dataStatus: [],
        item: [],
      };
    }
    const deptSet = new Set<string>();
    const subdeptSet = new Set<string>();
    const catSet = new Set<string>();
    const subcatSet = new Set<string>();
    const tagSet = new Set<string>();
    const itemMap = new Map<string, ExcelFilterOption>();
    let hasPriceCnt = 0;
    let noPriceCnt = 0;

    const fDept = hargaFilters.dept.length > 0 ? new Set(hargaFilters.dept) : null;
    const fSubdept = hargaFilters.subdept.length > 0 ? new Set(hargaFilters.subdept) : null;
    const fCat = hargaFilters.category.length > 0 ? new Set(hargaFilters.category) : null;
    const fSubcat = hargaFilters.subcategory.length > 0 ? new Set(hargaFilters.subcategory) : null;
    const fTag = hargaFilters.tag.length > 0 ? new Set(hargaFilters.tag) : null;

    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const deptVal = (p.dept || '').trim() || '(Tanpa Dept)';
      const subdeptVal = (p.subdept || '').trim() || '(Tanpa Subdept)';
      const catVal = (p.category || '').trim() || '(Tanpa Category)';
      const subcatVal = (p.subcategory || '').trim() || '(Tanpa Subcategory)';
      const tagVal = (p.tag || '').trim().toUpperCase() || '(Tanpa Tag)';

      deptSet.add(deptVal);
      const okDept = !fDept || fDept.has(deptVal);
      if (okDept) {
        subdeptSet.add(subdeptVal);
        const okSubdept = !fSubdept || fSubdept.has(subdeptVal);
        if (okSubdept) {
          catSet.add(catVal);
          const okCat = !fCat || fCat.has(catVal);
          if (okCat) {
            subcatSet.add(subcatVal);
            const okSubcat = !fSubcat || fSubcat.has(subcatVal);
            if (okSubcat) {
              tagSet.add(tagVal);
              const okTag = !fTag || fTag.has(tagVal);
              if (okTag) {
                if (monthPricePresenceSet.has(p.id)) hasPriceCnt += 1;
                else noPriceCnt += 1;

                const sku = (p.sku || p.itemCode || '').trim();
                const itemKey = sku || p.id;
                if (!itemMap.has(itemKey)) {
                  itemMap.set(itemKey, {
                    value: itemKey,
                    label: `${sku} — ${p.name}`,
                    searchText: `${sku} ${p.itemCode} ${p.name}`,
                  });
                }
              }
            }
          }
        }
      }
    }

    const toOpts = (set: Set<string>): ExcelFilterOption[] =>
      Array.from(set)
        .sort((a, b) => a.localeCompare(b, 'id'))
        .map((v) => ({ value: v, label: v }));

    return {
      dept: toOpts(deptSet),
      subdept: toOpts(subdeptSet),
      category: toOpts(catSet),
      subcategory: toOpts(subcatSet),
      tag: toOpts(tagSet),
      dataStatus: [
        {
          value: 'has-price',
          label: 'Ada Harga Bulan Ini',
          rightText: hasPriceCnt.toLocaleString('id-ID'),
        },
        {
          value: 'no-price',
          label: 'Belum Ada Harga Bulan Ini',
          rightText: noPriceCnt.toLocaleString('id-ID'),
        },
      ],
      item: Array.from(itemMap.values()).sort((a, b) =>
        a.label.localeCompare(b.label, 'id', { numeric: true })
      ),
    };
  }, [kind, products, hargaFilters, monthPricePresenceSet]);

  // Base products matching non-date filters (used by both filteredProducts and lazy date-column options)
  const baseHargaFilteredProducts = useMemo(() => {
    if (kind !== 'master-harga') return [];
    const q = searchTerm.trim().toLowerCase();
    const fDept = hargaFilters.dept.length > 0 ? new Set(hargaFilters.dept) : null;
    const fSubdept = hargaFilters.subdept.length > 0 ? new Set(hargaFilters.subdept) : null;
    const fCat = hargaFilters.category.length > 0 ? new Set(hargaFilters.category) : null;
    const fSubcat = hargaFilters.subcategory.length > 0 ? new Set(hargaFilters.subcategory) : null;
    const fTag = hargaFilters.tag.length > 0 ? new Set(hargaFilters.tag) : null;
    const fStatus = hargaFilters.dataStatus.length > 0 ? new Set(hargaFilters.dataStatus) : null;
    const fItem = hargaFilters.item.length > 0 ? new Set(hargaFilters.item) : null;

    return products.filter((p) => {
      if (fDept) {
        const v = (p.dept || '').trim() || '(Tanpa Dept)';
        if (!fDept.has(v)) return false;
      }
      if (fSubdept) {
        const v = (p.subdept || '').trim() || '(Tanpa Subdept)';
        if (!fSubdept.has(v)) return false;
      }
      if (fCat) {
        const v = (p.category || '').trim() || '(Tanpa Category)';
        if (!fCat.has(v)) return false;
      }
      if (fSubcat) {
        const v = (p.subcategory || '').trim() || '(Tanpa Subcategory)';
        if (!fSubcat.has(v)) return false;
      }
      if (fTag) {
        const v = (p.tag || '').trim().toUpperCase() || '(Tanpa Tag)';
        if (!fTag.has(v)) return false;
      }
      if (fStatus) {
        const statusKey = monthPricePresenceSet.has(p.id) ? 'has-price' : 'no-price';
        if (!fStatus.has(statusKey)) return false;
      }
      if (fItem) {
        const sku = (p.sku || p.itemCode || '').trim() || p.id;
        if (!fItem.has(sku)) return false;
      }
      if (q) {
        const matchesQ =
          (p.sku || '').toLowerCase().includes(q) ||
          p.itemCode.toLowerCase().includes(q) ||
          p.name.toLowerCase().includes(q) ||
          (p.dept || '').toLowerCase().includes(q) ||
          (p.category || '').toLowerCase().includes(q);
        if (!matchesQ) return false;
      }
      return true;
    });
  }, [kind, products, searchTerm, hargaFilters, monthPricePresenceSet]);

  // Lazy distinct options for whichever header column popover is currently open
  const activeColHeaderOptions = useMemo<ExcelFilterOption[]>(() => {
    if (kind !== 'master-harga' || !openHargaColHeader) return [];
    const col = openHargaColHeader.col;
    if (col === 'sku' || col === 'name') {
      return hargaFilterOptions.item;
    }
    const firstDateISO = monthDays[0]?.dateISO ?? '';
    const isFirstDay = col === firstDateISO;
    const otherDateFilters = Object.entries(hargaDateFilters).filter(
      ([dKey, vals]) => dKey !== col && vals.length > 0
    );
    const valCounts = new Map<string, { num: number; count: number }>();
    let emptyCount = 0;

    for (let i = 0; i < baseHargaFilteredProducts.length; i++) {
      const p = baseHargaFilteredProducts[i];
      let passOther = true;
      for (let j = 0; j < otherDateFilters.length; j++) {
        const [dKey, allowed] = otherDateFilters[j];
        const vOther = getProductMetricValForDate(p, dKey, dKey === firstDateISO);
        const tokenOther = vOther > 0 ? String(Math.round(vOther)) : '__EMPTY__';
        if (!allowed.includes(tokenOther)) {
          passOther = false;
          break;
        }
      }
      if (!passOther) continue;

      const val = getProductMetricValForDate(p, col, isFirstDay);
      if (val > 0) {
        const rounded = Math.round(val);
        const key = String(rounded);
        const prev = valCounts.get(key);
        if (prev) prev.count += 1;
        else valCounts.set(key, { num: rounded, count: 1 });
      } else {
        emptyCount += 1;
      }
    }

    const opts: ExcelFilterOption[] = Array.from(valCounts.entries())
      .sort((a, b) => a[1].num - b[1].num)
      .map(([key, info]) => ({
        value: key,
        label: formatCompactPrice(info.num),
        rightText: info.count.toLocaleString('id-ID'),
        searchText: `${key} ${formatCompactPrice(info.num)}`,
      }));

    if (emptyCount > 0) {
      opts.push({
        value: '__EMPTY__',
        label: '(Kosong / -)',
        rightText: emptyCount.toLocaleString('id-ID'),
        searchText: 'kosong empty - 0',
      });
    }
    return opts;
  }, [
    kind,
    openHargaColHeader,
    hargaFilterOptions.item,
    monthDays,
    hargaDateFilters,
    baseHargaFilteredProducts,
    getProductMetricValForDate,
  ]);

  const filteredProducts = useMemo(() => {
    if (kind !== 'master-harga') return [];
    const firstDateISO = monthDays[0]?.dateISO ?? '';
    const activeDateEntries = Object.entries(hargaDateFilters)
      .filter(([, vals]) => vals.length > 0)
      .map(([dKey, vals]) => [dKey, new Set(vals)] as const);

    const base =
      activeDateEntries.length === 0
        ? baseHargaFilteredProducts
        : baseHargaFilteredProducts.filter((p) => {
            for (let i = 0; i < activeDateEntries.length; i++) {
              const [dKey, allowedSet] = activeDateEntries[i];
              const val = getProductMetricValForDate(p, dKey, dKey === firstDateISO);
              const token = val > 0 ? String(Math.round(val)) : '__EMPTY__';
              if (!allowedSet.has(token)) return false;
            }
            return true;
          });

    if (hargaSort) {
      const { col, dir } = hargaSort;
      const mult = dir === 'asc' ? 1 : -1;
      return [...base].sort((a, b) => {
        if (col === 'sku') {
          return (
            (a.sku || a.itemCode).localeCompare(b.sku || b.itemCode, 'id', { numeric: true }) * mult
          );
        }
        if (col === 'name') {
          return a.name.localeCompare(b.name, 'id') * mult;
        }
        const isFirst = col === firstDateISO;
        const va = getProductMetricValForDate(a, col, isFirst);
        const vb = getProductMetricValForDate(b, col, isFirst);
        if (va === vb) {
          return (a.sku || a.itemCode).localeCompare(b.sku || b.itemCode, 'id', { numeric: true });
        }
        return (va - vb) * mult;
      });
    }

    return [...base].sort((a, b) => {
      const aHas = monthPricePresenceSet.has(a.id);
      const bHas = monthPricePresenceSet.has(b.id);
      if (aHas !== bHas) return aHas ? -1 : 1;
      return (a.sku || a.itemCode).localeCompare(b.sku || b.itemCode, 'id', { numeric: true });
    });
  }, [
    kind,
    baseHargaFilteredProducts,
    hargaDateFilters,
    hargaSort,
    monthDays,
    getProductMetricValForDate,
    monthPricePresenceSet,
  ]);

  const [genericColFilters, setGenericColFilters] = useState<Record<string, string[]>>({});
  const [genericSort, setGenericSort] = useState<ExcelSortState>(null);

  useEffect(() => {
    setGenericColFilters({});
    setGenericSort(null);
  }, [kind]);

  const baseGenericRows = useMemo(() => {
    if (kind === 'master-harga') return [];
    const q = searchTerm.trim().toLowerCase();
    if (!q) return storedDataset.rows;
    return storedDataset.rows.filter((row) =>
      Object.values(row).some((val) => String(val ?? '').toLowerCase().includes(q))
    );
  }, [kind, storedDataset.rows, searchTerm]);

  const filteredGenericRows = useMemo(() => {
    if (kind === 'master-harga') return [];
    const activeEntries = Object.entries(genericColFilters).filter(
      ([, vals]) => vals && vals.length > 0
    );
    const rows =
      activeEntries.length === 0
        ? baseGenericRows
        : baseGenericRows.filter((row) =>
            activeEntries.every(([colHeader, allowed]) =>
              matchColumnFilterValue(row[colHeader], allowed)
            )
          );

    if (!genericSort) return rows;
    const mult = genericSort.dir === 'asc' ? 1 : -1;
    return [...rows].sort((a, b) => {
      const av = String(a[genericSort.col] ?? '').trim();
      const bv = String(b[genericSort.col] ?? '').trim();
      return av.localeCompare(bv, 'id', { numeric: true }) * mult;
    });
  }, [kind, baseGenericRows, genericColFilters, genericSort]);

  const hasActiveGenericFilters = useMemo(
    () =>
      Object.values(genericColFilters).some((v) => v && v.length > 0) || genericSort !== null,
    [genericColFilters, genericSort]
  );

  const setGenericColFilter = (col: string, vals: string[], isAll: boolean) => {
    setGenericColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[col];
      else next[col] = vals;
      return next;
    });
    setPage(1);
  };

  useEffect(() => {
    setPage(1);
  }, [
    searchTerm,
    kind,
    selectedYear,
    selectedMonth,
    priceMetricFilter,
    hargaFilters,
    hargaDateFilters,
    hargaSort,
  ]);

  const totalItems =
    kind === 'master-harga' ? filteredProducts.length : filteredGenericRows.length;
  const paginatedProducts = filteredProducts.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);
  const paginatedGenericRows = filteredGenericRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);

  if (isInitialLoading) {
    return <MasterSkeletonLoader variant="master-table" label={`Memuat ${meta.title}...`} />;
  }

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-start gap-3">
          <div className="w-10 h-10 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 flex items-center justify-center text-[#7A6A22] dark:text-indigo-400 shrink-0">
            <HeaderIcon className="w-5 h-5" />
          </div>
          <div>
            <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
              {meta.title}
            </h1>
          </div>
        </div>

        <div className="flex items-center gap-2">
          <MasterRefreshButton
            isRefreshing={isRefreshing}
            lastFetchedAtISO={lastFetchedAtISO}
            onRefresh={refresh}
          />
        </div>
      </div>

      {/* Upload Dropzone Card */}
      {canImport && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-bold text-slate-900 dark:text-white">
                Import {meta.title} (.xlsx / .xls / .csv)
              </h2>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center p-1 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                <button
                  type="button"
                  onClick={() => setImportMode('merge')}
                  className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                    importMode === 'merge'
                      ? 'bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-[#F9A602] shadow-xs'
                      : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  Gabung / Tambah
                </button>
                <button
                  type="button"
                  onClick={() => setImportMode('replace')}
                  className={`px-3 py-1.5 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                    importMode === 'replace'
                      ? 'bg-white dark:bg-slate-900 text-rose-600 shadow-xs'
                      : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  Ganti Data Lama
                </button>
              </div>

              <button
                type="button"
                onClick={() => downloadTemplateXLSX(kind)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>Unduh Template (.xlsx)</span>
              </button>
            </div>
          </div>

          <div
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              if (!isDraggingFiles) setIsDraggingFiles(true);
            }}
            onDragLeave={() => setIsDraggingFiles(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDraggingFiles(false);
              const dropped = Array.from(e.dataTransfer.files ?? []);
              if (dropped.length > 0) void processSelectedFiles(dropped);
            }}
            className={`border-2 border-dashed rounded-2xl p-7 text-center cursor-pointer transition-colors ${
              isDraggingFiles
                ? 'border-[#7A6A22] dark:border-[#F9A602] bg-[#FAF5E4] dark:bg-indigo-950/30'
                : 'border-[#D4CCB0] dark:border-slate-700 hover:border-[#7A6A22] dark:hover:border-[#F9A602] bg-[#FDF9EC]/70 dark:bg-slate-800/30'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv"
              onChange={handleFileChange}
              className="hidden"
            />
            <UploadCloud className="w-8 h-8 text-[#7A6A22] dark:text-[#F9A602] mx-auto mb-2" />
            <div className="text-sm font-semibold text-slate-800 dark:text-slate-100">
              {isParsing
                ? parseStage || 'Membaca & memetakan file...'
                : `Klik untuk memilih satu atau beberapa file ${meta.title} (.xlsx, .xls, atau .csv)`}
            </div>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
              Bisa pilih banyak file sekaligus (Ctrl/Shift+Klik atau seret &amp; lepas). Otomatis tercatat di Monitoring Upload setelah diterapkan
            </p>
          </div>

          {/* Preview Panel: Master Harga */}
          {kind === 'master-harga' && hargaPreview && (
            <div className="border border-[#E8E2CC] dark:border-slate-700 rounded-2xl p-4 space-y-4 bg-[#FAF5E4]/60 dark:bg-slate-800/40">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-start gap-2.5">
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 mt-0.5 shrink-0" />
                  <div>
                    <div className="text-sm font-bold text-slate-900 dark:text-white">
                      Pratinjau: {hargaPreview.fileName}
                    </div>
                    <div className="text-xs text-slate-600 dark:text-slate-300 mt-0.5 flex flex-wrap items-center gap-1.5">
                      {hargaPreview.result.format === 'daily-matrix' ? (
                        <>
                          {hargaPreview.result.rows.length.toLocaleString('id-ID')} SKU ·{' '}
                          {hargaPreview.result.dates.length} tanggal (
                          {formatShortHeaderDate(hargaPreview.result.dates[0])} –{' '}
                          {formatShortHeaderDate(
                            hargaPreview.result.dates[hargaPreview.result.dates.length - 1]
                          )}
                          )
                        </>
                      ) : (
                        <>
                          <span>
                            {hargaPreview.result.isPriceListReport
                              ? 'ERP Price List Report'
                              : 'Master Harga'}{' '}
                            · {hargaPreview.result.rows.length.toLocaleString('id-ID')} SKU siap
                            diterapkan ke tanggal harian
                          </span>
                          {hargaPreview.result.reportSite && (
                            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-[10px] font-semibold bg-amber-100/80 dark:bg-amber-900/40 text-amber-800 dark:text-amber-200">
                              Site: {hargaPreview.result.reportSite}
                            </span>
                          )}
                        </>
                      )}
                    </div>
                    {hargaPreview.fileBreakdown.length > 1 && (
                      <div className="flex flex-wrap gap-1.5 mt-2">
                        {hargaPreview.fileBreakdown.map((fb, idx) => (
                          <span
                            key={`${fb.fileName}-${idx}`}
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-[10px] font-medium bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-slate-700 dark:text-slate-300"
                          >
                            <span className="truncate max-w-[180px]">{fb.fileName}</span>
                            <span className="font-mono-num text-slate-400">
                              ({fb.rowCount.toLocaleString('id-ID')})
                            </span>
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  {hargaPreview.result.format === 'flat' && (
                    <label className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs">
                      <span className="font-semibold text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        Tgl Harga:
                      </span>
                      <input
                        type="date"
                        value={hargaSnapshotDateISO}
                        onChange={(e) => setHargaSnapshotDateISO(e.target.value)}
                        className="bg-transparent text-xs font-mono-num font-semibold text-slate-900 dark:text-white outline-none"
                      />
                    </label>
                  )}
                  <div className="inline-flex flex-wrap items-center p-1 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs gap-0.5">
                    {hargaPreview.result.format === 'flat' &&
                      hargaPreview.result.detectedMetric === 'both' && (
                        <button
                          type="button"
                          onClick={() => setHargaTargetMetric('both')}
                          className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                            hargaTargetMetric === 'both'
                              ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                              : 'text-slate-600 dark:text-slate-300'
                          }`}
                        >
                          HPP &amp; H.Jual Retail
                        </button>
                      )}
                    <button
                      type="button"
                      onClick={() => setHargaTargetMetric('hpp')}
                      className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                        hargaTargetMetric === 'hpp'
                          ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                          : 'text-slate-600 dark:text-slate-300'
                      }`}
                    >
                      Simpan sebagai HPP
                    </button>
                    <button
                      type="button"
                      onClick={() => setHargaTargetMetric('price')}
                      className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                        hargaTargetMetric === 'price'
                          ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                          : 'text-slate-600 dark:text-slate-300'
                      }`}
                    >
                      Simpan sebagai H.Jual Retail
                    </button>
                    <button
                      type="button"
                      onClick={() => setHargaTargetMetric('grosir')}
                      className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                        hargaTargetMetric === 'grosir'
                          ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                          : 'text-slate-600 dark:text-slate-300'
                      }`}
                    >
                      Simpan sebagai H.Jual Grosir
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={() => setHargaPreview(null)}
                    className="px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300"
                  >
                    Batal
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleApplyHargaImport()}
                    className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm"
                  >
                    Terapkan Master Harga
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-700">
                {hargaPreview.result.format === 'daily-matrix' ? (
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-100 dark:border-slate-800 text-slate-500">
                        <th className="py-2 px-3 whitespace-nowrap">SKU</th>
                        <th className="py-2 px-3 whitespace-nowrap">Nama Produk</th>
                        {hargaPreview.result.dates.slice(0, 8).map((dt) => (
                          <th key={dt} className="py-2 px-3 text-right whitespace-nowrap font-mono-num">
                            {formatShortHeaderDate(dt)}
                          </th>
                        ))}
                        {hargaPreview.result.dates.length > 8 && (
                          <th className="py-2 px-3 text-right text-slate-400 whitespace-nowrap">
                            +{hargaPreview.result.dates.length - 8} tgl
                          </th>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                      {hargaPreview.result.rows.slice(0, 6).map((r) => (
                        <tr key={r.itemCode}>
                          <td className="py-2 px-3 font-mono-num font-semibold whitespace-nowrap">
                            {r.itemCode}
                          </td>
                          <td className="py-2 px-3 whitespace-nowrap max-w-[220px] truncate">
                            {r.productName || '-'}
                          </td>
                          {hargaPreview.result.dates.slice(0, 8).map((dt) => {
                            const val = r.dailyValuesByDate?.[dt] ?? 0;
                            return (
                              <td
                                key={dt}
                                className="py-2 px-3 text-right font-mono-num whitespace-nowrap"
                              >
                                {val > 0 ? formatCompactPrice(val) : '-'}
                              </td>
                            );
                          })}
                          {hargaPreview.result.dates.length > 8 && (
                            <td className="py-2 px-3 text-right text-slate-400">…</td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                ) : (
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-100 dark:border-slate-800 text-slate-500">
                        <th className="py-2 px-3">SKU</th>
                        <th className="py-2 px-3">Nama Produk</th>
                        <th className="py-2 px-3 text-right">HPP (Modal)</th>
                        <th className="py-2 px-3 text-right">H.Jual Retail</th>
                        <th className="py-2 px-3 text-right">H.Jual Grosir</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                      {hargaPreview.result.rows.slice(0, 6).map((r) => (
                        <tr key={r.itemCode}>
                          <td className="py-2 px-3 font-mono-num font-semibold">{r.itemCode}</td>
                          <td className="py-2 px-3">{r.productName || '-'}</td>
                          <td className="py-2 px-3 text-right font-mono-num">
                            {r.costPrice > 0 ? formatIDR(r.costPrice) : '-'}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num font-semibold">
                            {r.sellPrice > 0 ? formatIDR(r.sellPrice) : '-'}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-amber-300">
                            {(r.wholesalePrice ?? 0) > 0 ? formatIDR(r.wholesalePrice ?? 0) : '-'}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          )}

          {/* Preview Panel: Generic Master Tables */}
          {kind !== 'master-harga' && genericPreview && (
            <div className="border border-[#E8E2CC] dark:border-slate-700 rounded-2xl p-4 space-y-4 bg-[#FAF5E4]/60 dark:bg-slate-800/40">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-start gap-2.5">
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 mt-0.5 shrink-0" />
                  <div>
                    <div className="text-sm font-bold text-slate-900 dark:text-white">
                      Pratinjau: {genericPreview.fileName}
                    </div>
                    <div className="text-xs text-slate-600 dark:text-slate-300 mt-0.5">
                      {genericPreview.rows.length} baris terbaca · {genericPreview.headers.length} kolom
                    </div>
                    {genericPreview.fileBreakdown.length > 1 && (
                      <div className="flex flex-wrap gap-1.5 mt-2">
                        {genericPreview.fileBreakdown.map((fb, idx) => (
                          <span
                            key={`${fb.fileName}-${idx}`}
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg text-[10px] font-medium bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-slate-700 dark:text-slate-300"
                          >
                            <span className="truncate max-w-[180px]">{fb.fileName}</span>
                            <span className="font-mono-num text-slate-400">
                              ({fb.rowCount.toLocaleString('id-ID')})
                            </span>
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setGenericPreview(null)}
                    className="px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300"
                  >
                    Batal
                  </button>
                  <button
                    type="button"
                    onClick={handleApplyGenericImport}
                    className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm"
                  >
                    Simpan &amp; Terapkan
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-700">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-100 dark:border-slate-800 text-slate-500">
                      {genericPreview.headers.map((h) => (
                        <th key={h} className="py-2 px-3 whitespace-nowrap">
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                    {genericPreview.rows.slice(0, 6).map((r, idx) => (
                      <tr key={idx}>
                        {genericPreview.headers.map((h) => (
                          <td key={h} className="py-2 px-3 whitespace-nowrap">
                            {r[h] || '-'}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Active Data Table Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            {kind === 'master-harga'
              ? `Daftar Harga Produk (${totalItems.toLocaleString('id-ID')} SKU)`
              : `Data ${meta.title} (${totalItems.toLocaleString('id-ID')} baris)`}
          </h2>

          <div className="flex flex-wrap items-center gap-2">
            {kind === 'master-harga' && (
              <>
                {/* Unified Period Calendar Picker */}
                {(() => {
                  const { startDate, endDate } = monthYearToRangeISO(selectedYear, selectedMonth);
                  return (
                    <SingleCalendarRangePicker
                      startDate={startDate}
                      endDate={endDate}
                      onChangeRange={(_, endISO) => {
                        const { year, month } = extractYearMonthFromISO(endISO);
                        userTouchedPeriodRef.current = true;
                        setSelectedYear(year);
                        setSelectedMonth(month);
                      }}
                      buttonClassName="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                    />
                  );
                })()}

                {/* Filter HPP / H.Jual Retail / H.Jual Grosir */}
                <div className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
                  <button
                    type="button"
                    onClick={() => setPriceMetricFilter('hpp')}
                    className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                      priceMetricFilter === 'hpp'
                        ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white shadow-xs'
                        : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                    }`}
                  >
                    HPP
                  </button>
                  <button
                    type="button"
                    onClick={() => setPriceMetricFilter('price')}
                    className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                      priceMetricFilter === 'price'
                        ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white shadow-xs'
                        : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                    }`}
                  >
                    H.Jual Retail
                  </button>
                  <button
                    type="button"
                    onClick={() => setPriceMetricFilter('grosir')}
                    className={`px-3 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                      priceMetricFilter === 'grosir'
                        ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white shadow-xs'
                        : 'text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white'
                    }`}
                  >
                    H.Jual Grosir
                  </button>
                </div>
              </>
            )}

            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Cari data..."
                className="pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-slate-800 dark:text-slate-100 w-48 sm:w-52 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/30"
              />
            </div>

            {kind !== 'master-harga' && hasActiveGenericFilters && (
              <button
                type="button"
                onClick={() => {
                  setGenericColFilters({});
                  setGenericSort(null);
                  setPage(1);
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-semibold text-[#5C4E0E] dark:text-[#FACC15] bg-[#FDF9EC] dark:bg-[#F59E0B]/15 border border-[#C9BE98] dark:border-[#F59E0B]/40 hover:bg-[#DDD5B8] dark:hover:bg-[#F59E0B]/25 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>
        </div>

        {kind === 'master-harga' ? (
          <>
            {/* Unified Table Card with Standardized Excel-Style Filter Bar */}
            <div className="rounded-xl border border-slate-200 dark:border-slate-700 overflow-hidden bg-white dark:bg-slate-900">
              <div className="no-print px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-2">
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
                  <Filter className="w-3 h-3 text-[#7A6A22] dark:text-[#F9A602]" />
                  <span>Filter:</span>
                </span>
                {HARGA_FILTER_META.map((fm) => {
                  const selectedArr = hargaFilters[fm.id];
                  const opts = hargaFilterOptions[fm.id];
                  const isActive = selectedArr.length > 0;
                  const isOpen = openHargaFilter === fm.id;
                  const singleLabel =
                    selectedArr.length === 1
                      ? opts.find((o) => o.value === selectedArr[0])?.label ?? selectedArr[0]
                      : '';
                  const displayLabel =
                    selectedArr.length === 1
                      ? `${fm.shortLabel}: ${singleLabel}`
                      : selectedArr.length > 1
                        ? `${fm.shortLabel} (${selectedArr.length})`
                        : `${fm.label}: Semua`;

                  return (
                    <button
                      key={fm.id}
                      ref={(el) => {
                        hargaFilterBtnRefs.current[fm.id] = el;
                      }}
                      type="button"
                      onClick={() => toggleHargaFilterPopover(fm.id)}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 max-w-[210px] ${
                        isActive || isOpen
                          ? 'border-[#7A6A22] dark:border-[#F9A602] bg-[#FAF5E4] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-300 font-semibold'
                          : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                      }`}
                      title={`Filter ${fm.label} (${opts.length.toLocaleString('id-ID')} pilihan tersedia)`}
                    >
                      <span className="truncate">{displayLabel}</span>
                      <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-70" />
                    </button>
                  );
                })}
                {hasActiveHargaFilter && (
                  <button
                    type="button"
                    onClick={() => {
                      setHargaFilters(EMPTY_HARGA_FILTERS);
                      setHargaDateFilters({});
                      setHargaSort(null);
                      setOpenHargaFilter(null);
                      setOpenHargaColHeader(null);
                    }}
                    className="inline-flex items-center gap-1 px-2 py-1 text-xs font-semibold text-[#7A6A22] dark:text-[#F9A602] hover:underline whitespace-nowrap"
                  >
                    <X className="w-3.5 h-3.5" />
                    <span>Reset Filter</span>
                  </button>
                )}
              </div>

              <div className="max-h-[calc(100vh-260px)] overflow-auto">
                <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
                  <thead className="sticky top-0 z-30">
                    <tr>
                      {/* Frozen Corner 1: SKU */}
                      <th className="sticky left-0 top-0 z-40 w-[124px] min-w-[124px] max-w-[124px] bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2.5 font-semibold whitespace-nowrap">
                        <div className="inline-flex items-center justify-between gap-1.5 w-full">
                          <span className="inline-flex items-center gap-1 truncate">
                            <span>SKU</span>
                            {hargaSort?.col === 'sku' &&
                              (hargaSort.dir === 'asc' ? (
                                <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                              ) : (
                                <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                              ))}
                          </span>
                          <button
                            type="button"
                            onClick={(e) => openHargaColHeaderPopover('sku', e.currentTarget)}
                            title="Filter & Sortir SKU"
                            className={`p-1 rounded-md border transition-colors shrink-0 cursor-pointer ${
                              openHargaColHeader?.col === 'sku' ||
                              hargaFilters.item.length > 0 ||
                              hargaSort?.col === 'sku'
                                ? 'border-[#5C4E0E] bg-[#5C4E0E] text-white dark:border-[#F59E0B] dark:bg-[#F59E0B] dark:text-slate-950'
                                : 'border-[#C9BE98]/80 dark:border-[#263044] bg-white/70 dark:bg-[#0B1021]/70 text-[#5C4E0E]/80 dark:text-slate-300 hover:bg-white dark:hover:bg-slate-800'
                            }`}
                          >
                            <Filter className="w-3 h-3" />
                          </button>
                        </div>
                      </th>

                      {/* Frozen Corner 2: Nama Produk */}
                      <th className="sticky left-[124px] top-0 z-40 w-[264px] min-w-[264px] max-w-[264px] bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-[#263044] px-3 py-2.5 font-semibold whitespace-nowrap shadow-[4px_0_8px_-2px_rgba(0,0,0,0.22)]">
                        <div className="inline-flex items-center justify-between gap-1.5 w-full">
                          <span className="inline-flex items-center gap-1 truncate">
                            <span>Nama Produk</span>
                            {hargaSort?.col === 'name' &&
                              (hargaSort.dir === 'asc' ? (
                                <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                              ) : (
                                <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                              ))}
                          </span>
                          <button
                            type="button"
                            onClick={(e) => openHargaColHeaderPopover('name', e.currentTarget)}
                            title="Filter & Sortir Nama Produk"
                            className={`p-1 rounded-md border transition-colors shrink-0 cursor-pointer ${
                              openHargaColHeader?.col === 'name' ||
                              hargaFilters.item.length > 0 ||
                              hargaSort?.col === 'name'
                                ? 'border-[#5C4E0E] bg-[#5C4E0E] text-white dark:border-[#F59E0B] dark:bg-[#F59E0B] dark:text-slate-950'
                                : 'border-[#C9BE98]/80 dark:border-[#263044] bg-white/70 dark:bg-[#0B1021]/70 text-[#5C4E0E]/80 dark:text-slate-300 hover:bg-white dark:hover:bg-slate-800'
                            }`}
                          >
                            <Filter className="w-3 h-3" />
                          </button>
                        </div>
                      </th>

                      {/* Scrollable Date Columns (Vertical Sticky Top) */}
                      {monthDays.map((d) => {
                        const isColFiltered = (hargaDateFilters[d.dateISO]?.length ?? 0) > 0;
                        const isColSorted = hargaSort?.col === d.dateISO;
                        const isColActive =
                          openHargaColHeader?.col === d.dateISO || isColFiltered || isColSorted;
                        return (
                          <th
                            key={d.dateISO}
                            title={d.label}
                            className="sticky top-0 z-30 min-w-[94px] bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98]/70 dark:border-[#263044] px-2.5 py-2.5 font-mono-num font-semibold whitespace-nowrap"
                          >
                            <div className="inline-flex items-center justify-between gap-1.5 w-full">
                              <span className="inline-flex items-center gap-1 ml-auto">
                                {isColSorted &&
                                  (hargaSort?.dir === 'asc' ? (
                                    <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                                  ) : (
                                    <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
                                  ))}
                                <span>{d.day}</span>
                              </span>
                              <button
                                type="button"
                                onClick={(e) => openHargaColHeaderPopover(d.dateISO, e.currentTarget)}
                                title={`Filter & Sortir Tanggal ${d.label}`}
                                className={`p-0.5 rounded border transition-colors shrink-0 cursor-pointer ${
                                  isColActive
                                    ? 'border-[#5C4E0E] bg-[#5C4E0E] text-white dark:border-[#F59E0B] dark:bg-[#F59E0B] dark:text-slate-950'
                                    : 'border-[#C9BE98]/70 dark:border-[#263044] bg-white/60 dark:bg-[#0B1021]/60 text-[#5C4E0E]/75 dark:text-slate-400 hover:bg-white dark:hover:bg-slate-800'
                                }`}
                              >
                                <ChevronDown className="w-3 h-3" />
                              </button>
                            </div>
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {paginatedProducts.length === 0 ? (
                      <tr>
                        <td
                          colSpan={2 + monthDays.length}
                          className="py-8 text-center text-xs text-slate-400 bg-white dark:bg-[#0B1021]"
                        >
                          Belum ada data harga produk yang cocok dengan filter aktif.
                        </td>
                      </tr>
                    ) : (
                      paginatedProducts.map((p) => {
                        const metricTooltipPrefix =
                          priceMetricFilter === 'hpp'
                            ? 'HPP'
                            : priceMetricFilter === 'grosir'
                              ? 'H.Jual Grosir'
                              : 'H.Jual Retail';
                        return (
                          <tr
                            key={p.id}
                            className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4]/60 dark:hover:bg-[#151C2C] transition-colors"
                          >
                            <td className="sticky left-0 z-20 w-[124px] min-w-[124px] max-w-[124px] py-2.5 px-3 font-mono-num font-semibold text-[#5C4E0E] dark:text-[#F59E0B] whitespace-nowrap truncate bg-white dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-r border-[#E8E2CC] dark:border-[#1E293B]">
                              {p.sku || p.itemCode}
                            </td>
                            <td
                              title={p.name}
                              className="sticky left-[124px] z-20 w-[264px] min-w-[264px] max-w-[264px] py-2.5 px-3 font-medium text-slate-800 dark:text-slate-100 truncate bg-white dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]"
                            >
                              {p.name}
                            </td>
                            {monthDays.map((d, dayIdx) => {
                              const val = getProductMetricValForDate(p, d.dateISO, dayIdx === 0);
                              return (
                                <td
                                  key={d.dateISO}
                                  title={
                                    val > 0
                                      ? `${metricTooltipPrefix} ${d.label}: ${formatIDR(val)}`
                                      : `${d.label}: belum ada data`
                                  }
                                  className={`min-w-[94px] py-2.5 px-2.5 text-right font-mono-num whitespace-nowrap border-b border-r border-[#EFE9D4]/70 dark:border-[#1E293B]/70 ${
                                    val > 0
                                      ? 'text-slate-800 dark:text-slate-100 font-medium'
                                      : 'text-slate-300 dark:text-slate-600'
                                  }`}
                                >
                                  {val > 0 ? formatCompactPrice(val) : '-'}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Standardized Excel-Style Multi-Select Filter Popover for Filter Bar Pills */}
            {openHargaFilter && (
              <ExcelFilterPopover
                key={openHargaFilter}
                popoverRef={hargaFilterPopoverRef}
                ignoreOutsideRef={{ current: hargaFilterBtnRefs.current[openHargaFilter] }}
                className="fixed z-50"
                widthClass="w-72"
                style={{
                  top: hargaPopoverPos.top,
                  left: hargaPopoverPos.left,
                }}
                options={hargaFilterOptions[openHargaFilter]}
                selectedValues={hargaFilters[openHargaFilter]}
                emptyMeansAll
                onApply={(nextValues, isAll) =>
                  handleApplyHargaFilter(openHargaFilter, nextValues, isAll)
                }
                onCancel={() => setOpenHargaFilter(null)}
              />
            )}

            {/* Header-Attached Excel Filter & Sort Popover (SKU, Nama Produk, & Date Columns) */}
            {openHargaColHeader && (() => {
              const col = openHargaColHeader.col;
              const isTextCol = col === 'sku' || col === 'name';
              const isSortedAsc = hargaSort?.col === col && hargaSort.dir === 'asc';
              const isSortedDesc = hargaSort?.col === col && hargaSort.dir === 'desc';
              const currentSelected = isTextCol
                ? hargaFilters.item
                : (hargaDateFilters[col] ?? []);
              return (
                <ExcelFilterPopover
                  key={`col-hdr-${col}`}
                  popoverRef={hargaColHeaderPopoverRef}
                  ignoreOutsideRef={{ current: openHargaColHeader.triggerEl }}
                  className="fixed z-50"
                  widthClass="w-80"
                  style={{
                    top: openHargaColHeader.top,
                    left: openHargaColHeader.left,
                  }}
                  options={activeColHeaderOptions}
                  selectedValues={currentSelected}
                  emptyMeansAll
                  searchPlaceholder={
                    isTextCol ? 'Cari SKU atau nama produk...' : 'Cari nilai harga...'
                  }
                  headerSlot={() => (
                    <div className="space-y-1 pb-1.5 border-b border-slate-200 dark:border-slate-700/80">
                      <button
                        type="button"
                        onClick={() => {
                          setHargaSort({ col, dir: 'asc' });
                          setOpenHargaColHeader(null);
                        }}
                        className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                          isSortedAsc
                            ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B]/20 dark:text-[#FACC15]'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                        }`}
                      >
                        <ArrowUp className="w-3.5 h-3.5 shrink-0" />
                        <span>{isTextCol ? 'Sort A to Z' : 'Sort Terkecil → Terbesar'}</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setHargaSort({ col, dir: 'desc' });
                          setOpenHargaColHeader(null);
                        }}
                        className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                          isSortedDesc
                            ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B]/20 dark:text-[#FACC15]'
                            : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                        }`}
                      >
                        <ArrowDown className="w-3.5 h-3.5 shrink-0" />
                        <span>{isTextCol ? 'Sort Z to A' : 'Sort Terbesar → Terkecil'}</span>
                      </button>
                      {(isSortedAsc || isSortedDesc) && (
                        <button
                          type="button"
                          onClick={() => {
                            setHargaSort(null);
                            setOpenHargaColHeader(null);
                          }}
                          className="w-full flex items-center gap-2 px-2 py-1 rounded-md text-[11px] font-semibold text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                        >
                          <X className="w-3 h-3 shrink-0" />
                          <span>Clear Sort</span>
                        </button>
                      )}
                    </div>
                  )}
                  onApply={(nextValues, isAll) => {
                    if (isTextCol) {
                      handleApplyHargaFilter('item', nextValues, isAll);
                    } else {
                      const resolved = isAll || nextValues.length === 0 ? [] : nextValues;
                      setHargaDateFilters((prev) => {
                        const next = { ...prev };
                        if (resolved.length === 0) delete next[col];
                        else next[col] = resolved;
                        return next;
                      });
                    }
                    setOpenHargaColHeader(null);
                  }}
                  onCancel={() => setOpenHargaColHeader(null)}
                />
              );
            })()}

            <TablePagination
              currentPage={page}
              totalItems={totalItems}
              pageSize={PAGE_SIZE}
              onPageChange={setPage}
              unitLabel="item"
            />
          </>
        ) : storedDataset.rows.length === 0 ? (
          <div className="py-10 text-center text-xs text-slate-500 dark:text-slate-400">
            Belum ada file {meta.title} yang diimpor. Unduh template di atas dan unggah file Excel/CSV untuk mulai mengisi data.
          </div>
        ) : (
          <>
            <FreezeTableContainer maxHeightClass="max-h-[calc(100vh-280px)]">
              <table className="w-full text-left border-separate border-spacing-0 text-xs sm:text-sm">
                <thead>
                  <tr className="text-xs">
                    {storedDataset.headers.map((h, hIdx) => {
                      const isFirst = hIdx === 0;
                      return (
                        <th
                          key={h}
                          className={
                            isFirst
                              ? `${FREEZE_TH_CORNER_LEFT} left-0 w-[185px] min-w-[185px] max-w-[220px] py-2.5 px-3 shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]`
                              : `${FREEZE_TH_BASE} py-2.5 px-3 min-w-[135px]`
                          }
                        >
                          <ExcelHeaderFilter
                            label={h}
                            colKey={h}
                            getOptions={() =>
                              buildColumnFilterOptions(baseGenericRows, (row) => row[h])
                            }
                            selectedValues={genericColFilters[h] ?? []}
                            onApplyFilter={(vals, isAll) => setGenericColFilter(h, vals, isAll)}
                            sortState={genericSort}
                            onSortChange={(nextSort) => {
                              setGenericSort(nextSort);
                              setPage(1);
                            }}
                            searchPlaceholder={`Cari ${h}...`}
                          />
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {paginatedGenericRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={Math.max(1, storedDataset.headers.length)}
                        className="py-10 text-center text-xs text-slate-400"
                      >
                        Tidak ada baris {meta.title} yang cocok dengan filter saat ini.
                      </td>
                    </tr>
                  ) : (
                    paginatedGenericRows.map((row, idx) => (
                      <tr
                        key={idx}
                        className="group bg-white dark:bg-[#0B1021] hover:bg-[#FAF5E4] dark:hover:bg-[#151C2C] transition-colors"
                      >
                        {storedDataset.headers.map((h, cIdx) => (
                          <td
                            key={h}
                            className={
                              cIdx === 0
                                ? `${FREEZE_TD_LEFT_EDGE} left-0 w-[185px] min-w-[185px] max-w-[220px] py-2.5 px-3 font-medium text-slate-800 dark:text-slate-100 whitespace-nowrap truncate`
                                : 'py-2.5 px-3 border-b border-r border-[#E8E2CC] dark:border-[#1E293B] text-slate-700 dark:text-slate-200 whitespace-nowrap'
                            }
                            title={cIdx === 0 ? String(row[h] || '-') : undefined}
                          >
                            {row[h] || '-'}
                          </td>
                        ))}
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </FreezeTableContainer>
            <TablePagination
              currentPage={page}
              totalItems={totalItems}
              pageSize={PAGE_SIZE}
              onPageChange={setPage}
              unitLabel="baris"
            />
          </>
        )}
      </div>
    </div>
  );
};
