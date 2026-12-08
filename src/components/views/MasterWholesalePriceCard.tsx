import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  ChevronDown,
  Download,
  Filter,
  Layers,
  RotateCcw,
  Search,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import { Product } from '../../types/retail';
import { formatIDR, formatPercent } from '../../utils/formatters';
import {
  exportWorkbookXLSX,
  parseExcelObjects,
  parseFlexibleNumber,
  resolveLatestMasterHarga,
} from '../../utils/promoMerchEngine';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import {
  MasterWholesalePriceEntry,
  MasterWholesalePriceStore,
  buildMasterWholesalePriceLookup,
  computeUnitGmPct,
  hydrateMasterWholesalePrices,
  lookupMasterWholesalePrice,
  readMasterWholesalePricesSync,
  saveMasterWholesalePrices,
} from '../../utils/wholesalePricing';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { TablePagination } from '../common/TablePagination';

export interface MasterWholesalePriceCardProps {
  products: Product[];
  canImport: boolean;
  onRecordUploadLog?: (summary: {
    fileName: string;
    importMode: 'merge' | 'replace';
    rowCount: number;
    summaryText: string;
  }) => void;
  pushToast: (msg: string, type?: 'success' | 'info' | 'warning') => void;
}

type FilterDim = 'dept' | 'subdept' | 'category' | 'subcategory' | 'status';

interface PreviewWholesaleImport {
  fileName: string;
  entries: MasterWholesalePriceEntry[];
  matchedMasterCount: number;
}

function pickColumnValue(row: Record<string, unknown>, candidates: string[]): unknown {
  const keys = Object.keys(row);
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase() === target) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          return val;
        }
      }
    }
  }
  // Fuzzy contains match as fallback
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase().includes(target)) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          return val;
        }
      }
    }
  }
  return undefined;
}

export const MasterWholesalePriceCard: React.FC<MasterWholesalePriceCardProps> = ({
  products,
  canImport,
  onRecordUploadLog,
  pushToast,
}) => {
  const [store, setStore] = useState<MasterWholesalePriceStore>(() => readMasterWholesalePricesSync());
  const [importMode, setImportMode] = useState<'merge' | 'replace'>('merge');
  const [isParsing, setIsParsing] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [preview, setPreview] = useState<PreviewWholesaleImport | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);
  const PAGE_SIZE = 50;

  // Excel-style cascading filters (empty array === "(Select All)")
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedSubcategories, setSelectedSubcategories] = useState<string[]>([]);
  const [selectedStatuses, setSelectedStatuses] = useState<string[]>([]);
  const [openFilter, setOpenFilter] = useState<FilterDim | null>(null);

  const triggerRefs: Record<FilterDim, React.RefObject<HTMLButtonElement | null>> = {
    dept: useRef<HTMLButtonElement | null>(null),
    subdept: useRef<HTMLButtonElement | null>(null),
    category: useRef<HTMLButtonElement | null>(null),
    subcategory: useRef<HTMLButtonElement | null>(null),
    status: useRef<HTMLButtonElement | null>(null),
  };

  // Inline edit draft by itemCode
  const [editingCode, setEditingCode] = useState<string | null>(null);
  const [editingPriceInput, setEditingPriceInput] = useState('');

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    let active = true;
    void hydrateMasterWholesalePrices().then((loaded) => {
      if (active) setStore(loaded);
    });
    return () => {
      active = false;
    };
  }, []);

  const productLookup = useMemo(() => {
    const map = new Map<string, Product>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const exact = normalizeItemCodeExact(p.itemCode);
      const loose = normalizeItemCodeLoose(p.itemCode);
      const skuExact = normalizeItemCodeExact(p.sku);
      if (exact) map.set(exact, p);
      if (skuExact && !map.has(skuExact)) map.set(skuExact, p);
      if (loose && !map.has(loose)) map.set(loose, p);
    }
    return map;
  }, [products]);

  const wholesaleLookup = useMemo(() => buildMasterWholesalePriceLookup(store), [store]);

  // Combine Master Product list + any extra SKUs imported in Master Harga Grosir
  const combinedRows = useMemo(() => {
    const seenExact = new Set<string>();
    const list: Array<{
      itemCode: string;
      itemName: string;
      dept: string;
      subdept: string;
      category: string;
      subcategory: string;
      hpp: number;
      retailPrice: number;
      wholesalePrice: number;
      gmGrsPct: number;
      retailDiffPct: number | null;
    }> = [];

    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const code = (p.itemCode || p.sku || '').trim();
      const exact = normalizeItemCodeExact(code);
      if (!exact || seenExact.has(exact)) continue;
      seenExact.add(exact);

      const harga = resolveLatestMasterHarga(p);
      const wholesalePrice =
        lookupMasterWholesalePrice(p.itemCode, wholesaleLookup) ||
        lookupMasterWholesalePrice(p.sku, wholesaleLookup);
      const gmGrsPct = wholesalePrice > 0 ? computeUnitGmPct(wholesalePrice, harga.hpp) : 0;
      const retailDiffPct =
        wholesalePrice > 0 && harga.sellPrice > 0
          ? ((harga.sellPrice - wholesalePrice) / wholesalePrice) * 100
          : null;

      list.push({
        itemCode: code,
        itemName: p.name,
        dept: (p.dept || '').trim() || '(Tanpa Dept)',
        subdept: (p.subdept || '').trim() || '(Tanpa Subdept)',
        category: (p.category || '').trim() || '(Tanpa Category)',
        subcategory: (p.subcategory || '').trim() || '(Tanpa Subcategory)',
        hpp: harga.hpp,
        retailPrice: harga.sellPrice,
        wholesalePrice,
        gmGrsPct,
        retailDiffPct,
      });
    }

    // Include imported wholesale SKUs not found in Master Product
    for (let i = 0; i < store.items.length; i++) {
      const entry = store.items[i];
      const exact = normalizeItemCodeExact(entry.itemCode);
      if (!exact || seenExact.has(exact)) continue;
      seenExact.add(exact);
      list.push({
        itemCode: entry.itemCode,
        itemName: entry.itemName || entry.itemCode,
        dept: '(Di Luar Master Produk)',
        subdept: '-',
        category: '-',
        subcategory: '-',
        hpp: 0,
        retailPrice: 0,
        wholesalePrice: entry.wholesalePrice,
        gmGrsPct: 0,
        retailDiffPct: null,
      });
    }

    // Sort: items WITH Harga Grosir first, then by Item Code
    list.sort((a, b) => {
      const aHas = a.wholesalePrice > 0 ? 1 : 0;
      const bHas = b.wholesalePrice > 0 ? 1 : 0;
      if (aHas !== bHas) return bHas - aHas;
      return a.itemCode.localeCompare(b.itemCode, 'id', { numeric: true });
    });

    return list;
  }, [products, store.items, wholesaleLookup]);

  const populatedCount = useMemo(
    () => combinedRows.filter((r) => r.wholesalePrice > 0).length,
    [combinedRows]
  );

  // Cascading Excel filter options
  const deptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    combinedRows.forEach((r) => counts.set(r.dept, (counts.get(r.dept) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [combinedRows]);

  const afterDept = useMemo(() => {
    if (selectedDepts.length === 0) return combinedRows;
    const set = new Set(selectedDepts);
    return combinedRows.filter((r) => set.has(r.dept));
  }, [combinedRows, selectedDepts]);

  const subdeptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    afterDept.forEach((r) => counts.set(r.subdept, (counts.get(r.subdept) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [afterDept]);

  const afterSubdept = useMemo(() => {
    if (selectedSubdepts.length === 0) return afterDept;
    const set = new Set(selectedSubdepts);
    return afterDept.filter((r) => set.has(r.subdept));
  }, [afterDept, selectedSubdepts]);

  const categoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    afterSubdept.forEach((r) => counts.set(r.category, (counts.get(r.category) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [afterSubdept]);

  const afterCategory = useMemo(() => {
    if (selectedCategories.length === 0) return afterSubdept;
    const set = new Set(selectedCategories);
    return afterSubdept.filter((r) => set.has(r.category));
  }, [afterSubdept, selectedCategories]);

  const subcategoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    afterCategory.forEach((r) => counts.set(r.subcategory, (counts.get(r.subcategory) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [afterCategory]);

  const afterSubcat = useMemo(() => {
    if (selectedSubcategories.length === 0) return afterCategory;
    const set = new Set(selectedSubcategories);
    return afterCategory.filter((r) => set.has(r.subcategory));
  }, [afterCategory, selectedSubcategories]);

  const statusOptions = useMemo<ExcelFilterOption[]>(() => {
    let hasCount = 0;
    let emptyCount = 0;
    afterSubcat.forEach((r) => {
      if (r.wholesalePrice > 0) hasCount++;
      else emptyCount++;
    });
    return [
      { value: 'has-grs', label: 'Ada H.Grs', rightText: hasCount },
      { value: 'no-grs', label: 'Belum Ada H.Grs', rightText: emptyCount },
    ];
  }, [afterSubcat]);

  const filteredRows = useMemo(() => {
    let list = afterSubcat;
    if (selectedStatuses.length > 0) {
      const set = new Set(selectedStatuses);
      list = list.filter((r) => set.has(r.wholesalePrice > 0 ? 'has-grs' : 'no-grs'));
    }
    const q = searchQuery.trim().toLowerCase();
    if (q) {
      list = list.filter(
        (r) =>
          r.itemCode.toLowerCase().includes(q) ||
          r.itemName.toLowerCase().includes(q) ||
          r.dept.toLowerCase().includes(q) ||
          r.subcategory.toLowerCase().includes(q)
      );
    }
    return list;
  }, [afterSubcat, selectedStatuses, searchQuery]);

  const pagedRows = useMemo(
    () => filteredRows.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE),
    [filteredRows, page]
  );

  const hasAnyFilter =
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedSubcategories.length > 0 ||
    selectedStatuses.length > 0 ||
    searchQuery.trim().length > 0;

  const resetFilters = () => {
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedSubcategories([]);
    setSelectedStatuses([]);
    setSearchQuery('');
    setPage(1);
  };

  // Download Template Excel for Master Harga Grosir
  const handleDownloadTemplate = () => {
    const sampleRows =
      products.length > 0
        ? products.slice(0, 30).map((p) => {
            const h = resolveLatestMasterHarga(p);
            const existingGrs =
              lookupMasterWholesalePrice(p.itemCode, wholesaleLookup) ||
              Math.round(h.sellPrice * 0.85);
            return {
              'Item Code': p.itemCode || p.sku,
              'Item Name': p.name,
              'Harga Grosir': existingGrs > 0 ? existingGrs : 0,
            };
          })
        : [
            { 'Item Code': '1006178', 'Item Name': 'ZAM-ZAM 5 L', 'Harga Grosir': 315000 },
            { 'Item Code': '2403140', 'Item Name': 'KURMA SUKARI 3 KG', 'Harga Grosir': 165000 },
          ];

    void exportWorkbookXLSX('Template_Master_Harga_Grosir.xlsx', [
      {
        name: 'Master Harga Grosir',
        rows: sampleRows,
      },
      {
        name: 'Panduan',
        rows: [
          {
            Kolom: 'Item Code',
            Wajib: 'Ya',
            Keterangan: 'Kode Item / SKU produk (harus cocok dengan Master Produk).',
          },
          {
            Kolom: 'Item Name',
            Wajib: 'Opsional',
            Keterangan: 'Nama produk (jika kosong otomatis dicocokkan dari Master Produk).',
          },
          {
            Kolom: 'Harga Grosir',
            Wajib: 'Ya',
            Keterangan:
              'Harga jual toko grosir (Inc-PPN dalam Rupiah). Otomatis tampil sebagai kolom H.Grs & GM% Grs pada menu Target > Target Simulation > Store > Tabel Harga Grosir.',
          },
        ],
      },
    ]);
  };

  const handleExportCurrentData = () => {
    const rowsToExport = filteredRows
      .filter((r) => r.wholesalePrice > 0)
      .map((r) => ({
        'Item Code': r.itemCode,
        'Item Name': r.itemName,
        Dept: r.dept,
        Subcategory: r.subcategory,
        HPP: Math.round(r.hpp),
        'H.Jual Retail': Math.round(r.retailPrice),
        'Harga Grosir': Math.round(r.wholesalePrice),
        'GM% Grs': Number(r.gmGrsPct.toFixed(2)),
      }));
    if (rowsToExport.length === 0) {
      pushToast('Belum ada data Harga Grosir untuk diekspor.', 'warning');
      return;
    }
    void exportWorkbookXLSX('Master_Harga_Grosir.xlsx', [
      { name: 'Master Harga Grosir', rows: rowsToExport },
    ]);
  };

  // Parse uploaded Excel/CSV file
  const processFiles = async (files: File[]) => {
    const validFiles = files.filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (validFiles.length === 0) {
      pushToast('Format file harus .xlsx, .xls, atau .csv.', 'warning');
      return;
    }

    setIsParsing(true);
    try {
      const merged = new Map<string, MasterWholesalePriceEntry>();
      let matchedMasterCount = 0;
      const seenMatched = new Set<string>();

      for (let f = 0; f < validFiles.length; f++) {
        const rawRows = await parseExcelObjects(validFiles[f]);
        for (let i = 0; i < rawRows.length; i++) {
          const row = rawRows[i];
          const codeRaw = pickColumnValue(row, [
            'Item Code',
            'SKU',
            'Kode Item',
            'Kode',
            'PLU',
          ]);
          const code = String(codeRaw ?? '').trim();
          const exact = normalizeItemCodeExact(code);
          if (!exact) continue;

          const priceRaw = pickColumnValue(row, [
            'Harga Grosir',
            'H.Grs',
            'H Grs',
            'Harga Jual Grosir',
            'Price Grosir',
            'Grosir',
            'Harga',
            'Price',
          ]);
          const price = Math.round(parseFlexibleNumber(priceRaw));
          if (price <= 0) continue;

          const prod =
            productLookup.get(exact) ?? productLookup.get(normalizeItemCodeLoose(code));
          if (prod && !seenMatched.has(exact)) {
            seenMatched.add(exact);
            matchedMasterCount++;
          }
          const nameRaw = pickColumnValue(row, [
            'Item Name',
            'Nama Produk',
            'Product Name',
            'Nama Item',
            'Nama',
          ]);
          merged.set(exact, {
            itemCode: prod?.itemCode || code,
            itemName: String(nameRaw ?? prod?.name ?? code).trim(),
            wholesalePrice: price,
          });
        }
      }

      const entries = Array.from(merged.values());
      if (entries.length === 0) {
        pushToast(
          'Tidak ditemukan baris valid (Item Code/SKU & Harga Grosir > 0). Gunakan template yang disediakan.',
          'warning'
        );
        return;
      }

      setPreview({
        fileName:
          validFiles.length === 1
            ? validFiles[0].name
            : `${validFiles.length} file (${validFiles[0].name}, ...)`,
        entries,
        matchedMasterCount,
      });
    } catch {
      pushToast('Gagal membaca file Master Harga Grosir. Pastikan format Excel/CSV valid.', 'warning');
    } finally {
      setIsParsing(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleApplyImport = async () => {
    if (!preview) return;
    const nowISO = new Date().toISOString();
    const map = new Map<string, MasterWholesalePriceEntry>();

    if (importMode === 'merge') {
      store.items.forEach((it) => {
        const k = normalizeItemCodeExact(it.itemCode);
        if (k) map.set(k, it);
      });
    }

    preview.entries.forEach((entry) => {
      const k = normalizeItemCodeExact(entry.itemCode);
      if (k) {
        map.set(k, { ...entry, updatedAtISO: nowISO });
      }
    });

    const saved = await saveMasterWholesalePrices({
      items: Array.from(map.values()),
      updatedAtISO: nowISO,
      fileName: preview.fileName,
    });
    setStore(saved);

    onRecordUploadLog?.({
      fileName: preview.fileName,
      importMode,
      rowCount: preview.entries.length,
      summaryText: `${preview.entries.length} SKU Master Harga Grosir (${preview.matchedMasterCount} cocok Master Produk)`,
    });

    pushToast(
      `${preview.entries.length.toLocaleString('id-ID')} item Harga Grosir berhasil disimpan & tersinkron ke Simulasi Target.`,
      'success'
    );
    setPreview(null);
    setPage(1);
  };

  const handleCommitInlineEdit = async (itemCode: string, itemName: string) => {
    const parsedPrice = Math.max(0, Math.round(parseFlexibleNumber(editingPriceInput)));
    const exact = normalizeItemCodeExact(itemCode);
    const nextItems = store.items.filter(
      (it) => normalizeItemCodeExact(it.itemCode) !== exact
    );
    if (parsedPrice > 0) {
      nextItems.push({
        itemCode,
        itemName,
        wholesalePrice: parsedPrice,
        updatedAtISO: new Date().toISOString(),
      });
    }
    const saved = await saveMasterWholesalePrices({
      items: nextItems,
      updatedAtISO: new Date().toISOString(),
      fileName: store.fileName,
    });
    setStore(saved);
    setEditingCode(null);
    setEditingPriceInput('');
  };

  const handleDeleteEntry = async (itemCode: string) => {
    const exact = normalizeItemCodeExact(itemCode);
    const nextItems = store.items.filter(
      (it) => normalizeItemCodeExact(it.itemCode) !== exact
    );
    const saved = await saveMasterWholesalePrices({
      items: nextItems,
      updatedAtISO: new Date().toISOString(),
      fileName: store.fileName,
    });
    setStore(saved);
    pushToast(`Harga Grosir untuk ${itemCode} dihapus.`, 'info');
  };

  const handleClearAll = async () => {
    const saved = await saveMasterWholesalePrices({
      items: [],
      updatedAtISO: new Date().toISOString(),
    });
    setStore(saved);
    setConfirmClearAll(false);
    pushToast('Semua data Master Harga Grosir berhasil dikosongkan.', 'info');
  };

  const formatPillLabel = (
    label: string,
    shortLabel: string,
    selected: string[],
    formatSingle?: (v: string) => string
  ) => {
    if (selected.length === 0) return `${label}: Semua`;
    if (selected.length === 1) {
      const txt = formatSingle ? formatSingle(selected[0]) : selected[0];
      return `${shortLabel}: ${txt.length > 18 ? `${txt.slice(0, 18)}…` : txt}`;
    }
    return `${shortLabel} (${selected.length})`;
  };

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
      {/* Header Row */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-start gap-2.5">
          <div className="w-9 h-9 rounded-xl bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center text-[#7A6A22] dark:text-[#F9A602] shrink-0">
            <Layers className="w-4 h-4" />
          </div>
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                Master Harga Grosir (Toko Grosir)
              </h2>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-mono-num font-bold bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-amber-300">
                {populatedCount.toLocaleString('id-ID')} SKU Terisi
              </span>
            </div>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              Harga jual lini bisnis toko grosir (di luar harga grosir retail). Otomatis tampil sebagai kolom <strong>H.Grs</strong> &amp; <strong>GM% Grs</strong> di Target › Target Simulation › Store › Tabel Harga Grosir.
              {store.updatedAtISO && (
                <span className="ml-1.5 font-mono-num text-[11px]">
                  · Update: {new Date(store.updatedAtISO).toLocaleString('id-ID')}
                </span>
              )}
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {canImport && (
            <>
              <div className="inline-flex items-center p-0.5 rounded-xl bg-slate-100 dark:bg-slate-800 text-xs">
                <button
                  type="button"
                  onClick={() => setImportMode('merge')}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
                    importMode === 'merge'
                      ? 'bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-[#F9A602] shadow-xs'
                      : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  Gabung / Update
                </button>
                <button
                  type="button"
                  onClick={() => setImportMode('replace')}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors whitespace-nowrap ${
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
                onClick={handleDownloadTemplate}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>Template H.Grs (.xlsx)</span>
              </button>
            </>
          )}

          {populatedCount > 0 && (
            <button
              type="button"
              onClick={handleExportCurrentData}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export</span>
            </button>
          )}

          {canImport && populatedCount > 0 && (
            confirmClearAll ? (
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl bg-rose-50 dark:bg-rose-950/50 border border-rose-200 dark:border-rose-800 text-xs">
                <span className="text-rose-700 dark:text-rose-300 font-semibold">Hapus semua?</span>
                <button
                  type="button"
                  onClick={() => void handleClearAll()}
                  className="px-2 py-0.5 rounded-lg bg-rose-600 text-white font-bold"
                >
                  Ya
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmClearAll(false)}
                  className="px-2 py-0.5 rounded-lg bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300"
                >
                  Batal
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => setConfirmClearAll(true)}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-rose-200 dark:border-rose-900/60 bg-rose-50/70 hover:bg-rose-100 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-xs font-semibold whitespace-nowrap"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>Kosongkan</span>
              </button>
            )
          )}
        </div>
      </div>

      {/* Upload Dropzone */}
      {canImport && (
        <div
          onClick={() => fileInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            if (!isDragging) setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            const dropped = Array.from(e.dataTransfer.files ?? []);
            if (dropped.length > 0) void processFiles(dropped);
          }}
          className={`border-2 border-dashed rounded-2xl p-5 text-center cursor-pointer transition-colors ${
            isDragging
              ? 'border-[#7A6A22] dark:border-[#F9A602] bg-[#FAF5E4] dark:bg-indigo-950/30'
              : 'border-[#D4CCB0] dark:border-slate-700 hover:border-[#7A6A22] dark:hover:border-[#F9A602] bg-[#FDF9EC]/70 dark:bg-slate-800/30'
          }`}
        >
          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept=".xlsx,.xls,.csv"
            onChange={(e) => {
              const selected = Array.from(e.target.files ?? []);
              if (selected.length > 0) void processFiles(selected);
            }}
            className="hidden"
          />
          <UploadCloud className="w-6 h-6 text-[#7A6A22] dark:text-[#F9A602] mx-auto mb-1.5" />
          <div className="text-xs sm:text-sm font-semibold text-slate-800 dark:text-slate-100">
            {isParsing
              ? 'Membaca file Master Harga Grosir...'
              : 'Klik atau seret file Excel/CSV Template Harga Grosir (.xlsx, .xls, .csv)'}
          </div>
          <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
            Kolom yang dikenali: <strong>Item Code / SKU</strong>, <strong>Item Name</strong>, <strong>Harga Grosir / H.Grs</strong>
          </p>
        </div>
      )}

      {/* Preview Import Panel */}
      {preview && (
        <div className="border border-[#E8E2CC] dark:border-slate-700 rounded-2xl p-4 space-y-3 bg-[#FAF5E4]/60 dark:bg-slate-800/40">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-start gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 mt-0.5 shrink-0" />
              <div>
                <div className="text-sm font-bold text-slate-900 dark:text-white">
                  Pratinjau Import: {preview.fileName}
                </div>
                <div className="text-xs text-slate-600 dark:text-slate-300">
                  {preview.entries.length.toLocaleString('id-ID')} SKU valid ·{' '}
                  {preview.matchedMasterCount.toLocaleString('id-ID')} cocok dengan Master Produk
                </div>
              </div>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setPreview(null)}
                className="px-3 py-1.5 rounded-xl border border-[#D4CCB0] dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={() => void handleApplyImport()}
                className="px-4 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold shadow-xs"
              >
                Terapkan Harga Grosir
              </button>
            </div>
          </div>

          <div className="overflow-x-auto bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-700">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-100 dark:border-slate-800 text-slate-500">
                  <th className="py-2 px-3">Item Code</th>
                  <th className="py-2 px-3">Item Name</th>
                  <th className="py-2 px-3 text-right">Harga Grosir (H.Grs)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {preview.entries.slice(0, 6).map((e) => (
                  <tr key={e.itemCode}>
                    <td className="py-2 px-3 font-mono-num font-semibold">{e.itemCode}</td>
                    <td className="py-2 px-3">{e.itemName || '-'}</td>
                    <td className="py-2 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300">
                      {formatIDR(e.wholesalePrice)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Standardized Excel-Style Filter Bar + Search */}
      <div className="rounded-xl border border-slate-200 dark:border-slate-700 overflow-hidden bg-white dark:bg-slate-900">
        <div className="px-3.5 py-2.5 bg-slate-50 dark:bg-slate-800 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
              <Filter className="w-3 h-3 text-[#5E5CE6]" />
              Filter:
            </span>

            {(
              [
                {
                  key: 'dept' as FilterDim,
                  label: 'Dept',
                  shortLabel: 'Dept',
                  selected: selectedDepts,
                  options: deptOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedDepts(isAll ? [] : vals);
                    setSelectedSubdepts([]);
                    setSelectedCategories([]);
                    setSelectedSubcategories([]);
                    setPage(1);
                  },
                },
                {
                  key: 'subdept' as FilterDim,
                  label: 'Subdept',
                  shortLabel: 'Subdept',
                  selected: selectedSubdepts,
                  options: subdeptOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedSubdepts(isAll ? [] : vals);
                    setSelectedCategories([]);
                    setSelectedSubcategories([]);
                    setPage(1);
                  },
                },
                {
                  key: 'category' as FilterDim,
                  label: 'Category',
                  shortLabel: 'Cat',
                  selected: selectedCategories,
                  options: categoryOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedCategories(isAll ? [] : vals);
                    setSelectedSubcategories([]);
                    setPage(1);
                  },
                },
                {
                  key: 'subcategory' as FilterDim,
                  label: 'Subcategory',
                  shortLabel: 'Subcat',
                  selected: selectedSubcategories,
                  options: subcategoryOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedSubcategories(isAll ? [] : vals);
                    setPage(1);
                  },
                },
                {
                  key: 'status' as FilterDim,
                  label: 'Status H.Grs',
                  shortLabel: 'Status',
                  selected: selectedStatuses,
                  options: statusOptions,
                  formatSingle: (v: string) => (v === 'has-grs' ? 'Ada H.Grs' : 'Belum Ada'),
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedStatuses(isAll ? [] : vals);
                    setPage(1);
                  },
                },
              ] as const
            ).map((f) => {
              const isActive = f.selected.length > 0 || openFilter === f.key;
              return (
                <div key={f.key} className="relative">
                  <button
                    ref={triggerRefs[f.key]}
                    type="button"
                    onClick={() => setOpenFilter((prev) => (prev === f.key ? null : f.key))}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap ${
                      isActive
                        ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                        : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                    }`}
                  >
                    <span>
                      {formatPillLabel(
                        f.label,
                        f.shortLabel,
                        f.selected,
                        'formatSingle' in f ? f.formatSingle : undefined
                      )}
                    </span>
                    <ChevronDown className="w-3 h-3 opacity-70" />
                  </button>

                  {openFilter === f.key && (
                    <ExcelFilterPopover
                      options={f.options}
                      selectedValues={f.selected}
                      emptyMeansAll
                      onApply={(nextVals, isAll) => {
                        f.onApply(nextVals, isAll);
                        setOpenFilter(null);
                      }}
                      onCancel={() => setOpenFilter(null)}
                      searchPlaceholder={`Cari ${f.label}...`}
                      ignoreOutsideRef={triggerRefs[f.key]}
                    />
                  )}
                </div>
              );
            })}

            {hasAnyFilter && (
              <button
                type="button"
                onClick={resetFilters}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
              >
                <RotateCcw className="w-3 h-3" />
                Reset Filter
              </button>
            )}
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => {
                setSearchQuery(e.target.value);
                setPage(1);
              }}
              placeholder="Cari SKU / nama..."
              className="pl-8 pr-7 py-1 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-100 w-44 sm:w-52"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => {
                  setSearchQuery('');
                  setPage(1);
                }}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* Data Table */}
        <div className="overflow-x-auto max-h-[52vh]">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="border-b border-slate-200 dark:border-slate-800 bg-[#FDF9EC]/80 dark:bg-slate-800/80 text-slate-500 dark:text-slate-400">
                <th className="py-2.5 px-3 font-semibold whitespace-nowrap sticky top-0 left-0 z-20 bg-[#FDF9EC] dark:bg-slate-800 min-w-[108px]">
                  Item Code
                </th>
                <th className="py-2.5 px-3 font-semibold whitespace-nowrap sticky top-0 left-[108px] z-20 bg-[#FDF9EC] dark:bg-slate-800 min-w-[210px] border-r border-slate-200 dark:border-slate-700">
                  Item Name
                </th>
                <th className="py-2.5 px-3 font-semibold whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                  Dept / Subcategory
                </th>
                <th className="py-2.5 px-3 font-semibold text-right whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                  HPP
                </th>
                <th className="py-2.5 px-3 font-semibold text-right whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                  H.Jual Retail
                </th>
                <th className="py-2.5 px-3 font-semibold text-right whitespace-nowrap sticky top-0 z-10 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-amber-300">
                  H.Grs (Harga Grosir)
                </th>
                <th className="py-2.5 px-3 font-semibold text-right whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                  GM% Grs
                </th>
                <th className="py-2.5 px-3 font-semibold text-right whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                  Selisih Retail
                </th>
                {canImport && (
                  <th className="py-2.5 px-3 font-semibold text-center whitespace-nowrap sticky top-0 z-10 bg-[#FDF9EC] dark:bg-slate-800">
                    Aksi
                  </th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {pagedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={canImport ? 9 : 8}
                    className="py-8 text-center text-xs text-slate-400"
                  >
                    Tidak ada item yang cocok dengan filter.
                  </td>
                </tr>
              ) : (
                pagedRows.map((row) => {
                  const isEditing = editingCode === row.itemCode;
                  return (
                    <tr
                      key={row.itemCode}
                      className="group hover:bg-[#FAF5E4]/40 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="py-2 px-3 font-mono-num font-semibold text-[#5C4E0E] dark:text-[#F9A602] whitespace-nowrap sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/90">
                        {row.itemCode}
                      </td>
                      <td
                        title={row.itemName}
                        className="py-2 px-3 font-medium text-slate-800 dark:text-slate-100 sticky left-[108px] z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FAF5E4] dark:group-hover:bg-slate-800/90 max-w-[230px] truncate border-r border-slate-100 dark:border-slate-800"
                      >
                        {row.itemName}
                      </td>
                      <td className="py-2 px-3 text-[11px] text-slate-500 dark:text-slate-400 whitespace-nowrap">
                        {row.dept} › {row.subcategory}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-slate-600 dark:text-slate-300 whitespace-nowrap">
                        {row.hpp > 0 ? formatIDR(row.hpp) : '-'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-slate-700 dark:text-slate-200 whitespace-nowrap">
                        {row.retailPrice > 0 ? formatIDR(row.retailPrice) : '-'}
                      </td>
                      <td className="py-1.5 px-3 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/30 dark:bg-slate-800/20">
                        {isEditing ? (
                          <input
                            type="number"
                            autoFocus
                            min={0}
                            value={editingPriceInput}
                            onChange={(e) => setEditingPriceInput(e.target.value)}
                            onBlur={() => void handleCommitInlineEdit(row.itemCode, row.itemName)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                void handleCommitInlineEdit(row.itemCode, row.itemName);
                              } else if (e.key === 'Escape') {
                                setEditingCode(null);
                                setEditingPriceInput('');
                              }
                            }}
                            className="w-28 px-2 py-1 text-right text-xs font-mono-num font-bold rounded-lg border border-[#7A6A22] dark:border-[#F9A602] bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                          />
                        ) : (
                          <button
                            type="button"
                            disabled={!canImport}
                            onClick={() => {
                              setEditingCode(row.itemCode);
                              setEditingPriceInput(row.wholesalePrice > 0 ? String(row.wholesalePrice) : '');
                            }}
                            title={canImport ? 'Klik untuk ubah Harga Grosir secara langsung' : undefined}
                            className={`px-2 py-0.5 rounded-lg font-bold transition-colors ${
                              row.wholesalePrice > 0
                                ? 'text-[#5C4E0E] dark:text-amber-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700'
                                : 'text-slate-400 dark:text-slate-600 hover:bg-slate-100 dark:hover:bg-slate-800 font-normal'
                            }`}
                          >
                            {row.wholesalePrice > 0 ? formatIDR(row.wholesalePrice) : '+ Isi H.Grs'}
                          </button>
                        )}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold whitespace-nowrap">
                        {row.wholesalePrice > 0 ? (
                          <span
                            className={
                              row.gmGrsPct >= 20
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : row.gmGrsPct >= 10
                                  ? 'text-amber-700 dark:text-amber-400'
                                  : 'text-rose-600 dark:text-rose-400'
                            }
                          >
                            {formatPercent(row.gmGrsPct, false, 1)}
                          </span>
                        ) : (
                          <span className="text-slate-300 dark:text-slate-600">-</span>
                        )}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {row.retailDiffPct !== null ? (
                          <span
                            className={
                              row.retailDiffPct >= 0
                                ? 'text-emerald-700 dark:text-emerald-400 font-semibold'
                                : 'text-rose-600 dark:text-rose-400 font-semibold'
                            }
                          >
                            {formatPercent(row.retailDiffPct, true, 1)}
                          </span>
                        ) : (
                          <span className="text-slate-300 dark:text-slate-600">-</span>
                        )}
                      </td>
                      {canImport && (
                        <td className="py-2 px-3 text-center">
                          {row.wholesalePrice > 0 && (
                            <button
                              type="button"
                              title="Hapus H.Grs"
                              onClick={() => void handleDeleteEntry(row.itemCode)}
                              className="p-1 rounded-md text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      <TablePagination
        currentPage={page}
        totalItems={filteredRows.length}
        pageSize={PAGE_SIZE}
        onPageChange={setPage}
        unitLabel="item"
      />
    </div>
  );
};
