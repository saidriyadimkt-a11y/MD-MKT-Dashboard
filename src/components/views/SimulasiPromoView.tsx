import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FolderPlus,
  Plus,
  Save,
  Search,
  Sparkles,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserImportData } from '../../utils/permissionUtils';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  monthYearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import {
  PromoItemHistorySplit,
  SimulasiProgram,
  SimulasiProgramItem,
  SimulasiPromoPeriodData,
  TipePromo,
  buildDefaultPromoPeriodData,
  buildPromoItemHistoryMap,
  buildStoreStockMatrixForProduct,
  computeHistoryMonthSpan,
  computeProgramItemDerived,
  emptyStoreMatrix,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
  loadPromoPeriodData,
  parseExcelObjects,
  parseFlexibleNumber,
  postPromoToSimulasiHarga,
  savePromoPeriodData,
  sumStoreMatrix,
} from '../../utils/promoMerchEngine';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { formatCompactIDR, formatIDR, formatPercent } from '../../utils/formatters';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { globalLoading } from '../../utils/globalLoading';

const TIPE_PROMO_OPTIONS: TipePromo[] = [
  'Diskon Langsung',
  'Buy X Get Y Item Sama',
  'Buy X Get Y Free Item Berbeda',
  'Potongan Rp + Min Qty',
];

function shiftDays(iso: string, delta: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + delta));
  return dt.toISOString().slice(0, 10);
}

function formatIdNumber(val: number): string {
  if (!Number.isFinite(val)) return '0';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(val));
}

function parseIdInputNumber(raw: string): number {
  const cleaned = raw.replace(/%/g, '').trim();
  if (!cleaned) return 0;
  // Indonesian format: dots are thousands separators, comma is decimal separator
  if (cleaned.includes(',')) {
    const normalized = cleaned.replace(/\./g, '').replace(',', '.');
    const n = Number(normalized);
    return Number.isFinite(n) ? n : 0;
  }
  const dots = (cleaned.match(/\./g) || []).length;
  if (dots > 1) {
    const n = Number(cleaned.replace(/\./g, ''));
    return Number.isFinite(n) ? n : 0;
  }
  if (dots === 1) {
    const parts = cleaned.split('.');
    if (parts[1] && parts[1].length === 3 && /^\d+$/.test(parts[0]) && /^\d+$/.test(parts[1])) {
      const n = Number(parts.join(''));
      return Number.isFinite(n) ? n : 0;
    }
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

const PromoNumberInput: React.FC<{
  value: number;
  min?: number;
  onCommit: (val: number) => void;
  className?: string;
}> = ({ value, min = 0, onCommit, className = '' }) => {
  const [isFocused, setIsFocused] = useState(false);
  const [draft, setDraft] = useState('');

  const displayVal = isFocused ? draft : formatIdNumber(value);

  return (
    <input
      type="text"
      inputMode="numeric"
      value={displayVal}
      onFocus={() => {
        setIsFocused(true);
        setDraft(Number.isFinite(value) ? String(Math.round(value)) : '0');
      }}
      onChange={(e) => {
        const next = e.target.value;
        setDraft(next);
        const parsed = Math.round(parseIdInputNumber(next));
        onCommit(Math.max(min, parsed));
      }}
      onBlur={() => {
        setIsFocused(false);
      }}
      className={className}
    />
  );
};

const PromoNullableNumberInput: React.FC<{
  value: number | null;
  min?: number;
  placeholder?: string;
  onCommit: (val: number | null) => void;
  className?: string;
}> = ({ value, min = 0, placeholder = '-', onCommit, className = '' }) => {
  const [isFocused, setIsFocused] = useState(false);
  const [draft, setDraft] = useState('');

  const displayVal = isFocused
    ? draft
    : value !== null && Number.isFinite(value)
      ? formatIdNumber(value)
      : '';

  return (
    <input
      type="text"
      inputMode="numeric"
      value={displayVal}
      placeholder={placeholder}
      onFocus={() => {
        setIsFocused(true);
        setDraft(
          value !== null && Number.isFinite(value)
            ? String(Math.round(value))
            : ''
        );
      }}
      onChange={(e) => {
        const next = e.target.value;
        setDraft(next);
        if (next.trim() === '') {
          onCommit(null);
        } else {
          const parsed = Math.round(parseIdInputNumber(next));
          onCommit(Math.max(min, parsed));
        }
      }}
      onBlur={() => {
        setIsFocused(false);
      }}
      className={className}
    />
  );
};

const FreeItemProductPicker: React.FC<{
  value: string;
  products: Array<{ itemCode: string; sku: string; name: string; costPrice: number }>;
  selectedProduct?: { itemCode: string; name: string };
  onSelect: (itemCode: string) => void;
}> = ({ value, products, selectedProduct, onSelect }) => {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [pos, setPos] = useState<{ top: number; left: number; width: number }>({
    top: 0,
    left: 0,
    width: 300,
  });
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const popoverRef = useRef<HTMLDivElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  const updatePos = useCallback(() => {
    const el = triggerRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const popW = 320;
    const popH = 290;
    const spaceBelow = window.innerHeight - rect.bottom;
    const top = spaceBelow >= popH || spaceBelow >= rect.top ? rect.bottom + 4 : Math.max(8, rect.top - popH - 4);
    const left = Math.max(8, Math.min(rect.left, window.innerWidth - popW - 8));
    setPos({ top, left, width: popW });
  }, []);

  useEffect(() => {
    if (!open) return;
    updatePos();
    const t = window.setTimeout(() => searchInputRef.current?.focus(), 0);
    const onScrollOrResize = () => updatePos();
    const onPointerDown = (e: MouseEvent) => {
      const target = e.target as Node | null;
      if (
        (triggerRef.current && triggerRef.current.contains(target)) ||
        (popoverRef.current && popoverRef.current.contains(target))
      ) {
        return;
      }
      setOpen(false);
      setQuery('');
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setOpen(false);
        setQuery('');
      }
    };
    window.addEventListener('resize', onScrollOrResize);
    window.addEventListener('scroll', onScrollOrResize, true);
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      window.clearTimeout(t);
      window.removeEventListener('resize', onScrollOrResize);
      window.removeEventListener('scroll', onScrollOrResize, true);
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open, updatePos]);

  const matches = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return products.slice(0, 60);
    const out: typeof products = [];
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (
        p.itemCode.toLowerCase().includes(q) ||
        p.sku.toLowerCase().includes(q) ||
        p.name.toLowerCase().includes(q)
      ) {
        out.push(p);
        if (out.length >= 60) break;
      }
    }
    return out;
  }, [products, query]);

  const hasValue = Boolean(value && value.trim());

  return (
    <div className="inline-flex items-center gap-1 max-w-[170px]">
      <button
        ref={triggerRef}
        type="button"
        onClick={() => {
          setQuery('');
          setOpen((v) => !v);
        }}
        title={
          selectedProduct
            ? `${selectedProduct.itemCode} — ${selectedProduct.name}`
            : hasValue
              ? value
              : 'Klik untuk cari & pilih Free Item dari Master Product'
        }
        className={`flex items-center justify-between gap-1.5 w-[148px] px-2 py-0.5 rounded border text-left text-[11px] transition-colors cursor-pointer ${
          hasValue
            ? 'bg-[#FDF9EC] dark:bg-slate-800 border-[#C9BE98] dark:border-amber-600/60 text-[#5C4E0E] dark:text-slate-100 font-semibold'
            : 'bg-white dark:bg-slate-900 border-[#E8E2CC] dark:border-slate-700 text-[#7A6A22]/75 dark:text-slate-400 hover:border-[#7A6A22]'
        }`}
      >
        <span className="truncate font-mono-num">
          {selectedProduct
            ? `${selectedProduct.itemCode} — ${selectedProduct.name}`
            : hasValue
              ? value
              : 'Pilih Free Item...'}
        </span>
        <Search className="w-3 h-3 shrink-0 opacity-70" />
      </button>

      {hasValue && (
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            onSelect('');
          }}
          title="Hapus Free Item"
          className="p-0.5 rounded text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 cursor-pointer shrink-0"
        >
          <X className="w-3 h-3" />
        </button>
      )}

      {open &&
        createPortal(
          <div
            ref={popoverRef}
            style={{ position: 'fixed', top: pos.top, left: pos.left, width: pos.width, zIndex: 9999 }}
            className="bg-white dark:bg-slate-900 rounded-xl border border-[#DDD5B8] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="p-2 border-b border-[#EFE9D4] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-800/80">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  placeholder="Cari SKU / nama item Master Product..."
                  className="w-full pl-8 pr-7 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white focus:outline-none focus:border-[#7A6A22] dark:focus:border-[#F9A602]"
                />
                {query && (
                  <button
                    type="button"
                    onClick={() => setQuery('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    <X className="w-3 h-3" />
                  </button>
                )}
              </div>
            </div>

            <div className="max-h-[225px] overflow-y-auto divide-y divide-[#F5F0DF] dark:divide-slate-800">
              {matches.length === 0 ? (
                <div className="px-3 py-6 text-center text-xs text-[#7A6A22] dark:text-slate-400">
                  Item tidak ditemukan di Master Product.
                </div>
              ) : (
                matches.map((p) => {
                  const isSelected = value.trim().toLowerCase() === p.itemCode.trim().toLowerCase();
                  return (
                    <button
                      key={p.itemCode}
                      type="button"
                      onClick={() => {
                        onSelect(p.itemCode);
                        setOpen(false);
                        setQuery('');
                      }}
                      className={`w-full px-3 py-1.5 text-left transition-colors cursor-pointer flex items-center justify-between gap-2 ${
                        isSelected
                          ? 'bg-[#FAF5E4] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-amber-300 font-bold'
                          : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="text-[11px] font-mono-num font-bold text-[#7A6A22] dark:text-amber-300">
                          {p.itemCode}
                        </div>
                        <div className="text-[11px] truncate">{p.name}</div>
                      </div>
                      <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                        {formatIDR(p.costPrice)}
                      </span>
                    </button>
                  );
                })
              )}
            </div>
          </div>,
          document.body
        )}
    </div>
  );
};

export const SimulasiPromoView: React.FC = () => {
  const {
    products,
    branches,
    transactions,
    dailyStockSnapshots,
    currentUser,
    pushToast,
    dateBounds,
    isTransactionsPartial,
    ensureTransactionRangesLoaded,
  } = useRetailStore();
  const canImport = canUserImportData(currentUser?.permissions);
  const canExport = currentUser?.permissions.canExport ?? false;

  const initialPeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialPeriod.month);
  const [selectedYear, setSelectedYear] = useState<number>(initialPeriod.year);
  const periodKey = formatPeriodKey(selectedYear, selectedMonth);

  const prevGlobalEndRef = useRef<string>(dateBounds.endISO);
  useEffect(() => {
    if (dateBounds.endISO && dateBounds.endISO !== prevGlobalEndRef.current) {
      prevGlobalEndRef.current = dateBounds.endISO;
      const next = resolveActiveYearMonth(dateBounds.endISO);
      setSelectedYear(next.year);
      setSelectedMonth(next.month);
    }
  }, [dateBounds.endISO]);

  const [periodData, setPeriodData] = useState<SimulasiPromoPeriodData>(() =>
    buildDefaultPromoPeriodData(
      periodKey,
      shiftDays(REFERENCE_TODAY_ISO, -29),
      REFERENCE_TODAY_ISO,
      products,
      branches,
      transactions,
      dailyStockSnapshots
    )
  );
  const [isDirty, setIsDirty] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);

  // Program Simulasi Toolbar & Pagination
  const [selectedProgramIds, setSelectedProgramIds] = useState<string[]>([]);
  const [progSearch, setProgSearch] = useState('');
  const [progPage, setProgPage] = useState(1);
  const [progPageSize, setProgPageSize] = useState(25);
  const progFileRef = useRef<HTMLInputElement | null>(null);

  // Modals
  const [showAddProgramModal, setShowAddProgramModal] = useState(false);
  const [newProgName, setNewProgName] = useState('');
  const [newProgIncreasePct, setNewProgIncreasePct] = useState(25);

  const [showAddProgItemModal, setShowAddProgItemModal] = useState(false);
  const [addProgTargetId, setAddProgTargetId] = useState('');
  const [addProgItemCode, setAddProgItemCode] = useState('');
  const [addProgTipe, setAddProgTipe] = useState<TipePromo>('Diskon Langsung');

  const productByCode = useMemo(() => {
    const map = new Map<string, (typeof products)[number]>();
    products.forEach((p) => map.set(p.itemCode.trim().toLowerCase(), p));
    return map;
  }, [products]);

  // Load saved period or build default when periodKey changes
  useEffect(() => {
    let cancelled = false;
    const taskId = globalLoading.start('Memuat Simulasi Promo...', 18, { background: true });
    (async () => {
      try {
        const saved = await loadPromoPeriodData(periodKey);
        if (cancelled) return;
        if (saved) {
          setPeriodData(saved);
          setIsDirty(false);
        } else {
          setPeriodData(
            buildDefaultPromoPeriodData(
              periodKey,
              shiftDays(REFERENCE_TODAY_ISO, -29),
              REFERENCE_TODAY_ISO,
              products,
              branches,
              transactions,
              dailyStockSnapshots
            )
          );
          setIsDirty(false);
        }
        setProgPage(1);
      } finally {
        globalLoading.finish(taskId);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [periodKey, products, branches, transactions, dailyStockSnapshots]);

  const updatePeriodData = useCallback(
    (updater: (prev: SimulasiPromoPeriodData) => SimulasiPromoPeriodData) => {
      setPeriodData((prev) => updater(prev));
      setIsDirty(true);
    },
    []
  );

  // Auto-fetch missing historical transaction ranges from PostgreSQL when partial cache is active
  useEffect(() => {
    if (!isTransactionsPartial) return;
    if (!periodData.historyStartISO || !periodData.historyEndISO) return;
    void ensureTransactionRangesLoaded([
      { start: periodData.historyStartISO, end: periodData.historyEndISO },
    ]);
  }, [
    isTransactionsPartial,
    periodData.historyStartISO,
    periodData.historyEndISO,
    ensureTransactionRangesLoaded,
  ]);

  // Live Master > Sales index split by Same Store vs New Store for the selected history period
  const liveHistoryIndex = useMemo(
    () =>
      buildPromoItemHistoryMap(
        transactions,
        branches,
        periodData.historyStartISO,
        periodData.historyEndISO
      ),
    [transactions, branches, periodData.historyStartISO, periodData.historyEndISO]
  );

  const lookupLiveHistory = useCallback(
    (itemCode: string): PromoItemHistorySplit | undefined => {
      if (transactions.length === 0) return undefined;
      const exact = normalizeItemCodeExact(itemCode);
      const loose = normalizeItemCodeLoose(itemCode);
      const prod = productByCode.get(itemCode.trim().toLowerCase());
      const skuExact = prod?.sku ? normalizeItemCodeExact(prod.sku) : '';
      return (
        liveHistoryIndex.byCode.get(exact) ??
        (skuExact ? liveHistoryIndex.byCode.get(skuExact) : undefined) ??
        (loose ? liveHistoryIndex.byCode.get(loose) : undefined) ?? {
          sameQty: 0,
          newQty: 0,
          totalQty: 0,
          sameNs: 0,
          newNs: 0,
          totalNs: 0,
        }
      );
    },
    [transactions.length, liveHistoryIndex, productByCode]
  );

  const materializePeriodData = useCallback(
    (source: SimulasiPromoPeriodData): SimulasiPromoPeriodData => {
      const progMap = new Map(source.programs.map((p) => [p.id, p]));
      return {
        ...source,
        programItems: source.programItems.map((it) => {
          const liveHist = lookupLiveHistory(it.itemCode);
          const derived = computeProgramItemDerived(
            it,
            progMap.get(it.programId),
            productByCode,
            liveHist
          );
          const hasOverride =
            (it.targetSameQtyOverride !== undefined && it.targetSameQtyOverride !== null) ||
            (it.targetNewQtyOverride !== undefined && it.targetNewQtyOverride !== null) ||
            (it.targetQtyOverride !== undefined && it.targetQtyOverride !== null);
          return {
            ...it,
            historyQty: derived.historyQty,
            historySameQty: derived.historySameQty,
            historyNewQty: derived.historyNewQty,
            historySameNs: derived.historySameNs,
            historyNewNs: derived.historyNewNs,
            targetQtyOverride: hasOverride ? derived.targetQty : null,
          };
        }),
      };
    },
    [lookupLiveHistory, productByCode]
  );

  // Header Actions
  const handleAmbilHistory = async () => {
    const taskId = globalLoading.start('Mengambil History Sales rata-rata per bulan...', 25);
    const monthSpan = computeHistoryMonthSpan(periodData.historyStartISO, periodData.historyEndISO);
    const monthSpanLabel = Number.isInteger(monthSpan)
      ? `${monthSpan} bulan`
      : `${monthSpan.toFixed(1)} bulan`;
    try {
      if (isTransactionsPartial && periodData.historyStartISO && periodData.historyEndISO) {
        await ensureTransactionRangesLoaded([
          { start: periodData.historyStartISO, end: periodData.historyEndISO },
        ]);
      }
      const freshIndex = buildPromoItemHistoryMap(
        transactions,
        branches,
        periodData.historyStartISO,
        periodData.historyEndISO
      );
      updatePeriodData((prev) => {
        const nextProgItems = prev.programItems.map((it) => {
          const exact = normalizeItemCodeExact(it.itemCode);
          const loose = normalizeItemCodeLoose(it.itemCode);
          const prod = productByCode.get(it.itemCode.trim().toLowerCase());
          const skuExact = prod?.sku ? normalizeItemCodeExact(prod.sku) : '';
          const hist =
            freshIndex.byCode.get(exact) ??
            (skuExact ? freshIndex.byCode.get(skuExact) : undefined) ??
            (loose ? freshIndex.byCode.get(loose) : undefined);
          const stockMat = prod
            ? buildStoreStockMatrixForProduct(prod, branches, dailyStockSnapshots)
            : null;
          return {
            ...it,
            historySameQty: hist?.sameQty ?? 0,
            historyNewQty: hist?.newQty ?? 0,
            historyQty: hist?.totalQty ?? 0,
            historySameNs: hist?.sameNs ?? 0,
            historyNewNs: hist?.newNs ?? 0,
            stockToko: stockMat ? sumStoreMatrix(stockMat) - stockMat.DC : it.stockToko,
            stockDc: stockMat ? stockMat.DC : it.stockDc,
          };
        });

        return { ...prev, programItems: nextProgItems };
      });
      pushToast(
        `History Sales rata-rata/bulan (${monthSpanLabel}: ${periodData.historyStartISO} s.d. ${periodData.historyEndISO}) & Stok berhasil ditarik.`,
        'success'
      );
    } finally {
      globalLoading.finish(taskId);
    }
  };

  const handleSavePeriod = async () => {
    setIsSyncing(true);
    try {
      await globalLoading.track('Menyimpan Simulasi Promo...', async () => {
        const materialized = materializePeriodData(periodData);
        await savePromoPeriodData(materialized);
        setPeriodData(materialized);
        setIsDirty(false);
        pushToast(`Data Promosi ${formatPeriodLabel(periodKey)} berhasil disimpan.`, 'success');
      });
    } finally {
      setIsSyncing(false);
    }
  };

  const handlePostingPromo = async () => {
    setIsSyncing(true);
    try {
      await globalLoading.track('Posting Program Promo...', async () => {
        const materialized = materializePeriodData(periodData);
        const res = await postPromoToSimulasiHarga(materialized, products, transactions);
        setPeriodData({
          ...materialized,
          status: 'POSTED',
          postedAtISO: new Date().toISOString(),
        });
        setIsDirty(false);
        pushToast(
          `✓ Program Promo ${formatPeriodLabel(periodKey)} di-POSTING. ${res.syncedItemsCount} item promo tersinkron ke Simulasi Harga & Target Planning.`,
          'success'
        );
      });
    } finally {
      setIsSyncing(false);
    }
  };

  // ==================== SIMULASI PROGRAM PROMO DERIVED ====================

  const programMap = useMemo(
    () => new Map(periodData.programs.map((p) => [p.id, p])),
    [periodData.programs]
  );

  const progComputed = useMemo(() => {
    return periodData.programItems.map((item) => ({
      item,
      derived: computeProgramItemDerived(
        item,
        programMap.get(item.programId),
        productByCode,
        lookupLiveHistory(item.itemCode)
      ),
    }));
  }, [periodData.programItems, programMap, productByCode, lookupLiveHistory]);

  const filteredProgItems = useMemo(() => {
    const q = progSearch.trim().toLowerCase();
    return progComputed.filter(({ item, derived }) => {
      if (selectedProgramIds.length > 0 && !selectedProgramIds.includes(item.programId)) return false;
      if (q) {
        const hit =
          derived.namaProgram.toLowerCase().includes(q) ||
          item.itemCode.toLowerCase().includes(q) ||
          item.itemName.toLowerCase().includes(q) ||
          item.tipePromo.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [progComputed, selectedProgramIds, progSearch]);

  const pagedProgItems = useMemo(() => {
    const start = (progPage - 1) * progPageSize;
    return filteredProgItems.slice(start, start + progPageSize);
  }, [filteredProgItems, progPage, progPageSize]);

  const progKpis = useMemo(() => {
    let totalTargetNs = 0;
    let totalTargetDpp = 0;
    let totalTargetGp = 0;
    let totalPromoCost = 0;
    progComputed.forEach(({ derived }) => {
      totalTargetNs += derived.targetNs;
      totalTargetDpp += derived.targetDpp;
      totalTargetGp += derived.targetGp;
      totalPromoCost += derived.promoCost;
    });
    return {
      totalProgram: periodData.programs.length,
      totalItem: periodData.programItems.length,
      totalTargetNs,
      totalPromoCost,
      gmProgramPct: totalTargetDpp > 0 ? (totalTargetGp / totalTargetDpp) * 100 : 0,
    };
  }, [periodData.programs.length, periodData.programItems.length, progComputed]);

  const handleAddProgramSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newProgName.trim()) return;
    const newProg: SimulasiProgram = {
      id: `prg-${Date.now()}`,
      namaProgram: newProgName.trim(),
      estKenaikanPct: newProgIncreasePct,
    };
    updatePeriodData((prev) => ({
      ...prev,
      programs: [...prev.programs, newProg],
    }));
    setSelectedProgramIds([newProg.id]);
    setNewProgName('');
    setShowAddProgramModal(false);
    pushToast(`Program "${newProg.namaProgram}" ditambahkan.`, 'success');
  };

  const handleAddProgItemSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const progId =
      addProgTargetId ||
      (selectedProgramIds.length === 1 ? selectedProgramIds[0] : periodData.programs[0]?.id);
    if (!progId) {
      pushToast('Buat program terlebih dahulu via tombol + Program.', 'warning');
      return;
    }
    const prod = productByCode.get(addProgItemCode.trim().toLowerCase()) ?? products[0];
    if (!prod) return;
    const stockMat = buildStoreStockMatrixForProduct(prod, branches, dailyStockSnapshots);
    const liveHist = lookupLiveHistory(prod.itemCode);
    const newItem: SimulasiProgramItem = {
      id: `pitm-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
      programId: progId,
      itemCode: prod.itemCode,
      itemName: prod.name,
      tipePromo: addProgTipe,
      buyQty: addProgTipe.startsWith('Buy X Get Y') ? 2 : 1,
      getQty: addProgTipe.startsWith('Buy X Get Y') ? 1 : 0,
      freeItemCode: addProgTipe === 'Buy X Get Y Free Item Berbeda' ? prod.itemCode : '',
      minQty: addProgTipe === 'Potongan Rp + Min Qty' ? 2 : 1,
      potPerUnit: addProgTipe === 'Potongan Rp + Min Qty' ? 2500 : 0,
      hpp: prod.costPrice,
      price: prod.sellPrice,
      diskonRp: addProgTipe === 'Diskon Langsung' ? Math.round((prod.sellPrice * 0.1) / 500) * 500 : 0,
      stockToko: sumStoreMatrix(stockMat) - stockMat.DC,
      stockDc: stockMat.DC,
      historyQty: liveHist?.totalQty ?? 0,
      historySameQty: liveHist?.sameQty ?? 0,
      historyNewQty: liveHist?.newQty ?? 0,
      historySameNs: liveHist?.sameNs ?? 0,
      historyNewNs: liveHist?.newNs ?? 0,
      targetQtyOverride: null,
      targetSameQtyOverride: null,
      targetNewQtyOverride: null,
    };
    updatePeriodData((prev) => ({
      ...prev,
      programItems: [newItem, ...prev.programItems],
    }));
    setShowAddProgItemModal(false);
    pushToast(`Item ${prod.itemCode} ditambahkan ke Program.`, 'success');
  };

  const handleImportProgramExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }
      const pickCol = (row: Record<string, unknown>, patterns: RegExp[]): unknown => {
        const entries = Object.entries(row);
        for (let p = 0; p < patterns.length; p++) {
          const rx = patterns[p];
          for (let e = 0; e < entries.length; e++) {
            const normKey = entries[e][0]
              .replace(/[\r\n\t]+/g, ' ')
              .replace(/\s+/g, ' ')
              .trim()
              .toLowerCase();
            if (rx.test(normKey)) {
              return entries[e][1];
            }
          }
        }
        return undefined;
      };

      const isNonEmptyCell = (v: unknown) =>
        v !== undefined && v !== null && String(v).trim() !== '' && String(v).trim() !== '-';

      updatePeriodData((prev) => {
        const nextPrograms = [...prev.programs];
        const progByName = new Map(nextPrograms.map((p) => [p.namaProgram.toLowerCase(), p]));
        const nextItems = [...prev.programItems];

        rawRows.forEach((r, idx) => {
          const progName = String(
            pickCol(r, [/^nama\s*program$/, /^program$/]) ?? 'Program Import'
          ).trim();
          const estPct = parseFlexibleNumber(
            pickCol(r, [/^est\.?\s*kenaikan/]) ?? 0
          );
          let prog = progByName.get(progName.toLowerCase());
          if (!prog) {
            prog = { id: `prg-imp-${Date.now()}-${idx}`, namaProgram: progName, estKenaikanPct: estPct };
            nextPrograms.push(prog);
            progByName.set(progName.toLowerCase(), prog);
          }
          const code = String(
            pickCol(r, [/^sku$/, /^item\s*code$/, /^kode\s*item$/]) ?? ''
          ).trim();
          const prod = productByCode.get(code.toLowerCase());
          const tipeRaw = String(
            pickCol(r, [/^tipe\s*promo$/, /^mekanisme/]) ?? 'Diskon Langsung'
          ).trim();
          const tipePromo: TipePromo = TIPE_PROMO_OPTIONS.includes(tipeRaw as TipePromo)
            ? (tipeRaw as TipePromo)
            : 'Diskon Langsung';
          const stockMat = prod
            ? buildStoreStockMatrixForProduct(prod, branches, dailyStockSnapshots)
            : emptyStoreMatrix();
          const liveHist = lookupLiveHistory(code);

          // Match wrapped/multi-line headers such as "Target Qty\nSame Str." and "Target Qty\nNew Str."
          const rawTargetSame = pickCol(r, [
            /target.*same\s*st(r|ore)?/,
            /^same\s*st(r|ore)?\s*target/,
          ]);
          const rawTargetNew = pickCol(r, [
            /target.*new\s*st(r|ore)?/,
            /^new\s*st(r|ore)?\s*target/,
          ]);
          const targetSameQtyOverride = isNonEmptyCell(rawTargetSame)
            ? parseFlexibleNumber(rawTargetSame)
            : null;
          const targetNewQtyOverride = isNonEmptyCell(rawTargetNew)
            ? parseFlexibleNumber(rawTargetNew)
            : null;
          const rawTargetTotal = pickCol(r, [
            /^target\s*(sale\s*)?qty\s*total$/,
            /^target\s*(sale\s*)?qty(\s*promo)?$/,
          ]);
          const targetQtyOverride =
            targetSameQtyOverride !== null || targetNewQtyOverride !== null
              ? (targetSameQtyOverride ?? 0) + (targetNewQtyOverride ?? 0)
              : isNonEmptyCell(rawTargetTotal)
                ? parseFlexibleNumber(rawTargetTotal)
                : null;

          const itemNameRaw = pickCol(r, [/^item\s*name$/, /^nama\s*item$/, /^nama\s*produk$/]);
          const rawBuyQty = pickCol(r, [/^buy\s*qty$/]);
          const rawGetQty = pickCol(r, [/^get\s*qty$/]);
          const rawFreeItem = pickCol(r, [/^free\s*item/]);
          const rawMinQty = pickCol(r, [/^min\s*qty$/]);
          const rawPotUnit = pickCol(r, [/^pot\s*\/?\s*unit$/, /^potongan/]);
          const rawHpp = pickCol(r, [/^hpp$/, /^cogs$/, /^harga\s*beli$/]);
          const rawPrice = pickCol(r, [/^price$/, /^harga\s*jual$/, /^h\.?\s*jual$/]);
          const rawDiskon = pickCol(r, [/^diskon(\s*rp)?$/]);
          const rawStokToko = pickCol(r, [/^stok\s*toko$/]);
          const rawStokDc = pickCol(r, [/^stok\s*dc$/]);
          const rawHistSame = pickCol(r, [/history.*qty.*same\s*st(r|ore)?/]);
          const rawHistNew = pickCol(r, [/history.*qty.*new\s*st(r|ore)?/]);
          const rawHistTotal = pickCol(r, [/^history\s*qty(\s*total)?$/]);

          nextItems.push({
            id: `pitm-imp-${Date.now()}-${idx}`,
            programId: prog.id,
            itemCode: code || `IMP-${idx + 1}`,
            itemName: String(itemNameRaw ?? prod?.name ?? code).trim(),
            tipePromo,
            buyQty: parseFlexibleNumber(rawBuyQty) || 1,
            getQty: parseFlexibleNumber(rawGetQty) || 0,
            freeItemCode: String(rawFreeItem ?? '').trim(),
            minQty: parseFlexibleNumber(rawMinQty) || 1,
            potPerUnit: parseFlexibleNumber(rawPotUnit),
            hpp: parseFlexibleNumber(rawHpp) || prod?.costPrice || 0,
            price: parseFlexibleNumber(rawPrice) || prod?.sellPrice || 0,
            diskonRp: parseFlexibleNumber(rawDiskon),
            stockToko: parseFlexibleNumber(rawStokToko) || sumStoreMatrix(stockMat) - stockMat.DC,
            stockDc: parseFlexibleNumber(rawStokDc) || stockMat.DC,
            historyQty: liveHist?.totalQty ?? parseFlexibleNumber(rawHistTotal),
            historySameQty: liveHist?.sameQty ?? parseFlexibleNumber(rawHistSame),
            historyNewQty: liveHist?.newQty ?? parseFlexibleNumber(rawHistNew),
            historySameNs: liveHist?.sameNs,
            historyNewNs: liveHist?.newNs,
            targetQtyOverride,
            targetSameQtyOverride,
            targetNewQtyOverride,
          });
        });

        return { ...prev, programs: nextPrograms, programItems: nextItems };
      });
      pushToast(`${rawRows.length} item program berhasil di-import.`, 'success');
    } catch (err) {
      pushToast(
        `Gagal import Excel: ${err instanceof Error ? err.message : 'Format salah'}`,
        'warning'
      );
    }
  };

  const handleDownloadPromoTemplate = () => {
    const p1 = products[0];
    const p2 = products[1] ?? products[0];
    const sampleRows = [
      {
        'Nama Program': 'Promo Payday Spesial',
        'Est. Kenaikan %': 25,
        SKU: p1?.itemCode ?? '1006178',
        'Item Name': p1?.name ?? 'CONTOH ITEM PROMO 1',
        'Tipe Promo': 'Diskon Langsung',
        'Buy Qty': 1,
        'Get Qty': 0,
        'Free Item': '',
        'Min Qty': 1,
        'Pot/Unit': 0,
        HPP: p1?.costPrice ?? 50000,
        Price: p1?.sellPrice ?? 80000,
        Diskon: 5000,
        'Target Qty Same Str.': '',
        'Target Qty New Str.': '',
      },
      {
        'Nama Program': 'Promo Tebus / Free Item',
        'Est. Kenaikan %': 30,
        SKU: p2?.itemCode ?? '2202156',
        'Item Name': p2?.name ?? 'CONTOH ITEM PROMO 2',
        'Tipe Promo': 'Buy X Get Y Free Item Berbeda',
        'Buy Qty': 2,
        'Get Qty': 1,
        'Free Item': p1?.itemCode ?? 'FREE-ITEM-01',
        'Min Qty': 2,
        'Pot/Unit': 0,
        HPP: p2?.costPrice ?? 45000,
        Price: p2?.sellPrice ?? 75000,
        Diskon: 0,
        'Target Qty Same Str.': '',
        'Target Qty New Str.': '',
      },
    ];
    void exportWorkbookXLSX(`Template_Import_Program_Promo_${periodKey}.xlsx`, [
      { name: 'Template Program Promo', rows: sampleRows },
    ]);
    pushToast('Template Excel Import Program Promo berhasil diunduh.', 'success');
  };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Title Header */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 sm:px-5 py-3.5 shadow-xs">
        <div className="flex items-center gap-2.5 flex-wrap">
          <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Simulasi Program Promo
          </h1>
          <span
            className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold uppercase tracking-wide ${
              periodData.status === 'POSTED'
                ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-800 dark:text-amber-300'
            }`}
          >
            {periodData.status === 'POSTED' ? '✓ POSTED' : 'DRAFT'}
          </span>
          {isDirty && (
            <span className="text-[11px] font-medium text-amber-700 dark:text-amber-400">
              • Perubahan belum disimpan
            </span>
          )}
        </div>
      </div>

      {/* ==================== SIMULASI PROGRAM PROMO ==================== */}
      <div className="space-y-4">
          {/* Unified Action Bar: Left = Posting/Import/Export/Hapus ALL · Far Right = History Sales, Periode (Bulan-Tahun), Refresh, Simpan */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={handlePostingPromo}
                disabled={isSyncing || periodData.programItems.length === 0}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-xs transition-colors disabled:opacity-50"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                Posting
              </button>

              {canImport && (
                <>
                  <input
                    ref={progFileRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) void handleImportProgramExcel(f);
                      e.target.value = '';
                    }}
                  />
                  <button
                    type="button"
                    onClick={() => progFileRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 cursor-pointer"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    Import
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadPromoTemplate}
                    title="Unduh template Excel untuk import Program Promo"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 cursor-pointer"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    Template
                  </button>
                </>
              )}

              {canExport && (
                <button
                  type="button"
                  onClick={() =>
                    void exportWorkbookXLSX(`Simulasi_Program_Promo_${periodKey}.xlsx`, [
                      {
                        name: 'Program Promo',
                        rows: filteredProgItems.map(({ item, derived }, idx) => ({
                          No: idx + 1,
                          'Nama Program': derived.namaProgram,
                          'Est. Kenaikan %': derived.estKenaikanPct,
                          SKU: item.itemCode,
                          'Item Name': item.itemName,
                          'Tipe Promo': item.tipePromo,
                          'Buy Qty': item.buyQty,
                          'Get Qty': item.getQty,
                          'Free Item': item.freeItemCode,
                          'Min Qty': item.minQty,
                          'Pot/Unit': item.potPerUnit,
                          HPP: item.hpp,
                          Price: item.price,
                          Diskon: item.diskonRp,
                          'Fix Price': derived.fixPrice,
                          'GM% Normal': Number(derived.gmNormalPct.toFixed(2)),
                          'GM% Promo': Number(derived.gmPromoUnitPct.toFixed(2)),
                          'History Qty Same Str.': derived.historySameQty,
                          'History Qty New Str.': derived.historyNewQty,
                          'History Qty Total': derived.historyQty,
                          'Target Qty Same Str.': derived.targetSameQty,
                          'Target Qty New Str.': derived.targetNewQty,
                          'Target Qty Total': derived.targetQty,
                          'Growth Qty %': Number(derived.qtyGrowthPct.toFixed(2)),
                          'History NS Same Str.': Math.round(derived.historySameNs),
                          'History NS New Str.': Math.round(derived.historyNewNs),
                          'History NS Total': Math.round(derived.historyNs),
                          'Target NS Same Str.': Math.round(derived.targetSameNs),
                          'Target NS New Str.': Math.round(derived.targetNewNs),
                          'Target NS Total': Math.round(derived.targetNs),
                          'Growth NS %': Number(derived.nsGrowthPct.toFixed(2)),
                          'Promo Cost': Math.round(derived.promoCost),
                          'Target GP': Math.round(derived.targetGp),
                          'GM% Program': Number(derived.gmProgramPct.toFixed(2)),
                        })),
                      },
                    ])
                  }
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#7A6A22] dark:text-slate-300"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export
                </button>
              )}

              <button
                type="button"
                onClick={() => {
                  updatePeriodData((prev) => ({
                    ...prev,
                    programs: [],
                    programItems: [],
                    status: 'DRAFT',
                  }));
                  pushToast('Semua program promo dikosongkan.', 'info');
                }}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-rose-200 dark:border-rose-900/60 bg-rose-50/70 hover:bg-rose-100 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-xs font-medium"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Hapus ALL
              </button>
            </div>

            {/* Far Right Controls: History Sales + Ambil History, Periode (Bulan-Tahun 1 kolom), Refresh, Simpan */}
            <div className="flex flex-wrap items-center gap-1.5 ml-auto">
              <SingleCalendarRangePicker
                startDate={periodData.historyStartISO}
                endDate={periodData.historyEndISO}
                onChangeRange={(s, e) =>
                  updatePeriodData((prev) => ({ ...prev, historyStartISO: s, historyEndISO: e }))
                }
                buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-100 font-mono-num text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              />
              <button
                type="button"
                onClick={handleAmbilHistory}
                title="Ambil History Sales rata-rata per bulan dari rentang tanggal yang dipilih"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-slate-700 dark:hover:bg-slate-600 text-[#5C4E0E] dark:text-white text-[11px] font-semibold transition-colors whitespace-nowrap"
              >
                <Sparkles className="w-3 h-3" />
                History Sales
              </button>

              {(() => {
                const { startDate, endDate } = monthYearToRangeISO(selectedYear, selectedMonth);
                return (
                  <SingleCalendarRangePicker
                    startDate={startDate}
                    endDate={endDate}
                    displayLabel={formatPeriodLabel(periodKey)}
                    onChangeRange={(_, endISO) => {
                      const { year, month } = extractYearMonthFromISO(endISO);
                      setSelectedYear(year);
                      setSelectedMonth(month);
                    }}
                    buttonClassName="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                  />
                );
              })()}

              <TableRefreshButton size="xs" />

              <button
                type="button"
                onClick={handleSavePeriod}
                disabled={isSyncing}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-[11px] font-semibold transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <Save className="w-3 h-3" />
                Simpan
              </button>
            </div>
          </div>

          {/* 5 KPI Cards */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
            {[
              { label: 'Total Program', val: progKpis.totalProgram.toLocaleString('id-ID') },
              { label: 'Total Item', val: progKpis.totalItem.toLocaleString('id-ID') },
              {
                label: 'Total Target Net Sales Promo',
                val: formatCompactIDR(progKpis.totalTargetNs),
                sub: formatIDR(progKpis.totalTargetNs),
              },
              {
                label: 'Total Promo Cost',
                val: formatCompactIDR(progKpis.totalPromoCost),
                sub: formatIDR(progKpis.totalPromoCost),
              },
              {
                label: 'GM% Program',
                val: formatPercent(progKpis.gmProgramPct, false, 2),
                accent:
                  progKpis.gmProgramPct >= 20
                    ? 'text-emerald-700 dark:text-emerald-400'
                    : 'text-rose-600 dark:text-rose-400',
              },
            ].map((k) => (
              <div
                key={k.label}
                className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 shadow-2xs"
              >
                <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                  {k.label}
                </div>
                <div
                  className={`mt-1 text-lg font-bold font-mono-num ${
                    k.accent || 'text-[#5C4E0E] dark:text-white'
                  }`}
                >
                  {k.val}
                </div>
                {k.sub && (
                  <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 mt-0.5 truncate">
                    {k.sub}
                  </div>
                )}
              </div>
            ))}
          </div>

          {/* Table Detail Program & Product */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
            {/* Table Toolbar */}
            <div className="flex flex-wrap items-center justify-between gap-2.5">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowAddProgramModal(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-[#5C4E0E] dark:text-white text-xs font-semibold"
                >
                  <FolderPlus className="w-3.5 h-3.5" />
                  + Program
                </button>

                <ExcelColumnFilter
                  variant="pill"
                  label={`Program (${periodData.programs.length})`}
                  shortLabel="Program"
                  options={periodData.programs.map((p) => ({
                    value: p.id,
                    label: `${p.namaProgram} (${formatPercent(p.estKenaikanPct, true, 2)})`,
                  }))}
                  selectedValues={selectedProgramIds}
                  onApply={(vals, isAll) => {
                    setSelectedProgramIds(isAll ? [] : vals);
                    setProgPage(1);
                  }}
                />

                <button
                  type="button"
                  onClick={() => {
                    setAddProgTargetId(
                      selectedProgramIds.length === 1
                        ? selectedProgramIds[0]
                        : periodData.programs[0]?.id ?? ''
                    );
                    setAddProgItemCode(products[0]?.itemCode ?? '');
                    setShowAddProgItemModal(true);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
                >
                  <Plus className="w-3.5 h-3.5" />
                  + Item
                </button>
              </div>

              <div className="relative">
                <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={progSearch}
                  onChange={(e) => {
                    setProgSearch(e.target.value);
                    setProgPage(1);
                  }}
                  placeholder="Cari program / item..."
                  className="pl-8 pr-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 w-52"
                />
              </div>
            </div>

            {/* Table — Sticky 3-row header + Freeze 4 left columns */}
            <div className="overflow-auto max-h-[60vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-full text-[11px] border-separate border-spacing-0">
                <thead>
                  {/* Header Row 1 */}
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                    <th
                      rowSpan={3}
                      className="sticky top-0 left-0 z-30 w-[40px] min-w-[40px] max-w-[40px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-center"
                    >
                      No
                    </th>
                    <th
                      rowSpan={3}
                      className="sticky top-0 left-[40px] z-30 w-[150px] min-w-[150px] max-w-[150px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-left"
                    >
                      Nama Program
                    </th>
                    <th
                      rowSpan={3}
                      className="sticky top-0 left-[190px] z-30 w-[90px] min-w-[90px] max-w-[90px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-left"
                    >
                      SKU
                    </th>
                    <th
                      rowSpan={3}
                      className="sticky top-0 left-[280px] z-30 w-[180px] min-w-[180px] max-w-[180px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-left shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]"
                    >
                      Item Name
                    </th>
                    <th
                      colSpan={6}
                      className="sticky top-0 z-20 h-[28px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      MEKANISME PROMO
                    </th>
                    <th
                      colSpan={4}
                      className="sticky top-0 z-20 h-[28px] bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      PRICE
                    </th>
                    <th
                      colSpan={2}
                      className="sticky top-0 z-20 h-[28px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      GM%
                    </th>
                    <th
                      colSpan={2}
                      className="sticky top-0 z-20 h-[28px] bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      STOCK
                    </th>
                    <th
                      colSpan={7}
                      className="sticky top-0 z-20 h-[28px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      TARGET SALE QTY PROMO
                    </th>
                    <th
                      colSpan={7}
                      className="sticky top-0 z-20 h-[28px] bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      NS PROMO
                    </th>
                    <th
                      colSpan={3}
                      className="sticky top-0 z-20 h-[28px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      PROGRAM PROFIT
                    </th>
                    <th
                      rowSpan={3}
                      className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-center"
                    >
                      Aksi
                    </th>
                  </tr>

                  {/* Header Row 2 */}
                  <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
                    {[
                      'Tipe Promo',
                      'Buy Qty',
                      'Get Qty',
                      'Free Item',
                      'Min Qty',
                      'Pot/Unit',
                      'HPP',
                      'Price',
                      'Diskon',
                      'Fix Price',
                      'Normal',
                      'Promo',
                      'Toko',
                      'DC',
                    ].map((h) => (
                      <th
                        key={h}
                        rowSpan={2}
                        className="sticky top-[28px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                      >
                        {h}
                      </th>
                    ))}

                    {/* TARGET SALE QTY PROMO sub-groups */}
                    <th
                      colSpan={3}
                      className="sticky top-[28px] z-20 h-[26px] bg-[#F5EED6] dark:bg-slate-800/95 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      History
                    </th>
                    <th
                      colSpan={3}
                      className="sticky top-[28px] z-20 h-[26px] bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      Target
                    </th>
                    <th
                      rowSpan={2}
                      className="sticky top-[28px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                    >
                      Growth
                    </th>

                    {/* NS PROMO sub-groups */}
                    <th
                      colSpan={3}
                      className="sticky top-[28px] z-20 h-[26px] bg-[#F5EED6] dark:bg-slate-800/95 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      History
                    </th>
                    <th
                      colSpan={3}
                      className="sticky top-[28px] z-20 h-[26px] bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1 text-center whitespace-nowrap"
                    >
                      Target
                    </th>
                    <th
                      rowSpan={2}
                      className="sticky top-[28px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                    >
                      Growth
                    </th>

                    {/* PROGRAM PROFIT columns */}
                    {['Promo Cost', 'Target GP', 'GM% Program'].map((h) => (
                      <th
                        key={h}
                        rowSpan={2}
                        className="sticky top-[28px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap"
                      >
                        {h}
                      </th>
                    ))}
                  </tr>

                  {/* Header Row 3 — Same Str., New Str., Total sub-columns */}
                  <tr className="bg-[#FDF9EC] dark:bg-slate-800/90 text-[#7A6A22] dark:text-slate-300 font-semibold text-[10px]">
                    {[
                      'qty-hist-same',
                      'qty-hist-new',
                      'qty-hist-total',
                      'qty-tgt-same',
                      'qty-tgt-new',
                      'qty-tgt-total',
                      'ns-hist-same',
                      'ns-hist-new',
                      'ns-hist-total',
                      'ns-tgt-same',
                      'ns-tgt-new',
                      'ns-tgt-total',
                    ].map((colKey) => {
                      const label = colKey.endsWith('-same')
                        ? 'Same Str.'
                        : colKey.endsWith('-new')
                          ? 'New Str.'
                          : 'Total';
                      const isTotal = colKey.endsWith('-total');
                      return (
                        <th
                          key={colKey}
                          className={`sticky top-[54px] z-20 h-[26px] bg-[#FDF9EC] dark:bg-slate-800/95 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1 text-right whitespace-nowrap ${
                            isTotal ? 'text-[#5C4E0E] dark:text-white font-bold' : ''
                          }`}
                        >
                          {label}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {pagedProgItems.length === 0 ? (
                    <tr>
                      <td
                        colSpan={36}
                        className="py-10 text-center text-[#7A6A22] dark:text-slate-400"
                      >
                        Belum ada item program. Klik <strong>+ Program</strong> dan <strong>+ Item</strong> atau <strong>Import</strong> untuk menambahkan.
                      </td>
                    </tr>
                  ) : (
                    pagedProgItems.map(({ item, derived }, idx) => {
                      const rowNum = (progPage - 1) * progPageSize + idx + 1;
                      const updateItem = (patch: Partial<SimulasiProgramItem>) => {
                        updatePeriodData((prev) => ({
                          ...prev,
                          programItems: prev.programItems.map((it) =>
                            it.id === item.id ? { ...it, ...patch } : it
                          ),
                        }));
                      };
                      return (
                        <tr
                          key={item.id}
                          className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60"
                        >
                          <td className="sticky left-0 z-10 w-[40px] min-w-[40px] max-w-[40px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-center font-mono-num">
                            {rowNum}
                          </td>
                          <td
                            title={derived.namaProgram}
                            className="sticky left-[40px] z-10 w-[150px] min-w-[150px] max-w-[150px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-semibold text-[#5C4E0E] dark:text-white truncate"
                          >
                            {derived.namaProgram}
                          </td>
                          <td className="sticky left-[190px] z-10 w-[90px] min-w-[90px] max-w-[90px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 font-mono-num">
                            {item.itemCode}
                          </td>
                          <td
                            title={item.itemName}
                            className="sticky left-[280px] z-10 w-[180px] min-w-[180px] max-w-[180px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 truncate shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
                          >
                            {item.itemName}
                          </td>

                          {/* MEKANISME PROMO */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1.5 py-1">
                            <select
                              value={item.tipePromo}
                              onChange={(e) =>
                                updateItem({ tipePromo: e.target.value as TipePromo })
                              }
                              className="bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1.5 py-0.5 text-[11px] max-w-[165px]"
                            >
                              {TIPE_PROMO_OPTIONS.map((t) => (
                                <option key={t} value={t}>
                                  {t}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNumberInput
                              value={item.buyQty}
                              min={1}
                              onCommit={(val) => updateItem({ buyQty: val })}
                              className="w-12 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1 py-0.5"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNumberInput
                              value={item.getQty}
                              min={0}
                              onCommit={(val) => updateItem({ getQty: val })}
                              className="w-12 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1 py-0.5"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1">
                            <FreeItemProductPicker
                              value={item.freeItemCode}
                              products={products}
                              selectedProduct={
                                item.freeItemCode
                                  ? productByCode.get(item.freeItemCode.trim().toLowerCase())
                                  : undefined
                              }
                              onSelect={(itemCode) => updateItem({ freeItemCode: itemCode })}
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNumberInput
                              value={item.minQty}
                              min={1}
                              onCommit={(val) => updateItem({ minQty: val })}
                              className="w-12 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1 py-0.5"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNumberInput
                              value={item.potPerUnit}
                              min={0}
                              onCommit={(val) => updateItem({ potPerUnit: val })}
                              className="w-20 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1 py-0.5"
                            />
                          </td>

                          {/* PRICE */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(item.hpp)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(item.price)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNumberInput
                              value={item.diskonRp}
                              min={0}
                              onCommit={(val) => updateItem({ diskonRp: val })}
                              className="w-20 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1.5 py-0.5"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                            {formatIDR(derived.fixPrice)}
                          </td>

                          {/* GM% (2 angka di belakang koma) */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatPercent(derived.gmNormalPct, false, 2)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            <span
                              className={`inline-block px-1.5 py-0.5 rounded font-bold ${
                                derived.gmPromoUnitPct >= 20
                                  ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                                  : 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300'
                              }`}
                            >
                              {formatPercent(derived.gmPromoUnitPct, false, 2)}
                            </span>
                          </td>

                          {/* STOCK */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                            {formatIdNumber(item.stockToko)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                            {formatIdNumber(item.stockDc)}
                          </td>

                          {/* TARGET SALE QTY PROMO — History (Same Str., New Str., Total) & Target (Same Str., New Str., Total) & Growth */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                            {formatIdNumber(derived.historySameQty)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num">
                            {formatIdNumber(derived.historyNewQty)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                            {formatIdNumber(derived.historyQty)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNullableNumberInput
                              value={
                                item.targetSameQtyOverride !== undefined &&
                                item.targetSameQtyOverride !== null
                                  ? item.targetSameQtyOverride
                                  : item.targetQtyOverride !== undefined &&
                                      item.targetQtyOverride !== null
                                    ? derived.targetSameQty
                                    : null
                              }
                              min={0}
                              onCommit={(nextSame) => {
                                const curNew =
                                  item.targetNewQtyOverride !== undefined &&
                                  item.targetNewQtyOverride !== null
                                    ? item.targetNewQtyOverride
                                    : null;
                                updateItem({
                                  targetSameQtyOverride: nextSame,
                                  targetQtyOverride:
                                    nextSame !== null || curNew !== null
                                      ? (nextSame ?? 0) + (curNew ?? 0)
                                      : null,
                                });
                              }}
                              className="w-16 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1.5 py-0.5 font-semibold"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1 py-1 text-right font-mono-num">
                            <PromoNullableNumberInput
                              value={
                                item.targetNewQtyOverride !== undefined &&
                                item.targetNewQtyOverride !== null
                                  ? item.targetNewQtyOverride
                                  : item.targetQtyOverride !== undefined &&
                                      item.targetQtyOverride !== null
                                    ? derived.targetNewQty
                                    : null
                              }
                              min={0}
                              onCommit={(nextNew) => {
                                const curSame =
                                  item.targetSameQtyOverride !== undefined &&
                                  item.targetSameQtyOverride !== null
                                    ? item.targetSameQtyOverride
                                    : null;
                                updateItem({
                                  targetNewQtyOverride: nextNew,
                                  targetQtyOverride:
                                    curSame !== null || nextNew !== null
                                      ? (curSame ?? 0) + (nextNew ?? 0)
                                      : null,
                                });
                              }}
                              className="w-16 text-right bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 rounded px-1.5 py-0.5 font-semibold"
                            />
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                            {item.targetSameQtyOverride !== null &&
                            item.targetSameQtyOverride !== undefined ||
                            (item.targetNewQtyOverride !== null &&
                              item.targetNewQtyOverride !== undefined) ||
                            (item.targetQtyOverride !== null &&
                              item.targetQtyOverride !== undefined)
                              ? formatIdNumber(derived.targetQty)
                              : '-'}
                          </td>
                          <td
                            className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                              derived.qtyGrowthPct >= 0
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : 'text-rose-600'
                            }`}
                          >
                            {formatPercent(derived.qtyGrowthPct, true, 2)}
                          </td>

                          {/* NS PROMO — History (Same Str., New Str., Total) & Target (Same Str., New Str., Total) & Growth */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(derived.historySameNs)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(derived.historyNewNs)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatIDR(derived.historyNs)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(derived.targetSameNs)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap">
                            {formatIDR(derived.targetNewNs)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatIDR(derived.targetNs)}
                          </td>
                          <td
                            className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                              derived.nsGrowthPct >= 0
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : 'text-rose-600'
                            }`}
                          >
                            {formatPercent(derived.nsGrowthPct, true, 2)}
                          </td>

                          {/* PROGRAM PROFIT */}
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num text-amber-800 dark:text-amber-300 whitespace-nowrap">
                            {formatIDR(derived.promoCost)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                            {formatIDR(derived.targetGp)}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                            {formatPercent(derived.gmProgramPct, false, 2)}
                          </td>

                          {/* Aksi */}
                          <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1 text-center">
                            <button
                              type="button"
                              title="Hapus item"
                              onClick={() =>
                                updatePeriodData((prev) => ({
                                  ...prev,
                                  programItems: prev.programItems.filter((x) => x.id !== item.id),
                                }))
                              }
                              className="p-1 rounded-md text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            <ModuleTablePagination
              currentPage={progPage}
              totalItems={filteredProgItems.length}
              pageSize={progPageSize}
              onPageChange={setProgPage}
              onPageSizeChange={setProgPageSize}
              unitLabel="item program"
            />
          </div>
      </div>

      {/* Modal: + Program */}
      {showAddProgramModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <form
            onSubmit={handleAddProgramSubmit}
            className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-md p-5 space-y-4 shadow-xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Buat Program Promo Baru
              </h3>
              <button type="button" onClick={() => setShowAddProgramModal(false)}>
                <X className="w-4 h-4 text-[#7A6A22]" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Nama Program
                </label>
                <input
                  type="text"
                  required
                  value={newProgName}
                  onChange={(e) => setNewProgName(e.target.value)}
                  placeholder="Contoh: Promo Akhir Bulan Member"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                />
              </div>
              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Est. Kenaikan (%)
                </label>
                <input
                  type="number"
                  value={newProgIncreasePct}
                  onChange={(e) => setNewProgIncreasePct(Number(e.target.value))}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 font-mono-num"
                />
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowAddProgramModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-medium"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] text-white text-xs font-semibold"
              >
                Simpan Program
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Modal: + Item ke Program */}
      {showAddProgItemModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <form
            onSubmit={handleAddProgItemSubmit}
            className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-md p-5 space-y-4 shadow-xl"
          >
            <div className="flex items-center justify-between">
              <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Tambah Item ke Program Promo
              </h3>
              <button type="button" onClick={() => setShowAddProgItemModal(false)}>
                <X className="w-4 h-4 text-[#7A6A22]" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Program Tujuan
                </label>
                <select
                  value={addProgTargetId}
                  onChange={(e) => setAddProgTargetId(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                >
                  {periodData.programs.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.namaProgram} (+{p.estKenaikanPct}%)
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Produk
                </label>
                <select
                  value={addProgItemCode}
                  onChange={(e) => setAddProgItemCode(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                >
                  {products.map((p) => (
                    <option key={p.id} value={p.itemCode}>
                      {p.itemCode} — {p.name}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Tipe Promo
                </label>
                <select
                  value={addProgTipe}
                  onChange={(e) => setAddProgTipe(e.target.value as TipePromo)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800"
                >
                  {TIPE_PROMO_OPTIONS.map((t) => (
                    <option key={t} value={t}>
                      {t}
                    </option>
                  ))}
                </select>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setShowAddProgItemModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-medium"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] text-white text-xs font-semibold"
              >
                Tambahkan Item
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
