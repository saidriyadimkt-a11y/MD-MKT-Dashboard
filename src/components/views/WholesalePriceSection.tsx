import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpDown,
  ChevronDown,
  Download,
  Filter,
  Layers,
  Percent,
  RotateCcw,
  Search,
  TrendingUp,
} from 'lucide-react';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import {
  WholesaleSchemeModal,
  WholesaleSchemeModalTab,
} from '../common/WholesaleSchemeModal';
import { exportWorkbookXLSX } from '../../utils/promoMerchEngine';
import { formatIDR, formatPercent } from '../../utils/formatters';
import {
  MASTER_WHOLESALE_PRICE_UPDATED_EVENT,
  MasterWholesalePriceStore,
  WHOLESALE_CONFIG_UPDATED_EVENT,
  WHOLESALE_RULE_LEVEL_LABELS,
  WHOLESALE_TIERS,
  WholesaleItemInput,
  WholesalePricingConfig,
  WholesaleRowComputed,
  buildMasterWholesalePriceLookup,
  buildWholesaleRuleLookupIndex,
  computeWholesaleRow,
  hydrateMasterWholesalePrices,
  hydrateWholesalePricingConfig,
  lookupMasterWholesalePrice,
  readMasterWholesalePricesSync,
  readWholesalePricingConfigSync,
} from '../../utils/wholesalePricing';

export interface WholesalePriceSectionProps {
  items: WholesaleItemInput[];
  periodKey: string;
  canExport: boolean;
  pushToast: (msg: string, type?: 'success' | 'info' | 'warning') => void;
}

type WholesaleSortKey =
  | 'itemCode'
  | 'itemName'
  | 'hpp'
  | 'sellPrice'
  | 'gmPct'
  | 'masterWholesalePrice'
  | 'masterWholesaleGmPct'
  | 'avgSellPrice';

type WholesaleFilterDim = 'dept' | 'subdept' | 'category' | 'subcategory' | 'scheme' | 'item';

export const WholesalePriceSection: React.FC<WholesalePriceSectionProps> = ({
  items,
  periodKey,
  canExport,
  pushToast,
}) => {
  const [config, setConfig] = useState<WholesalePricingConfig>(() =>
    readWholesalePricingConfigSync()
  );
  const [masterWholesaleStore, setMasterWholesaleStore] = useState<MasterWholesalePriceStore>(() =>
    readMasterWholesalePricesSync()
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [sortKey, setSortKey] = useState<WholesaleSortKey>('itemName');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);

  // Standardized Excel-style multi-select filters (empty array === "(Select All)")
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedSubcategories, setSelectedSubcategories] = useState<string[]>([]);
  const [selectedSchemes, setSelectedSchemes] = useState<string[]>([]);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [openFilter, setOpenFilter] = useState<WholesaleFilterDim | null>(null);

  const filterTriggerRefs: Record<WholesaleFilterDim, React.RefObject<HTMLButtonElement | null>> = {
    dept: useRef<HTMLButtonElement | null>(null),
    subdept: useRef<HTMLButtonElement | null>(null),
    category: useRef<HTMLButtonElement | null>(null),
    subcategory: useRef<HTMLButtonElement | null>(null),
    scheme: useRef<HTMLButtonElement | null>(null),
    item: useRef<HTMLButtonElement | null>(null),
  };

  // Shared modal state
  const [showSchemeModal, setShowSchemeModal] = useState(false);
  const [modalInitialTab, setModalInitialTab] = useState<WholesaleSchemeModalTab>('range_discount');

  // Hydrate persisted scheme config + Master Harga Grosir from IndexedDB / PostgreSQL on mount
  useEffect(() => {
    let active = true;
    void hydrateWholesalePricingConfig().then((loaded) => {
      if (active) setConfig(loaded);
    });
    void hydrateMasterWholesalePrices().then((loaded) => {
      if (active) setMasterWholesaleStore(loaded);
    });
    const onMasterGrsUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterWholesalePriceStore>)?.detail;
      if (detail && Array.isArray(detail.items)) {
        setMasterWholesaleStore(detail);
      } else {
        setMasterWholesaleStore(readMasterWholesalePricesSync());
      }
    };
    const onConfigUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<WholesalePricingConfig>)?.detail;
      if (detail && Array.isArray(detail.specialRules)) {
        setConfig(detail);
      } else {
        setConfig(readWholesalePricingConfigSync());
      }
    };
    window.addEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
    window.addEventListener(WHOLESALE_CONFIG_UPDATED_EVENT, onConfigUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
      window.removeEventListener(WHOLESALE_CONFIG_UPDATED_EVENT, onConfigUpdated);
    };
  }, []);

  // Master Harga Grosir lookup index
  const masterWholesaleLookup = useMemo(
    () => buildMasterWholesalePriceLookup(masterWholesaleStore),
    [masterWholesaleStore]
  );

  // Compute all wholesale rows (attaching H.Grs from Master > Pricing)
  const ruleIndex = useMemo(
    () => buildWholesaleRuleLookupIndex(config.specialRules),
    [config.specialRules]
  );

  const computedRows = useMemo<WholesaleRowComputed[]>(
    () =>
      items.map((it) => {
        const masterGrs =
          it.masterWholesalePrice && it.masterWholesalePrice > 0
            ? it.masterWholesalePrice
            : lookupMasterWholesalePrice(it.itemCode, masterWholesaleLookup);
        return computeWholesaleRow({ ...it, masterWholesalePrice: masterGrs }, config, ruleIndex);
      }),
    [items, masterWholesaleLookup, config, ruleIndex]
  );

  const masterGrsMatchedCount = useMemo(
    () => computedRows.filter((r) => r.masterWholesalePrice > 0).length,
    [computedRows]
  );

  const rangeRulesCount = useMemo(
    () => config.specialRules.filter((r) => r.mode !== 'markup_from_wholesale').length,
    [config.specialRules]
  );

  const markupRulesCount = useMemo(
    () => config.specialRules.filter((r) => r.mode === 'markup_from_wholesale').length,
    [config.specialRules]
  );

  // Cascading Excel filter options
  const deptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    computedRows.forEach((r) => {
      const k = r.dept || 'Lainnya';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [computedRows]);

  const rowsAfterDept = useMemo(() => {
    if (selectedDepts.length === 0) return computedRows;
    const set = new Set(selectedDepts);
    return computedRows.filter((r) => set.has(r.dept || 'Lainnya'));
  }, [computedRows, selectedDepts]);

  const subdeptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterDept.forEach((r) => {
      const k = r.subdept || 'Lainnya';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterDept]);

  const rowsAfterSubdept = useMemo(() => {
    if (selectedSubdepts.length === 0) return rowsAfterDept;
    const set = new Set(selectedSubdepts);
    return rowsAfterDept.filter((r) => set.has(r.subdept || 'Lainnya'));
  }, [rowsAfterDept, selectedSubdepts]);

  const categoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterSubdept.forEach((r) => {
      const k = r.category || 'Lainnya';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterSubdept]);

  const rowsAfterCategory = useMemo(() => {
    if (selectedCategories.length === 0) return rowsAfterSubdept;
    const set = new Set(selectedCategories);
    return rowsAfterSubdept.filter((r) => set.has(r.category || 'Lainnya'));
  }, [rowsAfterSubdept, selectedCategories]);

  const subcategoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    rowsAfterCategory.forEach((r) => {
      const k = r.subcategory || 'Lainnya';
      counts.set(k, (counts.get(k) ?? 0) + 1);
    });
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [rowsAfterCategory]);

  const rowsAfterSubcat = useMemo(() => {
    if (selectedSubcategories.length === 0) return rowsAfterCategory;
    const set = new Set(selectedSubcategories);
    return rowsAfterCategory.filter((r) => set.has(r.subcategory || 'Lainnya'));
  }, [rowsAfterCategory, selectedSubcategories]);

  const schemeOptions = useMemo<ExcelFilterOption[]>(() => {
    let noneCount = 0;
    let rangeCount = 0;
    let markupCount = 0;
    rowsAfterSubcat.forEach((r) => {
      if (r.schemeType === 'khusus') {
        if (r.matchedRule?.mode === 'markup_from_wholesale') markupCount++;
        else rangeCount++;
      } else {
        noneCount++;
      }
    });
    return [
      { value: 'standar', label: 'Tanpa Potongan (0%)', rightText: noneCount },
      { value: 'khusus-disc', label: 'Potongan per Range (%)', rightText: rangeCount },
      { value: 'khusus-grs', label: 'Di Atas H.Grs (+%)', rightText: markupCount },
    ];
  }, [rowsAfterSubcat]);

  const rowsAfterScheme = useMemo(() => {
    if (selectedSchemes.length === 0) return rowsAfterSubcat;
    const set = new Set(selectedSchemes);
    return rowsAfterSubcat.filter((r) => {
      if (r.schemeType === 'standar') return set.has('standar');
      const modeKey =
        r.matchedRule?.mode === 'markup_from_wholesale' ? 'khusus-grs' : 'khusus-disc';
      return set.has(modeKey);
    });
  }, [rowsAfterSubcat, selectedSchemes]);

  const itemFilterOptions = useMemo<ExcelFilterOption[]>(
    () =>
      rowsAfterScheme.map((r) => ({
        value: r.itemCode,
        label: r.itemCode,
        subLabel: r.itemName,
        searchText: `${r.itemCode} ${r.itemName}`,
      })),
    [rowsAfterScheme]
  );

  // Final filtered + sorted rows
  const filteredRows = useMemo(() => {
    let list = rowsAfterScheme;
    if (selectedItems.length > 0) {
      const set = new Set(selectedItems);
      list = list.filter((r) => set.has(r.itemCode));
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
    const sorted = [...list].sort((a, b) => {
      let cmp = 0;
      if (sortKey === 'itemCode' || sortKey === 'itemName') {
        cmp = a[sortKey].localeCompare(b[sortKey]);
      } else {
        cmp = a[sortKey] - b[sortKey];
      }
      return sortDir === 'asc' ? cmp : -cmp;
    });
    return sorted;
  }, [rowsAfterScheme, selectedItems, searchQuery, sortKey, sortDir]);

  const pagedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, page, pageSize]);

  const hasAnyFilter =
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedSubcategories.length > 0 ||
    selectedSchemes.length > 0 ||
    selectedItems.length > 0 ||
    searchQuery.trim().length > 0;

  const resetAllFilters = () => {
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedSubcategories([]);
    setSelectedSchemes([]);
    setSelectedItems([]);
    setSearchQuery('');
    setPage(1);
  };

  const toggleSort = (key: WholesaleSortKey) => {
    if (sortKey === key) {
      setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir(key === 'itemCode' || key === 'itemName' ? 'asc' : 'desc');
    }
    setPage(1);
  };

  const openSchemeModal = (initialTab: WholesaleSchemeModalTab = 'range_discount') => {
    setModalInitialTab(initialTab);
    setShowSchemeModal(true);
  };

  const handleExportExcel = () => {
    void exportWorkbookXLSX(`Harga_Grosir_Store_${periodKey}.xlsx`, [
      {
        name: 'Harga Grosir',
        rows: filteredRows.map((r) => ({
          'Item Code': r.itemCode,
          'Item Name': r.itemName,
          Dept: r.dept,
          Subdept: r.subdept,
          Category: r.category,
          Subcategory: r.subcategory,
          Skema: r.matchedRule
            ? r.matchedRule.mode === 'markup_from_wholesale'
              ? `Di Atas H.Grs (+${r.matchedRule.wholesaleMarkupPct ?? 0}%, Min ${r.matchedRule.minQty ?? 1} pcs — ${WHOLESALE_RULE_LEVEL_LABELS[r.matchedRule.level]}: ${r.matchedRule.label})`
              : `Potongan Range (${WHOLESALE_RULE_LEVEL_LABELS[r.matchedRule.level]}: ${r.matchedRule.label})`
            : 'Tanpa Potongan (0%)',
          HPP: Math.round(r.hpp),
          'H.Jual': Math.round(r.sellPrice),
          'GM%': Number(r.gmPct.toFixed(2)),
          'H.Grs': r.masterWholesalePrice > 0 ? Math.round(r.masterWholesalePrice) : 0,
          'GM% Grs': r.masterWholesalePrice > 0 ? Number(r.masterWholesaleGmPct.toFixed(2)) : 0,
          'Grosir 1-5': r.tiers.t1_5.price,
          'Grosir 6-20': r.tiers.t6_20.price,
          'Grosir 21-50': r.tiers.t21_50.price,
          'Grosir 51-99': r.tiers.t51_99.price,
          'Grosir 100-299': r.tiers.t100_299.price,
          'Grosir >300': r.tiers.t300_plus.price,
          'avg H.Jual': r.avgSellPrice,
          'avg GM%': Number(r.avgGmPct.toFixed(2)),
        })),
      },
    ]);
  };

  // Pill label helper matching AGENTS.md standard
  const formatFilterPillLabel = (
    label: string,
    shortLabel: string,
    selected: string[],
    formatSingle?: (val: string) => string
  ): string => {
    if (selected.length === 0) return `${label}: Semua`;
    if (selected.length === 1) {
      const display = formatSingle ? formatSingle(selected[0]) : selected[0];
      return `${shortLabel}: ${display.length > 18 ? `${display.slice(0, 18)}…` : display}`;
    }
    return `${shortLabel} (${selected.length})`;
  };

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
      {/* Header Row */}
      <div className="flex flex-wrap items-center justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2">
          <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
            <Layers className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
            Harga Grosir
            <span className="text-xs font-mono-num font-semibold text-[#7A6A22] dark:text-slate-400">
              ({filteredRows.length.toLocaleString('id-ID')} SKU)
            </span>
          </h2>
          <span
            title="Jumlah SKU yang sudah memiliki H.Jual Grosir (H.Grs) dari Master Data > Pricing"
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-50 dark:bg-emerald-950/50 border border-emerald-200 dark:border-emerald-800/70 text-emerald-800 dark:text-emerald-300 font-mono-num"
          >
            Master H.Grs: {masterGrsMatchedCount.toLocaleString('id-ID')} SKU
          </span>
          {rangeRulesCount > 0 && (
            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-indigo-50 dark:bg-indigo-950/60 border border-indigo-200 dark:border-indigo-800 text-[#5E5CE6] dark:text-indigo-300">
              <Percent className="w-3 h-3" />
              Potongan Range: {rangeRulesCount} aturan
            </span>
          )}
          {markupRulesCount > 0 && (
            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold bg-amber-50 dark:bg-amber-950/50 border border-amber-200 dark:border-amber-800 text-amber-800 dark:text-amber-300">
              <TrendingUp className="w-3 h-3" />
              Di Atas H.Grs: {markupRulesCount} aturan
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => openSchemeModal('range_discount')}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-[#5C4E0E] dark:text-slate-950 text-xs font-bold shadow-2xs transition-colors"
          >
            <Percent className="w-3.5 h-3.5" />
            Atur Potongan Harga Grosir
            {config.specialRules.length > 0 && (
              <span className="ml-0.5 px-1.5 py-0.2 rounded-full bg-white/80 dark:bg-slate-900/20 text-[10px] font-mono-num">
                {config.specialRules.length}
              </span>
            )}
          </button>

          {canExport && (
            <button
              type="button"
              onClick={handleExportExcel}
              disabled={filteredRows.length === 0}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors disabled:opacity-50"
            >
              <Download className="w-3.5 h-3.5" />
              Export
            </button>
          )}
        </div>
      </div>

      {/* Standardized Excel-Style Filter Bar (AGENTS.md mandatory standard) */}
      <div className="flex flex-wrap items-center justify-between gap-2 py-2 px-3 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-800/40 border border-[#E8E2CC] dark:border-slate-800">
        <div className="flex flex-wrap items-center gap-1.5 text-xs">
          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">
            <Filter className="w-3 h-3 text-[#5E5CE6]" />
            Filter:
          </span>

          {(
            [
              {
                key: 'dept' as WholesaleFilterDim,
                label: 'Dept',
                shortLabel: 'Dept',
                selected: selectedDepts,
                options: deptOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedDepts(isAll ? [] : vals);
                  setSelectedSubdepts([]);
                  setSelectedCategories([]);
                  setSelectedSubcategories([]);
                  setSelectedItems([]);
                  setPage(1);
                },
              },
              {
                key: 'subdept' as WholesaleFilterDim,
                label: 'Subdept',
                shortLabel: 'Subdept',
                selected: selectedSubdepts,
                options: subdeptOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedSubdepts(isAll ? [] : vals);
                  setSelectedCategories([]);
                  setSelectedSubcategories([]);
                  setSelectedItems([]);
                  setPage(1);
                },
              },
              {
                key: 'category' as WholesaleFilterDim,
                label: 'Category',
                shortLabel: 'Cat',
                selected: selectedCategories,
                options: categoryOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedCategories(isAll ? [] : vals);
                  setSelectedSubcategories([]);
                  setSelectedItems([]);
                  setPage(1);
                },
              },
              {
                key: 'subcategory' as WholesaleFilterDim,
                label: 'Subcategory',
                shortLabel: 'Subcat',
                selected: selectedSubcategories,
                options: subcategoryOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedSubcategories(isAll ? [] : vals);
                  setSelectedItems([]);
                  setPage(1);
                },
              },
              {
                key: 'scheme' as WholesaleFilterDim,
                label: 'Skema',
                shortLabel: 'Skema',
                selected: selectedSchemes,
                options: schemeOptions,
                formatSingle: (v: string) =>
                  v === 'khusus-grs'
                    ? 'Di Atas H.Grs (+%)'
                    : v === 'khusus-disc'
                      ? 'Potongan Range (%)'
                      : 'Tanpa Potongan (0%)',
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedSchemes(isAll ? [] : vals);
                  setPage(1);
                },
              },
              {
                key: 'item' as WholesaleFilterDim,
                label: 'Item',
                shortLabel: 'Item',
                selected: selectedItems,
                options: itemFilterOptions,
                onApply: (vals: string[], isAll: boolean) => {
                  setSelectedItems(isAll ? [] : vals);
                  setPage(1);
                },
              },
            ] as const
          ).map((f) => {
            const isActive = f.selected.length > 0 || openFilter === f.key;
            return (
              <div key={f.key} className="relative">
                <button
                  ref={filterTriggerRefs[f.key]}
                  type="button"
                  onClick={() => setOpenFilter((prev) => (prev === f.key ? null : f.key))}
                  className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap ${
                    isActive
                      ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                      : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                  }`}
                >
                  <span>
                    {formatFilterPillLabel(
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
                    ignoreOutsideRef={filterTriggerRefs[f.key]}
                    widthClass={f.key === 'item' ? 'w-80' : 'w-72'}
                  />
                )}
              </div>
            );
          })}

          {hasAnyFilter && (
            <button
              type="button"
              onClick={resetAllFilters}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
            >
              <RotateCcw className="w-3 h-3" />
              Reset Filter
            </button>
          )}
        </div>

        <div className="relative">
          <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => {
              setSearchQuery(e.target.value);
              setPage(1);
            }}
            placeholder="Cari item / kode..."
            className="pl-8 pr-3 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-slate-100 w-48"
          />
        </div>
      </div>

      {/* Table Harga Grosir — Sticky 2-row header + Freeze Item Code & Item Name */}
      <div className="overflow-auto max-h-[60vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
        <table className="w-full text-[11px] border-separate border-spacing-0">
          <thead>
            {/* Row 1 */}
            <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
              <th
                rowSpan={2}
                onClick={() => toggleSort('itemCode')}
                className="sticky top-0 left-0 z-30 w-[116px] min-w-[116px] max-w-[116px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-left cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  Item Code <ArrowUpDown className="w-3 h-3 opacity-70" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('itemName')}
                className="sticky top-0 left-[116px] z-30 w-[205px] min-w-[205px] max-w-[205px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-left cursor-pointer whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.12)]"
              >
                <span className="inline-flex items-center gap-1">
                  Item Name <ArrowUpDown className="w-3 h-3 opacity-70" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('hpp')}
                className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  HPP <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('sellPrice')}
                className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  H.Jual <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('gmPct')}
                className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  GM% <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('masterWholesalePrice')}
                title="H.Jual Grosir dari Master Data > Pricing"
                className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  H.Grs <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('masterWholesaleGmPct')}
                title="Gross Margin (%) berdasarkan H.Grs Master (H.Grs ÷ 1,11 − HPP)"
                className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  GM% Grs <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
              <th
                colSpan={6}
                className="sticky top-0 z-20 h-[28px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-1 text-center whitespace-nowrap"
              >
                Harga Grosir (Range Qty)
              </th>
              <th
                rowSpan={2}
                onClick={() => toggleSort('avgSellPrice')}
                className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right cursor-pointer whitespace-nowrap"
              >
                <span className="inline-flex items-center gap-1">
                  avg H.Jual <ArrowUpDown className="w-3 h-3 opacity-60" />
                </span>
              </th>
            </tr>

            {/* Row 2 — 6 Wholesale Qty Ranges */}
            <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-200 font-semibold">
              {WHOLESALE_TIERS.map((tier) => (
                <th
                  key={tier.key}
                  className="sticky top-[28px] z-20 bg-[#FAF5E4] dark:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-1.5 text-right whitespace-nowrap"
                >
                  {tier.label}
                </th>
              ))}
            </tr>
          </thead>

          <tbody>
            {pagedRows.length === 0 ? (
              <tr>
                <td
                  colSpan={14}
                  className="py-10 text-center text-[#7A6A22] dark:text-slate-400"
                >
                  Tidak ada item yang cocok dengan filter Harga Grosir.
                </td>
              </tr>
            ) : (
              pagedRows.map((row) => (
                <tr
                  key={row.itemCode}
                  className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60"
                >
                  <td className="sticky left-0 z-10 w-[116px] min-w-[116px] max-w-[116px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 font-mono-num">
                    <div className="flex flex-col gap-0.5">
                      <span className="font-semibold text-[#5C4E0E] dark:text-slate-100">
                        {row.itemCode}
                      </span>
                      {row.matchedRule && (
                        <span
                          title={
                            row.matchedRule.mode === 'markup_from_wholesale'
                              ? `Di Atas H.Grs (+${row.matchedRule.wholesaleMarkupPct ?? 0}%, Min ${row.matchedRule.minQty ?? 1} pcs · ${WHOLESALE_RULE_LEVEL_LABELS[row.matchedRule.level]}: ${row.matchedRule.label})${row.missingMasterWholesaleForRule ? ' — H.Grs Master belum diisi (default 0%)' : ''}`
                              : `Potongan Range (${WHOLESALE_RULE_LEVEL_LABELS[row.matchedRule.level]}: ${row.matchedRule.label})${row.matchedRule.note ? ` · ${row.matchedRule.note}` : ''}`
                          }
                          className={`inline-flex items-center gap-0.5 w-fit px-1.5 py-0 rounded text-[9px] font-bold border ${
                            row.missingMasterWholesaleForRule
                              ? 'bg-amber-50 dark:bg-amber-950/60 text-amber-800 dark:text-amber-300 border-amber-300 dark:border-amber-700'
                              : row.matchedRule.mode === 'markup_from_wholesale'
                                ? 'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-800 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800'
                                : 'bg-indigo-50 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300 border-indigo-200 dark:border-indigo-800'
                          }`}
                        >
                          {row.missingMasterWholesaleForRule ? (
                            <>
                              <AlertTriangle className="w-2.5 h-2.5 shrink-0" />
                              No H.Grs
                            </>
                          ) : row.matchedRule.mode === 'markup_from_wholesale' ? (
                            `+${row.matchedRule.wholesaleMarkupPct ?? 0}% Grs ≥${row.matchedRule.minQty ?? 1}`
                          ) : (
                            `Range · ${WHOLESALE_RULE_LEVEL_LABELS[row.matchedRule.level].split(' ')[0]}`
                          )}
                        </span>
                      )}
                    </div>
                  </td>

                  <td
                    title={`${row.itemName} (${row.dept} › ${row.subcategory})`}
                    className="sticky left-[116px] z-10 w-[205px] min-w-[205px] max-w-[205px] bg-white group-hover:bg-[#FDF9EC] dark:bg-slate-900 dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 font-medium text-[#5C4E0E] dark:text-white truncate shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
                  >
                    {row.itemName}
                  </td>

                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                    {formatIDR(row.hpp)}
                  </td>

                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-bold whitespace-nowrap text-[#5C4E0E] dark:text-white">
                    {formatIDR(row.sellPrice)}
                  </td>

                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-bold whitespace-nowrap">
                    <span
                      className={
                        row.gmPct >= 25
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : row.gmPct >= 15
                            ? 'text-amber-700 dark:text-amber-400'
                            : 'text-rose-600 dark:text-rose-400'
                      }
                    >
                      {formatPercent(row.gmPct, false, 1)}
                    </span>
                  </td>

                  {/* H.Grs (Master H.Jual Grosir) */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-bold whitespace-nowrap bg-[#FAF5E4]/35 dark:bg-slate-800/30">
                    {row.masterWholesalePrice > 0 ? (
                      <span className="text-[#5C4E0E] dark:text-amber-300">
                        {formatIDR(row.masterWholesalePrice)}
                      </span>
                    ) : (
                      <span className="text-slate-300 dark:text-slate-600 font-normal">-</span>
                    )}
                  </td>

                  {/* GM% Grs */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-bold whitespace-nowrap bg-[#FAF5E4]/35 dark:bg-slate-800/30">
                    {row.masterWholesalePrice > 0 ? (
                      <span
                        className={
                          row.masterWholesaleGmPct >= 20
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : row.masterWholesaleGmPct >= 10
                              ? 'text-amber-700 dark:text-amber-400'
                              : 'text-rose-600 dark:text-rose-400'
                        }
                      >
                        {formatPercent(row.masterWholesaleGmPct, false, 1)}
                      </span>
                    ) : (
                      <span className="text-slate-300 dark:text-slate-600 font-normal">-</span>
                    )}
                  </td>

                  {WHOLESALE_TIERS.map((tierDef) => {
                    const t = row.tiers[tierDef.key];
                    const isThinMargin = row.hpp > 0 && t.gmPct < 10;
                    const isFromGrs = t.source === 'markup_from_wholesale';
                    const isMissingGrs = Boolean(t.missingMasterWholesale);
                    return (
                      <td
                        key={tierDef.key}
                        title={
                          isFromGrs
                            ? `Range ${t.label}: H.Grs (${formatIDR(row.masterWholesalePrice)}) + ${t.wholesaleMarkupPct}% = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                            : isMissingGrs
                              ? `Range ${t.label}: Skema +${t.wholesaleMarkupPct ?? 0}% di atas H.Grs aktif, namun Master H.Jual Grosir item ini belum diimport`
                              : `Range ${t.label}: Diskon ${t.discountPct}% · Harga ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                        }
                        className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap ${
                          isFromGrs
                            ? 'bg-emerald-50/45 dark:bg-emerald-950/20'
                            : isMissingGrs
                              ? 'bg-amber-50/45 dark:bg-amber-950/20'
                              : t.discountPct > 0
                                ? 'bg-indigo-50/30 dark:bg-indigo-950/15'
                                : ''
                        }`}
                      >
                        <div className="font-semibold text-[#5C4E0E] dark:text-slate-100">
                          {formatIDR(t.price)}
                        </div>
                        <div
                          className={`text-[9px] leading-tight ${
                            isMissingGrs
                              ? 'text-amber-700 dark:text-amber-400 font-semibold'
                              : isThinMargin
                                ? 'text-rose-600 dark:text-rose-400 font-semibold'
                                : isFromGrs
                                  ? 'text-emerald-700 dark:text-emerald-400 font-semibold'
                                : t.discountPct > 0
                                  ? 'text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                                  : 'text-[#7A6A22]/75 dark:text-slate-400'
                          }`}
                        >
                          {isFromGrs
                            ? `+${t.wholesaleMarkupPct}% Grs · GM ${t.gmPct.toFixed(1)}%`
                            : isMissingGrs
                              ? `+${t.wholesaleMarkupPct ?? 0}% Grs (No H.Grs)`
                              : `-${t.discountPct}% · GM ${t.gmPct.toFixed(1)}%`}
                        </div>
                      </td>
                    );
                  })}

                  <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/40 dark:bg-slate-800/30">
                    <div className="font-bold text-[#5C4E0E] dark:text-amber-300">
                      {formatIDR(row.avgSellPrice)}
                    </div>
                    <div className="text-[9px] leading-tight text-[#7A6A22] dark:text-slate-400">
                      GM {row.avgGmPct.toFixed(1)}%
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      <ModuleTablePagination
        currentPage={page}
        totalItems={filteredRows.length}
        pageSize={pageSize}
        pageSizeOptions={[25, 50, 100]}
        onPageChange={setPage}
        onPageSizeChange={(sz) => {
          setPageSize(sz);
          setPage(1);
        }}
        unitLabel="item grosir"
      />

      <WholesaleSchemeModal
        isOpen={showSchemeModal}
        initialTab={modalInitialTab}
        config={config}
        items={items}
        masterWholesaleLookup={masterWholesaleLookup}
        onClose={() => setShowSchemeModal(false)}
        onSaved={(saved) => setConfig(saved)}
        pushToast={pushToast}
      />
    </div>
  );
};
