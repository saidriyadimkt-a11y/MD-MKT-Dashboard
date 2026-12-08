import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpDown,
  ChevronDown,
  Download,
  Edit3,
  Filter,
  Layers,
  Percent,
  Plus,
  RotateCcw,
  Save,
  Search,
  SlidersHorizontal,
  Trash2,
  TrendingUp,
  Upload,
  X,
} from 'lucide-react';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import {
  exportWorkbookXLSX,
  parseExcelObjects,
  parseFlexibleNumber,
} from '../../utils/promoMerchEngine';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import { formatIDR, formatPercent } from '../../utils/formatters';
import {
  DEFAULT_WHOLESALE_STANDARD_DISCOUNTS,
  MASTER_WHOLESALE_PRICE_UPDATED_EVENT,
  MasterWholesalePriceStore,
  WHOLESALE_RULE_LEVEL_LABELS,
  WHOLESALE_RULE_PRIORITY,
  WHOLESALE_TIERS,
  WholesaleDiscounts,
  WholesaleItemInput,
  WholesalePricingConfig,
  WholesaleRowComputed,
  WholesaleRuleLevel,
  WholesaleSpecialRule,
  buildMasterWholesalePriceLookup,
  buildWholesaleRuleLookupIndex,
  clampDiscountPct,
  clampMarkupPct,
  clampMinQty,
  computeWholesaleRow,
  hydrateMasterWholesalePrices,
  hydrateWholesalePricingConfig,
  lookupMasterWholesalePrice,
  readMasterWholesalePricesSync,
  readWholesalePricingConfigSync,
  saveWholesalePricingConfig,
  tierQualifiesForMinQty,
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

type SchemeModalTab = 'range_discount' | 'above_wholesale';

const LEVEL_BADGE_STYLES: Record<WholesaleRuleLevel, string> = {
  item: 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/70 dark:text-indigo-300 border-indigo-200 dark:border-indigo-800',
  subcategory: 'bg-violet-100 text-violet-800 dark:bg-violet-950/70 dark:text-violet-300 border-violet-200 dark:border-violet-800',
  category: 'bg-amber-100 text-amber-800 dark:bg-amber-950/70 dark:text-amber-300 border-amber-200 dark:border-amber-800',
  subdept: 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/70 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800',
  dept: 'bg-sky-100 text-sky-800 dark:bg-sky-950/70 dark:text-sky-300 border-sky-200 dark:border-sky-800',
};

const RULE_LEVEL_ORDER: WholesaleRuleLevel[] = ['dept', 'subdept', 'category', 'subcategory', 'item'];

function pickExcelCell(row: Record<string, unknown>, candidates: string[]): unknown {
  const keys = Object.keys(row);
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase() === target) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase().includes(target)) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  return undefined;
}

function parseRuleLevelText(raw: unknown): WholesaleRuleLevel | null {
  const txt = String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, '');
  if (!txt) return null;
  if (txt === 'item' || txt === 'itemcode' || txt === 'itemcodename' || txt === 'sku' || txt === 'produk') {
    return 'item';
  }
  if (txt === 'subcategory' || txt === 'subcat' || txt === 'subkategori') return 'subcategory';
  if (txt === 'category' || txt === 'cat' || txt === 'kategori') return 'category';
  if (txt === 'subdept' || txt === 'subdepartment') return 'subdept';
  if (txt === 'dept' || txt === 'department') return 'dept';
  return null;
}

export const WholesalePriceSection: React.FC<WholesalePriceSectionProps> = ({
  items,
  periodKey,
  canExport,
  pushToast,
}) => {
  const [config, setConfig] = useState<WholesalePricingConfig>(() => readWholesalePricingConfigSync());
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

  // Modal state for the 2 separate pricing schemes (default = 0% discount, no standard scheme)
  const [showSchemeModal, setShowSchemeModal] = useState(false);
  const [modalTab, setModalTab] = useState<SchemeModalTab>('range_discount');
  const [draftConfig, setDraftConfig] = useState<WholesalePricingConfig>(config);
  const [isSavingConfig, setIsSavingConfig] = useState(false);

  // Rule Form state inside Modal (shared target picker, separated params per tab)
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const [ruleLevel, setRuleLevel] = useState<WholesaleRuleLevel>('dept');
  const [ruleValue, setRuleValue] = useState('');
  const [ruleLabel, setRuleLabel] = useState('');
  const [ruleNote, setRuleNote] = useState('');
  const [ruleDiscounts, setRuleDiscounts] = useState<WholesaleDiscounts>(() => ({
    ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS,
  }));
  const [ruleMarkupPct, setRuleMarkupPct] = useState<number>(5);
  const [ruleMinQty, setRuleMinQty] = useState<number>(6);
  const [targetSearch, setTargetSearch] = useState('');
  const [showTargetDropdown, setShowTargetDropdown] = useState(false);
  const targetPickerRef = useRef<HTMLDivElement | null>(null);
  const rangeImportInputRef = useRef<HTMLInputElement | null>(null);
  const markupImportInputRef = useRef<HTMLInputElement | null>(null);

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
    window.addEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, onMasterGrsUpdated);
    };
  }, []);

  // Close target picker dropdown on outside click
  useEffect(() => {
    if (!showTargetDropdown) return;
    const onDown = (e: MouseEvent) => {
      if (targetPickerRef.current && !targetPickerRef.current.contains(e.target as Node)) {
        setShowTargetDropdown(false);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [showTargetDropdown]);

  // Item lookup for resolving Item Code -> Item Name on Excel import
  const itemLookupByCode = useMemo(() => {
    const map = new Map<string, WholesaleItemInput>();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const exact = normalizeItemCodeExact(it.itemCode);
      const loose = normalizeItemCodeLoose(it.itemCode);
      if (exact) map.set(exact, it);
      if (loose && !map.has(loose)) map.set(loose, it);
    }
    return map;
  }, [items]);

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
        return computeWholesaleRow(
          { ...it, masterWholesalePrice: masterGrs },
          config,
          ruleIndex
        );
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

  // Modal helpers
  const resetRuleForm = () => {
    setEditingRuleId(null);
    setRuleValue('');
    setRuleLabel('');
    setRuleNote('');
    setTargetSearch('');
    setShowTargetDropdown(false);
    setRuleDiscounts({ ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS });
    setRuleMarkupPct(5);
    setRuleMinQty(6);
  };

  const openSchemeModal = (initialTab: SchemeModalTab = 'range_discount') => {
    setDraftConfig({
      standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
      specialRules: config.specialRules.map((r) => ({ ...r, discounts: { ...r.discounts } })),
      updatedAtISO: config.updatedAtISO,
    });
    setModalTab(initialTab);
    setRuleLevel('dept');
    resetRuleForm();
    setShowSchemeModal(true);
  };

  const switchModalTab = (nextTab: SchemeModalTab) => {
    setModalTab(nextTab);
    resetRuleForm();
  };

  // Available target options in Rule Form based on selected ruleLevel
  const specialTargetOptions = useMemo<
    Array<{ value: string; label: string; meta?: string; masterGrs?: number; sellPrice?: number }>
  >(() => {
    if (ruleLevel === 'item') {
      return items.map((it) => {
        const grs = lookupMasterWholesalePrice(it.itemCode, masterWholesaleLookup);
        return {
          value: it.itemCode,
          label: `${it.itemCode} — ${it.itemName}`,
          meta: grs > 0 ? `H.Grs ${formatIDR(grs)}` : `${it.dept} › ${it.subcategory}`,
          masterGrs: grs,
          sellPrice: it.sellPrice,
        };
      });
    }
    const unique = new Map<string, number>();
    items.forEach((it) => {
      const val = (it[ruleLevel] || '').trim();
      if (!val) return;
      unique.set(val, (unique.get(val) ?? 0) + 1);
    });
    return Array.from(unique.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, cnt]) => ({ value: v, label: v, meta: `${cnt} SKU` }));
  }, [items, ruleLevel, masterWholesaleLookup]);

  const filteredTargetOptions = useMemo(() => {
    const q = targetSearch.trim().toLowerCase();
    const list = q
      ? specialTargetOptions.filter(
          (o) =>
            o.value.toLowerCase().includes(q) ||
            o.label.toLowerCase().includes(q) ||
            (o.meta && o.meta.toLowerCase().includes(q))
        )
      : specialTargetOptions;
    return list.slice(0, 120);
  }, [specialTargetOptions, targetSearch]);

  // Separate rule lists for Tab 1 (Potongan Range %) vs Tab 2 (Di Atas H.Grs)
  const draftRangeDiscountRules = useMemo(() => {
    const prioIndex = (lvl: WholesaleRuleLevel) => WHOLESALE_RULE_PRIORITY.indexOf(lvl);
    return draftConfig.specialRules
      .filter((r) => r.mode !== 'markup_from_wholesale')
      .sort((a, b) => {
        const diff = prioIndex(a.level) - prioIndex(b.level);
        if (diff !== 0) return diff;
        return a.label.localeCompare(b.label);
      });
  }, [draftConfig.specialRules]);

  const draftMarkupRules = useMemo(() => {
    const prioIndex = (lvl: WholesaleRuleLevel) => WHOLESALE_RULE_PRIORITY.indexOf(lvl);
    return draftConfig.specialRules
      .filter((r) => r.mode === 'markup_from_wholesale')
      .sort((a, b) => {
        const diff = prioIndex(a.level) - prioIndex(b.level);
        if (diff !== 0) return diff;
        return a.label.localeCompare(b.label);
      });
  }, [draftConfig.specialRules]);

  const handleSaveRuleToDraft = () => {
    const cleanVal = ruleValue.trim();
    if (!cleanVal) {
      pushToast(`Pilih target ${WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]} terlebih dahulu.`, 'warning');
      return;
    }
    const cleanLabel = ruleLabel.trim() || cleanVal;
    const isMarkupTab = modalTab === 'above_wholesale';

    const nextRule: WholesaleSpecialRule = {
      id: editingRuleId ?? `wrule-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      level: ruleLevel,
      value: cleanVal,
      label: cleanLabel,
      mode: isMarkupTab ? 'markup_from_wholesale' : 'discount_pct',
      discounts: isMarkupTab ? { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS } : { ...ruleDiscounts },
      ...(isMarkupTab
        ? {
            wholesaleMarkupPct: clampMarkupPct(ruleMarkupPct),
            minQty: clampMinQty(ruleMinQty),
          }
        : {}),
      note: ruleNote.trim() || undefined,
    };

    setDraftConfig((prev) => {
      const normKey = `${nextRule.level}::${nextRule.value.toLowerCase()}`;
      const filtered = prev.specialRules.filter(
        (r) =>
          r.id !== editingRuleId && `${r.level}::${r.value.toLowerCase()}` !== normKey
      );
      return {
        ...prev,
        specialRules: [nextRule, ...filtered],
      };
    });
    resetRuleForm();
  };

  const handleEditRule = (rule: WholesaleSpecialRule) => {
    const targetTab: SchemeModalTab =
      rule.mode === 'markup_from_wholesale' ? 'above_wholesale' : 'range_discount';
    setModalTab(targetTab);
    setEditingRuleId(rule.id);
    setRuleLevel(rule.level);
    setRuleValue(rule.value);
    setRuleLabel(rule.label);
    setRuleNote(rule.note ?? '');
    setTargetSearch(rule.label);
    setRuleDiscounts({ ...rule.discounts });
    setRuleMarkupPct(clampMarkupPct(rule.wholesaleMarkupPct ?? 5));
    setRuleMinQty(clampMinQty(rule.minQty ?? 6));
    setShowTargetDropdown(false);
  };

  const handleDeleteRule = (ruleId: string) => {
    setDraftConfig((prev) => ({
      ...prev,
      specialRules: prev.specialRules.filter((r) => r.id !== ruleId),
    }));
    if (editingRuleId === ruleId) {
      resetRuleForm();
    }
  };

  // ==================== EXCEL TEMPLATE & IMPORT: TAB 1 (POTONGAN RANGE %) ====================

  const handleDownloadRangeDiscountTemplate = () => {
    const sampleItem = items[0];
    const sampleDept = items[0]?.dept || 'FOOD';
    const sampleSubcat = items[0]?.subcategory || 'KURMA';
    void exportWorkbookXLSX('Template_Skema_Potongan_Range_Grosir.xlsx', [
      {
        name: 'Skema Potongan Range',
        rows: [
          {
            Level: 'Dept',
            Target: sampleDept,
            '1-5 (%)': 0,
            '6-20 (%)': 2,
            '21-50 (%)': 4,
            '51-99 (%)': 6,
            '100-299 (%)': 8,
            '>300 (%)': 10,
            Catatan: 'Contoh skema per Dept',
          },
          {
            Level: 'Subcategory',
            Target: sampleSubcat,
            '1-5 (%)': 0,
            '6-20 (%)': 3,
            '21-50 (%)': 5,
            '51-99 (%)': 7,
            '100-299 (%)': 9,
            '>300 (%)': 12,
            Catatan: 'Contoh skema per Subcategory',
          },
          {
            Level: 'Item',
            Target: sampleItem?.itemCode || '1006178',
            '1-5 (%)': 0,
            '6-20 (%)': 2.5,
            '21-50 (%)': 5,
            '51-99 (%)': 7.5,
            '100-299 (%)': 10,
            '>300 (%)': 12.5,
            Catatan: sampleItem?.itemName || 'Contoh skema per Item Code',
          },
        ],
      },
      {
        name: 'Panduan',
        rows: [
          {
            Kolom: 'Level',
            Wajib: 'Ya (atau kosong jika pakai kolom Item Code/SKU)',
            Keterangan: 'Isi salah satu: Dept, Subdept, Category, Subcategory, atau Item.',
          },
          {
            Kolom: 'Target',
            Wajib: 'Ya',
            Keterangan: 'Nama Dept/Subdept/Category/Subcategory atau Item Code/SKU.',
          },
          {
            Kolom: '1-5 (%) s.d. >300 (%)',
            Wajib: 'Ya',
            Keterangan: 'Persentase potongan harga dari H.Jual Retail (angka 0–99, misal 2.5 atau 5%).',
          },
          {
            Kolom: 'Catatan',
            Wajib: 'Opsional',
            Keterangan: 'Keterangan tambahan aturan potongan.',
          },
        ],
      },
    ]);
  };

  const handleImportRangeDiscountExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const importedRules: WholesaleSpecialRule[] = [];
      for (let i = 0; i < rawRows.length; i++) {
        const r = rawRows[i];
        const explicitLevel = parseRuleLevelText(
          pickExcelCell(r, ['Level', 'Dimensi', 'Tipe', 'Scope'])
        );
        const targetRaw = pickExcelCell(r, [
          'Target',
          'Nilai',
          'Value',
          'Item Code',
          'SKU',
          'Kode Item',
          'Subcategory',
          'Category',
          'Subdept',
          'Dept',
        ]);
        const cleanTarget = String(targetRaw ?? '').trim();
        if (!cleanTarget) continue;

        let resolvedLevel: WholesaleRuleLevel = explicitLevel ?? 'item';
        if (!explicitLevel) {
          if (pickExcelCell(r, ['Item Code', 'SKU', 'Kode Item']) !== undefined) {
            resolvedLevel = 'item';
          } else if (pickExcelCell(r, ['Subcategory', 'Subcat']) !== undefined) {
            resolvedLevel = 'subcategory';
          } else if (pickExcelCell(r, ['Category', 'Cat']) !== undefined) {
            resolvedLevel = 'category';
          } else if (pickExcelCell(r, ['Subdept']) !== undefined) {
            resolvedLevel = 'subdept';
          } else if (pickExcelCell(r, ['Dept']) !== undefined) {
            resolvedLevel = 'dept';
          }
        }

        const matchedItem =
          resolvedLevel === 'item'
            ? (itemLookupByCode.get(normalizeItemCodeExact(cleanTarget)) ??
              itemLookupByCode.get(normalizeItemCodeLoose(cleanTarget)))
            : undefined;

        const discounts: WholesaleDiscounts = {
          t1_5: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['1-5 (%)', '1-5', '1 - 5', 't1_5']) ?? 0)
          ),
          t6_20: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['6-20 (%)', '6-20', '6 - 20', 't6_20']) ?? 0)
          ),
          t21_50: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['21-50 (%)', '21-50', '21 - 50', 't21_50']) ?? 0)
          ),
          t51_99: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['51-99 (%)', '51-99', '51 - 99', 't51_99']) ?? 0)
          ),
          t100_299: clampDiscountPct(
            parseFlexibleNumber(
              pickExcelCell(r, ['100-299 (%)', '100-299', '100 - 299', 't100_299']) ?? 0
            )
          ),
          t300_plus: clampDiscountPct(
            parseFlexibleNumber(
              pickExcelCell(r, ['>300 (%)', '>300', '> 300', '>=300', '300+', 't300_plus']) ?? 0
            )
          ),
        };

        const noteRaw = pickExcelCell(r, ['Catatan', 'Note', 'Keterangan']);
        const finalValue = matchedItem ? matchedItem.itemCode : cleanTarget;
        const finalLabel = matchedItem
          ? `${matchedItem.itemCode} — ${matchedItem.itemName}`
          : cleanTarget;

        importedRules.push({
          id: `wrule-imp-${Date.now()}-${i}`,
          level: resolvedLevel,
          value: finalValue,
          label: finalLabel,
          mode: 'discount_pct',
          discounts,
          note: noteRaw ? String(noteRaw).trim() : undefined,
        });
      }

      if (importedRules.length === 0) {
        pushToast(
          'Tidak ditemukan baris valid pada file Excel. Pastikan kolom Level, Target, dan 1-5 (%) s.d. >300 (%) tersedia.',
          'warning'
        );
        return;
      }

      setDraftConfig((prev) => {
        const importedKeys = new Set(
          importedRules.map((x) => `${x.level}::${x.value.toLowerCase()}`)
        );
        const kept = prev.specialRules.filter(
          (r) => !importedKeys.has(`${r.level}::${r.value.toLowerCase()}`)
        );
        return {
          ...prev,
          specialRules: [...importedRules, ...kept],
        };
      });

      pushToast(
        `${importedRules.length} aturan Skema Potongan per Range berhasil di-import. Klik "Simpan Skema Grosir" untuk menerapkan.`,
        'success'
      );
    } catch {
      pushToast('Gagal membaca file Excel skema potongan harga grosir.', 'warning');
    }
  };

  // ==================== EXCEL TEMPLATE & IMPORT: TAB 2 (DI ATAS H.GRS) ====================

  const handleDownloadMarkupTemplate = () => {
    const sampleItem = items[0];
    void exportWorkbookXLSX('Template_Skema_Harga_Diatas_HGrs.xlsx', [
      {
        name: 'Skema Di Atas H.Grs',
        rows: [
          {
            Level: 'Item',
            Target: sampleItem?.itemCode || '1006178',
            'Tambahan % di Atas H.Grs': 5,
            'Minimal Qty (pcs)': 6,
            Catatan: sampleItem?.itemName || 'Contoh +5% dari H.Grs min 6 pcs',
          },
          {
            Level: 'Subcategory',
            Target: sampleItem?.subcategory || 'KURMA',
            'Tambahan % di Atas H.Grs': 7.5,
            'Minimal Qty (pcs)': 21,
            Catatan: 'Contoh +7.5% dari H.Grs min 21 pcs',
          },
        ],
      },
    ]);
  };

  const handleImportMarkupExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const importedRules: WholesaleSpecialRule[] = [];
      for (let i = 0; i < rawRows.length; i++) {
        const r = rawRows[i];
        const explicitLevel = parseRuleLevelText(
          pickExcelCell(r, ['Level', 'Dimensi', 'Tipe', 'Scope'])
        );
        const targetRaw = pickExcelCell(r, [
          'Target',
          'Nilai',
          'Value',
          'Item Code',
          'SKU',
          'Kode Item',
          'Subcategory',
          'Category',
          'Subdept',
          'Dept',
        ]);
        const cleanTarget = String(targetRaw ?? '').trim();
        if (!cleanTarget) continue;

        const resolvedLevel: WholesaleRuleLevel = explicitLevel ?? 'item';
        const matchedItem =
          resolvedLevel === 'item'
            ? (itemLookupByCode.get(normalizeItemCodeExact(cleanTarget)) ??
              itemLookupByCode.get(normalizeItemCodeLoose(cleanTarget)))
            : undefined;

        const markupRaw = pickExcelCell(r, [
          'Tambahan % di Atas H.Grs',
          'Tambahan %',
          'Markup %',
          'Selisih %',
          'Persen',
          '%',
        ]);
        const minQtyRaw = pickExcelCell(r, [
          'Minimal Qty (pcs)',
          'Minimal Qty',
          'Min Qty',
          'Min Pembelian',
          'Qty',
        ]);
        const noteRaw = pickExcelCell(r, ['Catatan', 'Note', 'Keterangan']);

        const finalValue = matchedItem ? matchedItem.itemCode : cleanTarget;
        const finalLabel = matchedItem
          ? `${matchedItem.itemCode} — ${matchedItem.itemName}`
          : cleanTarget;

        importedRules.push({
          id: `wrule-grs-imp-${Date.now()}-${i}`,
          level: resolvedLevel,
          value: finalValue,
          label: finalLabel,
          mode: 'markup_from_wholesale',
          discounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
          wholesaleMarkupPct: clampMarkupPct(parseFlexibleNumber(markupRaw ?? 0)),
          minQty: clampMinQty(parseFlexibleNumber(minQtyRaw ?? 1)),
          note: noteRaw ? String(noteRaw).trim() : undefined,
        });
      }

      if (importedRules.length === 0) {
        pushToast('Tidak ditemukan baris valid pada file Excel Skema Harga di Atas H.Grs.', 'warning');
        return;
      }

      setDraftConfig((prev) => {
        const importedKeys = new Set(
          importedRules.map((x) => `${x.level}::${x.value.toLowerCase()}`)
        );
        const kept = prev.specialRules.filter(
          (r) => !importedKeys.has(`${r.level}::${r.value.toLowerCase()}`)
        );
        return {
          ...prev,
          specialRules: [...importedRules, ...kept],
        };
      });

      pushToast(
        `${importedRules.length} aturan Skema Di Atas H.Grs berhasil di-import. Klik "Simpan Skema Grosir" untuk menerapkan.`,
        'success'
      );
    } catch {
      pushToast('Gagal membaca file Excel Skema Harga di Atas H.Grs.', 'warning');
    }
  };

  const handleCommitSchemeModal = async () => {
    setIsSavingConfig(true);
    try {
      const saved = await saveWholesalePricingConfig({
        ...draftConfig,
        standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
      });
      setConfig(saved);
      setShowSchemeModal(false);
      pushToast(
        `Pengaturan Harga Grosir disimpan (${saved.specialRules.length} aturan aktif, default tanpa potongan 0%).`,
        'success'
      );
    } finally {
      setIsSavingConfig(false);
    }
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

  // Live preview sample in Markup-from-H.Grs tab
  const selectedItemSample = useMemo(() => {
    if (ruleLevel !== 'item' || !ruleValue) return null;
    const hit = specialTargetOptions.find((o) => o.value === ruleValue);
    if (!hit) return null;
    return {
      masterGrs: hit.masterGrs ?? 0,
      sellPrice: hit.sellPrice ?? 0,
    };
  }, [ruleLevel, ruleValue, specialTargetOptions]);

  const markupPreviewRetail =
    selectedItemSample && selectedItemSample.sellPrice > 0 ? selectedItemSample.sellPrice : 100_000;
  const markupPreviewGrs =
    selectedItemSample && selectedItemSample.masterGrs > 0 ? selectedItemSample.masterGrs : 80_000;
  const markupPreviewResultPrice = Math.round(
    markupPreviewGrs * (1 + clampMarkupPct(ruleMarkupPct) / 100)
  );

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
                    return (
                      <td
                        key={tierDef.key}
                        title={
                          isFromGrs
                            ? `Range ${t.label}: H.Grs (${formatIDR(row.masterWholesalePrice)}) + ${t.wholesaleMarkupPct}% = ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                            : `Range ${t.label}: Diskon ${t.discountPct}% · Harga ${formatIDR(t.price)} · GM ${t.gmPct.toFixed(1)}%`
                        }
                        className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap ${
                          isFromGrs
                            ? 'bg-emerald-50/45 dark:bg-emerald-950/20'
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
                            isThinMargin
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

      {/* Modal: Pengaturan Potongan Harga Grosir — 2 Skema Terpisah (Default 0%, tanpa Standar) */}
      {showSchemeModal && (
        <div className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-4xl max-h-[90vh] flex flex-col shadow-2xl overflow-hidden">
            {/* Modal Header */}
            <div className="flex items-center justify-between px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/90">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-xl bg-[#DDD5B8] dark:bg-[#F9A602]/20 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602]">
                  <SlidersHorizontal className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="font-display font-bold text-sm sm:text-base text-[#5C4E0E] dark:text-white">
                    Pengaturan Potongan Harga Grosir
                  </h3>
                  <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    Default semua item tanpa potongan (0%). Pilih skema di bawah untuk mengatur potongan per range belanja atau harga di atas H.Grs Master.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowSchemeModal(false)}
                className="p-1.5 rounded-lg text-[#7A6A22] hover:bg-[#E8E2CC]/60 dark:text-slate-400 dark:hover:bg-slate-800"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* 2 Separated Scheme Tabs */}
            <div className="px-5 pt-3.5 pb-2 flex flex-wrap items-center gap-2 border-b border-[#E8E2CC]/70 dark:border-slate-800">
              <button
                type="button"
                onClick={() => switchModalTab('range_discount')}
                className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold transition-colors ${
                  modalTab === 'range_discount'
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                    : 'bg-[#FAF5E4] text-[#5C4E0E] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
                }`}
              >
                <Percent className="w-3.5 h-3.5" />
                1. Skema Potongan Harga per Range Belanja
                <span
                  className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                    modalTab === 'range_discount'
                      ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                      : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-200'
                  }`}
                >
                  {draftRangeDiscountRules.length}
                </span>
              </button>

              <button
                type="button"
                onClick={() => switchModalTab('above_wholesale')}
                className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold transition-colors ${
                  modalTab === 'above_wholesale'
                    ? 'bg-emerald-700 text-white dark:bg-emerald-500 dark:text-slate-950 shadow-xs'
                    : 'bg-[#FAF5E4] text-[#5C4E0E] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
                }`}
              >
                <TrendingUp className="w-3.5 h-3.5" />
                2. Skema Harga di Atas Harga Grosir (+XX% H.Grs)
                <span
                  className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                    modalTab === 'above_wholesale'
                      ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                      : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-200'
                  }`}
                >
                  {draftMarkupRules.length}
                </span>
              </button>
            </div>

            {/* Modal Body */}
            <div className="p-5 overflow-y-auto flex-1 space-y-4">
              {/* Priority + Import Excel Toolbar */}
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-indigo-200/80 dark:border-indigo-900/60 bg-indigo-50/55 dark:bg-indigo-950/30 px-3.5 py-2.5 text-[11px]">
                <div className="text-indigo-900 dark:text-indigo-200 flex flex-wrap items-center gap-1">
                  <span className="font-bold">Prioritas:</span>
                  <span>Item Code/Name</span>
                  <span>›</span>
                  <span>Subcategory</span>
                  <span>›</span>
                  <span>Category</span>
                  <span>›</span>
                  <span>Subdept</span>
                  <span>›</span>
                  <span>Dept</span>
                  <span>›</span>
                  <span className="opacity-75">Default 0%</span>
                </div>

                {modalTab === 'range_discount' ? (
                  <div className="flex flex-wrap items-center gap-1.5">
                    <input
                      ref={rangeImportInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) void handleImportRangeDiscountExcel(f);
                        e.target.value = '';
                      }}
                    />
                    <button
                      type="button"
                      onClick={handleDownloadRangeDiscountTemplate}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-semibold hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
                    >
                      <Download className="w-3 h-3" />
                      Template Excel
                    </button>
                    <button
                      type="button"
                      onClick={() => rangeImportInputRef.current?.click()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#5E5CE6] hover:bg-indigo-700 text-white font-bold shadow-2xs"
                    >
                      <Upload className="w-3 h-3" />
                      Import Excel
                    </button>
                  </div>
                ) : (
                  <div className="flex flex-wrap items-center gap-1.5">
                    <input
                      ref={markupImportInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) void handleImportMarkupExcel(f);
                        e.target.value = '';
                      }}
                    />
                    <button
                      type="button"
                      onClick={handleDownloadMarkupTemplate}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-semibold hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
                    >
                      <Download className="w-3 h-3" />
                      Template Excel
                    </button>
                    <button
                      type="button"
                      onClick={() => markupImportInputRef.current?.click()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow-2xs"
                    >
                      <Upload className="w-3 h-3" />
                      Import Excel
                    </button>
                  </div>
                )}
              </div>

              {/* Form Tambah / Edit Aturan */}
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800/50 p-4 space-y-3.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h4 className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                    {editingRuleId
                      ? modalTab === 'range_discount'
                        ? 'Edit Aturan Potongan Harga per Range Belanja'
                        : 'Edit Aturan Harga di Atas Harga Grosir (+XX% H.Grs)'
                      : modalTab === 'range_discount'
                        ? 'Tambah Aturan Potongan Harga per Range Belanja'
                        : 'Tambah Aturan Harga di Atas Harga Grosir (+XX% H.Grs)'}
                  </h4>
                  {editingRuleId && (
                    <button
                      type="button"
                      onClick={resetRuleForm}
                      className="text-[11px] font-semibold text-rose-600 hover:underline"
                    >
                      Batal Edit
                    </button>
                  )}
                </div>

                {/* Level Selector Pills */}
                <div className="space-y-1.5">
                  <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300">
                    Pilih Dimensi / Target
                  </label>
                  <div className="flex flex-wrap gap-1.5">
                    {RULE_LEVEL_ORDER.map((lvl) => (
                      <button
                        key={lvl}
                        type="button"
                        onClick={() => {
                          setRuleLevel(lvl);
                          setRuleValue('');
                          setRuleLabel('');
                          setTargetSearch('');
                          setShowTargetDropdown(false);
                        }}
                        className={`px-2.5 py-1 rounded-lg border text-[11px] font-semibold transition-colors ${
                          ruleLevel === lvl
                            ? 'border-[#5E5CE6] bg-indigo-50 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 hover:border-[#C9BE98]'
                        }`}
                      >
                        {WHOLESALE_RULE_LEVEL_LABELS[lvl]}
                      </button>
                    ))}
                  </div>
                </div>

                {/* Searchable Target Value & Optional Note */}
                <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5">
                  <div ref={targetPickerRef} className="sm:col-span-8 relative">
                    <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300 mb-1">
                      {WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]}
                    </label>
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                      <input
                        type="text"
                        value={targetSearch}
                        onFocus={() => setShowTargetDropdown(true)}
                        onChange={(e) => {
                          setTargetSearch(e.target.value);
                          setShowTargetDropdown(true);
                          if (ruleLevel !== 'item') {
                            setRuleValue(e.target.value);
                            setRuleLabel(e.target.value);
                          } else {
                            setRuleValue('');
                            setRuleLabel('');
                          }
                        }}
                        placeholder={
                          ruleLevel === 'item'
                            ? 'Cari & pilih Item Code atau Item Name...'
                            : `Cari & pilih ${WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]}...`
                        }
                        className="w-full pl-8 pr-8 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white"
                      />
                      {targetSearch && (
                        <button
                          type="button"
                          onClick={() => {
                            setTargetSearch('');
                            setRuleValue('');
                            setRuleLabel('');
                          }}
                          className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </div>

                    {showTargetDropdown && (
                      <div className="absolute left-0 right-0 top-full mt-1 z-50 max-h-56 overflow-y-auto rounded-xl border border-[#DDD5B8] dark:border-slate-700 bg-white dark:bg-slate-900 shadow-xl py-1">
                        {filteredTargetOptions.length === 0 ? (
                          <div className="px-3 py-2 text-[11px] text-[#7A6A22] dark:text-slate-400">
                            Tidak ada pilihan cocok.
                          </div>
                        ) : (
                          filteredTargetOptions.map((opt) => {
                            const isSel = opt.value.toLowerCase() === ruleValue.toLowerCase();
                            return (
                              <button
                                key={opt.value}
                                type="button"
                                onClick={() => {
                                  setRuleValue(opt.value);
                                  setRuleLabel(opt.label);
                                  setTargetSearch(opt.label);
                                  setShowTargetDropdown(false);
                                }}
                                className={`w-full px-3 py-1.5 text-left text-xs flex items-center justify-between gap-2 transition-colors ${
                                  isSel
                                    ? 'bg-indigo-50 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                                    : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200'
                                }`}
                              >
                                <span className="truncate">{opt.label}</span>
                                {opt.meta && (
                                  <span className="text-[10px] text-[#7A6A22] dark:text-slate-400 shrink-0 font-mono-num">
                                    {opt.meta}
                                  </span>
                                )}
                              </button>
                            );
                          })
                        )}
                      </div>
                    )}
                  </div>

                  <div className="sm:col-span-4">
                    <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300 mb-1">
                      Catatan (Opsional)
                    </label>
                    <input
                      type="text"
                      value={ruleNote}
                      onChange={(e) => setRuleNote(e.target.value)}
                      placeholder={
                        modalTab === 'range_discount' ? 'Contoh: Grosir Kurma' : 'Contoh: Markup +5%'
                      }
                      className="w-full px-2.5 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white"
                    />
                  </div>
                </div>

                {/* Tab-Specific Parameter Inputs */}
                {modalTab === 'range_discount' ? (
                  <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                    {WHOLESALE_TIERS.map((tier) => (
                      <div key={tier.key}>
                        <label className="block text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300 mb-1">
                          Qty {tier.label} (%)
                        </label>
                        <div className="relative">
                          <input
                            type="number"
                            min={0}
                            max={99}
                            step={0.5}
                            value={ruleDiscounts[tier.key]}
                            onChange={(e) =>
                              setRuleDiscounts((prev) => ({
                                ...prev,
                                [tier.key]: clampDiscountPct(e.target.value),
                              }))
                            }
                            className="w-full pr-6 pl-2 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-right font-mono-num text-xs font-bold text-[#5C4E0E] dark:text-white"
                          />
                          <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] text-[#7A6A22] dark:text-slate-400">
                            %
                          </span>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="space-y-3">
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-white dark:bg-slate-900 p-3 space-y-1">
                        <label className="block text-[11px] font-bold text-emerald-800 dark:text-emerald-300">
                          Selisih / Tambahan di Atas H.Grs (%)
                        </label>
                        <div className="relative">
                          <span className="absolute left-2.5 top-1/2 -translate-y-1/2 text-xs font-bold text-emerald-700 dark:text-emerald-400">
                            +
                          </span>
                          <input
                            type="number"
                            min={0}
                            max={500}
                            step={0.5}
                            value={ruleMarkupPct}
                            onChange={(e) => setRuleMarkupPct(clampMarkupPct(e.target.value))}
                            className="w-full pl-6 pr-7 py-1.5 rounded-lg border border-emerald-300 dark:border-emerald-700 bg-[#FDF9EC]/50 dark:bg-slate-800 text-right font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white"
                          />
                          <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                            %
                          </span>
                        </div>
                        <p className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          Rumus: <strong>H.Grs (Master) × (1 + {ruleMarkupPct}%)</strong>
                        </p>
                      </div>

                      <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-white dark:bg-slate-900 p-3 space-y-1">
                        <label className="block text-[11px] font-bold text-emerald-800 dark:text-emerald-300">
                          Minimal Pembelian (Qty pcs)
                        </label>
                        <div className="relative">
                          <input
                            type="number"
                            min={1}
                            max={100000}
                            step={1}
                            value={ruleMinQty}
                            onChange={(e) => setRuleMinQty(clampMinQty(e.target.value))}
                            className="w-full pl-3 pr-10 py-1.5 rounded-lg border border-emerald-300 dark:border-emerald-700 bg-[#FDF9EC]/50 dark:bg-slate-800 text-right font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white"
                          />
                          <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                            pcs
                          </span>
                        </div>
                        <p className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          Range di bawah {ruleMinQty} pcs tetap harga H.Jual Retail normal (0% potongan).
                        </p>
                      </div>
                    </div>

                    {/* Live Preview for +XX% dari H.Grs */}
                    <div className="rounded-xl border border-emerald-200/80 dark:border-emerald-900/60 bg-emerald-50/40 dark:bg-emerald-950/20 p-3 space-y-1.5">
                      <div className="text-[10px] font-bold text-emerald-900 dark:text-emerald-300">
                        Simulasi Penerapan Range (
                        {selectedItemSample && selectedItemSample.masterGrs > 0
                          ? `Data Item Terpilih · H.Grs ${formatIDR(selectedItemSample.masterGrs)}`
                          : 'Contoh H.Grs Rp 80.000 · H.Jual Rp 100.000'}
                        )
                      </div>
                      <div className="grid grid-cols-3 sm:grid-cols-6 gap-1.5 text-[10px] font-mono-num">
                        {WHOLESALE_TIERS.map((tier) => {
                          const qualifies = tierQualifiesForMinQty(tier, ruleMinQty);
                          const samplePrice = qualifies
                            ? markupPreviewResultPrice
                            : markupPreviewRetail;
                          return (
                            <div
                              key={tier.key}
                              className={`rounded-lg px-2 py-1 border ${
                                qualifies
                                  ? 'bg-emerald-100/80 dark:bg-emerald-950/70 border-emerald-300 dark:border-emerald-700 text-emerald-900 dark:text-emerald-200'
                                  : 'bg-white dark:bg-slate-900 border-[#E8E2CC] dark:border-slate-700 text-slate-600 dark:text-slate-400'
                              }`}
                            >
                              <div className="font-semibold">
                                {tier.label} {qualifies ? `(+${ruleMarkupPct}%)` : '(0%)'}
                              </div>
                              <div className="font-bold">{formatIDR(samplePrice)}</div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  </div>
                )}

                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={handleSaveRuleToDraft}
                    className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-white dark:text-slate-950 text-xs font-bold transition-colors ${
                      modalTab === 'above_wholesale'
                        ? 'bg-emerald-700 hover:bg-emerald-800 dark:bg-emerald-500 dark:hover:bg-emerald-400'
                        : 'bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500'
                    }`}
                  >
                    <Plus className="w-3.5 h-3.5" />
                    {editingRuleId ? 'Simpan Perubahan Aturan' : 'Tambah Aturan'}
                  </button>
                </div>
              </div>

              {/* Separate Active Rules Table per Tab */}
              {modalTab === 'range_discount' ? (
                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-x-auto">
                  <table className="w-full text-[11px]">
                    <thead className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <tr>
                        <th className="px-3 py-2 text-left whitespace-nowrap">Level</th>
                        <th className="px-3 py-2 text-left">Target</th>
                        {WHOLESALE_TIERS.map((t) => (
                          <th key={t.key} className="px-2 py-2 text-right whitespace-nowrap">
                            {t.label}
                          </th>
                        ))}
                        <th className="px-2.5 py-2 text-center whitespace-nowrap">Aksi</th>
                      </tr>
                    </thead>
                    <tbody>
                      {draftRangeDiscountRules.length === 0 ? (
                        <tr>
                          <td
                            colSpan={9}
                            className="py-6 text-center text-[#7A6A22] dark:text-slate-400"
                          >
                            Belum ada aturan Skema Potongan Harga per Range Belanja. Tambah manual di atas atau klik <strong>Import Excel</strong>.
                          </td>
                        </tr>
                      ) : (
                        draftRangeDiscountRules.map((rule) => (
                          <tr
                            key={rule.id}
                            className={`border-t border-[#E8E2CC] dark:border-slate-800 ${
                              editingRuleId === rule.id
                                ? 'bg-indigo-50/50 dark:bg-indigo-950/30'
                                : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                            }`}
                          >
                            <td className="px-3 py-2 whitespace-nowrap">
                              <span
                                className={`inline-flex items-center px-2 py-0.5 rounded-full border text-[10px] font-bold ${LEVEL_BADGE_STYLES[rule.level]}`}
                              >
                                {WHOLESALE_RULE_LEVEL_LABELS[rule.level]}
                              </span>
                            </td>
                            <td className="px-3 py-2 max-w-[230px]">
                              <div
                                className="font-semibold text-[#5C4E0E] dark:text-white truncate"
                                title={rule.label}
                              >
                                {rule.label}
                              </div>
                              {rule.note && (
                                <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate">
                                  {rule.note}
                                </div>
                              )}
                            </td>
                            {WHOLESALE_TIERS.map((t) => (
                              <td
                                key={t.key}
                                className="px-2 py-2 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap"
                              >
                                -{rule.discounts[t.key]}%
                              </td>
                            ))}
                            <td className="px-2.5 py-2 text-center whitespace-nowrap">
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  title="Edit aturan"
                                  onClick={() => handleEditRule(rule)}
                                  className="p-1 rounded-md text-[#7A6A22] hover:bg-[#FAF5E4] dark:text-slate-300 dark:hover:bg-slate-800"
                                >
                                  <Edit3 className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  title="Hapus aturan"
                                  onClick={() => handleDeleteRule(rule.id)}
                                  className="p-1 rounded-md text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              ) : (
                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-x-auto">
                  <table className="w-full text-[11px]">
                    <thead className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <tr>
                        <th className="px-3 py-2 text-left whitespace-nowrap">Level</th>
                        <th className="px-3 py-2 text-left">Target</th>
                        <th className="px-2.5 py-2 text-right whitespace-nowrap">Tambahan (%)</th>
                        <th className="px-2.5 py-2 text-right whitespace-nowrap">Min Qty</th>
                        {WHOLESALE_TIERS.map((t) => (
                          <th key={t.key} className="px-2 py-2 text-right whitespace-nowrap">
                            {t.label}
                          </th>
                        ))}
                        <th className="px-2.5 py-2 text-center whitespace-nowrap">Aksi</th>
                      </tr>
                    </thead>
                    <tbody>
                      {draftMarkupRules.length === 0 ? (
                        <tr>
                          <td
                            colSpan={11}
                            className="py-6 text-center text-[#7A6A22] dark:text-slate-400"
                          >
                            Belum ada aturan Skema Harga di Atas Harga Grosir. Tambahkan di form atas untuk mengatur harga jual = H.Grs Master + XX% mulai minimal qty tertentu.
                          </td>
                        </tr>
                      ) : (
                        draftMarkupRules.map((rule) => {
                          const mPct = clampMarkupPct(rule.wholesaleMarkupPct ?? 0);
                          const mQty = clampMinQty(rule.minQty ?? 1);
                          return (
                            <tr
                              key={rule.id}
                              className={`border-t border-[#E8E2CC] dark:border-slate-800 ${
                                editingRuleId === rule.id
                                  ? 'bg-emerald-50/50 dark:bg-emerald-950/30'
                                  : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                              }`}
                            >
                              <td className="px-3 py-2 whitespace-nowrap">
                                <span
                                  className={`inline-flex items-center px-2 py-0.5 rounded-full border text-[10px] font-bold ${LEVEL_BADGE_STYLES[rule.level]}`}
                                >
                                  {WHOLESALE_RULE_LEVEL_LABELS[rule.level]}
                                </span>
                              </td>
                              <td className="px-3 py-2 max-w-[200px]">
                                <div
                                  className="font-semibold text-[#5C4E0E] dark:text-white truncate"
                                  title={rule.label}
                                >
                                  {rule.label}
                                </div>
                                {rule.note && (
                                  <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate">
                                    {rule.note}
                                  </div>
                                )}
                              </td>
                              <td className="px-2.5 py-2 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                                +{mPct}%
                              </td>
                              <td className="px-2.5 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                                ≥ {mQty.toLocaleString('id-ID')} pcs
                              </td>
                              {WHOLESALE_TIERS.map((t) => {
                                const qualifies = tierQualifiesForMinQty(t, mQty);
                                return (
                                  <td
                                    key={t.key}
                                    className={`px-2 py-2 text-right font-mono-num whitespace-nowrap ${
                                      qualifies
                                        ? 'font-bold text-emerald-700 dark:text-emerald-400'
                                        : 'text-slate-400 dark:text-slate-500'
                                    }`}
                                  >
                                    {qualifies ? `+${mPct}%` : '0%'}
                                  </td>
                                );
                              })}
                              <td className="px-2.5 py-2 text-center whitespace-nowrap">
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    title="Edit aturan"
                                    onClick={() => handleEditRule(rule)}
                                    className="p-1 rounded-md text-[#7A6A22] hover:bg-[#FAF5E4] dark:text-slate-300 dark:hover:bg-slate-800"
                                  >
                                    <Edit3 className="w-3.5 h-3.5" />
                                  </button>
                                  <button
                                    type="button"
                                    title="Hapus aturan"
                                    onClick={() => handleDeleteRule(rule.id)}
                                    className="p-1 rounded-md text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40"
                                  >
                                    <Trash2 className="w-3.5 h-3.5" />
                                  </button>
                                </div>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            {/* Modal Footer */}
            <div className="flex items-center justify-end gap-2 px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900">
              <button
                type="button"
                onClick={() => setShowSchemeModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={isSavingConfig}
                onClick={() => void handleCommitSchemeModal()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors disabled:opacity-50"
              >
                <Save className="w-3.5 h-3.5" />
                {isSavingConfig ? 'Menyimpan...' : 'Simpan Skema Grosir'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
