import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ChevronLeft,
  ChevronRight,
  Download,
  Filter,
  Percent,
  RotateCcw,
  Save,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  SimulasiHargaRow,
  TargetGmRule,
  TargetGmRuleLevel,
  extractRuleItemCode,
  formatPeriodKey,
  resolveRuleGmPctForPeriod,
  resolveTargetGmForRow,
} from '../../utils/promoMerchEngine';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import { normalizeTagCode } from '../../utils/tagProductRules';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import { ModuleTablePagination } from '../common/ModuleTablePagination';

export type TargetGmSelectorLevel =
  | 'tagProduct'
  | 'dept'
  | 'subdept'
  | 'category'
  | 'subcategory'
  | 'itemCode';

const SELECTOR_TABS: ReadonlyArray<{
  id: TargetGmSelectorLevel;
  buttonLabel: string;
  colHeader: string;
}> = [
  { id: 'tagProduct', buttonLabel: 'Tag', colHeader: 'Tag' },
  { id: 'dept', buttonLabel: 'Dept', colHeader: 'Dept' },
  { id: 'subdept', buttonLabel: 'Subdept', colHeader: 'Subdept' },
  { id: 'category', buttonLabel: 'Cat', colHeader: 'Cat' },
  { id: 'subcategory', buttonLabel: 'Subcat', colHeader: 'Subcat' },
  { id: 'itemCode', buttonLabel: 'Item Name', colHeader: 'Item Name' },
];

const MONTHS_SHORT = [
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

interface DimensionRowItem {
  key: string;
  ruleValue: string;
  primaryLabel: string;
  subLabel?: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  tagProduct: string;
  productRole: string;
  skuCount: number;
  sampleRow: SimulasiHargaRow;
}

function normMatchKey(level: TargetGmSelectorLevel, raw: string): string {
  const t = String(raw || '').trim();
  if (!t || t === '-') return '';
  if (level === 'itemCode') {
    const code = extractRuleItemCode(t);
    return normalizeItemCodeExact(code) || code.toLowerCase();
  }
  if (level === 'tagProduct') {
    return normalizeTagCode(t) || t.toUpperCase();
  }
  return t.replace(/\s+/g, ' ').toLowerCase();
}

function fmtCellInput(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val) || val <= 0) return '';
  return Number.isInteger(val) ? String(val) : String(Math.round(val * 100) / 100);
}

interface InlineGmCellInputProps {
  value: number | null;
  placeholder?: string;
  tooltip?: string;
  isActiveMonth?: boolean;
  isDirect?: boolean;
  disabled?: boolean;
  onCommit: (nextVal: number | null) => void;
}

const InlineGmCellInput: React.FC<InlineGmCellInputProps> = ({
  value,
  placeholder,
  tooltip,
  isActiveMonth,
  isDirect,
  disabled = false,
  onCommit,
}) => {
  const [text, setText] = useState<string>(() => fmtCellInput(value));
  const [focused, setFocused] = useState(false);

  useEffect(() => {
    if (!focused) {
      setText(fmtCellInput(value));
    }
  }, [value, focused]);

  const commitValue = () => {
    const cleaned = text.replace(/%/g, '').replace(',', '.').trim();
    if (!cleaned) {
      onCommit(null);
      return;
    }
    const parsed = Number(cleaned);
    if (!Number.isFinite(parsed) || parsed <= 0) {
      onCommit(null);
      setText('');
      return;
    }
    const clamped = Math.max(1, Math.min(95, Math.round(parsed * 100) / 100));
    onCommit(clamped);
    setText(fmtCellInput(clamped));
  };

  return (
    <input
      type="text"
      inputMode="decimal"
      disabled={disabled}
      value={text}
      placeholder={placeholder}
      title={tooltip}
      onFocus={(e) => {
        if (disabled) return;
        setFocused(true);
        e.currentTarget.select();
      }}
      onChange={(e) => {
        if (disabled) return;
        setText(e.target.value);
      }}
      onBlur={() => {
        if (disabled) return;
        setFocused(false);
        commitValue();
      }}
      onKeyDown={(e) => {
        if (disabled) return;
        if (e.key === 'Enter') {
          e.currentTarget.blur();
        } else if (e.key === 'Escape') {
          setText(fmtCellInput(value));
          setFocused(false);
          e.currentTarget.blur();
        }
      }}
      className={`w-[58px] px-1.5 py-1 rounded-md text-right font-mono-num text-[11px] transition-colors focus:outline-none focus:ring-1 focus:ring-[#5E5CE6] dark:focus:ring-[#F9A602] disabled:opacity-65 disabled:cursor-not-allowed ${
        isDirect
          ? isActiveMonth
            ? 'bg-amber-50 dark:bg-amber-950/60 border border-amber-400 dark:border-amber-500 text-[#5C4E0E] dark:text-amber-200 font-bold'
            : 'bg-indigo-50/70 dark:bg-indigo-950/50 border border-indigo-300 dark:border-indigo-700 text-[#5C4E0E] dark:text-indigo-200 font-bold'
          : isActiveMonth
            ? 'bg-[#FDF9EC] dark:bg-slate-800/90 border border-[#DDD5B8] dark:border-slate-600 text-slate-600 dark:text-slate-300 placeholder:text-[#7A6A22]/55 dark:placeholder:text-slate-500'
            : 'bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-slate-600 dark:text-slate-300 placeholder:text-slate-400/75 dark:placeholder:text-slate-600'
      }`}
    />
  );
};

export interface SimulasiHargaTargetGmSectionProps {
  liveRows: SimulasiHargaRow[];
  rules: TargetGmRule[];
  targetGmTotalPct: number;
  activeYear: number;
  activeMonth: number;
  canEdit?: boolean;
  canExport?: boolean;
  onChangeRulesLive: (nextRules: TargetGmRule[]) => void;
  onSaveRulesPersist: (nextRules: TargetGmRule[]) => void;
}

export const SimulasiHargaTargetGmSection: React.FC<SimulasiHargaTargetGmSectionProps> = ({
  liveRows,
  rules,
  targetGmTotalPct,
  activeYear,
  activeMonth,
  canEdit = true,
  canExport = true,
  onChangeRulesLive,
  onSaveRulesPersist,
}) => {
  // Default to Subcat as requested ("penentuan target gm% per subcategory")
  const [selectedLevel, setSelectedLevel] = useState<TargetGmSelectorLevel>('subcategory');
  const [tableYear, setTableYear] = useState<number>(activeYear);
  const [searchQuery, setSearchQuery] = useState('');
  const [filterDepts, setFilterDepts] = useState<string[]>([]);
  const [filterSubdepts, setFilterSubdepts] = useState<string[]>([]);
  const [filterCategories, setFilterCategories] = useState<string[]>([]);
  const [filterStatuses, setFilterStatuses] = useState<string[]>([]);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);
  const [hasUnsavedEdits, setHasUnsavedEdits] = useState(false);

  // Sync table year when user changes Simulasi Harga's active year
  useEffect(() => {
    setTableYear(activeYear);
  }, [activeYear]);

  // Reset pagination & level-irrelevant filters when level changes
  useEffect(() => {
    setPage(1);
    setSearchQuery('');
    setFilterDepts([]);
    setFilterSubdepts([]);
    setFilterCategories([]);
    setFilterStatuses([]);
  }, [selectedLevel]);

  // Pre-build quick lookup map of existing rules for all 6 selector levels
  const ruleLookup = useMemo(() => {
    const byLevel = new Map<TargetGmSelectorLevel, Map<string, TargetGmRule>>();
    const countByLevel: Record<TargetGmSelectorLevel, number> = {
      tagProduct: 0,
      dept: 0,
      subdept: 0,
      category: 0,
      subcategory: 0,
      itemCode: 0,
    };

    for (let i = 0; i < rules.length; i++) {
      const r = rules[i];
      if (r.level === 'productRole') continue;
      const lvl = r.level as TargetGmSelectorLevel;
      const hasAnyValue =
        (typeof r.targetGmPct === 'number' && r.targetGmPct > 0) ||
        Boolean(
          r.monthlyTargetGmPct &&
            Object.values(r.monthlyTargetGmPct).some((v) => typeof v === 'number' && v > 0)
        );
      if (!hasAnyValue) continue;

      const key = normMatchKey(lvl, r.value);
      if (!key) continue;

      let map = byLevel.get(lvl);
      if (!map) {
        map = new Map();
        byLevel.set(lvl, map);
      }
      if (!map.has(key)) {
        map.set(key, r);
        countByLevel[lvl] += 1;
      }
      if (lvl === 'itemCode') {
        const loose = normalizeItemCodeLoose(extractRuleItemCode(r.value));
        if (loose && !map.has(loose)) {
          map.set(loose, r);
        }
      }
    }

    return { byLevel, countByLevel };
  }, [rules]);

  // Build unique dimension rows for the active selector level from liveRows
  const dimensionRows = useMemo<DimensionRowItem[]>(() => {
    const map = new Map<string, DimensionRowItem>();

    for (let i = 0; i < liveRows.length; i++) {
      const row = liveRows[i];
      let rawVal = '';
      let primaryLabel = '';
      let subLabel: string | undefined;

      switch (selectedLevel) {
        case 'tagProduct': {
          rawVal = (row.tagProduct || '').trim();
          if (!rawVal || rawVal === '-') continue;
          primaryLabel = rawVal;
          subLabel = row.productRole && row.productRole !== 'LAINNYA' ? row.productRole : undefined;
          break;
        }
        case 'dept': {
          rawVal = (row.dept || '').trim();
          if (!rawVal || rawVal === '-') continue;
          primaryLabel = rawVal;
          break;
        }
        case 'subdept': {
          rawVal = (row.subdept || '').trim();
          if (!rawVal || rawVal === '-') continue;
          primaryLabel = rawVal;
          subLabel = row.dept || undefined;
          break;
        }
        case 'category': {
          rawVal = (row.category || '').trim();
          if (!rawVal || rawVal === '-') continue;
          primaryLabel = rawVal;
          subLabel = [row.dept, row.subdept].filter(Boolean).join(' › ') || undefined;
          break;
        }
        case 'subcategory': {
          rawVal = (row.subcategory || '').trim();
          if (!rawVal || rawVal === '-') continue;
          primaryLabel = rawVal;
          subLabel = [row.dept, row.category].filter(Boolean).join(' › ') || undefined;
          break;
        }
        case 'itemCode': {
          rawVal = (row.itemCode || '').trim();
          if (!rawVal) continue;
          primaryLabel = row.itemName || rawVal;
          subLabel = `${rawVal}${row.subcategory ? ` · ${row.subcategory}` : ''}`;
          break;
        }
      }

      const key = normMatchKey(selectedLevel, rawVal);
      if (!key) continue;

      const existing = map.get(key);
      if (existing) {
        existing.skuCount += 1;
      } else {
        map.set(key, {
          key,
          ruleValue: rawVal,
          primaryLabel,
          subLabel,
          dept: row.dept || '-',
          subdept: row.subdept || '-',
          category: row.category || '-',
          subcategory: row.subcategory || '-',
          tagProduct: row.tagProduct || '-',
          productRole: row.productRole || 'LAINNYA',
          skuCount: 1,
          sampleRow: row,
        });
      }
    }

    return Array.from(map.values()).sort((a, b) =>
      a.primaryLabel.localeCompare(b.primaryLabel, 'id')
    );
  }, [liveRows, selectedLevel]);

  const filterOptions = useMemo(() => {
    const depts = new Set<string>();
    const subdepts = new Set<string>();
    const cats = new Set<string>();
    for (let i = 0; i < dimensionRows.length; i++) {
      const r = dimensionRows[i];
      if (r.dept && r.dept !== '-') depts.add(r.dept);
      if (r.subdept && r.subdept !== '-') subdepts.add(r.subdept);
      if (r.category && r.category !== '-') cats.add(r.category);
    }
    return {
      depts: Array.from(depts).sort((a, b) => a.localeCompare(b, 'id')),
      subdepts: Array.from(subdepts).sort((a, b) => a.localeCompare(b, 'id')),
      categories: Array.from(cats).sort((a, b) => a.localeCompare(b, 'id')),
    };
  }, [dimensionRows]);

  const getDirectRuleForItem = (item: DimensionRowItem): TargetGmRule | undefined => {
    const lvlMap = ruleLookup.byLevel.get(selectedLevel);
    if (!lvlMap) return undefined;
    const hit = lvlMap.get(item.key);
    if (hit) return hit;
    if (selectedLevel === 'itemCode') {
      const loose = normalizeItemCodeLoose(item.ruleValue);
      if (loose) return lvlMap.get(loose);
    }
    return undefined;
  };

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const deptSet = filterDepts.length > 0 ? new Set(filterDepts) : null;
    const subdeptSet = filterSubdepts.length > 0 ? new Set(filterSubdepts) : null;
    const catSet = filterCategories.length > 0 ? new Set(filterCategories) : null;
    const statusSet = filterStatuses.length > 0 ? new Set(filterStatuses) : null;
    const yearPrefix = `${tableYear}-`;

    return dimensionRows.filter((item) => {
      if (deptSet && !deptSet.has(item.dept)) return false;
      if (subdeptSet && !subdeptSet.has(item.subdept)) return false;
      if (catSet && !catSet.has(item.category)) return false;

      if (statusSet) {
        const direct = getDirectRuleForItem(item);
        const hasForYear = Boolean(
          direct &&
            ((direct.targetGmPct ?? 0) > 0 ||
              (direct.monthlyTargetGmPct &&
                Object.entries(direct.monthlyTargetGmPct).some(
                  ([k, v]) => k.startsWith(yearPrefix) && typeof v === 'number' && v > 0
                )))
        );
        const st = hasForYear ? 'Sudah Diisi' : 'Belum Diisi';
        if (!statusSet.has(st)) return false;
      }

      if (q) {
        const match =
          item.primaryLabel.toLowerCase().includes(q) ||
          item.ruleValue.toLowerCase().includes(q) ||
          (item.subLabel?.toLowerCase().includes(q) ?? false);
        if (!match) return false;
      }
      return true;
    });
  }, [
    dimensionRows,
    searchQuery,
    filterDepts,
    filterSubdepts,
    filterCategories,
    filterStatuses,
    tableYear,
    ruleLookup,
    selectedLevel,
  ]);

  useEffect(() => {
    setPage(1);
  }, [searchQuery, filterDepts, filterSubdepts, filterCategories, filterStatuses, tableYear]);

  const pagedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, page, pageSize]);

  // Rules helper excluding the current level to preview inherited fallback placeholder cleanly
  const parentFallbackRules = useMemo(() => {
    const priorityOrder: TargetGmRuleLevel[] = [
      'itemCode',
      'subcategory',
      'category',
      'subdept',
      'dept',
      'tagProduct',
      'productRole',
    ];
    const currentIdx = priorityOrder.indexOf(selectedLevel);
    const allowedParents = new Set(priorityOrder.slice(currentIdx + 1));
    return rules.filter((r) => allowedParents.has(r.level));
  }, [rules, selectedLevel]);

  // Update a single month's Target GM% for a dimension row (live update to Simulasi Harga!)
  const handleMonthChange = (
    item: DimensionRowItem,
    month1: number,
    nextVal: number | null
  ) => {
    const pKey = formatPeriodKey(tableYear, month1);
    const targetNorm = item.key;
    const targetLoose =
      selectedLevel === 'itemCode' ? normalizeItemCodeLoose(item.ruleValue) : '';

    const matchRule = (r: TargetGmRule): boolean => {
      if (r.level !== selectedLevel) return false;
      const rn = normMatchKey(selectedLevel, r.value);
      if (rn === targetNorm) return true;
      if (selectedLevel === 'itemCode' && targetLoose) {
        return normalizeItemCodeLoose(extractRuleItemCode(r.value)) === targetLoose;
      }
      return false;
    };

    const existingIdx = rules.findIndex(matchRule);
    let nextRules: TargetGmRule[];

    if (existingIdx >= 0) {
      const prevRule = rules[existingIdx];
      const nextMonthly: Record<string, number> = { ...(prevRule.monthlyTargetGmPct ?? {}) };
      if (nextVal === null) {
        delete nextMonthly[pKey];
      } else {
        nextMonthly[pKey] = nextVal;
      }
      const hasRemainingMonthly = Object.keys(nextMonthly).length > 0;
      const hasDefaultPct = (prevRule.targetGmPct ?? 0) > 0;

      if (!hasRemainingMonthly && !hasDefaultPct) {
        nextRules = rules.filter((_, i) => i !== existingIdx);
      } else {
        nextRules = rules.map((r, i) =>
          i === existingIdx
            ? {
                ...r,
                monthlyTargetGmPct: hasRemainingMonthly ? nextMonthly : undefined,
              }
            : r
        );
      }
    } else if (nextVal !== null) {
      nextRules = [
        ...rules,
        {
          id: `tgm-${selectedLevel}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          level: selectedLevel,
          value: item.ruleValue,
          targetGmPct: 0,
          monthlyTargetGmPct: { [pKey]: nextVal },
        },
      ];
    } else {
      return;
    }

    setHasUnsavedEdits(true);
    onChangeRulesLive(nextRules);
  };

  // Apply one Target GM% value across all 12 months of `tableYear`
  const handleApplyAllMonthsForYear = (
    item: DimensionRowItem,
    nextVal: number | null
  ) => {
    const targetNorm = item.key;
    const targetLoose =
      selectedLevel === 'itemCode' ? normalizeItemCodeLoose(item.ruleValue) : '';

    const matchRule = (r: TargetGmRule): boolean => {
      if (r.level !== selectedLevel) return false;
      const rn = normMatchKey(selectedLevel, r.value);
      if (rn === targetNorm) return true;
      if (selectedLevel === 'itemCode' && targetLoose) {
        return normalizeItemCodeLoose(extractRuleItemCode(r.value)) === targetLoose;
      }
      return false;
    };

    const existingIdx = rules.findIndex(matchRule);
    let nextRules: TargetGmRule[];

    if (existingIdx >= 0) {
      const prevRule = rules[existingIdx];
      const nextMonthly: Record<string, number> = { ...(prevRule.monthlyTargetGmPct ?? {}) };
      for (let m = 1; m <= 12; m++) {
        const pk = formatPeriodKey(tableYear, m);
        if (nextVal === null) {
          delete nextMonthly[pk];
        } else {
          nextMonthly[pk] = nextVal;
        }
      }
      const hasRemainingMonthly = Object.keys(nextMonthly).length > 0;
      const nextDefault = nextVal === null ? 0 : prevRule.targetGmPct;

      if (!hasRemainingMonthly && nextDefault <= 0) {
        nextRules = rules.filter((_, i) => i !== existingIdx);
      } else {
        nextRules = rules.map((r, i) =>
          i === existingIdx
            ? {
                ...r,
                targetGmPct: nextDefault,
                monthlyTargetGmPct: hasRemainingMonthly ? nextMonthly : undefined,
              }
            : r
        );
      }
    } else if (nextVal !== null) {
      const nextMonthly: Record<string, number> = {};
      for (let m = 1; m <= 12; m++) {
        nextMonthly[formatPeriodKey(tableYear, m)] = nextVal;
      }
      nextRules = [
        ...rules,
        {
          id: `tgm-${selectedLevel}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          level: selectedLevel,
          value: item.ruleValue,
          targetGmPct: 0,
          monthlyTargetGmPct: nextMonthly,
        },
      ];
    } else {
      return;
    }

    setHasUnsavedEdits(true);
    onChangeRulesLive(nextRules);
  };

  const handleSaveNow = () => {
    onSaveRulesPersist(rules);
    setHasUnsavedEdits(false);
  };

  const handleExportXlsx = () => {
    const activeTabMeta = SELECTOR_TABS.find((t) => t.id === selectedLevel)!;
    const exportRows = filteredRows.map((item) => {
      const direct = getDirectRuleForItem(item);
      const rowObj: Record<string, string | number> = {
        [activeTabMeta.colHeader]:
          selectedLevel === 'itemCode'
            ? `${item.ruleValue} — ${item.primaryLabel}`
            : item.primaryLabel,
        'Jumlah SKU': item.skuCount,
      };
      for (let m = 1; m <= 12; m++) {
        const pk = formatPeriodKey(tableYear, m);
        const directRes = direct ? resolveRuleGmPctForPeriod(direct, pk) : null;
        rowObj[`${MONTHS_SHORT[m - 1]} ${tableYear} (%)`] =
          directRes !== null ? directRes.pct : '';
      }
      return rowObj;
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(exportRows);
    XLSX.utils.book_append_sheet(wb, ws, `Target GM ${activeTabMeta.buttonLabel}`);
    XLSX.writeFile(wb, `Target_GM_${activeTabMeta.buttonLabel}_${tableYear}.xlsx`);
  };

  const activeTabMeta = SELECTOR_TABS.find((t) => t.id === selectedLevel)!;
  const hasAnyFilter =
    searchQuery.trim() !== '' ||
    filterDepts.length > 0 ||
    filterSubdepts.length > 0 ||
    filterCategories.length > 0 ||
    filterStatuses.length > 0;

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 shadow-2xs overflow-hidden">
      {/* Header — Minimalist Icon + Main Title + Badges Only (AGENTS.md) */}
      <div className="flex flex-wrap items-center justify-between gap-3 px-4 sm:px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/80 dark:bg-slate-900">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-[#DDD5B8]/70 dark:bg-slate-800 border border-[#C9BE98]/70 dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602] shrink-0">
            <Percent className="w-4 h-4" />
          </div>
          <h2 className="text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Target GM%
          </h2>
          <span className="inline-flex items-center px-2 py-0.5 rounded-lg text-[11px] font-bold font-mono-num bg-[#DDD5B8]/65 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
            {filteredRows.length.toLocaleString('id-ID')} {activeTabMeta.buttonLabel}
          </span>
          <span
            title="Urutan prioritas pemilihan Target GM% pada Simulasi Harga (dari paling spesifik ke paling umum)"
            className="hidden md:inline-flex items-center px-2 py-0.5 rounded-lg text-[10px] font-semibold bg-white dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 border border-[#E8E2CC] dark:border-slate-700"
          >
            Prioritas: Item → Subcat → Cat → Subdept → Dept → Tag
          </span>
        </div>

        {/* Right Controls: Year Switcher + Export + Simpan */}
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex items-center gap-1 px-1.5 py-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
            <button
              type="button"
              onClick={() => setTableYear((y) => y - 1)}
              className="p-1 rounded-lg hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 cursor-pointer"
              aria-label="Tahun sebelumnya"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
            <span className="px-2 text-xs font-bold font-mono-num text-[#5C4E0E] dark:text-white">
              {tableYear}
            </span>
            <button
              type="button"
              onClick={() => setTableYear((y) => y + 1)}
              className="p-1 rounded-lg hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 cursor-pointer"
              aria-label="Tahun berikutnya"
            >
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>

          {canExport && (
            <button
              type="button"
              onClick={handleExportXlsx}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 hover:border-[#C9BE98] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export</span>
            </button>
          )}

          {canEdit && (
            <button
              type="button"
              onClick={handleSaveNow}
              className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shadow-2xs ${
                hasUnsavedEdits
                  ? 'bg-[#5E5CE6] hover:bg-indigo-600 text-white'
                  : 'bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950'
              }`}
            >
              <Save className="w-3.5 h-3.5" />
              <span>{hasUnsavedEdits ? 'Simpan Perubahan' : 'Simpan Target GM%'}</span>
            </button>
          )}
        </div>
      </div>

      {/* Level Selector Buttons: Tag | Dept | Subdept | Cat | Subcat | Item Name + Search */}
      <div className="flex flex-wrap items-center justify-between gap-2.5 px-4 sm:px-5 py-3 border-b border-[#E8E2CC]/80 dark:border-slate-800 bg-white dark:bg-slate-900">
        <div className="inline-flex flex-wrap items-center gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
          {SELECTOR_TABS.map((tab) => {
            const active = selectedLevel === tab.id;
            const ruleCount = ruleLookup.countByLevel[tab.id];
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setSelectedLevel(tab.id)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                  active
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700'
                }`}
              >
                <span>{tab.buttonLabel}</span>
                {ruleCount > 0 && (
                  <span
                    className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num font-bold ${
                      active
                        ? 'bg-[#5C4E0E]/15 text-[#5C4E0E] dark:bg-slate-950/25 dark:text-slate-950'
                        : 'bg-indigo-100 text-[#5E5CE6] dark:bg-indigo-950/70 dark:text-indigo-300'
                    }`}
                  >
                    {ruleCount}
                  </span>
                )}
              </button>
            );
          })}
        </div>

        {/* Search Input */}
        <div className="relative">
          <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder={`Cari ${activeTabMeta.buttonLabel}...`}
            className="w-52 sm:w-64 pl-8 pr-7 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:border-[#5E5CE6]"
          />
          {searchQuery && (
            <button
              type="button"
              onClick={() => setSearchQuery('')}
              className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
            >
              <X className="w-3 h-3" />
            </button>
          )}
        </div>
      </div>

      {/* Standardized Excel Filter Bar (AGENTS.md) */}
      <div className="flex flex-wrap items-center gap-1.5 px-4 sm:px-5 py-2 border-b border-[#E8E2CC]/75 dark:border-slate-800 bg-[#FDF9EC]/40 dark:bg-slate-900/60">
        <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-1">
          <Filter className="w-3 h-3 text-[#5E5CE6]" />
          <span>Filter:</span>
        </span>

        {selectedLevel !== 'tagProduct' && selectedLevel !== 'dept' && (
          <ExcelColumnFilter
            variant="pill"
            label="Department"
            shortLabel="Dept"
            options={filterOptions.depts.map((d) => ({ value: d, label: d }))}
            selectedValues={filterDepts}
            onApply={(vals, isAll) => setFilterDepts(isAll ? [] : vals)}
          />
        )}

        {(selectedLevel === 'category' ||
          selectedLevel === 'subcategory' ||
          selectedLevel === 'itemCode') && (
          <ExcelColumnFilter
            variant="pill"
            label="Subdepartment"
            shortLabel="Subdept"
            options={filterOptions.subdepts.map((s) => ({ value: s, label: s }))}
            selectedValues={filterSubdepts}
            onApply={(vals, isAll) => setFilterSubdepts(isAll ? [] : vals)}
          />
        )}

        {(selectedLevel === 'subcategory' || selectedLevel === 'itemCode') && (
          <ExcelColumnFilter
            variant="pill"
            label="Category"
            shortLabel="Cat"
            options={filterOptions.categories.map((c) => ({ value: c, label: c }))}
            selectedValues={filterCategories}
            onApply={(vals, isAll) => setFilterCategories(isAll ? [] : vals)}
          />
        )}

        <ExcelColumnFilter
          variant="pill"
          label="Status Setting"
          shortLabel="Status"
          options={[
            { value: 'Sudah Diisi', label: 'Sudah Diisi' },
            { value: 'Belum Diisi', label: 'Belum Diisi' },
          ]}
          selectedValues={filterStatuses}
          onApply={(vals, isAll) => setFilterStatuses(isAll ? [] : vals)}
        />

        {hasAnyFilter && (
          <button
            type="button"
            onClick={() => {
              setSearchQuery('');
              setFilterDepts([]);
              setFilterSubdepts([]);
              setFilterCategories([]);
              setFilterStatuses([]);
            }}
            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline cursor-pointer"
          >
            <RotateCcw className="w-3 h-3" />
            <span>Reset Filter</span>
          </button>
        )}
      </div>

      {/* Main Per-Month Target GM% Table */}
      <div className="overflow-x-auto max-h-[540px] overflow-y-auto">
        <table className="w-max min-w-full text-left border-separate border-spacing-0 text-xs">
          <thead>
            {/* Row 1: Dimension Name + All (1 Thn) + Grouped Header "Target GM% (Periode Per Bulan)" */}
            <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
              <th
                rowSpan={2}
                className="sticky top-0 left-0 z-30 min-w-[230px] max-w-[300px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3.5 py-2.5 text-left shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
              >
                {activeTabMeta.colHeader}
              </th>
              <th
                rowSpan={2}
                title={`Isi cepat Target GM% yang sama untuk seluruh 12 bulan tahun ${tableYear}`}
                className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-center whitespace-nowrap"
              >
                1 Thn (%)
              </th>
              <th
                colSpan={12}
                className="sticky top-0 z-20 h-[30px] bg-[#CFC49E] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center whitespace-nowrap"
              >
                Target GM% — Periode Per Bulan ({tableYear})
              </th>
              <th
                rowSpan={2}
                className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-center whitespace-nowrap"
              >
                Reset
              </th>
            </tr>

            {/* Row 2: Jan .. Des */}
            <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 font-semibold">
              {MONTHS_SHORT.map((mLabel, idx) => {
                const month1 = idx + 1;
                const isActiveMonth = tableYear === activeYear && month1 === activeMonth;
                return (
                  <th
                    key={mLabel}
                    className={`sticky top-[30px] z-20 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-1.5 py-1.5 text-center whitespace-nowrap ${
                      isActiveMonth
                        ? 'bg-amber-200/80 dark:bg-amber-900/50 text-[#5C4E0E] dark:text-amber-200 font-bold'
                        : 'bg-[#FAF5E4] dark:bg-slate-900'
                    }`}
                  >
                    {mLabel} {String(tableYear).slice(-2)}
                  </th>
                );
              })}
            </tr>
          </thead>

          <tbody>
            {pagedRows.length === 0 ? (
              <tr>
                <td
                  colSpan={15}
                  className="py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                >
                  Tidak ada data {activeTabMeta.buttonLabel} yang cocok dengan filter.
                </td>
              </tr>
            ) : (
              pagedRows.map((item) => {
                const directRule = getDirectRuleForItem(item);
                const yearValues: Array<number | null> = [];
                for (let m = 1; m <= 12; m++) {
                  const pk = formatPeriodKey(tableYear, m);
                  const exactMonthly = directRule?.monthlyTargetGmPct?.[pk];
                  if (
                    typeof exactMonthly === 'number' &&
                    Number.isFinite(exactMonthly) &&
                    exactMonthly > 0
                  ) {
                    yearValues.push(exactMonthly);
                  } else if (
                    directRule &&
                    typeof directRule.targetGmPct === 'number' &&
                    directRule.targetGmPct > 0
                  ) {
                    yearValues.push(directRule.targetGmPct);
                  } else {
                    yearValues.push(null);
                  }
                }
                const firstVal = yearValues[0];
                const allMonthsSame =
                  firstVal !== null && yearValues.every((v) => v === firstVal);
                const hasAnyDirectForRow = Boolean(
                  directRule &&
                    ((directRule.targetGmPct ?? 0) > 0 ||
                      yearValues.some((v) => v !== null))
                );

                return (
                  <tr
                    key={item.key}
                    className="group hover:bg-[#FDF9EC]/75 dark:hover:bg-slate-800/40 transition-colors"
                  >
                    {/* Frozen Column 1: Dynamic Dimension Name */}
                    <td className="sticky left-0 z-10 min-w-[230px] max-w-[300px] bg-white dark:bg-slate-900 group-hover:bg-[#FDF9EC] dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3.5 py-2 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.06)]">
                      <div className="flex items-center justify-between gap-2">
                        <span
                          className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate"
                          title={item.primaryLabel}
                        >
                          {item.primaryLabel}
                        </span>
                        {selectedLevel !== 'itemCode' && (
                          <span className="shrink-0 px-1.5 py-0.5 rounded text-[10px] font-mono-num bg-[#FDF9EC] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-400 border border-[#E8E2CC] dark:border-slate-700">
                            {item.skuCount}
                          </span>
                        )}
                      </div>
                      {item.subLabel && (
                        <div
                          className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate font-mono-num mt-0.5"
                          title={item.subLabel}
                        >
                          {item.subLabel}
                        </div>
                      )}
                    </td>

                    {/* Quick 1-Year Fill Cell */}
                    <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-1.5 py-1.5 text-center bg-[#FAF5E4]/40 dark:bg-slate-800/30">
                      <InlineGmCellInput
                        value={allMonthsSame ? firstVal : null}
                        placeholder="All"
                        tooltip={`Isi 1 angka untuk langsung menerapkan ke seluruh 12 bulan (${tableYear})`}
                        isDirect={allMonthsSame}
                        disabled={!canEdit}
                        onCommit={(val) => handleApplyAllMonthsForYear(item, val)}
                      />
                    </td>

                    {/* 12 Monthly Target GM% Cells */}
                    {MONTHS_SHORT.map((mLabel, idx) => {
                      const month1 = idx + 1;
                      const pk = formatPeriodKey(tableYear, month1);
                      const isActiveMonth = tableYear === activeYear && month1 === activeMonth;
                      const directVal = yearValues[idx];

                      // Compute inherited placeholder from parent hierarchy when blank
                      const inherited =
                        directVal === null
                          ? resolveTargetGmForRow(
                              item.sampleRow,
                              targetGmTotalPct,
                              parentFallbackRules,
                              pk
                            )
                          : null;

                      return (
                        <td
                          key={mLabel}
                          className={`border-b border-r border-[#E8E2CC]/80 dark:border-slate-800 px-1 py-1.5 text-center ${
                            isActiveMonth
                              ? 'bg-amber-50/70 dark:bg-amber-950/20'
                              : ''
                          }`}
                        >
                          <InlineGmCellInput
                            value={directVal}
                            placeholder={
                              inherited ? `${Number(inherited.targetGmPct.toFixed(1))}` : '-'
                            }
                            tooltip={
                              directVal !== null
                                ? `${activeTabMeta.buttonLabel} "${item.primaryLabel}" · ${mLabel} ${tableYear}: ${directVal}% (Aktif)`
                                : inherited
                                  ? `Kosong → otomatis mengikuti ${inherited.sumberTarget}: ${inherited.targetGmPct.toFixed(1)}%`
                                  : `Isi Target GM% (%) untuk ${mLabel} ${tableYear}`
                            }
                            isActiveMonth={isActiveMonth}
                            isDirect={directVal !== null}
                            disabled={!canEdit}
                            onCommit={(val) => handleMonthChange(item, month1, val)}
                          />
                        </td>
                      );
                    })}

                    {/* Row Reset */}
                    <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-center">
                      {canEdit && hasAnyDirectForRow ? (
                        <button
                          type="button"
                          onClick={() => handleApplyAllMonthsForYear(item, null)}
                          title={`Hapus setting Target GM% ${tableYear} untuk baris ini`}
                          className="p-1 rounded-lg text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      ) : (
                        <span className="text-slate-300 dark:text-slate-700">-</span>
                      )}
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Pagination */}
      <div className="px-4 py-2.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900">
        <ModuleTablePagination
          currentPage={page}
          totalItems={filteredRows.length}
          pageSize={pageSize}
          pageSizeOptions={[25, 50, 100, 250]}
          onPageChange={setPage}
          onPageSizeChange={(sz) => {
            setPageSize(sz);
            setPage(1);
          }}
          unitLabel={activeTabMeta.buttonLabel.toLowerCase()}
        />
      </div>
    </div>
  );
};
