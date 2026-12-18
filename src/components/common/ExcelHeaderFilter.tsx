import React, { useMemo, useRef, useState } from 'react';
import { ArrowDown, ArrowUp, ChevronDown, Filter, X } from 'lucide-react';
import { ExcelFilterOption, ExcelFilterPopover } from './ExcelFilterPopover';

export type ExcelSortState = { col: string; dir: 'asc' | 'desc' } | null;

export const EXCEL_EMPTY_TOKEN = '__EMPTY__';

export interface FreezeTableContainerProps {
  children: React.ReactNode;
  maxHeightClass?: string;
  className?: string;
}

/**
 * Reusable Freeze Panes scroll container for Master tables.
 * Provides consistent internal scrolling (vertical + horizontal) and Light/Dark borders
 * so sticky headers (z-30), sticky left/right columns (z-20), and corner cells (z-40) work cleanly.
 */
export const FreezeTableContainer: React.FC<FreezeTableContainerProps> = ({
  children,
  maxHeightClass = 'max-h-[calc(100vh-280px)]',
  className = '',
}) => (
  <div
    className={`${maxHeightClass} overflow-auto rounded-xl border border-[#E8E2CC] dark:border-[#263044] bg-white dark:bg-[#0B1021] ${className}`}
  >
    {children}
  </div>
);

/** Reusable sticky header & cell class constants aligned to MD & MKT Dashboard Light/Dark themes */
export const FREEZE_TH_BASE =
  'sticky top-0 z-30 bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-[#263044] font-semibold whitespace-nowrap';

export const FREEZE_TH_CORNER_LEFT =
  'sticky top-0 z-40 bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-[#263044] font-semibold whitespace-nowrap';

export const FREEZE_TH_CORNER_RIGHT =
  'sticky top-0 right-0 z-40 bg-[#DDD5B8] dark:bg-[#151C2C] text-[#5C4E0E] dark:text-slate-100 border-b border-l border-[#C9BE98] dark:border-[#263044] font-semibold whitespace-nowrap shadow-[-4px_0_8px_-2px_rgba(0,0,0,0.2)]';

export const FREEZE_TD_LEFT =
  'sticky z-20 bg-white dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-r border-[#E8E2CC] dark:border-[#1E293B]';

export const FREEZE_TD_LEFT_EDGE =
  'sticky z-20 bg-white dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-r border-[#C9BE98] dark:border-[#263044] shadow-[4px_0_8px_-2px_rgba(0,0,0,0.18)]';

export const FREEZE_TD_RIGHT =
  'sticky right-0 z-20 bg-white dark:bg-[#0F172A] group-hover:bg-[#FAF5E4] dark:group-hover:bg-[#151C2C] border-b border-l border-[#C9BE98] dark:border-[#263044] shadow-[-4px_0_8px_-2px_rgba(0,0,0,0.18)]';

export interface ExcelHeaderFilterProps {
  label: React.ReactNode;
  colKey: string;
  align?: 'left' | 'right' | 'center';
  isNumeric?: boolean;
  /** Lazy option builder invoked only when popover is opened */
  getOptions: () => ExcelFilterOption[];
  selectedValues: string[];
  onApplyFilter: (nextValues: string[], isAll: boolean) => void;
  sortState: ExcelSortState;
  onSortChange: (nextSort: ExcelSortState) => void;
  searchPlaceholder?: string;
  widthClass?: string;
  iconType?: 'filter' | 'chevron';
  disableFilter?: boolean;
}

/**
 * Reusable Excel-style Filter & Sort trigger attached directly to table column headers.
 * Opens a viewport-clamped portal ExcelFilterPopover with Quick Sort (ASC/DESC/Clear),
 * Search, (Select All Search Results), Add current selection to filter, Terpilih X/Y, OK & Cancel.
 */
export const ExcelHeaderFilter: React.FC<ExcelHeaderFilterProps> = ({
  label,
  colKey,
  align = 'left',
  isNumeric = false,
  getOptions,
  selectedValues,
  onApplyFilter,
  sortState,
  onSortChange,
  searchPlaceholder,
  widthClass = 'w-80',
  iconType = 'filter',
  disableFilter = false,
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [pos, setPos] = useState<{ top: number; left: number }>({ top: 0, left: 0 });
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const popoverRef = useRef<HTMLDivElement | null>(null);

  const isFiltered = selectedValues.length > 0;
  const isSortedAsc = sortState?.col === colKey && sortState.dir === 'asc';
  const isSortedDesc = sortState?.col === colKey && sortState.dir === 'desc';
  const isActive = isOpen || isFiltered || isSortedAsc || isSortedDesc;

  const options = useMemo<ExcelFilterOption[]>(() => {
    if (!isOpen) return [];
    return getOptions();
  }, [isOpen, getOptions]);

  const handleToggleOpen = (e: React.MouseEvent<HTMLButtonElement>) => {
    e.stopPropagation();
    if (isOpen) {
      setIsOpen(false);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const popW = 320;
    const left = Math.max(12, Math.min(rect.left, window.innerWidth - popW - 12));
    setPos({ top: rect.bottom + 4, left });
    setIsOpen(true);
  };

  return (
    <div className="inline-flex items-center justify-between gap-1.5 w-full">
      <span
        className={`inline-flex items-center gap-1 min-w-0 truncate ${
          align === 'right' ? 'ml-auto' : align === 'center' ? 'mx-auto' : ''
        }`}
      >
        {align === 'right' &&
          (isSortedAsc ? (
            <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
          ) : isSortedDesc ? (
            <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
          ) : null)}
        <span className="truncate">{label}</span>
        {align !== 'right' &&
          (isSortedAsc ? (
            <ArrowUp className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
          ) : isSortedDesc ? (
            <ArrowDown className="w-3 h-3 text-[#5C4E0E] dark:text-[#F59E0B] shrink-0" />
          ) : null)}
      </span>

      {!disableFilter && (
        <button
          ref={triggerRef}
          type="button"
          onClick={handleToggleOpen}
          title={`Filter & Sortir`}
          className={`p-0.5 rounded border transition-colors shrink-0 cursor-pointer ${
            isActive
              ? 'border-[#5C4E0E] bg-[#5C4E0E] text-white dark:border-[#F59E0B] dark:bg-[#F59E0B] dark:text-slate-950'
              : 'border-[#C9BE98]/80 dark:border-[#263044] bg-white/65 dark:bg-[#0B1021]/70 text-[#5C4E0E]/80 dark:text-slate-300 hover:bg-white dark:hover:bg-slate-800'
          }`}
        >
          {iconType === 'chevron' ? (
            <ChevronDown className="w-3 h-3" />
          ) : (
            <Filter className="w-3 h-3" />
          )}
        </button>
      )}

      {isOpen && (
        <ExcelFilterPopover
          popoverRef={popoverRef}
          ignoreOutsideRef={triggerRef}
          className="fixed z-50"
          widthClass={widthClass}
          style={{ top: pos.top, left: pos.left }}
          options={options}
          selectedValues={selectedValues}
          emptyMeansAll
          searchPlaceholder={searchPlaceholder ?? (isNumeric ? 'Cari nilai...' : 'Cari data...')}
          headerSlot={() => (
            <div className="space-y-1 pb-1.5 border-b border-slate-200 dark:border-slate-700/80">
              <button
                type="button"
                onClick={() => {
                  onSortChange({ col: colKey, dir: 'asc' });
                  setIsOpen(false);
                }}
                className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                  isSortedAsc
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B]/20 dark:text-[#FACC15]'
                    : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <ArrowUp className="w-3.5 h-3.5 shrink-0" />
                <span>{isNumeric ? 'Sort Terkecil → Terbesar' : 'Sort A to Z'}</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onSortChange({ col: colKey, dir: 'desc' });
                  setIsOpen(false);
                }}
                className={`w-full flex items-center gap-2 px-2 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                  isSortedDesc
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B]/20 dark:text-[#FACC15]'
                    : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                <ArrowDown className="w-3.5 h-3.5 shrink-0" />
                <span>{isNumeric ? 'Sort Terbesar → Terkecil' : 'Sort Z to A'}</span>
              </button>
              {(isSortedAsc || isSortedDesc) && (
                <button
                  type="button"
                  onClick={() => {
                    onSortChange(null);
                    setIsOpen(false);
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
            onApplyFilter(nextValues, isAll);
            setIsOpen(false);
          }}
          onCancel={() => setIsOpen(false)}
        />
      )}
    </div>
  );
};

/**
 * Helper to build distinct ExcelFilterOption[] for any column across a row array.
 */
export function buildColumnFilterOptions<T>(
  rows: T[],
  getRawValue: (row: T) => string | number | null | undefined,
  opts?: {
    isNumeric?: boolean;
    formatLabel?: (raw: string | number) => string;
  }
): ExcelFilterOption[] {
  const counts = new Map<string, { label: string; sortNum?: number; count: number }>();
  let emptyCount = 0;

  for (let i = 0; i < rows.length; i++) {
    const raw = getRawValue(rows[i]);
    if (raw === null || raw === undefined || String(raw).trim() === '') {
      emptyCount += 1;
      continue;
    }
    const valStr = typeof raw === 'number' ? String(raw) : String(raw).trim();
    const existing = counts.get(valStr);
    if (existing) {
      existing.count += 1;
    } else {
      const label = opts?.formatLabel ? opts.formatLabel(raw) : valStr;
      counts.set(valStr, {
        label,
        sortNum: opts?.isNumeric ? Number(raw) : undefined,
        count: 1,
      });
    }
  }

  const out: ExcelFilterOption[] = Array.from(counts.entries())
    .sort((a, b) => {
      if (opts?.isNumeric && a[1].sortNum !== undefined && b[1].sortNum !== undefined) {
        return a[1].sortNum - b[1].sortNum;
      }
      return a[1].label.localeCompare(b[1].label, 'id', { numeric: true });
    })
    .map(([value, info]) => ({
      value,
      label: info.label,
      rightText: info.count.toLocaleString('id-ID'),
      searchText: `${value} ${info.label}`,
    }));

  if (emptyCount > 0) {
    out.push({
      value: EXCEL_EMPTY_TOKEN,
      label: '(Kosong / -)',
      rightText: emptyCount.toLocaleString('id-ID'),
      searchText: 'kosong empty -',
    });
  }
  return out;
}

export function matchColumnFilterValue(
  raw: string | number | null | undefined,
  allowedValues: string[] | undefined
): boolean {
  if (!allowedValues || allowedValues.length === 0) return true;
  if (raw === null || raw === undefined || String(raw).trim() === '') {
    return allowedValues.includes(EXCEL_EMPTY_TOKEN);
  }
  const token = typeof raw === 'number' ? String(raw) : String(raw).trim();
  return allowedValues.includes(token);
}
