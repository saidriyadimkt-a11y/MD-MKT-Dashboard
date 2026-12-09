import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Check,
  ChevronDown,
  Filter,
  Minus,
  Search,
  X,
} from 'lucide-react';

export interface ExcelFilterOption {
  value: string;
  label: string;
  subLabel?: string;
  badge?: React.ReactNode;
  rightText?: string | number;
  colorDot?: string;
  searchText?: string;
}

export interface ExcelColumnFilterPopoverProps {
  options: ExcelFilterOption[];
  /** Currently committed selected values */
  selectedValues: string[];
  /** When true, an empty selectedValues array represents "(Select All)" */
  emptyMeansAll?: boolean;
  /** Called only when user clicks OK */
  onApply: (nextValues: string[], isAllSelected: boolean) => void;
  /** Called when user clicks Cancel, presses Escape, or clicks outside */
  onCancel: () => void;
  searchPlaceholder?: string;
  selectAllLabel?: string;
  selectAllSearchResultsLabel?: string;
  addCurrentSelectionLabel?: string;
  emptyText?: string;
  maxVisible?: number;
  widthClass?: string;
  /** Optional preset strip (e.g. PB Otomatis or Q1–Q4) rendered above Search */
  headerSlot?: (ctx: {
    draftSet: Set<string>;
    setDraftSet: React.Dispatch<React.SetStateAction<Set<string>>>;
  }) => React.ReactNode;
  className?: string;
  style?: React.CSSProperties;
  /** Container ref forwarded for outside-click exclusion if needed */
  popoverRef?: React.RefObject<HTMLDivElement | null>;
  /** Optional trigger element ref excluded from outside-click close */
  ignoreOutsideRef?: React.RefObject<HTMLElement | null>;
}

const POSITIONAL_CLASS_RE =
  /^(?:absolute|relative|fixed|static|sticky|top-|bottom-|left-|right-|inset-|mt-|mb-|ml-|mr-|z-)/;

const stripPositionalClasses = (cls: string): string =>
  cls
    .split(/\s+/)
    .filter((token) => token && !POSITIONAL_CLASS_RE.test(token))
    .join(' ');

function filterExcelOptions(options: ExcelFilterOption[], queryLower: string): ExcelFilterOption[] {
  if (!queryLower) return options;
  return options.filter((opt) => {
    if (opt.label.toLowerCase().includes(queryLower)) return true;
    if (opt.subLabel && opt.subLabel.toLowerCase().includes(queryLower)) return true;
    if (opt.searchText && opt.searchText.toLowerCase().includes(queryLower)) return true;
    return opt.value.toLowerCase().includes(queryLower);
  });
}

/**
 * Authentic Microsoft Excel Column Filter Popover:
 * 1. Top Search input with instant Clear (×) button.
 * 2. Pending draft state: edits NEVER apply until clicking OK; Cancel / Escape / Outside click discards.
 * 3. Normal mode (search empty): "(Select All)" with checked/indeterminate/unchecked state + full list.
 * 4. Search mode (search filled):
 *    - Top option becomes "(Select All Search Results)" auto-checked, with all matching items auto-checked.
 *    - Second checkbox: "Add current selection to filter" (default: unchecked).
 *    - Replace Mode (unchecked): OK replaces active filter with ONLY checked search results.
 *    - Append/Merge Mode (checked): OK merges (unions) checked search results with previous active filter.
 * 5. Portal-rendered at position: fixed; z-index: 9999 with viewport clamping & auto-flip.
 */
export const ExcelColumnFilterPopover: React.FC<ExcelColumnFilterPopoverProps> = ({
  options,
  selectedValues,
  emptyMeansAll = false,
  onApply,
  onCancel,
  searchPlaceholder = 'Search',
  selectAllLabel = '(Select All)',
  selectAllSearchResultsLabel = '(Select All Search Results)',
  addCurrentSelectionLabel = 'Add current selection to filter',
  emptyText = 'Tidak ada pilihan cocok.',
  maxVisible = 250,
  widthClass = 'w-72',
  headerSlot,
  className = 'absolute left-0 top-full mt-1.5 z-50',
  style,
  popoverRef: externalRef,
  ignoreOutsideRef,
}) => {
  const internalRef = useRef<HTMLDivElement | null>(null);
  const boxRef = externalRef ?? internalRef;
  const anchorMarkerRef = useRef<HTMLSpanElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  const isExplicitFixed =
    /\bfixed\b/.test(className) &&
    typeof style?.top === 'number' &&
    typeof style?.left === 'number';
  const alignRight = /\bright-0\b/.test(className);
  const extraClasses = useMemo(() => stripPositionalClasses(className), [className]);

  const [portalPos, setPortalPos] = useState<{
    top: number;
    left: number;
    maxHeight: number;
  } | null>(null);

  const computePortalPosition = useCallback(() => {
    if (typeof window === 'undefined') return;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const margin = 12;
    const gap = 6;
    const popW = boxRef.current?.offsetWidth || 288;
    const popH = boxRef.current?.offsetHeight || 360;

    if (isExplicitFixed && typeof style?.top === 'number' && typeof style?.left === 'number') {
      const rawTop = style.top;
      const rawLeft = style.left;
      const clampedLeft = Math.max(margin, Math.min(rawLeft, vw - popW - margin));
      const spaceBelow = vh - rawTop - margin;
      if (spaceBelow < Math.min(popH, 260) && rawTop > spaceBelow) {
        const anchorTop = Math.max(margin, rawTop - 40);
        const availAbove = Math.max(220, Math.min(440, anchorTop - margin));
        const placedTop = Math.max(margin, anchorTop - Math.min(popH, availAbove));
        setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availAbove });
      } else {
        const placedTop = Math.max(margin, Math.min(rawTop, vh - 220));
        const availBelow = Math.max(220, Math.min(440, vh - placedTop - margin));
        setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availBelow });
      }
      return;
    }

    const parentEl = anchorMarkerRef.current?.parentElement;
    if (!parentEl) return;
    const rect = parentEl.getBoundingClientRect();
    const rawLeft = alignRight ? rect.right - popW : rect.left;
    const clampedLeft = Math.max(margin, Math.min(rawLeft, vw - popW - margin));

    const spaceBelow = vh - rect.bottom - gap - margin;
    const spaceAbove = rect.top - gap - margin;

    if (spaceBelow >= Math.min(popH, 320) || spaceBelow >= spaceAbove) {
      const placedTop = Math.max(margin, Math.min(rect.bottom + gap, vh - 220));
      const availBelow = Math.max(220, Math.min(440, vh - placedTop - margin));
      setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availBelow });
    } else {
      const availAbove = Math.max(220, Math.min(440, spaceAbove));
      const placedTop = Math.max(margin, rect.top - gap - Math.min(popH, availAbove));
      setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availAbove });
    }
  }, [alignRight, boxRef, isExplicitFixed, style?.left, style?.top]);

  useLayoutEffect(() => {
    computePortalPosition();
    const rafId = window.requestAnimationFrame(computePortalPosition);
    const handleScroll = (ev: Event) => {
      if (boxRef.current && ev.target instanceof Node && boxRef.current.contains(ev.target)) {
        return;
      }
      computePortalPosition();
    };
    window.addEventListener('resize', computePortalPosition);
    window.addEventListener('scroll', handleScroll, true);
    return () => {
      window.cancelAnimationFrame(rafId);
      window.removeEventListener('resize', computePortalPosition);
      window.removeEventListener('scroll', handleScroll, true);
    };
  }, [boxRef, computePortalPosition]);

  const allValues = useMemo(() => options.map((o) => o.value), [options]);

  // Snapshot of the active committed filter when popover opened
  const committedSet = useMemo(() => {
    if (emptyMeansAll && selectedValues.length === 0) {
      return new Set(allValues);
    }
    return new Set(selectedValues);
  }, [allValues, emptyMeansAll, selectedValues]);

  // Pending draft state (Normal mode vs Search mode)
  const [search, setSearch] = useState('');
  const [normalDraftSet, setNormalDraftSet] = useState<Set<string>>(() => new Set(committedSet));
  const [searchDraftSet, setSearchDraftSet] = useState<Set<string>>(() => new Set());
  const [addCurrentSelection, setAddCurrentSelection] = useState(false);

  const trimmedSearch = search.trim();
  const isSearching = trimmedSearch.length > 0;

  const matchedOptions = useMemo(
    () => filterExcelOptions(options, trimmedSearch.toLowerCase()),
    [options, trimmedSearch]
  );

  // Authentic Excel behavior: typing in Search immediately selects all matching search results
  // in Replace Mode (deselecting non-matching old items unless user checks "Add current selection to filter").
  const handleSearchChange = useCallback(
    (nextValue: string) => {
      const nextTrimmed = nextValue.trim();
      setSearch(nextValue);
      if (!nextTrimmed) {
        setAddCurrentSelection(false);
        return;
      }
      const nextMatched = filterExcelOptions(options, nextTrimmed.toLowerCase());
      setSearchDraftSet(new Set(nextMatched.map((o) => o.value)));
    },
    [options]
  );

  const activeDraftSet = isSearching ? searchDraftSet : normalDraftSet;
  const setActiveDraftSet = isSearching ? setSearchDraftSet : setNormalDraftSet;

  const visibleOptions = useMemo(
    () =>
      matchedOptions.length > maxVisible ? matchedOptions.slice(0, maxVisible) : matchedOptions,
    [matchedOptions, maxVisible]
  );
  const truncatedCount = matchedOptions.length - visibleOptions.length;

  const matchedCheckedCount = useMemo(() => {
    let cnt = 0;
    for (let i = 0; i < matchedOptions.length; i++) {
      if (activeDraftSet.has(matchedOptions[i].value)) cnt += 1;
    }
    return cnt;
  }, [matchedOptions, activeDraftSet]);

  const isAllVisibleChecked =
    matchedOptions.length > 0 && matchedCheckedCount === matchedOptions.length;
  const isSomeVisibleChecked =
    matchedCheckedCount > 0 && matchedCheckedCount < matchedOptions.length;

  const handleToggleSelectAll = () => {
    if (matchedOptions.length === 0) return;
    setActiveDraftSet((prev) => {
      const next = new Set(prev);
      if (isAllVisibleChecked) {
        matchedOptions.forEach((o) => next.delete(o.value));
      } else {
        matchedOptions.forEach((o) => next.add(o.value));
      }
      return next;
    });
  };

  const handleToggleItem = (val: string) => {
    setActiveDraftSet((prev) => {
      const next = new Set(prev);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next;
    });
  };

  const canApply = useMemo(() => {
    if (options.length === 0) return false;
    if (!isSearching) {
      return normalDraftSet.size > 0;
    }
    if (addCurrentSelection) {
      return committedSet.size > 0 || searchDraftSet.size > 0;
    }
    return searchDraftSet.size > 0;
  }, [
    options.length,
    isSearching,
    normalDraftSet.size,
    addCurrentSelection,
    committedSet.size,
    searchDraftSet.size,
  ]);

  const handleOk = useCallback(() => {
    if (!canApply) return;

    let finalSet: Set<string>;
    if (!isSearching) {
      finalSet = normalDraftSet;
    } else if (addCurrentSelection) {
      // Append/Merge Mode: union previously active selection with checked search results
      finalSet = new Set<string>(committedSet);
      searchDraftSet.forEach((v) => finalSet.add(v));
    } else {
      // Replace Mode (Default): replace active filter with ONLY checked search results
      finalSet = new Set<string>(searchDraftSet);
    }

    const orderedSelected = allValues.filter((v) => finalSet.has(v));
    const isAllSelected = allValues.length > 0 && orderedSelected.length >= allValues.length;
    onApply(orderedSelected, isAllSelected);
  }, [
    canApply,
    isSearching,
    normalDraftSet,
    addCurrentSelection,
    committedSet,
    searchDraftSet,
    allValues,
    onApply,
  ]);

  // Close on Escape or outside mousedown (acts as Cancel); Enter commits OK
  useEffect(() => {
    const handleMouseDown = (ev: MouseEvent) => {
      const target = ev.target as Node | null;
      if (!target) return;
      if (boxRef.current && boxRef.current.contains(target)) return;
      if (ignoreOutsideRef?.current && ignoreOutsideRef.current.contains(target)) return;
      if (!isExplicitFixed && !ignoreOutsideRef) {
        const anchorParent = anchorMarkerRef.current?.parentElement;
        if (anchorParent && anchorParent.contains(target)) return;
      }
      onCancel();
    };
    const handleKeyDown = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        ev.stopPropagation();
        onCancel();
      } else if (ev.key === 'Enter' && ev.target === searchInputRef.current) {
        ev.preventDefault();
        ev.stopPropagation();
        handleOk();
      }
    };
    document.addEventListener('mousedown', handleMouseDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleMouseDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [boxRef, ignoreOutsideRef, isExplicitFixed, onCancel, handleOk]);

  useEffect(() => {
    if (portalPos && searchInputRef.current) {
      searchInputRef.current.focus({ preventScroll: true });
    }
  }, [portalPos !== null]);

  const {
    top: _ignoredTop,
    left: _ignoredLeft,
    bottom: _ignoredBottom,
    right: _ignoredRight,
    ...restStyle
  } = style ?? {};

  const resolvedStyle: React.CSSProperties = {
    ...restStyle,
    top: portalPos ? portalPos.top : -9999,
    left: portalPos ? portalPos.left : -9999,
    maxHeight: portalPos ? portalPos.maxHeight : 440,
    visibility: portalPos ? 'visible' : 'hidden',
  };

  const popoverPanel = (
    <div
      ref={boxRef}
      style={resolvedStyle}
      data-col-filter-popover="true"
      onClick={(e) => e.stopPropagation()}
      className={`no-print fixed z-[9999] ${extraClasses} ${widthClass} max-w-[92vw] rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#151C2C] shadow-2xl p-2.5 flex flex-col gap-2 text-left overflow-hidden`}
    >
      {headerSlot && (
        <div className="shrink-0">
          {headerSlot({ draftSet: activeDraftSet, setDraftSet: setActiveDraftSet })}
        </div>
      )}

      {/* Search Input with right Clear (×) button */}
      <div className="relative shrink-0">
        <Search className="w-3.5 h-3.5 text-slate-400 dark:text-slate-500 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
        <input
          ref={searchInputRef}
          type="text"
          value={search}
          onChange={(e) => handleSearchChange(e.target.value)}
          placeholder={searchPlaceholder}
          className="w-full pl-8 pr-7 py-1.5 text-xs rounded-md border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-[#5E5CE6] dark:focus:border-[#F9A602] focus:ring-1 focus:ring-[#5E5CE6]/30 dark:focus:ring-[#F9A602]/30"
        />
        {search && (
          <button
            type="button"
            onClick={() => {
              handleSearchChange('');
              searchInputRef.current?.focus();
            }}
            aria-label="Hapus pencarian"
            title="Hapus pencarian"
            className="absolute right-1.5 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-slate-700 hover:bg-slate-100 dark:hover:text-slate-200 dark:hover:bg-slate-800 transition-colors"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        )}
      </div>

      {/* Scrollable Bordered Excel Tree Checkbox List */}
      <div className="flex-1 min-h-[84px] max-h-60 overflow-auto rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900/95 py-1">
        <div className="min-w-max">
          {/* Top Checkbox: "(Select All)" or "(Select All Search Results)" */}
          {matchedOptions.length > 0 && (
            <button
              type="button"
              onClick={handleToggleSelectAll}
              className="w-full flex items-center justify-between gap-2 pl-2 pr-2.5 py-1 text-left hover:bg-slate-100/90 dark:hover:bg-slate-800/80 transition-colors"
            >
              <span className="inline-flex items-center gap-1.5 whitespace-nowrap">
                <span className="inline-flex items-center w-3 self-stretch relative">
                  <span className="absolute left-1 top-1/2 bottom-0 border-l border-dotted border-slate-400 dark:border-slate-600" />
                  <span className="w-2 ml-1 border-t border-dotted border-slate-400 dark:border-slate-600" />
                </span>
                <span
                  className={`w-3.5 h-3.5 rounded-[3px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                    isAllVisibleChecked || isSomeVisibleChecked
                      ? 'border-[#5E5CE6] dark:border-[#F9A602] bg-[#5E5CE6] dark:bg-[#F9A602] text-white dark:text-slate-950'
                      : 'border-slate-400 dark:border-slate-500 bg-white dark:bg-slate-900'
                  }`}
                >
                  {isAllVisibleChecked ? (
                    <Check className="w-2.5 h-2.5 stroke-[3]" />
                  ) : isSomeVisibleChecked ? (
                    <Minus className="w-2.5 h-2.5 stroke-[3]" />
                  ) : null}
                </span>
                <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  {isSearching ? selectAllSearchResultsLabel : selectAllLabel}
                </span>
              </span>
              <span className="text-[10px] font-mono-num text-slate-400 dark:text-slate-500 shrink-0 pl-2">
                {matchedOptions.length}
              </span>
            </button>
          )}

          {/* Second Checkbox in Search Mode: "Add current selection to filter" */}
          {isSearching && matchedOptions.length > 0 && (
            <button
              type="button"
              onClick={() => setAddCurrentSelection((prev) => !prev)}
              className="w-full flex items-center gap-1.5 pl-2 pr-2.5 py-1 text-left bg-indigo-50/55 dark:bg-indigo-950/30 hover:bg-indigo-100/70 dark:hover:bg-indigo-950/55 border-y border-slate-200/80 dark:border-slate-800 transition-colors"
            >
              <span className="inline-flex items-center w-3 self-stretch relative">
                <span className="absolute left-1 top-0 bottom-0 border-l border-dotted border-slate-400 dark:border-slate-600" />
              </span>
              <span
                className={`w-3.5 h-3.5 rounded-[3px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                  addCurrentSelection
                    ? 'border-emerald-600 dark:border-emerald-400 bg-emerald-600 dark:bg-emerald-500 text-white dark:text-slate-950'
                    : 'border-slate-400 dark:border-slate-500 bg-white dark:bg-slate-900'
                }`}
              >
                {addCurrentSelection && <Check className="w-2.5 h-2.5 stroke-[3]" />}
              </span>
              <span className="text-[11px] font-semibold text-indigo-800 dark:text-indigo-200 whitespace-nowrap">
                {addCurrentSelectionLabel}
              </span>
            </button>
          )}

          {/* Option Rows with Dotted Tree Connectors */}
          {visibleOptions.length === 0 ? (
            <div className="px-3 py-5 text-center text-xs text-slate-400 dark:text-slate-500">
              {emptyText}
            </div>
          ) : (
            visibleOptions.map((opt, idx) => {
              const checked = activeDraftSet.has(opt.value);
              const isLast = idx === visibleOptions.length - 1 && truncatedCount <= 0;
              return (
                <button
                  key={opt.value}
                  type="button"
                  onClick={() => handleToggleItem(opt.value)}
                  className="w-full flex items-center justify-between gap-2 pl-2 pr-2.5 py-1 text-left hover:bg-slate-100/90 dark:hover:bg-slate-800/80 transition-colors"
                >
                  <span className="inline-flex items-center gap-1.5 whitespace-nowrap">
                    <span className="inline-flex items-center w-3 self-stretch relative">
                      <span
                        className={`absolute left-1 top-0 ${
                          isLast ? 'h-1/2' : 'bottom-0'
                        } border-l border-dotted border-slate-400 dark:border-slate-600`}
                      />
                      <span className="w-2 ml-1 border-t border-dotted border-slate-400 dark:border-slate-600" />
                    </span>
                    <span
                      className={`w-3.5 h-3.5 rounded-[3px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                        checked
                          ? 'border-[#5E5CE6] dark:border-[#F9A602] bg-[#5E5CE6] dark:bg-[#F9A602] text-white dark:text-slate-950'
                          : 'border-slate-400 dark:border-slate-500 bg-white dark:bg-slate-900'
                      }`}
                    >
                      {checked && <Check className="w-2.5 h-2.5 stroke-[3]" />}
                    </span>
                    {opt.colorDot && (
                      <span
                        className="w-2.5 h-2.5 rounded-full shrink-0"
                        style={{ backgroundColor: opt.colorDot }}
                      />
                    )}
                    <span className="text-xs text-slate-900 dark:text-slate-100">{opt.label}</span>
                    {opt.subLabel && (
                      <span className="text-[11px] text-slate-500 dark:text-slate-400">
                        {opt.subLabel}
                      </span>
                    )}
                  </span>

                  {(opt.badge || opt.rightText !== undefined) && (
                    <span className="inline-flex items-center gap-1.5 shrink-0 pl-2">
                      {opt.badge}
                      {opt.rightText !== undefined && (
                        <span className="text-[10px] font-mono-num text-slate-400 dark:text-slate-500">
                          {opt.rightText}
                        </span>
                      )}
                    </span>
                  )}
                </button>
              );
            })
          )}

          {truncatedCount > 0 && (
            <div className="px-3 py-1.5 text-[10px] text-slate-400 dark:text-slate-500 whitespace-nowrap">
              +{truncatedCount.toLocaleString('id-ID')} lainnya — ketik di Search untuk menyaring
            </div>
          )}
        </div>
      </div>

      {/* Bottom Action Bar: [ OK ] (Primary) & [ Cancel ] (Secondary) */}
      <div className="flex items-center justify-between gap-2 pt-0.5 shrink-0">
        <span className="text-[10px] font-mono-num text-slate-500 dark:text-slate-400 truncate">
          {isSearching
            ? addCurrentSelection
              ? `Gabung +${matchedCheckedCount}`
              : `Terpilih ${matchedCheckedCount}/${matchedOptions.length}`
            : `Terpilih ${normalDraftSet.size}/${allValues.length}`}
        </span>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            disabled={!canApply}
            onClick={handleOk}
            title={canApply ? 'Terapkan filter (Enter)' : 'Pilih minimal 1 item'}
            className="min-w-[64px] px-3.5 py-1.5 rounded-md bg-[#5E5CE6] hover:bg-indigo-700 dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold shadow-2xs transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
          >
            OK
          </button>
          <button
            type="button"
            onClick={onCancel}
            className="min-w-[64px] px-3.5 py-1.5 rounded-md border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-medium transition-colors"
          >
            Cancel
          </button>
        </div>
      </div>
    </div>
  );

  return (
    <>
      <span
        ref={anchorMarkerRef}
        aria-hidden="true"
        style={{ position: 'absolute', width: 0, height: 0, pointerEvents: 'none' }}
      />
      {typeof document !== 'undefined' ? createPortal(popoverPanel, document.body) : popoverPanel}
    </>
  );
};

export interface ExcelColumnFilterProps {
  /** Column header label or filter pill dimension name */
  label: string;
  /** Short label used in pill mode when 1 or multiple values are selected */
  shortLabel?: string;
  options: ExcelFilterOption[];
  /** Currently active selected values (empty array === All when emptyMeansAll is true) */
  selectedValues: string[];
  emptyMeansAll?: boolean;
  onApply: (nextValues: string[], isAllSelected: boolean) => void;
  /** 'header' renders inline column-header controls; 'pill' renders AGENTS.md filter bar pill */
  variant?: 'header' | 'pill';
  align?: 'left' | 'right';
  sortDirection?: 'asc' | 'desc' | null;
  onToggleSort?: () => void;
  searchPlaceholder?: string;
  widthClass?: string;
  formatSingleValue?: (val: string) => string;
  headerSlot?: ExcelColumnFilterPopoverProps['headerSlot'];
  popoverAlignRight?: boolean;
}

/**
 * Reusable all-in-one ExcelColumnFilter component for BOTH:
 * - Table column headers (`variant="header"`) with active filter icon highlight & optional sort button
 * - Standardized above-table filter bar pills (`variant="pill"`) matching AGENTS.md UI standard
 */
export const ExcelColumnFilter: React.FC<ExcelColumnFilterProps> = ({
  label,
  shortLabel,
  options,
  selectedValues,
  emptyMeansAll = true,
  onApply,
  variant = 'pill',
  align = 'left',
  sortDirection = null,
  onToggleSort,
  searchPlaceholder,
  widthClass = 'w-72',
  formatSingleValue,
  headerSlot,
  popoverAlignRight = false,
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement | null>(null);

  const isFiltered = useMemo(() => {
    if (options.length === 0) return false;
    if (emptyMeansAll) {
      return selectedValues.length > 0 && selectedValues.length < options.length;
    }
    return selectedValues.length < options.length;
  }, [options.length, emptyMeansAll, selectedValues.length]);

  const activeCount = isFiltered ? selectedValues.length : 0;

  const pillText = useMemo(() => {
    const short = shortLabel || label;
    if (!isFiltered || selectedValues.length === 0) return `${label}: Semua`;
    if (selectedValues.length === 1) {
      const display = formatSingleValue
        ? formatSingleValue(selectedValues[0])
        : (options.find((o) => o.value === selectedValues[0])?.label ?? selectedValues[0]);
      return `${short}: ${display.length > 18 ? `${display.slice(0, 18)}…` : display}`;
    }
    return `${short} (${selectedValues.length})`;
  }, [shortLabel, label, isFiltered, selectedValues, formatSingleValue, options]);

  if (variant === 'header') {
    return (
      <div
        className={`relative flex items-center gap-1 ${
          align === 'right' ? 'justify-end' : 'justify-between'
        }`}
      >
        <span className="truncate">{label}</span>
        <div className="inline-flex items-center gap-0.5 shrink-0">
          {onToggleSort && (
            <button
              type="button"
              onClick={onToggleSort}
              className={`p-0.5 rounded transition-colors ${
                sortDirection
                  ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950'
                  : 'text-[#7A6A22]/75 hover:bg-[#CFC49E] dark:text-slate-400 dark:hover:bg-slate-700'
              }`}
              title={`Urutkan ${label}`}
            >
              {sortDirection === 'asc' ? (
                <ArrowUp className="w-3 h-3" />
              ) : sortDirection === 'desc' ? (
                <ArrowDown className="w-3 h-3" />
              ) : (
                <ArrowUpDown className="w-3 h-3" />
              )}
            </button>
          )}
          <button
            ref={triggerRef}
            type="button"
            data-col-filter-popover="true"
            onClick={() => setIsOpen((prev) => !prev)}
            title={
              activeCount > 0 ? `Filter aktif pada ${label} (${activeCount} dipilih)` : `Filter ${label}`
            }
            className={`inline-flex items-center gap-0.5 px-1 py-0.5 rounded transition-colors ${
              isFiltered || isOpen
                ? 'bg-[#5E5CE6] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                : 'text-[#7A6A22]/75 hover:bg-[#CFC49E] dark:text-slate-400 dark:hover:bg-slate-700'
            }`}
          >
            <Filter className="w-3 h-3" />
            {activeCount > 0 && (
              <span className="text-[9px] font-mono-num font-bold leading-none">
                {activeCount}
              </span>
            )}
          </button>
        </div>

        {isOpen && (
          <ExcelColumnFilterPopover
            options={options}
            selectedValues={selectedValues}
            emptyMeansAll={emptyMeansAll}
            onApply={(nextValues, isAll) => {
              onApply(nextValues, isAll);
              setIsOpen(false);
            }}
            onCancel={() => setIsOpen(false)}
            searchPlaceholder={searchPlaceholder ?? `Cari ${label}...`}
            widthClass={widthClass}
            headerSlot={headerSlot}
            ignoreOutsideRef={triggerRef}
            className={`absolute ${popoverAlignRight ? 'right-0' : 'left-0'} top-full mt-1 z-50`}
          />
        )}
      </div>
    );
  }

  return (
    <div className="relative">
      <button
        ref={triggerRef}
        type="button"
        onClick={() => setIsOpen((prev) => !prev)}
        className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap ${
          isFiltered || isOpen
            ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
            : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
        }`}
      >
        {isFiltered && <Filter className="w-2.5 h-2.5 shrink-0" />}
        <span>{pillText}</span>
        <ChevronDown className="w-3 h-3 opacity-70" />
      </button>

      {isOpen && (
        <ExcelColumnFilterPopover
          options={options}
          selectedValues={selectedValues}
          emptyMeansAll={emptyMeansAll}
          onApply={(nextValues, isAll) => {
            onApply(nextValues, isAll);
            setIsOpen(false);
          }}
          onCancel={() => setIsOpen(false)}
          searchPlaceholder={searchPlaceholder ?? `Cari ${label}...`}
          widthClass={widthClass}
          headerSlot={headerSlot}
          ignoreOutsideRef={triggerRef}
          className={`absolute ${popoverAlignRight ? 'right-0' : 'left-0'} top-full mt-1.5 z-50`}
        />
      )}
    </div>
  );
};
