import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Check, Minus, X } from 'lucide-react';

export interface ExcelFilterOption {
  value: string;
  label: string;
  subLabel?: string;
  badge?: React.ReactNode;
  rightText?: string | number;
  colorDot?: string;
  searchText?: string;
}

export interface ExcelFilterPopoverProps {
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

/**
 * Standardized Excel-style AutoFilter dropdown popover used across all filterable tables:
 * - Full-width top Search input
 * - Scrollable bordered checkbox tree with dotted guide lines & "(Select All)"
 * - Bottom-right [ OK ] [ Cancel ] action bar (changes apply only on OK)
 * - Full Light Mode & Dark Mode support
 */
const POSITIONAL_CLASS_RE =
  /^(?:absolute|relative|fixed|static|sticky|top-|bottom-|left-|right-|inset-|mt-|mb-|ml-|mr-|z-)/;

const stripPositionalClasses = (cls: string): string =>
  cls
    .split(/\s+/)
    .filter((token) => token && !POSITIONAL_CLASS_RE.test(token))
    .join(' ');

export const ExcelFilterPopover: React.FC<ExcelFilterPopoverProps> = ({
  options,
  selectedValues,
  emptyMeansAll = false,
  onApply,
  onCancel,
  searchPlaceholder = 'Search',
  selectAllLabel = '(Select All)',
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
    const popH = boxRef.current?.offsetHeight || 340;

    if (isExplicitFixed && typeof style?.top === 'number' && typeof style?.left === 'number') {
      const rawTop = style.top;
      const rawLeft = style.left;
      const clampedLeft = Math.max(margin, Math.min(rawLeft, vw - popW - margin));
      const spaceBelow = vh - rawTop - margin;
      if (spaceBelow < Math.min(popH, 260) && rawTop > spaceBelow) {
        const anchorTop = Math.max(margin, rawTop - 40);
        const availAbove = Math.max(200, Math.min(420, anchorTop - margin));
        const placedTop = Math.max(margin, anchorTop - Math.min(popH, availAbove));
        setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availAbove });
      } else {
        const placedTop = Math.max(margin, Math.min(rawTop, vh - 212));
        const availBelow = Math.max(200, Math.min(420, vh - placedTop - margin));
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
      const placedTop = Math.max(margin, Math.min(rect.bottom + gap, vh - 212));
      const availBelow = Math.max(200, Math.min(420, vh - placedTop - margin));
      setPortalPos({ top: placedTop, left: clampedLeft, maxHeight: availBelow });
    } else {
      const availAbove = Math.max(200, Math.min(420, spaceAbove));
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

  const [search, setSearch] = useState('');
  const [draftSet, setDraftSet] = useState<Set<string>>(() => {
    if (emptyMeansAll && selectedValues.length === 0) {
      return new Set(allValues);
    }
    return new Set(selectedValues);
  });

  // Close on Escape or outside mousedown (acts as Cancel)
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
      }
    };
    document.addEventListener('mousedown', handleMouseDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleMouseDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [boxRef, ignoreOutsideRef, isExplicitFixed, onCancel]);

  const matchedOptions = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return options;
    return options.filter((opt) => {
      if (opt.label.toLowerCase().includes(q)) return true;
      if (opt.subLabel && opt.subLabel.toLowerCase().includes(q)) return true;
      if (opt.searchText && opt.searchText.toLowerCase().includes(q)) return true;
      return opt.value.toLowerCase().includes(q);
    });
  }, [options, search]);

  const visibleOptions = useMemo(
    () =>
      matchedOptions.length > maxVisible ? matchedOptions.slice(0, maxVisible) : matchedOptions,
    [matchedOptions, maxVisible]
  );
  const truncatedCount = matchedOptions.length - visibleOptions.length;

  const visibleCheckedCount = useMemo(() => {
    let cnt = 0;
    for (let i = 0; i < matchedOptions.length; i++) {
      if (draftSet.has(matchedOptions[i].value)) cnt += 1;
    }
    return cnt;
  }, [matchedOptions, draftSet]);

  const isAllVisibleChecked =
    matchedOptions.length > 0 && visibleCheckedCount === matchedOptions.length;
  const isSomeVisibleChecked =
    visibleCheckedCount > 0 && visibleCheckedCount < matchedOptions.length;

  const handleToggleSelectAll = () => {
    setDraftSet((prev) => {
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
    setDraftSet((prev) => {
      const next = new Set(prev);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next;
    });
  };

  const handleOk = () => {
    const orderedSelected = allValues.filter((v) => draftSet.has(v));
    const isAllSelected = allValues.length > 0 && orderedSelected.length >= allValues.length;
    onApply(orderedSelected, isAllSelected);
  };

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
    maxHeight: portalPos ? portalPos.maxHeight : 420,
    visibility: portalPos ? 'visible' : 'hidden',
  };

  const popoverPanel = (
    <div
      ref={boxRef}
      style={resolvedStyle}
      data-col-filter-popover="true"
      onClick={(e) => e.stopPropagation()}
      className={`no-print fixed z-[9999] ${extraClasses} ${widthClass} max-w-[92vw] rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#151C2C] shadow-2xl p-2.5 flex flex-col gap-2 text-left overflow-hidden`}
    >
      {headerSlot && (
        <div className="shrink-0">{headerSlot({ draftSet, setDraftSet })}</div>
      )}

      {/* Search Input matching Excel AutoFilter */}
      <div className="relative shrink-0">
        <input
          ref={searchInputRef}
          type="text"
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder={searchPlaceholder}
          className="w-full px-2.5 pr-7 py-1.5 text-xs rounded-[4px] border border-slate-400/90 dark:border-slate-600 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-slate-800 dark:focus:border-indigo-400"
        />
        {search && (
          <button
            type="button"
            onClick={() => setSearch('')}
            aria-label="Clear search"
            className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        )}
      </div>

      {/* Scrollable Bordered Tree Checkbox List with Dotted Guide Lines */}
      <div className="flex-1 min-h-[72px] max-h-56 overflow-auto border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900/90 py-1">
        <div className="min-w-max">
          {/* (Select All) Root Row */}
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
                  className={`w-3.5 h-3.5 rounded-[2px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                    isAllVisibleChecked || isSomeVisibleChecked
                      ? 'border-slate-700 dark:border-indigo-400 bg-white dark:bg-[#F9A602] text-slate-900 dark:text-white'
                      : 'border-slate-500 dark:border-slate-500 bg-white dark:bg-slate-900'
                  }`}
                >
                  {isAllVisibleChecked ? (
                    <Check className="w-2.5 h-2.5 stroke-[3]" />
                  ) : isSomeVisibleChecked ? (
                    <Minus className="w-2.5 h-2.5 stroke-[3]" />
                  ) : null}
                </span>
                <span className="text-xs font-medium text-slate-900 dark:text-slate-100">
                  {selectAllLabel}
                </span>
              </span>
              <span className="text-[10px] font-mono-num text-slate-400 dark:text-slate-500 shrink-0 pl-2">
                {matchedOptions.length}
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
              const checked = draftSet.has(opt.value);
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
                      className={`w-3.5 h-3.5 rounded-[2px] border inline-flex items-center justify-center shrink-0 transition-colors ${
                        checked
                          ? 'border-slate-700 dark:border-indigo-400 bg-white dark:bg-[#F9A602] text-slate-900 dark:text-white'
                          : 'border-slate-500 dark:border-slate-500 bg-white dark:bg-slate-900'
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
                    <span className="text-xs text-slate-900 dark:text-slate-100">
                      {opt.label}
                    </span>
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

      {/* Bottom-Right Action Buttons: [ OK ] [ Cancel ] matching Excel standard */}
      <div className="flex items-center justify-end gap-2 pt-0.5 shrink-0">
        <button
          type="button"
          onClick={handleOk}
          className="min-w-[68px] px-4 py-1.5 rounded-[6px] border-2 border-slate-900 dark:border-indigo-400 bg-white dark:bg-[#F9A602] hover:bg-slate-100 dark:hover:bg-indigo-600 text-slate-900 dark:text-white text-xs font-semibold transition-colors"
        >
          OK
        </button>
        <button
          type="button"
          onClick={onCancel}
          className="min-w-[68px] px-4 py-1.5 rounded-[6px] border border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-800 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-medium transition-colors"
        >
          Cancel
        </button>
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
