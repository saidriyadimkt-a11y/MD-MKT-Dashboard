import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Check,
  Filter,
  Search,
  X,
} from 'lucide-react';

export type ColumnSortDirection = 'asc' | 'desc' | null;

export interface ColumnFilterOption {
  value: string;
  label: string;
  count: number;
}

interface ColumnSortFilterHeaderProps {
  label: string;
  align?: 'left' | 'right' | 'center';
  isNumeric?: boolean;
  sortDirection: ColumnSortDirection;
  onSortChange: (dir: ColumnSortDirection) => void;
  options: ColumnFilterOption[];
  selectedValues: string[]; // Empty array means "all" (no filter applied)
  onApplyFilter: (nextSelected: string[]) => void;
  className?: string;
}

const MAX_VISIBLE_OPTIONS = 200;

export const ColumnSortFilterHeader: React.FC<ColumnSortFilterHeaderProps> = ({
  label,
  align = 'left',
  isNumeric = false,
  sortDirection,
  onSortChange,
  options,
  selectedValues,
  onApplyFilter,
  className = '',
}) => {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState('');
  const [draftSelected, setDraftSelected] = useState<Set<string>>(new Set());
  const [popoverPos, setPopoverPos] = useState<{ top: number; left: number }>({
    top: 0,
    left: 0,
  });

  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const popoverRef = useRef<HTMLDivElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  const isFilterActive = selectedValues.length > 0;
  const hasAnyActive = isFilterActive || sortDirection !== null;

  // Initialize draft state when opening popover
  const handleToggleOpen = () => {
    if (open) {
      setOpen(false);
      return;
    }
    const rect = triggerRef.current?.getBoundingClientRect();
    if (rect) {
      const popoverWidth = 276;
      const estimatedHeight = 380;
      let left = align === 'right' ? rect.right - popoverWidth : rect.left;
      if (left + popoverWidth > window.innerWidth - 12) {
        left = window.innerWidth - popoverWidth - 12;
      }
      if (left < 12) left = 12;

      let top = rect.bottom + 6;
      if (top + estimatedHeight > window.innerHeight - 12 && rect.top > estimatedHeight) {
        top = rect.top - estimatedHeight - 6;
      }
      setPopoverPos({ top, left });
    }
    setSearch('');
    setDraftSelected(new Set(selectedValues));
    setOpen(true);
  };

  useEffect(() => {
    if (!open) return;
    window.setTimeout(() => {
      searchInputRef.current?.focus();
    }, 20);

    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        popoverRef.current &&
        !popoverRef.current.contains(target) &&
        triggerRef.current &&
        !triggerRef.current.contains(target)
      ) {
        setOpen(false);
      }
    };
    const handleScroll = (e: Event) => {
      if (popoverRef.current && popoverRef.current.contains(e.target as Node)) {
        return;
      }
      setOpen(false);
    };

    document.addEventListener('keydown', handleKey);
    document.addEventListener('mousedown', handleClickOutside);
    window.addEventListener('scroll', handleScroll, true);
    return () => {
      document.removeEventListener('keydown', handleKey);
      document.removeEventListener('mousedown', handleClickOutside);
      window.removeEventListener('scroll', handleScroll, true);
    };
  }, [open]);

  const filteredOptions = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return options;
    return options.filter(
      (opt) =>
        opt.label.toLowerCase().includes(q) || opt.value.toLowerCase().includes(q)
    );
  }, [options, search]);

  const visibleOptions = useMemo(
    () => filteredOptions.slice(0, MAX_VISIBLE_OPTIONS),
    [filteredOptions]
  );

  const toggleDraftValue = (val: string) => {
    setDraftSelected((prev) => {
      const next = new Set(prev);
      if (next.has(val)) {
        next.delete(val);
      } else {
        next.add(val);
      }
      return next;
    });
  };

  const handleSelectAllVisible = () => {
    setDraftSelected((prev) => {
      const next = new Set(prev);
      visibleOptions.forEach((opt) => next.add(opt.value));
      return next;
    });
  };

  const handleClearDraft = () => {
    setDraftSelected(new Set());
  };

  const handleApply = () => {
    onApplyFilter(Array.from(draftSelected));
    setOpen(false);
  };

  const handleResetColumn = () => {
    setDraftSelected(new Set());
    onApplyFilter([]);
    onSortChange(null);
    setOpen(false);
  };

  const justifyClass =
    align === 'right'
      ? 'justify-end'
      : align === 'center'
        ? 'justify-center'
        : 'justify-start';

  return (
    <th className={`py-2 px-2.5 select-none whitespace-nowrap ${className}`}>
      <div className={`flex items-center gap-1 ${justifyClass}`}>
        <button
          ref={triggerRef}
          type="button"
          onClick={handleToggleOpen}
          title={`Urutkan & Filter ${label}`}
          className={`group inline-flex items-center gap-1.5 px-1.5 py-1 rounded-lg text-xs font-semibold transition-colors ${
            hasAnyActive
              ? 'bg-[#7A6A22]/15 text-[#5C4E0E] dark:bg-[#F9A602]/25 dark:text-indigo-200'
              : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700/70'
          }`}
        >
          <span>{label}</span>
          <span className="inline-flex items-center gap-0.5 shrink-0">
            {sortDirection === 'asc' ? (
              <ArrowUp className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400" />
            ) : sortDirection === 'desc' ? (
              <ArrowDown className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400" />
            ) : (
              <ArrowUpDown className="w-3 h-3 opacity-45 group-hover:opacity-85" />
            )}
            <Filter
              className={`w-3 h-3 ${
                isFilterActive
                  ? 'text-[#7A6A22] dark:text-indigo-400 fill-current'
                  : 'opacity-45 group-hover:opacity-85'
              }`}
            />
            {isFilterActive && (
              <span className="ml-0.5 text-[10px] font-mono-num font-bold text-[#7A6A22] dark:text-indigo-300">
                {selectedValues.length}
              </span>
            )}
          </span>
        </button>
      </div>

      {open &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            ref={popoverRef}
            style={{ top: popoverPos.top, left: popoverPos.left }}
            className="fixed z-[9999] w-[276px] rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl text-left font-normal"
          >
          {/* Header */}
          <div className="flex items-center justify-between px-3 py-2 border-b border-[#EFE9D4] dark:border-slate-800">
            <span className="text-xs font-bold text-[#5C4E0E] dark:text-white truncate">
              Urutkan &amp; Filter: {label}
            </span>
            <button
              type="button"
              onClick={() => setOpen(false)}
              className="p-1 rounded-md text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800"
              aria-label="Tutup filter"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* Sort Controls */}
          <div className="p-2 border-b border-[#EFE9D4] dark:border-slate-800 grid grid-cols-2 gap-1.5">
            <button
              type="button"
              onClick={() => {
                onSortChange(sortDirection === 'asc' ? null : 'asc');
              }}
              className={`flex items-center justify-center gap-1.5 px-2 py-1.5 rounded-lg text-[11px] font-semibold border transition-colors ${
                sortDirection === 'asc'
                  ? 'bg-[#7A6A22] text-white border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602]'
                  : 'bg-[#FDF9EC] dark:bg-slate-800/80 text-[#5C4E0E] dark:text-slate-200 border-[#E8E2CC] dark:border-slate-700 hover:bg-[#EFE9D4] dark:hover:bg-slate-700'
              }`}
            >
              <ArrowUp className="w-3 h-3 shrink-0" />
              <span>{isNumeric ? 'Terkecil → Besar' : 'Urut A → Z'}</span>
            </button>
            <button
              type="button"
              onClick={() => {
                onSortChange(sortDirection === 'desc' ? null : 'desc');
              }}
              className={`flex items-center justify-center gap-1.5 px-2 py-1.5 rounded-lg text-[11px] font-semibold border transition-colors ${
                sortDirection === 'desc'
                  ? 'bg-[#7A6A22] text-white border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602]'
                  : 'bg-[#FDF9EC] dark:bg-slate-800/80 text-[#5C4E0E] dark:text-slate-200 border-[#E8E2CC] dark:border-slate-700 hover:bg-[#EFE9D4] dark:hover:bg-slate-700'
              }`}
            >
              <ArrowDown className="w-3 h-3 shrink-0" />
              <span>{isNumeric ? 'Terbesar → Kecil' : 'Urut Z → A'}</span>
            </button>
          </div>

          {/* Search & Bulk Actions */}
          <div className="p-2 space-y-2 border-b border-[#EFE9D4] dark:border-slate-800">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                ref={searchInputRef}
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder={`Cari ${label.toLowerCase()}...`}
                className="w-full pl-8 pr-7 py-1.5 text-xs rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
              />
              {search && (
                <button
                  type="button"
                  onClick={() => setSearch('')}
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
                  aria-label="Hapus pencarian"
                >
                  <X className="w-3 h-3" />
                </button>
              )}
            </div>

            <div className="flex items-center justify-between text-[11px]">
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleSelectAllVisible}
                  className="font-semibold text-[#7A6A22] dark:text-indigo-400 hover:underline"
                >
                  Pilih tampil ({visibleOptions.length})
                </button>
                <span className="text-slate-300 dark:text-slate-600">·</span>
                <button
                  type="button"
                  onClick={handleClearDraft}
                  className="font-medium text-slate-500 dark:text-slate-400 hover:text-rose-600 dark:hover:text-rose-400 hover:underline"
                >
                  Bersihkan
                </button>
              </div>
              <span className="font-mono-num text-[10px] text-slate-500 dark:text-slate-400">
                {draftSelected.size > 0 ? `${draftSelected.size} dipilih` : 'Semua'}
              </span>
            </div>
          </div>

          {/* Checkbox List */}
          <div className="max-h-[196px] overflow-y-auto p-1.5 space-y-0.5">
            {visibleOptions.length === 0 ? (
              <div className="py-6 text-center text-xs text-slate-400">
                Tidak ada nilai yang cocok.
              </div>
            ) : (
              visibleOptions.map((opt) => {
                const checked = draftSelected.has(opt.value);
                return (
                  <label
                    key={opt.value}
                    className={`flex items-center justify-between gap-2 px-2 py-1.5 rounded-lg text-xs cursor-pointer transition-colors ${
                      checked
                        ? 'bg-[#FDF9EC] dark:bg-indigo-950/50 text-[#5C4E0E] dark:text-indigo-200 font-semibold'
                        : 'text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/70'
                    }`}
                  >
                    <span className="flex items-center gap-2 min-w-0">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleDraftValue(opt.value)}
                        className="sr-only"
                      />
                      <span
                        className={`w-4 h-4 rounded flex items-center justify-center border shrink-0 transition-colors ${
                          checked
                            ? 'bg-[#7A6A22] border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602] text-white'
                            : 'border-slate-300 dark:border-slate-600 bg-white dark:bg-slate-900'
                        }`}
                      >
                        {checked && <Check className="w-3 h-3 stroke-[3]" />}
                      </span>
                      <span className="truncate" title={opt.label}>
                        {opt.label}
                      </span>
                    </span>
                    <span className="font-mono-num text-[10px] text-slate-400 shrink-0">
                      {opt.count}
                    </span>
                  </label>
                );
              })
            )}
            {filteredOptions.length > MAX_VISIBLE_OPTIONS && (
              <div className="px-2 py-1.5 text-[10px] text-center text-slate-400">
                Menampilkan {MAX_VISIBLE_OPTIONS} dari {filteredOptions.length} nilai unik. Ketik pencarian di atas untuk hasil spesifik.
              </div>
            )}
          </div>

          {/* Footer Buttons */}
          <div className="flex items-center justify-between gap-2 px-2.5 py-2 border-t border-[#EFE9D4] dark:border-slate-800 bg-[#FDF9EC]/50 dark:bg-slate-900/60 rounded-b-xl">
            <button
              type="button"
              onClick={handleResetColumn}
              className="px-2.5 py-1.5 rounded-lg text-[11px] font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors"
            >
              Reset
            </button>
            <button
              type="button"
              onClick={handleApply}
              className="px-3.5 py-1.5 rounded-lg text-[11px] font-semibold bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white transition-colors"
            >
              Terapkan
            </button>
          </div>
        </div>,
        document.body
      )}
    </th>
  );
};
