import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Calendar, ChevronDown, ChevronLeft, ChevronRight } from 'lucide-react';

interface TargetMonthRangePickerProps {
  year: number;
  selectedMonths: number[];
  onChange: (year: number, months: number[]) => void;
  prefixLabel?: string;
  align?: 'left' | 'right';
  buttonClassName?: string;
}

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

export function formatTargetMonthsSummary(year: number, months: number[]): string {
  const sorted = [...new Set(months)].filter((m) => m >= 1 && m <= 12).sort((a, b) => a - b);
  const yy = String(year).slice(-2);
  if (sorted.length === 0) return `- ${yy}`;
  if (sorted.length === 1) return `${SHORT_MONTHS[sorted[0] - 1]} ${yy}`;
  const isContiguous = sorted.every((m, idx) => idx === 0 || m === sorted[idx - 1] + 1);
  if (isContiguous) {
    return `${SHORT_MONTHS[sorted[0] - 1]}-${SHORT_MONTHS[sorted[sorted.length - 1] - 1]} ${yy}`;
  }
  if (sorted.length <= 3) {
    return `${sorted.map((m) => SHORT_MONTHS[m - 1]).join(', ')} ${yy}`;
  }
  return `${sorted.length} Bln ${yy}`;
}

export const TargetMonthRangePicker: React.FC<TargetMonthRangePickerProps> = ({
  year,
  selectedMonths,
  onChange,
  prefixLabel = 'Target:',
  align = 'right',
  buttonClassName,
}) => {
  const [open, setOpen] = useState(false);
  const [viewYear, setViewYear] = useState(year);
  const [pendingStart, setPendingStart] = useState<number | null>(null);
  const [hoverMonth, setHoverMonth] = useState<number | null>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const popoverRef = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ top: number; left: number }>({ top: 0, left: 0 });

  useEffect(() => {
    if (!open) {
      setViewYear(year);
      setPendingStart(null);
      setHoverMonth(null);
    }
  }, [open, year]);

  const updatePos = useCallback(() => {
    const btn = triggerRef.current;
    if (!btn) return;
    const rect = btn.getBoundingClientRect();
    const popW = 288;
    const popH = 310;
    let left = align === 'right' ? rect.right - popW : rect.left;
    if (left + popW > window.innerWidth - 12) left = window.innerWidth - popW - 12;
    if (left < 12) left = 12;
    let top = rect.bottom + 8;
    if (top + popH > window.innerHeight - 12 && rect.top - popH - 8 > 12) {
      top = rect.top - popH - 8;
    }
    setPos({ top, left });
  }, [align]);

  useLayoutEffect(() => {
    if (!open) return;
    updatePos();
    window.addEventListener('resize', updatePos);
    window.addEventListener('scroll', updatePos, true);
    return () => {
      window.removeEventListener('resize', updatePos);
      window.removeEventListener('scroll', updatePos, true);
    };
  }, [open, updatePos]);

  useEffect(() => {
    if (!open) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (triggerRef.current?.contains(target)) return;
      if (popoverRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKey);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKey);
    };
  }, [open]);

  const activeSet = useMemo(() => {
    if (pendingStart !== null) {
      const end = hoverMonth ?? pendingStart;
      const lo = Math.min(pendingStart, end);
      const hi = Math.max(pendingStart, end);
      const s = new Set<number>();
      for (let m = lo; m <= hi; m++) s.add(m);
      return { set: s, start: lo, end: hi };
    }
    const sorted = [...new Set(selectedMonths)].filter((m) => m >= 1 && m <= 12).sort((a, b) => a - b);
    return {
      set: new Set(sorted),
      start: sorted[0] ?? null,
      end: sorted[sorted.length - 1] ?? null,
    };
  }, [pendingStart, hoverMonth, selectedMonths]);

  const handleMonthClick = (m: number, e: React.MouseEvent) => {
    if (e.ctrlKey || e.metaKey) {
      setPendingStart(null);
      const exists = selectedMonths.includes(m);
      const next = exists
        ? selectedMonths.filter((x) => x !== m)
        : [...selectedMonths, m].sort((a, b) => a - b);
      onChange(viewYear, next.length > 0 ? next : [m]);
      return;
    }
    if (pendingStart === null) {
      setPendingStart(m);
      onChange(viewYear, [m]);
    } else {
      const lo = Math.min(pendingStart, m);
      const hi = Math.max(pendingStart, m);
      const range: number[] = [];
      for (let k = lo; k <= hi; k++) range.push(k);
      setPendingStart(null);
      setHoverMonth(null);
      onChange(viewYear, range);
      setOpen(false);
    }
  };

  const handleFullYear = () => {
    setPendingStart(null);
    setHoverMonth(null);
    onChange(viewYear, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    setOpen(false);
  };

  const summaryText = useMemo(
    () => formatTargetMonthsSummary(year, selectedMonths),
    [year, selectedMonths]
  );

  const yearChoices = useMemo(() => {
    const base = new Set([2025, 2026, 2027, 2028, 2029, year, viewYear]);
    return Array.from(base).sort((a, b) => a - b);
  }, [year, viewYear]);

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        onClick={() => setOpen((o) => !o)}
        className={
          buttonClassName ||
          'inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-[#5C4E0E] dark:text-slate-100 font-mono-num text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer'
        }
      >
        <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
        <span className="text-[#7A6A22] dark:text-slate-400 font-sans font-medium">{prefixLabel}</span>
        <span>{summaryText}</span>
        <ChevronDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
      </button>

      {open &&
        createPortal(
          <div
            ref={popoverRef}
            style={{ position: 'fixed', top: pos.top, left: pos.left, zIndex: 9999 }}
            className="w-[288px] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-[#111827] shadow-2xl p-3.5 text-slate-800 dark:text-slate-100 select-none"
          >
            {/* Header Navigation */}
            <div className="flex items-center justify-between gap-2 mb-2.5">
              <button
                type="button"
                onClick={() => {
                  const ny = viewYear - 1;
                  setViewYear(ny);
                  onChange(ny, selectedMonths);
                }}
                className="w-8 h-8 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/80 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 flex items-center justify-center text-slate-600 dark:text-slate-200 cursor-pointer"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>

              <select
                value={viewYear}
                onChange={(e) => {
                  const ny = Number(e.target.value) || viewYear;
                  setViewYear(ny);
                  onChange(ny, selectedMonths);
                }}
                className="px-3.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-bold text-[#5C4E0E] dark:text-white outline-none cursor-pointer"
              >
                {yearChoices.map((y) => (
                  <option key={y} value={y}>
                    {y}
                  </option>
                ))}
              </select>

              <button
                type="button"
                onClick={() => {
                  const ny = viewYear + 1;
                  setViewYear(ny);
                  onChange(ny, selectedMonths);
                }}
                className="w-8 h-8 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/80 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 flex items-center justify-center text-slate-600 dark:text-slate-200 cursor-pointer"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>

            <p className="text-[11px] text-center text-slate-500 dark:text-slate-400 mb-2.5 leading-snug">
              Klik bulan awal, lalu klik bulan akhir pada kalender
            </p>

            {/* 3x4 Month Grid */}
            <div className="grid grid-cols-3 gap-1.5 mb-3">
              {SHORT_MONTHS.map((mName, idx) => {
                const mNum = idx + 1;
                const isSelected = activeSet.set.has(mNum);
                const isEndpoint = mNum === activeSet.start || mNum === activeSet.end;
                return (
                  <button
                    key={mName}
                    type="button"
                    onMouseEnter={() => {
                      if (pendingStart !== null) setHoverMonth(mNum);
                    }}
                    onClick={(e) => handleMonthClick(mNum, e)}
                    className={`py-2 rounded-xl text-xs font-semibold transition-colors cursor-pointer ${
                      isEndpoint
                        ? 'bg-[#F59E0B] text-slate-950 font-bold shadow-xs'
                        : isSelected
                          ? 'bg-[#FAF5E4] text-[#7A6A22] dark:bg-[#F59E0B]/20 dark:text-amber-200'
                          : 'bg-slate-50 dark:bg-slate-800/60 text-slate-700 dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                    }`}
                  >
                    {mName}
                  </button>
                );
              })}
            </div>

            {/* Footer */}
            <div className="pt-2.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={handleFullYear}
                className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 cursor-pointer"
              >
                Pilih 1 Tahun Penuh
              </button>
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="px-2.5 py-1.5 text-[11px] font-semibold text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-white cursor-pointer"
              >
                Tutup
              </button>
            </div>
          </div>,
          document.body
        )}
    </>
  );
};
