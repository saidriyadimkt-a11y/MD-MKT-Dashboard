import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Calendar, ChevronDown, ChevronLeft, ChevronRight } from 'lucide-react';
import { formatDateID } from '../../utils/formatters';

interface SingleCalendarRangePickerProps {
  startDate: string;
  endDate: string;
  onChangeRange: (startISO: string, endISO: string) => void;
  mode?: 'range' | 'single';
  autoOpen?: boolean;
  onAutoOpenHandled?: () => void;
  prefixLabel?: string;
  displayLabel?: string;
  align?: 'left' | 'right';
  buttonClassName?: string;
  wrapperClassName?: string;
  locale?: 'id' | 'en';
  showFullMonthButton?: boolean;
  extraActionLabel?: string;
  onExtraAction?: () => void;
}

const MONTHS_ID = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

const MONTHS_EN = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

const WEEKDAYS_ID = ['Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab', 'Min'];
const WEEKDAYS_EN = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];

function toISODate(year: number, month0: number, day: number): string {
  return `${year}-${String(month0 + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

const SHORT_MONTHS_ID = [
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
];

const SHORT_MONTHS_EN = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
];

function formatShortYearDate(iso: string, locale: 'id' | 'en' = 'id'): string {
  if (!iso || iso.length < 10) return formatDateID(iso);
  const [y, m, d] = iso.slice(0, 10).split('-').map(Number);
  if (!y || !m || !d) return formatDateID(iso);
  const dd = String(d).padStart(2, '0');
  const months = locale === 'en' ? SHORT_MONTHS_EN : SHORT_MONTHS_ID;
  const mon = months[m - 1] ?? String(m).padStart(2, '0');
  const yy = String(y).slice(-2);
  return `${dd} ${mon} ${yy}`;
}

function getDaysInMonth(year: number, month0: number): number {
  return new Date(Date.UTC(year, month0 + 1, 0)).getUTCDate();
}

export function monthYearToRangeISO(year: number, month1Based: number): { startDate: string; endDate: string } {
  const safeYear = Number.isFinite(year) && year >= 2000 && year <= 2100 ? Math.trunc(year) : 2026;
  const safeMonth = Math.min(12, Math.max(1, Math.trunc(month1Based || 1)));
  const total = getDaysInMonth(safeYear, safeMonth - 1);
  return {
    startDate: toISODate(safeYear, safeMonth - 1, 1),
    endDate: toISODate(safeYear, safeMonth - 1, total),
  };
}

export function yearToRangeISO(year: number): { startDate: string; endDate: string } {
  const safeYear = Number.isFinite(year) && year >= 2000 && year <= 2100 ? Math.trunc(year) : 2026;
  return {
    startDate: `${safeYear}-01-01`,
    endDate: `${safeYear}-12-31`,
  };
}

export function extractYearMonthFromISO(iso: string): { year: number; month: number } {
  const m = /^(\d{4})-(\d{2})/.exec(iso || '');
  if (!m) {
    const now = new Date();
    return { year: now.getFullYear(), month: now.getMonth() + 1 };
  }
  return {
    year: Number(m[1]) || 2026,
    month: Math.min(12, Math.max(1, Number(m[2]) || 1)),
  };
}

export function extractMonthsInRange(startISO: string, endISO: string): { year: number; months: string[] } {
  const s = extractYearMonthFromISO(startISO);
  const e = extractYearMonthFromISO(endISO);
  const targetYear = e.year;
  const startM = s.year === targetYear ? s.month : 1;
  const endM = e.month;
  const lo = Math.min(startM, endM);
  const hi = Math.max(startM, endM);
  const months: string[] = [];
  for (let m = lo; m <= hi; m++) {
    months.push(String(m).padStart(2, '0'));
  }
  return { year: targetYear, months: months.length > 0 ? months : [String(e.month).padStart(2, '0')] };
}

export const SingleCalendarRangePicker: React.FC<SingleCalendarRangePickerProps> = ({
  startDate,
  endDate,
  onChangeRange,
  mode = 'range',
  autoOpen = false,
  onAutoOpenHandled,
  prefixLabel,
  displayLabel,
  align = 'right',
  buttonClassName,
  wrapperClassName,
  locale = 'id',
  showFullMonthButton,
  extraActionLabel,
  onExtraAction,
}) => {
  const isSingleMode = mode === 'single';
  const shouldShowFullMonth = showFullMonthButton ?? !isSingleMode;
  const isEn = locale === 'en';
  const monthsList = isEn ? MONTHS_EN : MONTHS_ID;
  const weekdaysList = isEn ? WEEKDAYS_EN : WEEKDAYS_ID;

  const [open, setOpen] = useState(false);
  const [viewYear, setViewYear] = useState<number>(() => Number(endDate.slice(0, 4)) || 2026);
  const [viewMonth0, setViewMonth0] = useState<number>(() => (Number(endDate.slice(5, 7)) || 11) - 1);
  const [draftStart, setDraftStart] = useState<string | null>(startDate);
  const [draftEnd, setDraftEnd] = useState<string | null>(endDate);
  const [hoverDate, setHoverDate] = useState<string | null>(null);
  const [portalPos, setPortalPos] = useState<{ top: number; left: number } | null>(null);

  const containerRef = useRef<HTMLDivElement | null>(null);
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const popoverRef = useRef<HTMLDivElement | null>(null);

  const syncViewToCommittedDates = useCallback(() => {
    const anchor = endDate || startDate;
    const y = Number(anchor.slice(0, 4)) || 2026;
    const m = (Number(anchor.slice(5, 7)) || 11) - 1;
    setViewYear(y);
    setViewMonth0(m);
    setDraftStart(startDate);
    setDraftEnd(endDate);
    setHoverDate(null);
  }, [startDate, endDate]);

  useEffect(() => {
    setDraftStart(startDate);
    setDraftEnd(endDate);
  }, [startDate, endDate]);

  useEffect(() => {
    if (autoOpen) {
      syncViewToCommittedDates();
      setOpen(true);
      onAutoOpenHandled?.();
    }
  }, [autoOpen, syncViewToCommittedDates, onAutoOpenHandled]);

  const computePortalPosition = useCallback(() => {
    if (typeof window === 'undefined' || !triggerRef.current) return;
    const rect = triggerRef.current.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const margin = 12;
    const gap = 8;
    const popW = popoverRef.current?.offsetWidth || 308;
    const popH = popoverRef.current?.offsetHeight || 360;

    const rawLeft = align === 'left' ? rect.left : rect.right - popW;
    const left = Math.max(margin, Math.min(rawLeft, vw - popW - margin));

    const spaceBelow = vh - rect.bottom - gap - margin;
    const spaceAbove = rect.top - gap - margin;
    let top: number;
    if (spaceBelow < popH && spaceAbove > spaceBelow) {
      top = Math.max(margin, rect.top - gap - popH);
    } else {
      top = Math.max(margin, Math.min(rect.bottom + gap, vh - popH - margin));
    }
    setPortalPos({ top, left });
  }, [align]);

  useLayoutEffect(() => {
    if (!open) {
      setPortalPos(null);
      return;
    }
    computePortalPosition();
    const handleReposition = () => computePortalPosition();
    window.addEventListener('resize', handleReposition);
    window.addEventListener('scroll', handleReposition, true);
    return () => {
      window.removeEventListener('resize', handleReposition);
      window.removeEventListener('scroll', handleReposition, true);
    };
  }, [open, computePortalPosition]);

  useEffect(() => {
    if (!open) return;
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        containerRef.current?.contains(target) ||
        popoverRef.current?.contains(target)
      ) {
        return;
      }
      setDraftStart(startDate);
      setDraftEnd(endDate);
      setOpen(false);
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setDraftStart(startDate);
        setDraftEnd(endDate);
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [open, startDate, endDate]);

  const calendarCells = useMemo(() => {
    const firstDayUTC = new Date(Date.UTC(viewYear, viewMonth0, 1)).getUTCDay();
    // Monday-first index (0=Sen .. 6=Min)
    const leadingBlanks = (firstDayUTC + 6) % 7;
    const totalDays = getDaysInMonth(viewYear, viewMonth0);
    const cells: Array<{ iso: string | null; day: number | null }> = [];
    for (let i = 0; i < leadingBlanks; i++) {
      cells.push({ iso: null, day: null });
    }
    for (let d = 1; d <= totalDays; d++) {
      cells.push({ iso: toISODate(viewYear, viewMonth0, d), day: d });
    }
    return cells;
  }, [viewYear, viewMonth0]);

  const shiftMonth = (delta: number) => {
    const dt = new Date(Date.UTC(viewYear, viewMonth0 + delta, 1));
    setViewYear(dt.getUTCFullYear());
    setViewMonth0(dt.getUTCMonth());
  };

  const handleToggleOpen = () => {
    setOpen((prev) => {
      if (!prev) {
        syncViewToCommittedDates();
        return true;
      }
      setDraftStart(startDate);
      setDraftEnd(endDate);
      return false;
    });
  };

  const handleDayClick = (iso: string) => {
    if (isSingleMode) {
      setDraftStart(iso);
      setDraftEnd(iso);
      onChangeRange(iso, iso);
      setOpen(false);
      return;
    }

    // Either starting fresh or restarting when a full range is already picked
    if (!draftStart || (draftStart && draftEnd)) {
      setDraftStart(iso);
      setDraftEnd(null);
      return;
    }

    // Second click completes the range
    const [finalStart, finalEnd] = iso < draftStart ? [iso, draftStart] : [draftStart, iso];
    setDraftStart(finalStart);
    setDraftEnd(finalEnd);
    onChangeRange(finalStart, finalEnd);
    setOpen(false);
  };

  const handleSelectFullMonth = () => {
    const total = getDaysInMonth(viewYear, viewMonth0);
    const s = toISODate(viewYear, viewMonth0, 1);
    const e = toISODate(viewYear, viewMonth0, total);
    setDraftStart(s);
    setDraftEnd(e);
    onChangeRange(s, e);
    setOpen(false);
  };

  const previewStart = useMemo(() => {
    if (!draftStart) return null;
    if (draftEnd) return draftStart;
    if (hoverDate && hoverDate < draftStart) return hoverDate;
    return draftStart;
  }, [draftStart, draftEnd, hoverDate]);

  const previewEnd = useMemo(() => {
    if (!draftStart) return null;
    if (draftEnd) return draftEnd;
    if (hoverDate && hoverDate >= draftStart) return hoverDate;
    return draftStart;
  }, [draftStart, draftEnd, hoverDate]);

  const triggerClasses =
    buttonClassName ??
    'inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-medium text-[#5C4E0E] dark:text-slate-200 hover:border-[#7A6A22] dark:hover:border-[#F9A602] transition-colors whitespace-nowrap shrink-0 font-mono-num cursor-pointer';

  const popoverNode =
    open && typeof document !== 'undefined'
      ? createPortal(
          <div
            ref={popoverRef}
            style={
              portalPos
                ? { position: 'fixed', top: portalPos.top, left: portalPos.left, zIndex: 9999 }
                : { position: 'fixed', top: -9999, left: -9999, zIndex: 9999, visibility: 'hidden' }
            }
            className="w-[308px] rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-2xl p-4 space-y-3"
          >
            {/* Month / Year Header */}
            <div className="flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => shiftMonth(-1)}
                className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                aria-label={isEn ? 'Previous Month' : 'Bulan Sebelumnya'}
              >
                <ChevronLeft className="w-4 h-4" />
              </button>

              <div className="flex items-center gap-1.5">
                <select
                  value={viewMonth0}
                  onChange={(e) => setViewMonth0(Number(e.target.value))}
                  aria-label={isEn ? 'Calendar Month' : 'Bulan Kalender'}
                  className="px-2 py-1 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-semibold text-slate-800 dark:text-slate-100 focus:outline-none cursor-pointer"
                >
                  {monthsList.map((m, idx) => (
                    <option key={m} value={idx}>
                      {m}
                    </option>
                  ))}
                </select>
                <input
                  type="number"
                  value={viewYear}
                  onChange={(e) => {
                    const next = Number(e.target.value);
                    if (next >= 2000 && next <= 2100) setViewYear(next);
                  }}
                  aria-label={isEn ? 'Calendar Year' : 'Tahun Kalender'}
                  className="w-16 px-2 py-1 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-semibold font-mono-num text-slate-800 dark:text-slate-100 text-center focus:outline-none"
                />
              </div>

              <button
                type="button"
                onClick={() => shiftMonth(1)}
                className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                aria-label={isEn ? 'Next Month' : 'Bulan Berikutnya'}
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>

            {/* Prompt Status */}
            <div className="text-[11px] text-center text-slate-500 dark:text-slate-400">
              {isSingleMode ? (
                <span>
                  {isEn ? 'Click a date on the calendar' : 'Klik tanggal pada kalender'}
                </span>
              ) : draftStart && !draftEnd ? (
                <span>
                  {isEn ? 'Start:' : 'Awal:'}{' '}
                  <strong className="text-[#3B2314] dark:text-[#F9A602] font-mono-num">
                    {formatShortYearDate(draftStart, locale)}
                  </strong>{' '}
                  · {isEn ? 'Click end date' : 'Klik tanggal akhir'}
                </span>
              ) : (
                <span>
                  {isEn
                    ? 'Click start date, then click end date on the calendar'
                    : 'Klik tanggal awal, lalu klik tanggal akhir pada kalender'}
                </span>
              )}
            </div>

            {/* Weekday Headers */}
            <div className="grid grid-cols-7 gap-1 text-center text-[11px] font-semibold text-slate-400 dark:text-slate-500">
              {weekdaysList.map((w) => (
                <div key={w} className="py-1">
                  {w}
                </div>
              ))}
            </div>

            {/* Calendar Grid */}
            <div
              className="grid grid-cols-7 gap-1"
              onMouseLeave={() => setHoverDate(null)}
            >
              {calendarCells.map((cell, idx) => {
                if (!cell.iso || cell.day === null) {
                  return <div key={`blank-${idx}`} className="h-8" />;
                }

                const isStart = previewStart === cell.iso;
                const isEnd = previewEnd === cell.iso;
                const isBetween =
                  Boolean(previewStart && previewEnd) &&
                  cell.iso > previewStart! &&
                  cell.iso < previewEnd!;

                return (
                  <button
                    key={cell.iso}
                    type="button"
                    onClick={() => handleDayClick(cell.iso!)}
                    onMouseEnter={() => setHoverDate(cell.iso!)}
                    className={`h-8 rounded-lg text-xs font-mono-num transition-colors flex items-center justify-center cursor-pointer ${
                      isStart || isEnd
                        ? 'bg-[#3B2314] text-white dark:bg-[#F9A602] dark:text-[#111111] font-bold shadow-xs'
                        : isBetween
                          ? 'bg-amber-100/90 dark:bg-[#F9A602]/20 text-[#3B2314] dark:text-amber-200 font-semibold'
                          : 'text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {cell.day}
                  </button>
                );
              })}
            </div>

            {/* Footer Quick Actions */}
            <div className="pt-2 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between gap-2 text-[11px]">
              <div className="flex items-center gap-1.5">
                {shouldShowFullMonth && (
                  <button
                    type="button"
                    onClick={handleSelectFullMonth}
                    className="px-2.5 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200/70 dark:hover:bg-slate-700 font-semibold cursor-pointer"
                  >
                    {isEn ? 'Select Full Month' : 'Pilih 1 Bulan Penuh'}
                  </button>
                )}
                {extraActionLabel && onExtraAction && (
                  <button
                    type="button"
                    onClick={() => {
                      onExtraAction();
                      setOpen(false);
                    }}
                    className="px-2.5 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200/70 dark:hover:bg-slate-700 font-semibold cursor-pointer"
                  >
                    {extraActionLabel}
                  </button>
                )}
              </div>
              <button
                type="button"
                onClick={() => {
                  setDraftStart(startDate);
                  setDraftEnd(endDate);
                  setOpen(false);
                }}
                className="px-2.5 py-1.5 rounded-lg text-slate-500 hover:text-slate-800 dark:hover:text-slate-200 font-medium cursor-pointer"
              >
                {isEn ? 'Close' : 'Tutup'}
              </button>
            </div>
          </div>,
          document.body
        )
      : null;

  const resolvedLabel =
    displayLabel ??
    (isSingleMode
      ? formatShortYearDate(startDate, locale)
      : `${formatShortYearDate(startDate, locale)} – ${formatShortYearDate(endDate, locale)}`);

  const resolvedTitle = isSingleMode
    ? formatDateID(startDate)
    : `${formatDateID(startDate)} — ${formatDateID(endDate)}`;

  return (
    <div ref={containerRef} className={`relative inline-flex ${wrapperClassName ?? ''}`}>
      <button
        ref={triggerRef}
        type="button"
        onClick={handleToggleOpen}
        title={resolvedTitle}
        className={`${triggerClasses} ${open ? 'border-[#7A6A22] dark:border-[#F9A602]' : ''}`}
        aria-label={isEn ? 'Select Date Range' : 'Pilih Rentang Tanggal Periode'}
        aria-expanded={open}
      >
        <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
        {prefixLabel && (
          <span className="text-[11px] font-bold text-[#7A6A22] dark:text-slate-400">
            {prefixLabel}
          </span>
        )}
        <span className="font-mono-num truncate">{resolvedLabel}</span>
        <ChevronDown
          className={`w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 transition-transform shrink-0 ml-auto ${
            open ? 'rotate-180' : ''
          }`}
        />
      </button>

      {popoverNode}
    </div>
  );
};
