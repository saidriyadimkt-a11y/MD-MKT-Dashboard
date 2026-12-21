/**
 * Shared live date/period helpers so every menu automatically opens on
 * the current real calendar date/month (or the globally selected period).
 */

export function getTodayISO(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getYesterdayISO(): string {
  const now = new Date();
  now.setDate(now.getDate() - 1);
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getDefaultMtdH1Range(): { startISO: string; endISO: string } {
  const endISO = getYesterdayISO();
  return {
    startISO: `${endISO.slice(0, 7)}-01`,
    endISO,
  };
}

export function getCurrentYearMonth(): { year: number; month: number } {
  const now = new Date();
  return { year: now.getFullYear(), month: now.getMonth() + 1 };
}

export function resolveActiveYearMonth(endISO?: string | null): { year: number; month: number } {
  if (endISO && /^\d{4}-\d{2}/.test(endISO)) {
    const year = Number(endISO.slice(0, 4));
    const month = Number(endISO.slice(5, 7));
    if (year >= 2000 && year <= 2100 && month >= 1 && month <= 12) {
      return { year, month };
    }
  }
  return getCurrentYearMonth();
}

export function getPreviousYearMonth(year: number, month: number): { year: number; month: number } {
  if (month <= 1) return { year: year - 1, month: 12 };
  return { year, month: month - 1 };
}

export function getMonthStartEndISO(year: number, month: number): { startISO: string; endISO: string } {
  const mm = String(month).padStart(2, '0');
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return {
    startISO: `${year}-${mm}-01`,
    endISO: `${year}-${mm}-${String(lastDay).padStart(2, '0')}`,
  };
}
