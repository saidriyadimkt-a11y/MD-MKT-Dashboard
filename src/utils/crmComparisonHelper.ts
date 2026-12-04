export interface CrmComparisonPeriods {
  lyKey: string; // e.g. '2025-11'
  lyLabel: string; // e.g. 'Nov 25 (LY)'
  m2Key: string; // e.g. '2026-09'
  m2Label: string; // e.g. 'Sep 26'
  m1Key: string; // e.g. '2026-10'
  m1Label: string; // e.g. 'Okt 26'
  currKey: string; // e.g. '2026-11'
  currLabel: string; // e.g. 'Nov 26'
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
] as const;

function shiftYearMonth(year: number, month1Based: number, deltaMonths: number): { year: number; month: number } {
  const dt = new Date(Date.UTC(year, month1Based - 1 + deltaMonths, 1));
  return {
    year: dt.getUTCFullYear(),
    month: dt.getUTCMonth() + 1,
  };
}

function makeKey(year: number, month: number): string {
  return `${year}-${String(month).padStart(2, '0')}`;
}

function makeShortLabel(year: number, month: number, suffix = ''): string {
  const mName = SHORT_MONTHS_ID[month - 1] ?? String(month);
  const yy = String(year).slice(-2);
  return `${mName} ${yy}${suffix}`;
}

/**
 * Resolves the 4 comparison periods for any CRM report:
 * - LY (same month last year)
 * - 3 consecutive months ending at the selected period (M-2, M-1, Current)
 */
export function resolveCrmComparisonPeriods(year: number, month1Based: number): CrmComparisonPeriods {
  const safeMonth = Math.max(1, Math.min(12, Math.floor(month1Based || 1)));
  const ly = { year: year - 1, month: safeMonth };
  const m2 = shiftYearMonth(year, safeMonth, -2);
  const m1 = shiftYearMonth(year, safeMonth, -1);
  const curr = { year, month: safeMonth };

  return {
    lyKey: makeKey(ly.year, ly.month),
    lyLabel: makeShortLabel(ly.year, ly.month, ' (LY)'),
    m2Key: makeKey(m2.year, m2.month),
    m2Label: makeShortLabel(m2.year, m2.month),
    m1Key: makeKey(m1.year, m1.month),
    m1Label: makeShortLabel(m1.year, m1.month),
    currKey: makeKey(curr.year, curr.month),
    currLabel: makeShortLabel(curr.year, curr.month),
  };
}

export function resolveCrmPeriodsFromDateISO(dateISO: string): CrmComparisonPeriods {
  const m = /^(\d{4})-(\d{2})/.exec(String(dateISO || '').trim());
  if (m) {
    return resolveCrmComparisonPeriods(Number(m[1]), Number(m[2]));
  }
  const now = new Date();
  return resolveCrmComparisonPeriods(now.getFullYear(), now.getMonth() + 1);
}

export function calcCrmGrowthPct(curr: number, prev: number): number | null {
  if (!Number.isFinite(prev) || Math.abs(prev) < 1e-9) return null;
  return ((curr - prev) / Math.abs(prev)) * 100;
}

export function formatCrmGrowthPct(val: number | null, decimals = 1): string {
  if (val === null || !Number.isFinite(val)) return '-';
  const sign = val > 0 ? '+' : '';
  return `${sign}${val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  })}%`;
}
