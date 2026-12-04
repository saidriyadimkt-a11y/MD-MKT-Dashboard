import { DisplayUnit } from '../types/retail';

export function formatIDR(amount: number): string {
  return new Intl.NumberFormat('id-ID', {
    style: 'currency',
    currency: 'IDR',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(Math.round(amount));
}

export function formatCompactIDR(amount: number): string {
  const abs = Math.abs(amount);
  const sign = amount < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    return `${sign}Rp ${(abs / 1_000_000_000).toFixed(1)}M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}Rp ${(abs / 1_000_000).toFixed(1)}Jt`;
  }
  if (abs >= 1_000) {
    return `${sign}Rp ${Math.round(abs / 1_000)}rb`;
  }
  return `${sign}Rp ${Math.round(abs)}`;
}

/**
 * Formats NS/GP figures according to user toggle:
 * - 'million': matches Image 2 & 3 concise tabular figures (in millions, e.g., 140,1 or 1.042)
 * - 'full': full Indonesian Rupiah formatting
 */
export function formatReportAmount(
  amount: number,
  unit: DisplayUnit,
  decimals = 1,
  showCurrency = true
): string {
  if (unit === 'full') {
    if (showCurrency) return formatIDR(amount);
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.round(amount));
  }
  if (unit === 'billion') {
    const inBillions = amount / 1_000_000_000;
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: Math.abs(inBillions) >= 100 ? 1 : 2,
      maximumFractionDigits: Math.abs(inBillions) >= 100 ? 1 : 2,
    }).format(inBillions);
  }
  const inMillions = amount / 1_000_000;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: Math.abs(inMillions) >= 100 ? 0 : decimals,
    maximumFractionDigits: Math.abs(inMillions) >= 100 ? 1 : decimals,
  }).format(inMillions);
}

export function formatMillionIDR(amount: number, unit: DisplayUnit = 'million'): string {
  if (unit === 'full') {
    return formatIDR(amount);
  }
  if (unit === 'billion') {
    const inBillions = amount / 1_000_000_000;
    const formatted = new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(inBillions);
    return `Rp ${formatted} Miliar`;
  }
  const inMillions = amount / 1_000_000;
  const formatted = new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  }).format(inMillions);
  return `Rp ${formatted} Juta`;
}

export function formatNumber(val: number, decimals = 1): string {
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: decimals,
  }).format(val);
}

export function formatPercent(val: number, includeSign = true, decimals = 1): string {
  if (!Number.isFinite(val)) return '0,0%';
  const formatted = new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(val);
  if (includeSign && val > 0) return `+${formatted}%`;
  return `${formatted}%`;
}

const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

export function formatDateID(dateISO: string): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return dateISO;
  return `${String(d).padStart(2, '0')} ${MONTHS_SHORT[m - 1]} ${y}`;
}

export function formatShortDateID(dateISO: string): string {
  const [, m, d] = dateISO.split('-').map(Number);
  if (!m || !d) return dateISO;
  return `${String(d).padStart(2, '0')} ${MONTHS_SHORT[m - 1]}`;
}

export function formatMonthYearID(monthKey: string): string {
  const [y, m] = monthKey.split('-').map(Number);
  if (!y || !m) return monthKey;
  return `${MONTHS_SHORT[m - 1]} ${y}`;
}

export function formatMonthYY(monthKey: string): string {
  const [y, m] = monthKey.split('-').map(Number);
  if (!y || !m) return monthKey;
  return `${MONTHS_SHORT[m - 1]}-${String(y).slice(-2)}`;
}

export function exportToCSV(filename: string, headers: string[], rows: Array<Array<string | number>>): void {
  const escapeCell = (cell: string | number): string => {
    const str = String(cell ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const csvContent =
    '\uFEFF' +
    [headers.map(escapeCell).join(','), ...rows.map((r) => r.map(escapeCell).join(','))].join('\n');

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename.endsWith('.csv') ? filename : `${filename}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export function triggerPrintPDF(): void {
  window.print();
}
