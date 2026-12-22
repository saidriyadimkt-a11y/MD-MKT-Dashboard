import * as XLSX from 'xlsx';
import { CalendarComparisonMode, HijriCalendarEntry } from '../types/retail';
import { parseAnyDateISO } from './excelImport';

export const HIJRI_MONTH_NAMES = [
  'Muharram',
  'Safar',
  'Rabiulawal',
  'Rabiulakhir',
  'Jumadilawal',
  'Jumadilakhir',
  'Rajab',
  'Syaban',
  'Ramadan',
  'Syawal',
  'Dzulqaidah',
  'Dzulhijjah',
] as const;

export const SEASONAL_EVENT_OPTIONS = [
  'Reguler',
  'Pre-Ramadan',
  'Ramadan',
  'Idul Fitri',
  'Haji',
  'Idul Adha',
  'Tahun Baru Hijriyah',
] as const;

const MASEHI_MONTH_SHORT_EN = [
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

const HIJRI_MONTH_ALIASES: Record<string, number> = {
  muharram: 1,
  muharam: 1,
  safar: 2,
  shafar: 2,
  rabiulawal: 3,
  rabiulawwal: 3,
  rabialawwal: 3,
  rabiulakhir: 4,
  rabialakhir: 4,
  rabiulthani: 4,
  jumadilawal: 5,
  jumadilawwal: 5,
  jumadaalula: 5,
  jumadilakhir: 6,
  jumadilakhirah: 6,
  jumadaalakhirah: 6,
  rajab: 7,
  syaban: 8,
  shaban: 8,
  syaban1: 8,
  ramadan: 9,
  ramadhan: 9,
  syawal: 10,
  shawwal: 10,
  dzulqaidah: 11,
  zulqaidah: 11,
  zulkaidah: 11,
  dhulqadah: 11,
  dhulqidah: 11,
  dzulhijjah: 12,
  zulhijjah: 12,
  dhulhijjah: 12,
};

let umalquraFormatter: Intl.DateTimeFormat | null = null;
try {
  umalquraFormatter = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura', {
    timeZone: 'UTC',
    day: 'numeric',
    month: 'numeric',
    year: 'numeric',
  });
} catch {
  umalquraFormatter = null;
}

export function addDaysUTCISO(baseISO: string, deltaDays: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  return dt.toISOString().slice(0, 10);
}

export function shiftGregorianYearISO(baseISO: string, deltaYears: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  if (!y || !m || !d) return baseISO;
  const lastDay = new Date(Date.UTC(y + deltaYears, m, 0)).getUTCDate();
  const clampedDay = Math.min(d, lastDay);
  const dt = new Date(Date.UTC(y + deltaYears, m - 1, clampedDay));
  return dt.toISOString().slice(0, 10);
}

export function diffDaysUTCISO(fromISO: string, toISO: string): number {
  const a = new Date(`${fromISO}T00:00:00Z`).getTime();
  const b = new Date(`${toISO}T00:00:00Z`).getTime();
  if (Number.isNaN(a) || Number.isNaN(b)) return 0;
  return Math.round((b - a) / 86400000);
}

/**
 * Annual shift relative to exact 1 Gregorian year ago (typically -10 to -11 days/year).
 * Example: TY = 2027-01-01, same day LY = 2026-01-01, Hijri LY = 2026-01-12 -> -11 hari.
 */
export function calcAnnualShiftDays(masehiISO: string, lyMasehiISO: string): number {
  const sameDayLastYear = shiftGregorianYearISO(masehiISO, -1);
  return diffDaysUTCISO(lyMasehiISO, sameDayLastYear);
}

export function formatMasehiDisplay(iso: string): string {
  const [y, m, d] = iso.split('-').map(Number);
  if (!y || !m || !d) return iso;
  const mon = MASEHI_MONTH_SHORT_EN[m - 1] ?? String(m).padStart(2, '0');
  return `${String(d).padStart(2, '0')}-${mon}-${String(y).slice(-2)}`;
}

export function formatHijriString(day: number, month1Based: number, year: number): string {
  const monthName = HIJRI_MONTH_NAMES[month1Based - 1] ?? HIJRI_MONTH_NAMES[0];
  return `${String(day).padStart(2, '0')}/${monthName}/${year}`;
}

export function detectSeasonalEvent(hijriMonth: number, hijriDay: number): string {
  if (hijriMonth === 8 && hijriDay >= 15) return 'Pre-Ramadan';
  if (hijriMonth === 9) return 'Ramadan';
  if (hijriMonth === 10 && hijriDay <= 7) return 'Idul Fitri';
  if (hijriMonth === 12 && hijriDay >= 1 && hijriDay <= 9) return 'Haji';
  if (hijriMonth === 12 && hijriDay >= 10 && hijriDay <= 13) return 'Idul Adha';
  if (hijriMonth === 1 && hijriDay === 1) return 'Tahun Baru Hijriyah';
  return 'Reguler';
}

/** Fallback Kuwaiti algorithmic conversion if Intl islamic-umalqura is unavailable */
function tabularIslamicFromGregorian(y: number, m: number, d: number): {
  hijriDay: number;
  hijriMonth: number;
  hijriYear: number;
} {
  let jd =
    Math.floor((1461 * (y + 4800 + Math.floor((m - 14) / 12))) / 4) +
    Math.floor((367 * (m - 2 - 12 * Math.floor((m - 14) / 12))) / 12) -
    Math.floor((3 * Math.floor((y + 4900 + Math.floor((m - 14) / 12)) / 100)) / 4) +
    d -
    32075;
  jd = jd - 1948440 + 10632;
  const n = Math.floor((jd - 1) / 10631);
  jd = jd - 10631 * n + 354;
  const j =
    Math.floor((10985 - jd) / 5316) * Math.floor((50 * jd) / 17719) +
    Math.floor(jd / 5670) * Math.floor((43 * jd) / 15238);
  jd =
    jd -
    Math.floor((30 - j) / 15) * Math.floor((17719 * j) / 50) -
    Math.floor(j / 16) * Math.floor((15238 * j) / 43) +
    29;
  const hMonth = Math.floor((24 * jd) / 709);
  const hDay = jd - Math.floor((709 * hMonth) / 24);
  const hYear = 30 * n + j - 30;
  return {
    hijriDay: Math.max(1, Math.min(30, hDay)),
    hijriMonth: Math.max(1, Math.min(12, hMonth)),
    hijriYear: hYear,
  };
}

export function masehiToHijri(
  masehiISO: string,
  offsetDays = 0
): {
  hijriDay: number;
  hijriMonth: number;
  hijriMonthName: string;
  hijriYear: number;
  hijriFormatted: string;
} {
  const shiftedISO = offsetDays !== 0 ? addDaysUTCISO(masehiISO, offsetDays) : masehiISO;
  const [y, m, d] = shiftedISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));

  let hijriDay = 1;
  let hijriMonth = 1;
  let hijriYear = 1447;

  if (umalquraFormatter && !Number.isNaN(dt.getTime())) {
    const parts = umalquraFormatter.formatToParts(dt);
    const dayVal = Number(parts.find((p) => p.type === 'day')?.value);
    const monthVal = Number(parts.find((p) => p.type === 'month')?.value);
    const yearVal = Number(parts.find((p) => p.type === 'year')?.value);
    if (dayVal >= 1 && dayVal <= 30 && monthVal >= 1 && monthVal <= 12 && yearVal > 1300) {
      hijriDay = dayVal;
      hijriMonth = monthVal;
      hijriYear = yearVal;
    } else {
      const fb = tabularIslamicFromGregorian(y, m, d);
      hijriDay = fb.hijriDay;
      hijriMonth = fb.hijriMonth;
      hijriYear = fb.hijriYear;
    }
  } else {
    const fb = tabularIslamicFromGregorian(y, m, d);
    hijriDay = fb.hijriDay;
    hijriMonth = fb.hijriMonth;
    hijriYear = fb.hijriYear;
  }

  const hijriMonthName = HIJRI_MONTH_NAMES[hijriMonth - 1] ?? HIJRI_MONTH_NAMES[0];
  return {
    hijriDay,
    hijriMonth,
    hijriMonthName,
    hijriYear,
    hijriFormatted: formatHijriString(hijriDay, hijriMonth, hijriYear),
  };
}

export function generateHijriCalendarRange(
  startYear: number,
  endYear: number,
  offsetDays = 0,
  existingEntries: HijriCalendarEntry[] = [],
  preserveManualOverrides = true
): HijriCalendarEntry[] {
  const safeStart = Math.max(2015, Math.min(startYear, endYear));
  const safeEnd = Math.min(2040, Math.max(startYear, endYear));

  // Build Hijri -> Masehi index starting 2 years earlier so every row in safeStart has an LY match
  const indexStartYear = Math.max(2010, safeStart - 2);
  const hijriToMasehiMap = new Map<string, string>();
  const targetDays: Array<{
    masehiISO: string;
    hijriDay: number;
    hijriMonth: number;
    hijriMonthName: string;
    hijriYear: number;
    hijriFormatted: string;
  }> = [];

  let cursor = new Date(Date.UTC(indexStartYear, 0, 1));
  const endCursor = new Date(Date.UTC(safeEnd, 11, 31));

  while (cursor.getTime() <= endCursor.getTime()) {
    const iso = cursor.toISOString().slice(0, 10);
    const yr = cursor.getUTCFullYear();
    const h = masehiToHijri(iso, offsetDays);
    const key = `${h.hijriYear}-${h.hijriMonth}-${h.hijriDay}`;
    if (!hijriToMasehiMap.has(key)) {
      hijriToMasehiMap.set(key, iso);
    }
    if (yr >= safeStart && yr <= safeEnd) {
      targetDays.push({
        masehiISO: iso,
        ...h,
      });
    }
    cursor = new Date(cursor.getTime() + 86400000);
  }

  const manualMap = new Map<string, HijriCalendarEntry>();
  if (preserveManualOverrides) {
    existingEntries.forEach((e) => {
      if (e.isManualOverride) {
        manualMap.set(e.masehiISO, e);
      }
    });
  }

  return targetDays.map((item) => {
    const existingManual = manualMap.get(item.masehiISO);
    if (existingManual) {
      return existingManual;
    }

    const exactLyKey = `${item.hijriYear - 1}-${item.hijriMonth}-${item.hijriDay}`;
    let lyMasehiISO = hijriToMasehiMap.get(exactLyKey) ?? '';
    let isEdgeCase29 = false;

    if (!lyMasehiISO && item.hijriDay === 30) {
      const fallback29Key = `${item.hijriYear - 1}-${item.hijriMonth}-29`;
      const fallback29 = hijriToMasehiMap.get(fallback29Key);
      if (fallback29) {
        lyMasehiISO = fallback29;
        isEdgeCase29 = true;
      }
    }

    if (!lyMasehiISO) {
      lyMasehiISO = addDaysUTCISO(item.masehiISO, -354);
    }

    return {
      masehiISO: item.masehiISO,
      hijriDay: item.hijriDay,
      hijriMonth: item.hijriMonth,
      hijriMonthName: item.hijriMonthName,
      hijriYear: item.hijriYear,
      hijriFormatted: item.hijriFormatted,
      lyMasehiISO,
      diffDays: calcAnnualShiftDays(item.masehiISO, lyMasehiISO),
      eventMusiman: detectSeasonalEvent(item.hijriMonth, item.hijriDay),
      isEdgeCase29,
      isManualOverride: false,
    };
  });
}

export function buildHijriCalendarMap(
  entries: HijriCalendarEntry[]
): Map<string, HijriCalendarEntry> {
  const map = new Map<string, HijriCalendarEntry>();
  entries.forEach((e) => {
    if (e.masehiISO) {
      map.set(e.masehiISO, e);
    }
  });
  return map;
}

/**
 * Resolve mapped LY Masehi date for any TY date using Master Kalender lookup (with Gregorian fallback).
 */
export function resolveMappedLyDate(
  tyDateISO: string,
  calendarMap: Map<string, HijriCalendarEntry>,
  mode: 'masehi' | 'hijriyah'
): string {
  if (mode === 'masehi') {
    return shiftGregorianYearISO(tyDateISO, -1);
  }
  const hit = calendarMap.get(tyDateISO);
  if (hit && hit.lyMasehiISO) {
    return hit.lyMasehiISO;
  }
  return addDaysUTCISO(tyDateISO, -354);
}

/**
 * Parse strings like "18/Jumadilakhir/1445", "23 Rajab 1448", "01-Rajab-1445"
 */
export function parseHijriDateString(raw: unknown): {
  hijriDay: number;
  hijriMonth: number;
  hijriMonthName: string;
  hijriYear: number;
  hijriFormatted: string;
} | null {
  const str = String(raw ?? '').trim();
  if (!str) return null;

  const parts = str.split(/[/\-\s,]+/).filter(Boolean);
  if (parts.length < 3) return null;

  const dayNum = Number(parts[0]);
  const yearNum = Number(parts[parts.length - 1]);
  const monthTokenRaw = parts.slice(1, parts.length - 1).join('');
  const monthClean = monthTokenRaw.toLowerCase().replace(/[^a-z0-9]/g, '');

  let monthNum = Number(monthClean);
  if (!Number.isFinite(monthNum) || monthNum < 1 || monthNum > 12) {
    monthNum = HIJRI_MONTH_ALIASES[monthClean] ?? 0;
  }
  if (!monthNum) {
    // Prefix/fuzzy match against canonical month names
    const foundIdx = HIJRI_MONTH_NAMES.findIndex((m) => {
      const k = m.toLowerCase();
      return k === monthClean || k.startsWith(monthClean.slice(0, 5)) || monthClean.startsWith(k.slice(0, 5));
    });
    if (foundIdx >= 0) monthNum = foundIdx + 1;
  }

  if (
    !Number.isFinite(dayNum) ||
    dayNum < 1 ||
    dayNum > 30 ||
    !Number.isFinite(yearNum) ||
    yearNum < 1300 ||
    yearNum > 1600 ||
    monthNum < 1 ||
    monthNum > 12
  ) {
    return null;
  }

  const hijriMonthName = HIJRI_MONTH_NAMES[monthNum - 1];
  return {
    hijriDay: Math.round(dayNum),
    hijriMonth: monthNum,
    hijriMonthName,
    hijriYear: Math.round(yearNum),
    hijriFormatted: formatHijriString(Math.round(dayNum), monthNum, Math.round(yearNum)),
  };
}

export interface ParsedHijriCalendarImportResult {
  entries: HijriCalendarEntry[];
  skippedRows: number;
}

function normHeader(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

export function parseHijriCalendarImportRows(
  rows: unknown[][]
): ParsedHijriCalendarImportResult {
  let headerIdx = 0;
  for (let r = 0; r < Math.min(10, rows.length); r++) {
    const cells = (rows[r] || []).map(normHeader);
    if (
      cells.some((c) => c.includes('masehi') || c === 'date' || c === 'tanggal') &&
      cells.some((c) => c.includes('hijri') || c.includes('convert') || c.includes('pembanding'))
    ) {
      headerIdx = r;
      break;
    }
  }

  const headers = (rows[headerIdx] || []).map(normHeader);
  const findIdx = (patterns: string[], exclude?: string[]): number => {
    for (const pat of patterns) {
      const idx = headers.findIndex(
        (h) => h === pat || (h.includes(pat) && !(exclude && exclude.some((ex) => h.includes(ex))))
      );
      if (idx >= 0) return idx;
    }
    return -1;
  };

  const idxMasehi = findIdx(['tanggalmasehi', 'masehi', 'date', 'tanggal'], ['hijri', 'pembanding', 'ly']);
  const idxHijri = findIdx(['tanggalhijriyah', 'tanggalhijri', 'hijriyah', 'hijri'], ['convert', 'pembanding', 'ly', 'hari', 'bulan']);
  const idxLy = findIdx([
    'tanggalpembandingly',
    'pembandingly',
    'converttglhijriyah',
    'converthijriyah',
    'convert',
    'lymasehi',
  ]);
  const idxEvent = findIdx(['eventmusiman', 'event', 'season', 'catatan']);

  const colMasehi = idxMasehi >= 0 ? idxMasehi : 0;
  const colHijri = idxHijri >= 0 ? idxHijri : 1;
  const colLy = idxLy >= 0 ? idxLy : 2;

  const entryMap = new Map<string, HijriCalendarEntry>();
  let skippedRows = 0;

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every((c) => String(c ?? '').trim() === '')) continue;

    const masehiISO = parseAnyDateISO(row[colMasehi]);
    if (!masehiISO) {
      skippedRows++;
      continue;
    }

    const parsedHijri = parseHijriDateString(row[colHijri]) ?? masehiToHijri(masehiISO, 0);
    const lyParsed = parseAnyDateISO(row[colLy]);
    const lyMasehiISO = lyParsed || addDaysUTCISO(masehiISO, -354);
    const eventRaw = idxEvent >= 0 ? String(row[idxEvent] ?? '').trim() : '';

    entryMap.set(masehiISO, {
      masehiISO,
      hijriDay: parsedHijri.hijriDay,
      hijriMonth: parsedHijri.hijriMonth,
      hijriMonthName: parsedHijri.hijriMonthName,
      hijriYear: parsedHijri.hijriYear,
      hijriFormatted: parsedHijri.hijriFormatted,
      lyMasehiISO,
      diffDays: calcAnnualShiftDays(masehiISO, lyMasehiISO),
      eventMusiman: eventRaw || detectSeasonalEvent(parsedHijri.hijriMonth, parsedHijri.hijriDay),
      isEdgeCase29: false,
      isManualOverride: true,
    });
  }

  const entries = Array.from(entryMap.values()).sort((a, b) =>
    a.masehiISO.localeCompare(b.masehiISO)
  );
  return { entries, skippedRows };
}

export function exportHijriCalendarXLSX(
  entries: HijriCalendarEntry[],
  filename = 'Master_Kalender_Pembanding_Masehi_Hijriyah.xlsx'
): void {
  const sheetRows = entries.map((e) => ({
    Tanggal_Masehi: e.masehiISO,
    Format_Masehi: formatMasehiDisplay(e.masehiISO),
    Tanggal_Hijriyah: e.hijriFormatted,
    Hari_Hijriyah: e.hijriDay,
    Bulan_Hijriyah: e.hijriMonthName,
    Tahun_Hijriyah: e.hijriYear,
    Tanggal_Pembanding_LY: e.lyMasehiISO,
    Selisih_Hari: e.diffDays,
    Event_Musiman: e.eventMusiman,
    Catatan: e.isEdgeCase29
      ? 'Edge Case 29/30'
      : e.isManualOverride
        ? 'Manual/Import'
        : 'Otomatis',
  }));

  const ws = XLSX.utils.json_to_sheet(sheetRows);
  ws['!cols'] = [
    { wch: 15 },
    { wch: 13 },
    { wch: 22 },
    { wch: 13 },
    { wch: 16 },
    { wch: 14 },
    { wch: 20 },
    { wch: 13 },
    { wch: 18 },
    { wch: 16 },
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Kalender Pembanding');
  XLSX.writeFile(wb, filename);
}

export function exportHijriCalendarCSV(
  entries: HijriCalendarEntry[],
  filename = 'Master_Kalender_Pembanding_Masehi_Hijriyah.csv'
): void {
  const headers = [
    'Tanggal_Masehi',
    'Tanggal_Hijriyah',
    'Hari_Hijriyah',
    'Bulan_Hijriyah',
    'Tahun_Hijriyah',
    'Tanggal_Pembanding_LY',
    'Selisih_Hari',
    'Event_Musiman',
  ];
  const esc = (v: string | number) => {
    const s = String(v ?? '');
    return s.includes(',') || s.includes('"') || s.includes('\n')
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  };
  const lines = [
    headers.join(','),
    ...entries.map((e) =>
      [
        e.masehiISO,
        e.hijriFormatted,
        e.hijriDay,
        e.hijriMonthName,
        e.hijriYear,
        e.lyMasehiISO,
        e.diffDays,
        e.eventMusiman,
      ]
        .map(esc)
        .join(',')
    ),
  ];
  const blob = new Blob(['\uFEFF' + lines.join('\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export function downloadHijriCalendarTemplateXLSX(): void {
  const sampleRows = [
    {
      'Tanggal (Masehi)': '01-Jan-24',
      'Tanggal (Hijriyah)': '18/Jumadilakhir/1445',
      'Convert Tgl Hijriyah / Pembanding LY': '28-Nov-23',
      Event_Musiman: 'Reguler',
    },
    {
      'Tanggal (Masehi)': '13-Jan-24',
      'Tanggal (Hijriyah)': '01/Rajab/1445',
      'Convert Tgl Hijriyah / Pembanding LY': '10-Dec-23',
      Event_Musiman: 'Reguler',
    },
    {
      'Tanggal (Masehi)': '01-Jan-27',
      'Tanggal (Hijriyah)': '23/Rajab/1448',
      'Convert Tgl Hijriyah / Pembanding LY': '12-Jan-26',
      Event_Musiman: 'Reguler',
    },
  ];
  const ws = XLSX.utils.json_to_sheet(sampleRows);
  ws['!cols'] = [{ wch: 18 }, { wch: 24 }, { wch: 36 }, { wch: 18 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Template Kalender');
  XLSX.writeFile(wb, 'Template_Master_Kalender_Hijriyah.xlsx');
}

/**
 * Hitung rasio pembagian Target NS MTD berdasarkan kontribusi Net Sales harian
 * tahun lalu (Masehi atau Hijriyah sesuai calendarMode) pada bulan yang sama.
 * Kontribusi hari d = LY_Sales(mapped(d)) / Total_LY_Sales_1_Bulan.
 * Target MTD = Target_1_Bulan * sum_{d in [startISO..endISO]} contrib(d).
 */
export function computeLyDailyContributionRatio(params: {
  year: number;
  month1Based: number;
  startISO: string;
  endISO: string;
  salesByDate: Map<string, number>;
  hijriCalendarMap: Map<string, HijriCalendarEntry>;
  calendarMode: CalendarComparisonMode;
  fallbackRatio: number;
}): number {
  const {
    year,
    month1Based,
    startISO,
    endISO,
    salesByDate,
    hijriCalendarMap,
    calendarMode,
    fallbackRatio,
  } = params;
  const daysInM = new Date(Date.UTC(year, month1Based, 0)).getUTCDate() || 30;
  const ym = `${String(year).padStart(4, '0')}-${String(month1Based).padStart(2, '0')}`;
  const mStart = `${ym}-01`;
  const mEnd = `${ym}-${String(daysInM).padStart(2, '0')}`;
  if (startISO <= mStart && endISO >= mEnd) return 1;

  const overlapStart = startISO > mStart ? startISO : mStart;
  const overlapEnd = endISO < mEnd ? endISO : mEnd;
  if (overlapStart > overlapEnd) return 0;

  const dailyWeights: Array<{ dISO: string; weight: number }> = [];
  let posSum = 0;
  let posCount = 0;

  for (let day = 1; day <= daysInM; day++) {
    const dISO = `${ym}-${String(day).padStart(2, '0')}`;
    const mappedLyISO = resolveMappedLyDate(dISO, hijriCalendarMap, calendarMode);
    let lySales = salesByDate.get(mappedLyISO) ?? 0;
    // Fallback ke tanggal Masehi LY bila tanggal Hijriyah jatuh di periode tanpa data history (mis. Jan 2026)
    if (lySales <= 0 && calendarMode === 'hijriyah') {
      const masehiLyISO = resolveMappedLyDate(dISO, hijriCalendarMap, 'masehi');
      lySales = salesByDate.get(masehiLyISO) ?? 0;
    }
    const w = lySales > 0 ? lySales : 0;
    if (w > 0) {
      posSum += w;
      posCount += 1;
    }
    dailyWeights.push({ dISO, weight: w });
  }

  if (posSum > 0) {
    // Pastikan hari tanpa history tidak membuat pembagi mengecil dan menggelembungkan rasio MTD
    const avgWeight = posSum / posCount;
    let fullMonthLySum = 0;
    let selectedLySum = 0;
    for (const item of dailyWeights) {
      const effectiveW = item.weight > 0 ? item.weight : avgWeight;
      fullMonthLySum += effectiveW;
      if (item.dISO >= overlapStart && item.dISO <= overlapEnd) {
        selectedLySum += effectiveW;
      }
    }
    if (fullMonthLySum > 0) {
      return Math.min(1, Math.max(0, selectedLySum / fullMonthLySum));
    }
  }
  return fallbackRatio;
}
