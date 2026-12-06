import { MasterDatasetKind } from '../data/erpNavigation';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbDelete, idbGet, idbSet } from './indexedDb';

export interface StoredMasterDataset {
  headers: string[];
  rows: Array<Record<string, string>>;
  updatedAtISO: string;
}

export type MasterSubmenuKind = Exclude<MasterDatasetKind, 'master-harga'>;

const STORAGE_MAP: Record<MasterSubmenuKind, string> = {
  'master-member': 'mdmkt_master_member_v1',
  'master-social-media': 'mdmkt_master_social_media_v1',
  'master-event-cs': 'mdmkt_master_event_cs_v1',
  'master-tag-product': 'mdmkt_master_tag_product_v1',
};

const ALL_SUBMENU_KINDS: MasterSubmenuKind[] = [
  'master-member',
  'master-social-media',
  'master-event-cs',
  'master-tag-product',
];

const EMPTY_DATASET: StoredMasterDataset = { headers: [], rows: [], updatedAtISO: '' };

const memoryMasterDatasets: Partial<Record<MasterSubmenuKind, StoredMasterDataset>> = {};

function dispatchMasterDatasetEvent(kind?: MasterSubmenuKind): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('mdmkt:master-dataset-updated', { detail: { kind } }));
  }
}

function normalizeDataset(raw: unknown): StoredMasterDataset {
  if (!raw || typeof raw !== 'object') return { ...EMPTY_DATASET };
  const parsed = raw as Partial<StoredMasterDataset>;
  return {
    headers: Array.isArray(parsed.headers) ? parsed.headers : [],
    rows: Array.isArray(parsed.rows) ? parsed.rows : [],
    updatedAtISO: typeof parsed.updatedAtISO === 'string' ? parsed.updatedAtISO : '',
  };
}

function readLocalFallback(kind: MasterSubmenuKind): StoredMasterDataset {
  try {
    const raw = localStorage.getItem(STORAGE_MAP[kind]);
    if (!raw) return { ...EMPTY_DATASET };
    return normalizeDataset(JSON.parse(raw));
  } catch {
    return { ...EMPTY_DATASET };
  }
}

/**
 * Hydrate Master Submenu datasets from IndexedDB for local/fallback mode
 * so large datasets (>5MB) that exceed localStorage quota still survive refresh.
 */
export async function hydrateMasterSubmenuDatasetsFromIdb(): Promise<void> {
  await Promise.all(
    ALL_SUBMENU_KINDS.map(async (kind) => {
      const idbVal = await idbGet<StoredMasterDataset>(`master_ds_${kind}`);
      if (idbVal && Array.isArray(idbVal.rows)) {
        const normalized = normalizeDataset(idbVal);
        const existing = memoryMasterDatasets[kind];
        if (!existing || existing.rows.length === 0 || normalized.updatedAtISO >= existing.updatedAtISO) {
          memoryMasterDatasets[kind] = normalized;
        }
      }
    })
  );
  dispatchMasterDatasetEvent();
}

export async function hydrateMasterSubmenuDatasetsFromApi(): Promise<void> {
  // Always hydrate local IndexedDB copy first so existing local uploads are never lost
  await hydrateMasterSubmenuDatasetsFromIdb();

  if (!isDbConnected()) {
    return;
  }
  const res = await apiFetch<{ datasets?: Record<string, StoredMasterDataset> }>(
    '/api/master-datasets',
    { silent: true }
  );
  if (!res.ok || !res.data?.datasets) {
    return;
  }

  for (const kind of ALL_SUBMENU_KINDS) {
    const ds = res.data.datasets[kind];
    const localExisting = memoryMasterDatasets[kind];
    if (ds && Array.isArray(ds.rows) && ds.rows.length > 0) {
      const normalized = normalizeDataset(ds);
      memoryMasterDatasets[kind] = normalized;
      void idbSet(`master_ds_${kind}`, normalized);
      if (normalized.rows.length <= 1500) {
        try {
          localStorage.setItem(STORAGE_MAP[kind], JSON.stringify(normalized));
        } catch {
          // Ignore localStorage quota; IndexedDB already has the full copy
        }
      }
    } else if (localExisting && localExisting.rows.length > 0) {
      // Preserve local IndexedDB dataset and push it up to the server so it persists on disk/DB
      void apiFetch(`/api/master-datasets/${encodeURIComponent(kind)}`, {
        method: 'PUT',
        body: JSON.stringify(localExisting),
        silent: true,
      });
    }
  }
  dispatchMasterDatasetEvent();
}

export function readStoredMasterDataset(kind: MasterSubmenuKind): StoredMasterDataset {
  const cached = memoryMasterDatasets[kind];
  if (cached) return cached;
  const local = readLocalFallback(kind);
  memoryMasterDatasets[kind] = local;
  return local;
}

export function writeStoredMasterDataset(
  kind: MasterSubmenuKind,
  dataset: StoredMasterDataset
): void {
  const normalized = normalizeDataset(dataset);
  memoryMasterDatasets[kind] = normalized;
  dispatchMasterDatasetEvent(kind);
  // Always persist immediately to IndexedDB (unlimited quota compared to localStorage 5MB limit)
  void idbSet(`master_ds_${kind}`, normalized);
  // Skip synchronous localStorage serialization on large datasets (>1500 rows) to avoid freezing main thread
  if (normalized.rows.length <= 1500) {
    try {
      localStorage.setItem(STORAGE_MAP[kind], JSON.stringify(normalized));
    } catch {
      // Ignore storage quota errors cleanly (IndexedDB retains full copy)
    }
  } else {
    try {
      localStorage.removeItem(STORAGE_MAP[kind]);
    } catch {}
  }
  if (isDbConnected()) {
    void apiFetch(`/api/master-datasets/${encodeURIComponent(kind)}`, {
      method: 'PUT',
      body: JSON.stringify(normalized),
      silent: true,
    }).then((res) => {
      if (!res.ok) {
        console.warn(`[Master Dataset] Gagal menyimpan ${kind} ke PostgreSQL:`, res.error);
      }
    });
  }
}

export function clearStoredMasterDataset(kind: MasterSubmenuKind): void {
  memoryMasterDatasets[kind] = { ...EMPTY_DATASET };
  dispatchMasterDatasetEvent(kind);
  void idbDelete(`master_ds_${kind}`);
  try {
    localStorage.removeItem(STORAGE_MAP[kind]);
  } catch {}
  if (isDbConnected()) {
    void apiFetch(`/api/master-datasets/${encodeURIComponent(kind)}`, {
      method: 'DELETE',
    }).then((res) => {
      if (!res.ok) {
        console.warn(`[Master Dataset] Gagal menghapus ${kind} di PostgreSQL:`, res.error);
      }
    });
  }
}

const MONTH_NAME_MAP: Record<string, string> = {
  jan: '01',
  januari: '01',
  january: '01',
  feb: '02',
  februari: '02',
  february: '02',
  mar: '03',
  maret: '03',
  march: '03',
  apr: '04',
  april: '04',
  mei: '05',
  may: '05',
  jun: '06',
  juni: '06',
  june: '06',
  jul: '07',
  juli: '07',
  july: '07',
  agu: '08',
  ags: '08',
  aug: '08',
  agustus: '08',
  august: '08',
  sep: '09',
  sept: '09',
  september: '09',
  okt: '10',
  oct: '10',
  oktober: '10',
  october: '10',
  nov: '11',
  november: '11',
  des: '12',
  dec: '12',
  desember: '12',
  december: '12',
};

const DATE_HEADER_PATTERN =
  /(tgl|tanggal|date|periode|period|join|daftar|created|updated|waktu|time|bulan|month|trx|transaksi)/i;
const YEAR_HEADER_PATTERN = /^(tahun|year|thn)$/i;
const MONTH_HEADER_PATTERN = /^(bulan|month|bln)$/i;

/**
 * Parse a loose string cell into `{ year, month }` if it represents a valid date/period.
 */
export function parseLooseDateToYearMonth(
  raw: string | undefined | null
): { year: string; month: string } | null {
  const s = (raw || '').trim();
  if (!s) return null;

  // YYYY-MM-DD or YYYY/MM/DD or YYYY-MM
  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12) {
      return { year: String(y), month: String(m).padStart(2, '0') };
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY
  const dmyMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmyMatch) {
    const m = Number(dmyMatch[2]);
    let y = Number(dmyMatch[3]);
    if (y < 100) y += 2000;
    if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12) {
      return { year: String(y), month: String(m).padStart(2, '0') };
    }
  }

  // DD-Mon-YY or DD Mon YYYY or Mon-YY or Mon YYYY
  const textMonthMatch = s.match(
    /(?:^|\b)(?:\d{1,2}[-\s/]+)?([a-zA-Z]{3,9})[-\s/]+(\d{2,4})(?:\b|$)/
  );
  if (textMonthMatch) {
    const mStr = MONTH_NAME_MAP[textMonthMatch[1].toLowerCase()];
    let y = Number(textMonthMatch[2]);
    if (y < 100) y += 2000;
    if (mStr && y >= 2000 && y <= 2100) {
      return { year: String(y), month: mStr };
    }
  }

  // Excel serial date (2000-01-01 = 36526 to 2099-12-31 = 73050)
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Math.floor(Number(s));
    if (serial >= 36526 && serial <= 73050) {
      const utcMs = (serial - 25569) * 86400 * 1000;
      const dt = new Date(utcMs);
      if (!Number.isNaN(dt.getTime())) {
        return {
          year: String(dt.getUTCFullYear()),
          month: String(dt.getUTCMonth() + 1).padStart(2, '0'),
        };
      }
    }
  }

  return null;
}

/**
 * Extract `{ year, month }` from a stored master submenu row by inspecting date/period columns,
 * or separate Tahun + Bulan columns.
 */
export function extractMasterRowYearMonth(
  row: Record<string, string>,
  headers: string[]
): { year: string; month: string } | null {
  const dateCols = headers.filter((h) => DATE_HEADER_PATTERN.test(h));
  for (let i = 0; i < dateCols.length; i++) {
    const parsed = parseLooseDateToYearMonth(row[dateCols[i]]);
    if (parsed) return parsed;
  }

  const yearCol = headers.find((h) => YEAR_HEADER_PATTERN.test(h.trim()));
  const monthCol = headers.find((h) => MONTH_HEADER_PATTERN.test(h.trim()));
  if (yearCol && monthCol) {
    const yRaw = (row[yearCol] || '').trim();
    const mRaw = (row[monthCol] || '').trim();
    if (/^\d{4}$/.test(yRaw)) {
      const mNumMatch = mRaw.match(/^(\d{1,2})(?:_|$)/);
      if (mNumMatch) {
        const mNum = Number(mNumMatch[1]);
        if (mNum >= 1 && mNum <= 12) {
          return { year: yRaw, month: String(mNum).padStart(2, '0') };
        }
      }
      const mMapped = MONTH_NAME_MAP[mRaw.toLowerCase()];
      if (mMapped) return { year: yRaw, month: mMapped };
    }
  }

  return null;
}

export interface StoredMasterPeriodInspection {
  totalRows: number;
  datedRowCount: number;
  hasDateColumn: boolean;
  availableYears: string[];
  updatedYearMonth: { year: string; month: string } | null;
}

export function inspectStoredMasterDatasetPeriods(
  dataset: StoredMasterDataset
): StoredMasterPeriodInspection {
  const yearSet = new Set<string>();
  let datedRowCount = 0;

  for (let i = 0; i < dataset.rows.length; i++) {
    const ym = extractMasterRowYearMonth(dataset.rows[i], dataset.headers);
    if (ym) {
      datedRowCount += 1;
      yearSet.add(ym.year);
    }
  }

  const updatedYearMonth = parseLooseDateToYearMonth(dataset.updatedAtISO);
  if (updatedYearMonth && dataset.rows.length > 0 && datedRowCount === 0) {
    yearSet.add(updatedYearMonth.year);
  }

  return {
    totalRows: dataset.rows.length,
    datedRowCount,
    hasDateColumn: datedRowCount > 0,
    availableYears: Array.from(yearSet).sort((a, b) => Number(b) - Number(a)),
    updatedYearMonth,
  };
}

export function countMatchingMasterDatasetRows(
  dataset: StoredMasterDataset,
  year: string,
  month: string
): { matchCount: number; usesUploadTimestampFallback: boolean } {
  if (dataset.rows.length === 0) {
    return { matchCount: 0, usesUploadTimestampFallback: false };
  }
  if (year === 'ALL' && month === 'ALL') {
    return { matchCount: dataset.rows.length, usesUploadTimestampFallback: false };
  }

  const inspection = inspectStoredMasterDatasetPeriods(dataset);
  if (!inspection.hasDateColumn) {
    const up = inspection.updatedYearMonth;
    const matchesUpdated =
      Boolean(up) &&
      (year === 'ALL' || up!.year === year) &&
      (month === 'ALL' || up!.month === month);
    return {
      matchCount: matchesUpdated ? dataset.rows.length : 0,
      usesUploadTimestampFallback: true,
    };
  }

  let matchCount = 0;
  for (let i = 0; i < dataset.rows.length; i++) {
    const ym = extractMasterRowYearMonth(dataset.rows[i], dataset.headers);
    if (!ym) continue;
    if (year !== 'ALL' && ym.year !== year) continue;
    if (month !== 'ALL' && ym.month !== month) continue;
    matchCount += 1;
  }
  return { matchCount, usesUploadTimestampFallback: false };
}

export function deleteStoredMasterDatasetByPeriod(
  kind: MasterSubmenuKind,
  year: string,
  month: string
): { deletedCount: number; remainingCount: number } {
  const dataset = readStoredMasterDataset(kind);
  if (dataset.rows.length === 0) {
    return { deletedCount: 0, remainingCount: 0 };
  }

  if (year === 'ALL' && month === 'ALL') {
    const deletedCount = dataset.rows.length;
    clearStoredMasterDataset(kind);
    return { deletedCount, remainingCount: 0 };
  }

  const { matchCount, usesUploadTimestampFallback } = countMatchingMasterDatasetRows(
    dataset,
    year,
    month
  );
  if (matchCount === 0) {
    return { deletedCount: 0, remainingCount: dataset.rows.length };
  }

  if (usesUploadTimestampFallback) {
    const deletedCount = dataset.rows.length;
    clearStoredMasterDataset(kind);
    return { deletedCount, remainingCount: 0 };
  }

  const remainingRows = dataset.rows.filter((row) => {
    const ym = extractMasterRowYearMonth(row, dataset.headers);
    if (!ym) return true;
    const matchesYear = year === 'ALL' || ym.year === year;
    const matchesMonth = month === 'ALL' || ym.month === month;
    return !(matchesYear && matchesMonth);
  });

  const deletedCount = dataset.rows.length - remainingRows.length;
  if (remainingRows.length === 0) {
    clearStoredMasterDataset(kind);
  } else {
    writeStoredMasterDataset(kind, {
      headers: dataset.headers,
      rows: remainingRows,
      updatedAtISO: new Date().toISOString(),
    });
  }

  return { deletedCount, remainingCount: remainingRows.length };
}
