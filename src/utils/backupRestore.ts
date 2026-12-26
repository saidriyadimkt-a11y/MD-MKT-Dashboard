import {
  Branch,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  HijriCalendarEntry,
  HistoricalStoreBaseline,
  ItemTarget,
  Product,
  SalesTarget,
  Transaction,
  UploadLogEntry,
} from '../types/retail';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import {
  buildDailyPerfDedupKey,
  buildTransactionDedupKey,
  deduplicateDailyPerfRecords,
} from './salesDedup';

export type BackupDatasetKey =
  | 'transactions'
  | 'dailyPerfRecords'
  | 'dailyStockSnapshots'
  | 'products'
  | 'branches'
  | 'targets'
  | 'itemTargets'
  | 'histBaselines'
  | 'hijriCalendar'
  | 'uploadLogs';

export interface RetailBackupDatasets {
  transactions: Transaction[];
  dailyPerfRecords: DailySalesPerfRecord[];
  dailyStockSnapshots: DailyStockSnapshot[];
  products: Product[];
  branches: Branch[];
  targets: SalesTarget[];
  itemTargets: ItemTarget[];
  histBaselines: HistoricalStoreBaseline[];
  hijriCalendar: HijriCalendarEntry[];
  uploadLogs: UploadLogEntry[];
}

export interface BackupExtrasPayload {
  reportConfigs?: Record<string, unknown>;
  simulasiPeriods?: Record<string, Record<string, unknown>>;
  masterDatasets?: Record<string, unknown>;
}

export interface RetailBackupFile {
  format: 'retailpulse-backup';
  version: 1;
  createdAtISO: string;
  brandName: string;
  note?: string;
  createdBy: {
    username: string;
    fullName: string;
  };
  includedKeys: BackupDatasetKey[];
  counts: Partial<Record<BackupDatasetKey, number>>;
  data: Partial<RetailBackupDatasets>;
  extras?: BackupExtrasPayload;
}

export interface LastBackupMeta {
  createdAtISO: string;
  fileName: string;
  datasetCount: number;
  totalRecords: number;
  sizeBytes: number;
  byName: string;
}

export interface DatasetDescriptor {
  key: BackupDatasetKey;
  label: string;
  group: 'Operasional Harian' | 'Master & Target' | 'Histori & Log';
  description: string;
  unitLabel: string;
}

export const LAST_BACKUP_META_STORAGE_KEY = 'rp_last_backup_meta_v1';
export const BACKUP_DAILY_SEQ_STORAGE_KEY = 'rp_backup_daily_seq_v1';

interface BackupDailySeqRecord {
  dateToken: string; // DDMMYYYY
  count: number;
}

let memoryLastBackupMeta: LastBackupMeta | null | undefined = undefined;
let memoryBackupDailySeq: BackupDailySeqRecord | null | undefined = undefined;

export function formatBackupDateToken(date = new Date()): string {
  const dd = String(date.getDate()).padStart(2, '0');
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  const yyyy = String(date.getFullYear());
  return `${dd}${mm}${yyyy}`;
}

function readTodayBackupCount(date = new Date()): number {
  const token = formatBackupDateToken(date);
  let seqCount = 0;
  if (
    memoryBackupDailySeq &&
    memoryBackupDailySeq.dateToken === token &&
    typeof memoryBackupDailySeq.count === 'number' &&
    memoryBackupDailySeq.count >= 0
  ) {
    seqCount = Math.floor(memoryBackupDailySeq.count);
  } else {
    try {
      const raw = localStorage.getItem(BACKUP_DAILY_SEQ_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as Partial<BackupDailySeqRecord>;
        if (parsed.dateToken === token && typeof parsed.count === 'number' && parsed.count >= 0) {
          seqCount = Math.floor(parsed.count);
        }
      }
    } catch {
      // Ignore storage read errors
    }
  }

  // Fallback check against lastBackupMeta in case a backup was already done earlier today
  if (seqCount === 0) {
    const last = loadLastBackupMeta();
    if (last?.createdAtISO) {
      const lastDate = new Date(last.createdAtISO);
      if (!Number.isNaN(lastDate.getTime()) && formatBackupDateToken(lastDate) === token) {
        seqCount = 1;
      }
    }
  }

  return seqCount;
}

export function getNextDefaultBackupNote(date = new Date()): string {
  const token = formatBackupDateToken(date);
  const nextSeq = readTodayBackupCount(date) + 1;
  return `Backup_${token}_${nextSeq}`;
}

export function recordBackupDailySequence(date = new Date()): string {
  const token = formatBackupDateToken(date);
  const nextCount = readTodayBackupCount(date) + 1;
  const record: BackupDailySeqRecord = { dateToken: token, count: nextCount };
  memoryBackupDailySeq = record;
  try {
    localStorage.setItem(BACKUP_DAILY_SEQ_STORAGE_KEY, JSON.stringify(record));
  } catch {
    // Ignore storage write errors
  }
  if (isDbConnected()) {
    void apiFetch('/api/reports/config/backup_daily_seq', {
      method: 'PUT',
      body: JSON.stringify({ data: record }),
      silent: true,
    });
  }
  return `Backup_${token}_${nextCount + 1}`;
}

export const BACKUP_DATASET_DESCRIPTORS: DatasetDescriptor[] = [
  {
    key: 'transactions',
    label: 'Sales Invoice (Transaksi)',
    group: 'Operasional Harian',
    description: 'Seluruh struk penjualan, item produk terjual, diskon, DPP, dan PPN.',
    unitLabel: 'invoice',
  },
  {
    key: 'dailyPerfRecords',
    label: 'SPD, STD & APC Harian',
    group: 'Operasional Harian',
    description: 'Rekap performa harian toko hasil import laporan SPD, STD, dan APC.',
    unitLabel: 'baris',
  },
  {
    key: 'dailyStockSnapshots',
    label: 'Stok Harian (Snapshot)',
    group: 'Operasional Harian',
    description: 'Posisi stok produk per tanggal dan outlet untuk laporan inventory.',
    unitLabel: 'snapshot',
  },
  {
    key: 'products',
    label: 'Master Produk & Hierarki',
    group: 'Master & Target',
    description: 'Kode item, SKU, Department, Subdept, Category, harga pokok & jual.',
    unitLabel: 'produk',
  },
  {
    key: 'branches',
    label: 'Master Cabang / Outlet',
    group: 'Master & Target',
    description: 'Daftar outlet, kode cabang, tipe toko (Same/New Store), dan PIC.',
    unitLabel: 'cabang',
  },
  {
    key: 'targets',
    label: 'Target Cabang (SPD/STD/APC)',
    group: 'Master & Target',
    description: 'Target penjualan harian, jumlah transaksi, dan APC per outlet.',
    unitLabel: 'target',
  },
  {
    key: 'itemTargets',
    label: 'Target Item (NS & GP)',
    group: 'Master & Target',
    description: 'Target Net Sales, Gross Profit, dan Gross Margin % per item.',
    unitLabel: 'target item',
  },
  {
    key: 'hijriCalendar',
    label: 'Master Kalender (Masehi - Hijriyah)',
    group: 'Master & Target',
    description: 'Referensi pemetaan tanggal Masehi-Hijriyah & tanggal pembanding LY.',
    unitLabel: 'tanggal',
  },
  {
    key: 'histBaselines',
    label: 'Baseline Histori MTD & YTD',
    group: 'Histori & Log',
    description: 'Data pembanding historis MTD & YTD tahun sebelumnya per cabang.',
    unitLabel: 'baseline',
  },
  {
    key: 'uploadLogs',
    label: 'Riwayat Log Upload',
    group: 'Histori & Log',
    description: 'Catatan daftar file Excel/CSV yang sudah pernah di-upload.',
    unitLabel: 'log',
  },
];

export const ALL_BACKUP_DATASET_KEYS: BackupDatasetKey[] = BACKUP_DATASET_DESCRIPTORS.map(
  (d) => d.key
);

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(2)} MB`;
}

export function buildBackupFileName(
  brandName: string,
  date = new Date(),
  compressed = false
): string {
  const safeBrand = (brandName || 'Sales-Dashboard')
    .trim()
    .replace(/[^a-zA-Z0-9_-]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 32) || 'Sales-Dashboard';

  const yyyy = date.getFullYear();
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  const dd = String(date.getDate()).padStart(2, '0');
  const hh = String(date.getHours()).padStart(2, '0');
  const min = String(date.getMinutes()).padStart(2, '0');
  return `Backup-${safeBrand}-${yyyy}-${mm}-${dd}_${hh}${min}.json${compressed ? '.gz' : ''}`;
}

export function createBackupPayload(params: {
  allData: RetailBackupDatasets;
  selectedKeys: BackupDatasetKey[];
  brandName: string;
  note?: string;
  createdBy: { username: string; fullName: string };
  extras?: BackupExtrasPayload;
}): RetailBackupFile {
  const includedKeys = params.selectedKeys.filter((k) => ALL_BACKUP_DATASET_KEYS.includes(k));
  const data: Partial<RetailBackupDatasets> = {};
  const counts: Partial<Record<BackupDatasetKey, number>> = {};

  includedKeys.forEach((key) => {
    const arr = params.allData[key];
    // Type-safe assignment per key
    (data as Record<BackupDatasetKey, unknown>)[key] = arr;
    counts[key] = Array.isArray(arr) ? arr.length : 0;
  });

  return {
    format: 'retailpulse-backup',
    version: 1,
    createdAtISO: new Date().toISOString(),
    brandName: params.brandName || 'Sales Dashboard',
    note: params.note?.trim() || undefined,
    createdBy: {
      username: params.createdBy.username || 'system',
      fullName: params.createdBy.fullName || 'Administrator',
    },
    includedKeys,
    counts,
    data,
    ...(params.extras ? { extras: params.extras } : {}),
  };
}

export async function compressBackupJsonToGzipBlob(
  jsonText: string
): Promise<{ blob: Blob; isGzip: boolean }> {
  if (typeof CompressionStream !== 'undefined') {
    try {
      const source = new Blob([jsonText], { type: 'application/json;charset=utf-8' });
      const compressedStream = source.stream().pipeThrough(new CompressionStream('gzip'));
      const blob = await new Response(compressedStream, {
        headers: { 'Content-Type': 'application/gzip' },
      }).blob();
      return { blob, isGzip: true };
    } catch {
      // Fallback to uncompressed JSON if browser CompressionStream fails
    }
  }
  return {
    blob: new Blob([jsonText], { type: 'application/json;charset=utf-8' }),
    isGzip: false,
  };
}

export async function readBackupFileText(file: File): Promise<string> {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const hasGzipMagic = bytes.length >= 2 && bytes[0] === 0x1f && bytes[1] === 0x8b;
  if (hasGzipMagic || file.name.toLowerCase().endsWith('.gz')) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Browser tidak mendukung dekompresi .gz (DecompressionStream).');
    }
    const ds = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    return await new Response(ds).text();
  }
  return new TextDecoder('utf-8').decode(bytes);
}

export async function fetchServerBackupExtras(): Promise<BackupExtrasPayload | undefined> {
  if (!isDbConnected()) return undefined;
  try {
    const res = await apiFetch<{ extras?: BackupExtrasPayload }>('/api/backup/export-extras', {
      silent: true,
    });
    if (res.ok && res.data?.extras) return res.data.extras;
  } catch {
    // ignore
  }
  return undefined;
}

export async function restoreBackupExtras(extras?: BackupExtrasPayload): Promise<void> {
  if (!extras || !isDbConnected()) return;
  try {
    await apiFetch('/api/backup/restore-extras', {
      method: 'POST',
      body: JSON.stringify({ extras }),
    });
  } catch {
    // ignore
  }
}

export async function downloadCompressedBackupFile(
  payload: RetailBackupFile,
  fileName?: string
): Promise<{ fileName: string; sizeBytes: number; isGzip: boolean }> {
  const jsonString = JSON.stringify(payload);
  const { blob, isGzip } = await compressBackupJsonToGzipBlob(jsonString);
  const baseName = fileName || buildBackupFileName(payload.brandName, new Date(payload.createdAtISO), isGzip);
  const finalName = isGzip && !baseName.toLowerCase().endsWith('.gz') ? `${baseName}.gz` : baseName;
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = finalName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { fileName: finalName, sizeBytes: blob.size, isGzip };
}

export function downloadBackupJsonFile(
  payload: RetailBackupFile,
  fileName?: string
): { fileName: string; sizeBytes: number } {
  const jsonString = JSON.stringify(payload, null, 2);
  const blob = new Blob([jsonString], { type: 'application/json;charset=utf-8' });
  const finalName = fileName || buildBackupFileName(payload.brandName, new Date(payload.createdAtISO));
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = finalName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { fileName: finalName, sizeBytes: blob.size };
}

export async function hydrateBackupMetaFromApi(): Promise<void> {
  if (!isDbConnected()) return;
  const [metaRes, seqRes] = await Promise.all([
    apiFetch<{ data?: LastBackupMeta | null }>('/api/reports/config/last_backup_meta', { silent: true }),
    apiFetch<{ data?: BackupDailySeqRecord | null }>('/api/reports/config/backup_daily_seq', { silent: true }),
  ]);
  if (metaRes.ok && metaRes.data?.data && typeof metaRes.data.data.createdAtISO === 'string') {
    memoryLastBackupMeta = metaRes.data.data;
    try {
      localStorage.setItem(LAST_BACKUP_META_STORAGE_KEY, JSON.stringify(metaRes.data.data));
    } catch {}
  }
  if (seqRes.ok && seqRes.data?.data && typeof seqRes.data.data.dateToken === 'string') {
    memoryBackupDailySeq = seqRes.data.data;
    try {
      localStorage.setItem(BACKUP_DAILY_SEQ_STORAGE_KEY, JSON.stringify(seqRes.data.data));
    } catch {}
  }
}

export function loadLastBackupMeta(): LastBackupMeta | null {
  if (memoryLastBackupMeta !== undefined) {
    return memoryLastBackupMeta;
  }
  try {
    const raw = localStorage.getItem(LAST_BACKUP_META_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as LastBackupMeta;
    if (!parsed || typeof parsed.createdAtISO !== 'string') return null;
    memoryLastBackupMeta = parsed;
    return parsed;
  } catch {
    return null;
  }
}

export function saveLastBackupMeta(meta: LastBackupMeta): void {
  memoryLastBackupMeta = meta;
  try {
    localStorage.setItem(LAST_BACKUP_META_STORAGE_KEY, JSON.stringify(meta));
  } catch {
    // Ignore storage quota issues for metadata
  }
  if (isDbConnected()) {
    void apiFetch('/api/reports/config/last_backup_meta', {
      method: 'PUT',
      body: JSON.stringify({ data: meta }),
      silent: true,
    });
  }
}

function isObjectRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export type ParseBackupResult =
  | { ok: true; backup: RetailBackupFile }
  | { ok: false; error: string };

export function parseAndValidateBackupFile(rawText: string): ParseBackupResult {
  if (!rawText || !rawText.trim()) {
    return { ok: false, error: 'File backup kosong atau tidak dapat dibaca.' };
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(rawText);
  } catch {
    return {
      ok: false,
      error: 'Format JSON tidak valid. Pastikan Anda memilih file backup (.json) yang dihasilkan dari menu Backup Data.',
    };
  }

  if (!isObjectRecord(parsed)) {
    return { ok: false, error: 'Struktur file backup tidak valid.' };
  }

  if (parsed.format !== 'retailpulse-backup') {
    return {
      ok: false,
      error: 'File JSON ini bukan file backup resmi aplikasi. Gunakan file hasil ekspor dari menu Backup Data.',
    };
  }

  if (parsed.version !== 1) {
    return {
      ok: false,
      error: `Versi format backup (${String(parsed.version ?? 'tidak dikenal')}) tidak didukung.`,
    };
  }

  if (!isObjectRecord(parsed.data)) {
    return { ok: false, error: 'Bagian data di dalam file backup tidak ditemukan.' };
  }

  const rawData = parsed.data;
  const validatedData: Partial<RetailBackupDatasets> = {};
  const validatedCounts: Partial<Record<BackupDatasetKey, number>> = {};
  const foundKeys: BackupDatasetKey[] = [];

  for (const key of ALL_BACKUP_DATASET_KEYS) {
    if (key in rawData && rawData[key] !== undefined) {
      const value = rawData[key];
      if (!Array.isArray(value)) {
        return {
          ok: false,
          error: `Dataset "${key}" di dalam file backup korup (bukan berupa daftar/array).`,
        };
      }
      // Keep only valid object records inside each array and ensure critical nested containers exist
      const cleanItems = value
        .filter((item) => isObjectRecord(item))
        .map((item) => {
          if (key === 'transactions') {
            return {
              ...item,
              items: Array.isArray(item.items) ? item.items : [],
              totalAmount: Number(item.totalAmount) || 0,
              totalDpp: Number(item.totalDpp) || 0,
            };
          }
          if (key === 'products') {
            return {
              ...item,
              stockByBranch: isObjectRecord(item.stockByBranch) ? item.stockByBranch : {},
              ...(isObjectRecord(item.dailyCostByDate)
                ? { dailyCostByDate: item.dailyCostByDate }
                : {}),
              ...(isObjectRecord(item.dailySellPriceByDate)
                ? { dailySellPriceByDate: item.dailySellPriceByDate }
                : {}),
              costPrice: Number(item.costPrice) || 0,
              sellPrice: Number(item.sellPrice) || 0,
              minStock: Number(item.minStock) || 0,
            };
          }
          if (key === 'uploadLogs') {
            return {
              ...item,
              coveredDates: Array.isArray(item.coveredDates) ? item.coveredDates : [],
              branchLabels: Array.isArray(item.branchLabels) ? item.branchLabels : [],
              rowCount: Number(item.rowCount) || 0,
            };
          }
          return item;
        });
      (validatedData as Record<BackupDatasetKey, unknown>)[key] = cleanItems;
      validatedCounts[key] = cleanItems.length;
      foundKeys.push(key);
    }
  }

  if (foundKeys.length === 0) {
    return {
      ok: false,
      error: 'File backup tidak berisi satu pun dataset yang dapat dipulihkan.',
    };
  }

  const rawCreator = isObjectRecord(parsed.createdBy) ? parsed.createdBy : {};

  const rawExtras = isObjectRecord(parsed.extras) ? (parsed.extras as BackupExtrasPayload) : undefined;

  const backup: RetailBackupFile = {
    format: 'retailpulse-backup',
    version: 1,
    createdAtISO:
      typeof parsed.createdAtISO === 'string' ? parsed.createdAtISO : new Date().toISOString(),
    brandName: typeof parsed.brandName === 'string' ? parsed.brandName : 'Sales Dashboard',
    note: typeof parsed.note === 'string' && parsed.note.trim() ? parsed.note.trim() : undefined,
    createdBy: {
      username: typeof rawCreator.username === 'string' ? rawCreator.username : 'unknown',
      fullName: typeof rawCreator.fullName === 'string' ? rawCreator.fullName : 'Pengguna',
    },
    includedKeys: foundKeys,
    counts: validatedCounts,
    data: validatedData,
    ...(rawExtras ? { extras: rawExtras } : {}),
  };

  return { ok: true, backup };
}

// ============================================================================
// SAFE MERGE / DEDUPLICATION HELPERS FOR RESTORE
// ============================================================================

export function mergeBranches(existing: Branch[], incoming: Branch[]): Branch[] {
  const map = new Map<string, Branch>();
  existing.forEach((b) => map.set(b.id, b));
  incoming.forEach((b) => {
    if (!b.id) return;
    map.set(b.id, b);
  });
  return Array.from(map.values());
}

export function mergeProducts(existing: Product[], incoming: Product[]): Product[] {
  const map = new Map<string, Product>();
  existing.forEach((p) => {
    const key = (p.itemCode || p.id || '').trim().toLowerCase();
    if (key) map.set(key, p);
  });
  incoming.forEach((p) => {
    const key = (p.itemCode || p.id || '').trim().toLowerCase();
    if (!key) return;
    const prev = map.get(key);
    if (prev) {
      map.set(key, {
        ...prev,
        ...p,
        stockByBranch: {
          ...(prev.stockByBranch || {}),
          ...(p.stockByBranch || {}),
        },
      });
    } else {
      map.set(key, p);
    }
  });
  return Array.from(map.values());
}

export function mergeTargets(existing: SalesTarget[], incoming: SalesTarget[]): SalesTarget[] {
  const map = new Map<string, SalesTarget>();
  existing.forEach((t) => map.set(t.branchId, t));
  incoming.forEach((t) => {
    if (!t.branchId) return;
    map.set(t.branchId, t);
  });
  return Array.from(map.values());
}

export function mergeItemTargets(existing: ItemTarget[], incoming: ItemTarget[]): ItemTarget[] {
  const map = new Map<string, ItemTarget>();
  existing.forEach((t) => {
    const key = `${t.branchId}::${(t.itemCode || '').trim().toLowerCase()}`;
    map.set(key, t);
  });
  incoming.forEach((t) => {
    if (!t.itemCode) return;
    const key = `${t.branchId || 'all'}::${t.itemCode.trim().toLowerCase()}`;
    map.set(key, t);
  });
  return Array.from(map.values());
}

export function mergeTransactions(existing: Transaction[], incoming: Transaction[]): Transaction[] {
  const map = new Map<string, Transaction>();
  existing.forEach((tx) => {
    const key = buildTransactionDedupKey(tx);
    if (key) map.set(key, tx);
  });
  incoming.forEach((tx) => {
    const key = buildTransactionDedupKey(tx);
    if (!key) return;
    map.set(key, tx);
  });
  return Array.from(map.values()).sort((a, b) =>
    `${b.dateISO} ${b.timeStr || ''}`.localeCompare(`${a.dateISO} ${a.timeStr || ''}`)
  );
}

export function mergeDailyStockSnapshots(
  existing: DailyStockSnapshot[],
  incoming: DailyStockSnapshot[]
): DailyStockSnapshot[] {
  const map = new Map<string, DailyStockSnapshot>();
  existing.forEach((s) => {
    const key = `${s.dateISO}::${s.branchId}::${(s.itemCode || '').trim().toLowerCase()}`;
    map.set(key, s);
  });
  incoming.forEach((s) => {
    if (!s.dateISO || !s.branchId || !s.itemCode) return;
    const key = `${s.dateISO}::${s.branchId}::${s.itemCode.trim().toLowerCase()}`;
    map.set(key, s);
  });
  return Array.from(map.values());
}

export function mergeDailyPerfRecords(
  existing: DailySalesPerfRecord[],
  incoming: DailySalesPerfRecord[]
): DailySalesPerfRecord[] {
  const normalizedIncoming = incoming
    .filter((r) => Boolean(r?.dateISO && r?.branchId))
    .map((r) => {
      const key = buildDailyPerfDedupKey(r);
      return key ? { ...r, id: key } : r;
    });
  return deduplicateDailyPerfRecords([...existing, ...normalizedIncoming]).sort((a, b) =>
    a.dateISO.localeCompare(b.dateISO)
  );
}

export function mergeHistBaselines(
  existing: HistoricalStoreBaseline[],
  incoming: HistoricalStoreBaseline[]
): HistoricalStoreBaseline[] {
  const map = new Map<string, HistoricalStoreBaseline>();
  existing.forEach((h) => {
    const key = `${h.branchId}::${(h.subdept || '').trim().toLowerCase()}`;
    map.set(key, h);
  });
  incoming.forEach((h) => {
    if (!h.branchId) return;
    const key = `${h.branchId}::${(h.subdept || '').trim().toLowerCase()}`;
    map.set(key, h);
  });
  return Array.from(map.values());
}

export function mergeUploadLogs(
  existing: UploadLogEntry[],
  incoming: UploadLogEntry[]
): UploadLogEntry[] {
  const map = new Map<string, UploadLogEntry>();
  existing.forEach((l) => map.set(l.id, l));
  incoming.forEach((l) => {
    if (!l.id) return;
    map.set(l.id, l);
  });
  return Array.from(map.values())
    .sort((a, b) => (b.uploadedAtISO || '').localeCompare(a.uploadedAtISO || ''))
    .slice(0, 500);
}

export function mergeHijriCalendar(
  existing: HijriCalendarEntry[],
  incoming: HijriCalendarEntry[]
): HijriCalendarEntry[] {
  const map = new Map<string, HijriCalendarEntry>();
  existing.forEach((e) => {
    if (e.masehiISO) map.set(e.masehiISO, e);
  });
  incoming.forEach((e) => {
    if (e.masehiISO) map.set(e.masehiISO, e);
  });
  return Array.from(map.values()).sort((a, b) => a.masehiISO.localeCompare(b.masehiISO));
}
