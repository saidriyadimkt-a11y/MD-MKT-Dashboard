import * as XLSX from 'xlsx';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { canonicalizeSiteName } from './branchFilter';
import { idbGet, idbSet } from './indexedDb';

export type ReturnStatusGroup = 'release' | 'process' | 'pending';

export interface ReturnRecord {
  id: string;
  itemCode: string;
  itemName: string;
  qty: number;
  supplier: string;
  issue: string;
  detailIssue: string;
  itemOrigin: string;
  entryDateISO: string;
  roNumber: string;
  supplierConfirmDate: string;
  planReturnDate: string;
  actualReturnDate: string;
  status: string;
  currentPic: string;
  agingDays: number;
  sla: string;
  notes: string;
}

export interface ReturnMonitoringStoreData {
  version: 1;
  seeded: boolean;
  records: ReturnRecord[];
  updatedAtISO?: string;
}

export const LS_RETURN_MONITORING_KEY = 'mdmkt_return_monitoring_v1';
export const RETURN_MONITORING_API_KEY = 'return_monitoring_v1';
export const RETURN_MONITORING_UPDATED_EVENT = 'mdmkt:return-monitoring-updated';

let memoryStore: ReturnMonitoringStoreData | null = null;

function cleanInlineText(raw: unknown): string {
  return String(raw ?? '')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function normalizeReturnIssue(raw: unknown): string {
  const s = cleanInlineText(raw).toUpperCase();
  return s || 'LAINNYA';
}

export function normalizeReturnSupplier(raw: unknown): string {
  const s = cleanInlineText(raw);
  return s && s !== '-' ? s : 'Belum Ada Supplier';
}

export function normalizeItemOrigin(raw: unknown): string {
  const trimmed = cleanInlineText(raw);
  if (!trimmed || trimmed === '-') return '-';
  const upper = trimmed.toUpperCase();
  if (upper === 'DC' || upper.startsWith('DC ')) return upper;
  if (upper === 'ALL OT' || upper === 'ALL OUTLET') return 'ALL OT';
  const canon = canonicalizeSiteName(trimmed);
  if (canon === 'UUB') return 'UUB';
  return upper.replace(/^OUTLET\s+/i, '').trim() || upper;
}

export function isReturnMusnah(
  status: string,
  roNumber?: string,
  actualReturnDate?: string
): boolean {
  const s = cleanInlineText(status).toLowerCase();
  if (s.includes('musnah') || s.includes('tidak bisa return') || s.includes('write-off')) {
    return true;
  }
  // Keep "Kembali ke Stock" out of Musnah even when RO Number says MUSNAH (cleaned/repaired items)
  if (s.includes('kembali ke stock') || s.includes('kembali ke stok')) {
    return false;
  }
  const actual = cleanInlineText(actualReturnDate).toLowerCase();
  if (actual.includes('musnah')) {
    return true;
  }
  const ro = cleanInlineText(roNumber).toLowerCase();
  if (s.includes('selesai') && ro.includes('musnah')) {
    return true;
  }
  return false;
}

export function classifyReturnStatusGroup(status: string): ReturnStatusGroup {
  const s = cleanInlineText(status).toLowerCase();
  if (
    s.includes('selesai') ||
    s.includes('kembali ke stock') ||
    s.includes('kembali ke stok') ||
    s.includes('musnah') ||
    s.includes('tidak bisa return') ||
    s.includes('release')
  ) {
    return 'release';
  }
  if (
    s.includes('nomor ro') ||
    s.includes('jadwal pickup') ||
    s.includes('pickup supplier') ||
    s.includes('pickup') ||
    s.includes('proses')
  ) {
    return 'process';
  }
  return 'pending';
}

export function isSlaOverdue(sla: string): boolean {
  const s = cleanInlineText(sla).toLowerCase();
  return s.includes('overdue') || s.includes('lewat') || s.includes('late') || s.includes('terlambat');
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

const MONTH_TOKEN_MAP: Record<string, number> = {
  jan: 1,
  january: 1,
  januari: 1,
  feb: 2,
  february: 2,
  februari: 2,
  mar: 3,
  march: 3,
  maret: 3,
  apr: 4,
  april: 4,
  may: 5,
  mei: 5,
  jun: 6,
  june: 6,
  juni: 6,
  jul: 7,
  july: 7,
  juli: 7,
  aug: 8,
  august: 8,
  agu: 8,
  agt: 8,
  ags: 8,
  agustus: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  okt: 10,
  oktober: 10,
  nov: 11,
  november: 11,
  nop: 11,
  dec: 12,
  december: 12,
  des: 12,
  desember: 12,
};

function parseExcelDateToISO(raw: unknown, preserveSpecialToken = false): string {
  if (raw === null || raw === undefined) return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${raw.getFullYear()}-${pad2(raw.getMonth() + 1)}-${pad2(raw.getDate())}`;
  }
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 1000 && raw < 100000) {
    const parsed = XLSX.SSF.parse_date_code(raw);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
    }
  }
  const str = cleanInlineText(raw);
  if (!str || str === '-' || str === '--' || str.startsWith('#')) return '';

  // ISO: YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = str.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (isoMatch) {
    return `${isoMatch[1]}-${pad2(Number(isoMatch[2]))}-${pad2(Number(isoMatch[3]))}`;
  }

  // Named month: "5 Dec 25", "20-Aug-2026", "05 Oct 2026"
  const namedMatch = str.match(/^(\d{1,2})[\s\-/.]+([a-zA-Z]{3,9})[\s\-/.]+(\d{2,4})$/);
  if (namedMatch) {
    const d = Number(namedMatch[1]);
    const m = MONTH_TOKEN_MAP[namedMatch[2].toLowerCase()];
    let y = Number(namedMatch[3]);
    if (y < 100) y += 2000;
    if (m && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // Numeric DMY: "16-11-26", "05/10/2026"
  const dmyMatch = str.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    let y = Number(dmyMatch[3]);
    if (y < 100) y += 2000;
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  if (preserveSpecialToken) {
    return str.toUpperCase();
  }

  // Safe fallback for other recognizable date strings containing digits
  if (/\d/.test(str)) {
    const dt = new Date(str);
    if (!Number.isNaN(dt.getTime())) {
      return `${dt.getFullYear()}-${pad2(dt.getMonth() + 1)}-${pad2(dt.getDate())}`;
    }
  }
  return '';
}

function normalizeHeaderCell(val: unknown): string {
  return cleanInlineText(val)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function parseExcelNumber(val: unknown): number {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  const raw = cleanInlineText(val);
  if (!raw || raw === '-' || raw.startsWith('#')) return Number.NaN;
  // Strip unit suffix like "Hari", "pcs"
  const token = raw.replace(/\s*(hari|hr|days?|pcs?)\s*$/i, '').trim();
  if (!token) return Number.NaN;
  // Handle comma thousands separator e.g. "2,154"
  const normalized = /^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(token)
    ? token.replace(/,/g, '')
    : token.replace(/[^\d.-]/g, '');
  if (!normalized || normalized === '-' || normalized === '.') return Number.NaN;
  const n = Number(normalized);
  return Number.isFinite(n) ? n : Number.NaN;
}

function diffDaysISO(startISO: string, endISO: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(startISO) || !/^\d{4}-\d{2}-\d{2}$/.test(endISO)) {
    return null;
  }
  const s = new Date(`${startISO}T00:00:00Z`).getTime();
  const e = new Date(`${endISO}T00:00:00Z`).getTime();
  if (Number.isNaN(s) || Number.isNaN(e)) return null;
  return Math.round((e - s) / 86_400_000);
}

export function parseReturnExcelBuffer(buffer: ArrayBuffer): ReturnRecord[] {
  // Use cellDates: false so Excel serial dates are decoded via SSF with zero timezone drift
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const monitoringSheet =
    wb.SheetNames.find((s) => s.trim().toLowerCase() === 'monitoring') ||
    wb.SheetNames.find((s) => !s.trim().toLowerCase().includes('pivot')) ||
    wb.SheetNames[0];
  if (!monitoringSheet) return [];

  // Optional fallback lookup from "Master Item" sheet when Item Name is blank
  const masterItemNames = new Map<string, string>();
  const masterSheetName = wb.SheetNames.find((s) => s.trim().toLowerCase() === 'master item');
  if (masterSheetName && wb.Sheets[masterSheetName]) {
    const mMatrix = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[masterSheetName], {
      header: 1,
      defval: '',
      raw: true,
    });
    let mHeaderIdx = -1;
    let mCodeCol = 0;
    let mNameCol = 1;
    for (let r = 0; r < Math.min(mMatrix.length, 10); r++) {
      const norm = (mMatrix[r] || []).map(normalizeHeaderCell);
      const ci = norm.findIndex((c) => c === 'itemcode' || c === 'item code' || c === 'sku');
      const ni = norm.findIndex((c) => c === 'itemname' || c === 'item name' || c === 'nama item');
      if (ci !== -1 && ni !== -1) {
        mHeaderIdx = r;
        mCodeCol = ci;
        mNameCol = ni;
        break;
      }
    }
    if (mHeaderIdx !== -1) {
      for (let r = mHeaderIdx + 1; r < mMatrix.length; r++) {
        const row = mMatrix[r] || [];
        const rawCode = row[mCodeCol];
        const code =
          typeof rawCode === 'number' && Number.isFinite(rawCode)
            ? String(Math.round(rawCode))
            : cleanInlineText(rawCode);
        const name = cleanInlineText(row[mNameCol]);
        if (code && name && !masterItemNames.has(code)) {
          masterItemNames.set(code, name);
        }
      }
    }
  }

  const ws = wb.Sheets[monitoringSheet];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '', raw: true });
  if (!matrix.length) return [];

  // Auto-detect header row (supports Row 1 A1:Q1 and Row 2 with Column A empty)
  let headerRowIdx = -1;
  for (let r = 0; r < Math.min(matrix.length, 15); r++) {
    const row = matrix[r] || [];
    const normCells = row.map(normalizeHeaderCell);
    const hasItemCode = normCells.some(
      (c) => c === 'item code' || c === 'itemcode' || c === 'sku' || c === 'plu'
    );
    const hasItemName = normCells.some(
      (c) => c === 'item name' || c === 'itemname' || c === 'nama item'
    );
    if (hasItemCode && hasItemName) {
      headerRowIdx = r;
      break;
    }
  }

  if (headerRowIdx === -1) {
    headerRowIdx = 0;
  }

  const headerCells = (matrix[headerRowIdx] || []).map(normalizeHeaderCell);
  const findCol = (aliases: string[]): number => {
    for (const alias of aliases) {
      const idx = headerCells.findIndex((c) => c === alias);
      if (idx !== -1) return idx;
    }
    for (const alias of aliases) {
      const idx = headerCells.findIndex((c) => c.includes(alias));
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const colIdx = {
    itemCode: findCol(['item code', 'itemcode', 'sku', 'plu']),
    itemName: findCol(['item name', 'itemname', 'nama item']),
    qty: findCol(['qty', 'quantity']),
    supplier: findCol(['supplier', 'nama supplier']),
    issue: findCol(['issue', 'alasan']),
    detailIssue: findCol(['detail issue', 'detail']),
    itemOrigin: findCol(['item origin', 'origin', 'toko', 'site']),
    entryDate: findCol(['entry date', 'tgl entry', 'tanggal']),
    roNumber: findCol(['ro number', 'no ro', 'ro']),
    supplierConfirmDate: findCol(['supplier confirm date', 'confirm date']),
    planReturnDate: findCol(['plan return date', 'plan return']),
    actualReturnDate: findCol(['actual return date', 'actual return']),
    status: findCol(['status']),
    currentPic: findCol(['current pic', 'pic']),
    aging: findCol(['aging', 'aging hari']),
    sla: findCol(['sla']),
    notes: findCol(['notes', 'catatan', 'note']),
  };

  const getCell = (row: unknown[], idx: number): unknown => (idx >= 0 ? row[idx] : '');
  const cleanStr = (val: unknown): string => {
    const s = cleanInlineText(val);
    if (!s || s === '-' || s === '--' || s.startsWith('#')) return '';
    return s;
  };
  const cleanItemCode = (val: unknown): string => {
    if (typeof val === 'number' && Number.isFinite(val)) {
      return String(Math.round(val));
    }
    return cleanStr(val);
  };

  const batchTs = Date.now();
  const records: ReturnRecord[] = [];
  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const itemCode = cleanItemCode(getCell(row, colIdx.itemCode));
    const rawItemName = cleanStr(getCell(row, colIdx.itemName));
    const itemName = rawItemName || (itemCode ? masterItemNames.get(itemCode) || '' : '');
    if (!itemCode && !itemName) continue;

    const qtyNum = parseExcelNumber(getCell(row, colIdx.qty));
    const qty = Number.isFinite(qtyNum) ? Math.max(0, Math.round(qtyNum)) : 0;
    const entryDateISO = parseExcelDateToISO(getCell(row, colIdx.entryDate), false);
    const supplierConfirmDate = parseExcelDateToISO(
      getCell(row, colIdx.supplierConfirmDate),
      false
    );
    const planReturnDate = parseExcelDateToISO(getCell(row, colIdx.planReturnDate), false);
    const actualReturnDate = parseExcelDateToISO(getCell(row, colIdx.actualReturnDate), true);

    const agingParsed = parseExcelNumber(getCell(row, colIdx.aging));
    let agingDays = 0;
    if (Number.isFinite(agingParsed)) {
      // Guard against Excel TODAY() - empty_cell (~46000+ days) when Entry Date is empty
      if (!entryDateISO && agingParsed > 30000) {
        agingDays = 0;
      } else {
        agingDays = Math.max(0, Math.round(agingParsed));
      }
    } else if (entryDateISO && /^\d{4}-\d{2}-\d{2}$/.test(actualReturnDate)) {
      const diff = diffDaysISO(entryDateISO, actualReturnDate);
      agingDays = diff !== null ? Math.max(0, diff) : 0;
    }

    records.push({
      id: `ret-${batchTs}-${r}`,
      itemCode: itemCode || '-',
      itemName: itemName || itemCode || '-',
      qty,
      supplier: normalizeReturnSupplier(getCell(row, colIdx.supplier)),
      issue: normalizeReturnIssue(getCell(row, colIdx.issue)),
      detailIssue: cleanStr(getCell(row, colIdx.detailIssue)),
      itemOrigin: normalizeItemOrigin(getCell(row, colIdx.itemOrigin)),
      entryDateISO: entryDateISO || '',
      roNumber: cleanStr(getCell(row, colIdx.roNumber)),
      supplierConfirmDate,
      planReturnDate,
      actualReturnDate,
      status: cleanStr(getCell(row, colIdx.status)) || 'Menunggu Konfirmasi Supplier',
      currentPic: cleanStr(getCell(row, colIdx.currentPic)).toUpperCase() || 'MD',
      agingDays,
      sla: cleanStr(getCell(row, colIdx.sla)) || 'On SLA',
      notes: cleanStr(getCell(row, colIdx.notes)),
    });
  }

  return records;
}

function createSeedReturnRecords(): ReturnRecord[] {
  return [
    {
      id: 'ret-seed-1',
      itemCode: '1006100',
      itemName: 'PAK GONDO ABON SAPI 100GR',
      qty: 18,
      supplier: 'SULAIMAN ABON',
      issue: 'EXPIRED',
      detailIssue: 'Mendekati ED kurang dari 30 hari',
      itemOrigin: 'GAYUNGSARI',
      entryDateISO: '2026-11-04',
      roNumber: 'RO-2611-001',
      supplierConfirmDate: '2026-11-06',
      planReturnDate: '2026-11-12',
      actualReturnDate: '2026-11-12',
      status: 'Return Selesai',
      currentPic: 'SUPPLIER',
      agingDays: 8,
      sla: 'On SLA',
      notes: 'Sudah dipotong nota kredit',
    },
    {
      id: 'ret-seed-2',
      itemCode: '2202156',
      itemName: 'KURMA AJWA GRADE A 500 GR',
      qty: 24,
      supplier: 'ANNY/ VICKY',
      issue: 'RUSAK',
      detailIssue: 'Kemasan penyok saat pengiriman DC',
      itemOrigin: 'DC',
      entryDateISO: '2026-11-14',
      roNumber: 'RO-2611-019',
      supplierConfirmDate: '2026-11-16',
      planReturnDate: '2026-11-22',
      actualReturnDate: '2026-11-21',
      status: 'Kembali ke Stock',
      currentPic: 'DC',
      agingDays: 7,
      sla: 'On SLA',
      notes: 'Repack ulang & masuk stok layak jual',
    },
    {
      id: 'ret-seed-3',
      itemCode: '1605124',
      itemName: 'KURMA KHALAS SAAD 10 KG',
      qty: 6,
      supplier: 'PT AL-BAROKAH KURMA',
      issue: 'EXPIRED',
      detailIssue: 'Kutu / lembab pada karton luar',
      itemOrigin: 'SIDOARJO',
      entryDateISO: '2026-11-20',
      roNumber: 'RO-2611-031',
      supplierConfirmDate: '2026-11-22',
      planReturnDate: '2026-11-28',
      actualReturnDate: '2026-11-29',
      status: 'Tidak bisa return (Musnah)',
      currentPic: 'DC',
      agingDays: 9,
      sla: 'On SLA',
      notes: 'Berita acara pemusnahan disetujui MD',
    },
    {
      id: 'ret-seed-4',
      itemCode: '1006101',
      itemName: 'BUMBU GULE 100 GR',
      qty: 30,
      supplier: 'ANNY/ VICKY',
      issue: 'KOTOR',
      detailIssue: 'Label basah & terkelupas',
      itemOrigin: 'NGAGEL',
      entryDateISO: '2026-12-02',
      roNumber: 'RO-2612-004',
      supplierConfirmDate: '2026-12-04',
      planReturnDate: '2026-12-18',
      actualReturnDate: '',
      status: 'Menunggu Jadwal Pickup',
      currentPic: 'DC',
      agingDays: 14,
      sla: 'On SLA',
      notes: 'Jadwal pickup bareng pengiriman reguler',
    },
    {
      id: 'ret-seed-5',
      itemCode: '1006103',
      itemName: 'CELAK RANI',
      qty: 42,
      supplier: 'HELMI',
      issue: 'KURANG',
      detailIssue: 'Selisih qty fisik penerimaan toko',
      itemOrigin: 'MALANG',
      entryDateISO: '2026-12-04',
      roNumber: '',
      supplierConfirmDate: '2026-12-07',
      planReturnDate: '2026-12-15',
      actualReturnDate: '',
      status: 'Menunggu Nomor RO',
      currentPic: 'MD',
      agingDays: 12,
      sla: 'Overdue',
      notes: 'Follow up admin purchasing untuk terbit RO',
    },
    {
      id: 'ret-seed-6',
      itemCode: '2610043',
      itemName: 'MULTAZAM KURMA MESIR GOLDEN 10 KG',
      qty: 8,
      supplier: 'PT AL-BAROKAH KURMA',
      issue: 'TARIK',
      detailIssue: 'Penarikan batch lama oleh principal',
      itemOrigin: 'ALL OT',
      entryDateISO: '2026-12-06',
      roNumber: 'RO-2612-012',
      supplierConfirmDate: '2026-12-08',
      planReturnDate: '2026-12-14',
      actualReturnDate: '',
      status: 'Menunggu Pickup Supplier',
      currentPic: 'SUPPLIER',
      agingDays: 10,
      sla: 'Overdue',
      notes: 'Driver supplier dijadwalkan ulang minggu ini',
    },
    {
      id: 'ret-seed-7',
      itemCode: '2509035',
      itemName: 'KURMA AJWA 7 BUTIR',
      qty: 55,
      supplier: 'Belum Ada Supplier',
      issue: 'MARKETING',
      detailIssue: 'Sisa sample event manasik',
      itemOrigin: 'GRESIK',
      entryDateISO: '2026-12-09',
      roNumber: '',
      supplierConfirmDate: '',
      planReturnDate: '',
      actualReturnDate: '',
      status: 'Menunggu Konfirmasi Supplier',
      currentPic: 'MD',
      agingDays: 7,
      sla: 'On SLA',
      notes: 'Konfirmasi alokasi ke tim MKT',
    },
    {
      id: 'ret-seed-8',
      itemCode: '1006178',
      itemName: 'AZ ZAM-ZAM 5 L',
      qty: 12,
      supplier: 'CV ZAMZAM NUSANTARA',
      issue: 'SALAH',
      detailIssue: 'Salah kirim varian kemasan',
      itemOrigin: 'NYAMPLUNGAN',
      entryDateISO: '2026-12-01',
      roNumber: '',
      supplierConfirmDate: '',
      planReturnDate: '',
      actualReturnDate: '',
      status: 'Menunggu Konfirmasi Supplier',
      currentPic: 'SUPPLIER',
      agingDays: 15,
      sla: 'Overdue',
      notes: 'Menunggu balasan WA sales supplier',
    },
  ];
}

function dispatchUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(RETURN_MONITORING_UPDATED_EVENT));
  }
}

export function readReturnMonitoringStore(): ReturnMonitoringStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_RETURN_MONITORING_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<ReturnMonitoringStoreData>;
      if (parsed && typeof parsed === 'object' && Array.isArray(parsed.records)) {
        memoryStore = {
          version: 1,
          seeded: Boolean(parsed.seeded),
          records: parsed.records,
          updatedAtISO: parsed.updatedAtISO,
        };
        return memoryStore;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryStore = {
    version: 1,
    seeded: true,
    records: createSeedReturnRecords(),
    updatedAtISO: new Date().toISOString(),
  };
  try {
    localStorage.setItem(LS_RETURN_MONITORING_KEY, JSON.stringify(memoryStore));
  } catch {
    // Ignore quota
  }
  return memoryStore;
}

export async function writeReturnMonitoringStore(
  next: ReturnMonitoringStoreData
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: ReturnMonitoringStoreData = {
    version: 1,
    seeded: true,
    records: Array.isArray(next.records) ? next.records : [],
    updatedAtISO: new Date().toISOString(),
  };

  memoryStore = normalized;
  void idbSet(LS_RETURN_MONITORING_KEY, normalized);
  try {
    localStorage.setItem(LS_RETURN_MONITORING_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchUpdated();

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${RETURN_MONITORING_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[Return Monitoring] Gagal menyimpan ke PostgreSQL:', res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateReturnMonitoringFromApi(): Promise<ReturnMonitoringStoreData> {
  const idbData = await idbGet<ReturnMonitoringStoreData>(LS_RETURN_MONITORING_KEY);
  if (idbData && typeof idbData === 'object' && Array.isArray(idbData.records)) {
    memoryStore = {
      version: 1,
      seeded: true,
      records: idbData.records,
      updatedAtISO: idbData.updatedAtISO,
    };
    try {
      localStorage.setItem(LS_RETURN_MONITORING_KEY, JSON.stringify(memoryStore));
    } catch {
      // Ignore quota
    }
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: Partial<ReturnMonitoringStoreData> | null }>(
      `/api/reports/config/${RETURN_MONITORING_API_KEY}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object' && Array.isArray(res.data.data.records)) {
      memoryStore = {
        version: 1,
        seeded: true,
        records: res.data.data.records,
        updatedAtISO: res.data.data.updatedAtISO,
      };
      void idbSet(LS_RETURN_MONITORING_KEY, memoryStore);
      try {
        localStorage.setItem(LS_RETURN_MONITORING_KEY, JSON.stringify(memoryStore));
      } catch {
        // Ignore quota
      }
    }
  }

  const resolved = readReturnMonitoringStore();
  dispatchUpdated();
  return resolved;
}
