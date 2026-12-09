import * as XLSX from 'xlsx';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { canonicalizeSiteName } from './branchFilter';

// ==================== TYPES ====================

export interface JwpScheduleRow {
  id: string;
  no: number;
  supplier: string;
  pic: string;
  hariPo: string; // Senin | Selasa | Rabu | Kamis | Jumat | Sabtu | Minggu
  hariKirim: string;
  leadTime: number; // days
  periodeMinggu: number; // e.g. 1, 2, 3, 4, 8, 12
  mingguKe: string; // e.g. "1", "2", "1, 3"
  keterangan: string;
  jamPo?: string; // e.g. "9:00"
  frekPerBulan?: number; // e.g. 4.33, 0.54
  siklus?: string; // e.g. "tiap 1 mg (ke-1)", "tiap 8 mg (ke-3)"
  /** Explicit scheduled dates per YYYY-MM imported from REKAP JADWAL PO BULANAN (empty array = 0 POs that month) */
  scheduledDatesByMonth?: Record<string, string[]>;
  /** Explicit target PO count per YYYY-MM imported from REKAP JADWAL PO BULANAN */
  targetPoByMonth?: Record<string, number>;
}

export interface PurchaseOrderLine {
  id: string;
  transactionCode: string;
  dateISO: string; // YYYY-MM-DD
  orderNo: string;
  supplierId: string;
  supplierName: string;
  payCode: string;
  itemCode: string;
  itemName: string;
  itemBrand: string;
  qty: number;
  shipmentQty: number;
  roQty: number;
  returnQty: number;
  balanceQty: number;
  serviceLevelPct: number;
  uom: string;
  price: number;
  forexAmount: number;
  amount: number;
  taxable: number;
  vat: number;
  nontaxable: number;
  totalAmount: number;
  roAmount: number;
  balanceAmount: number;
  status: string;
  postTime: string;
  postedBy: string;
  authorizeTime: string;
  authorizedBy: string;
  site?: string;
}

export interface ReceiveOrderLine {
  id: string;
  transactionCode: string;
  dateISO: string; // YYYY-MM-DD
  receiveOrderNo: string;
  purchaseOrderNo: string;
  deliveryOrderNo: string;
  supplierId: string;
  supplierName: string;
  itemCode: string;
  itemName: string;
  qty: number;
  packUom: string;
  baseQty: number;
  baseUom: string;
  status: string;
  postTime: string;
  postedBy: string;
  rnPostTime: string;
  rnPostedBy: string;
  unloadingTime: string;
  unloadingBy: string;
  finishUnloadingTime: string;
  finishUnloadingBy: string;
  rnClosedTime: string;
  rnClosedBy: string;
  site?: string;
}

export interface PoKendalaNoteEntry {
  extraKendalaCount: number;
  note: string;
  updatedAtISO: string;
}

export type PoKendalaNotesMap = Record<string, PoKendalaNoteEntry>; // key: `${periodKey}::${normSupplier}`

export type JwpOccurrenceStatus =
  | 'Sudah PO'
  | 'Harus PO Hari Ini'
  | 'Terlewat / Belum PO'
  | 'Jadwal Mendatang';

export interface JwpScheduledOccurrence {
  occurrenceId: string;
  jwpRow: JwpScheduleRow;
  scheduledDateISO: string;
  weekOfMonth: number;
  estDeliveryDateISO: string;
  status: JwpOccurrenceStatus;
  matchedPoNos: string[];
  matchedPoDateISO: string;
  matchedPoAmount: number;
  isLatePo: boolean;
}

export interface PoMonitoringSupplierRow {
  key: string;
  supplier: string;
  supplierId: string;
  pic: string;
  hariPo: string;
  leadTimeJwp: number;
  targetPo: number;
  actualPo: number;
  pencapaianPoPct: number;
  poNos: string[];
  roCount: number;
  poQty: number;
  roQty: number;
  returnQty: number;
  balanceQty: number;
  serviceLevelPct: number;
  totalPoAmount: number;
  totalRoAmount: number;
  autoKendalaCount: number;
  manualKendalaCount: number;
  totalKendala: number;
  kendalaDetails: string[];
  manualNote: string;
  statusLabel: 'Tercapai' | 'Sebagian' | 'Belum PO' | 'Di Luar JWP';
}

export interface PoMonitoringPicRow {
  pic: string;
  supplierCount: number;
  targetPo: number;
  actualPo: number;
  pencapaianPoPct: number;
  totalKendala: number;
  avgServiceLevelPct: number;
  totalPoAmount: number;
  totalRoAmount: number;
}

export interface PoReportSupplierSummary {
  supplier: string;
  supplierId: string;
  pic: string;
  poCount: number;
  roCount: number;
  skuCount: number;
  poQty: number;
  roQty: number;
  returnQty: number;
  balanceQty: number;
  fillRateQtyPct: number;
  avgServiceLevelPct: number;
  totalPoAmount: number;
  totalRoAmount: number;
  balanceAmount: number;
  leadTimeJwp: number | null;
  avgActualLeadTimeDays: number | null;
  avgUnloadingMinutes: number | null;
}

// ==================== STORAGE KEYS & PERSISTENCE ====================

const IDB_KEYS = {
  jwp: 'inv_po_jwp_data_v1',
  po: 'inv_po_orders_data_v1',
  ro: 'inv_po_receive_data_v1',
  kendala: 'inv_po_kendala_notes_v1',
} as const;

const API_KEYS = {
  jwp: 'inv_po_jwp_data',
  po: 'inv_po_orders_data',
  ro: 'inv_po_receive_data',
  kendala: 'inv_po_kendala_notes',
} as const;

export const PO_SYNC_EVENT = 'mdmkt:po-data-updated';

let memJwp: JwpScheduleRow[] | null = null;
let memPo: PurchaseOrderLine[] | null = null;
let memRo: ReceiveOrderLine[] | null = null;
let memKendala: PoKendalaNotesMap | null = null;

function notifyPoDataUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(PO_SYNC_EVENT));
  }
}

export async function loadPurchaseOrderStore(): Promise<{
  jwp: JwpScheduleRow[];
  po: PurchaseOrderLine[];
  ro: ReceiveOrderLine[];
  kendala: PoKendalaNotesMap;
}> {
  // Prefer PostgreSQL when connected, fallback cleanly to IndexedDB
  if (isDbConnected()) {
    try {
      const [rJwp, rPo, rRo, rKen] = await Promise.all([
        apiFetch<{ data?: JwpScheduleRow[] }>(`/api/reports/config/${API_KEYS.jwp}`, { silent: true }),
        apiFetch<{ data?: PurchaseOrderLine[] }>(`/api/reports/config/${API_KEYS.po}`, { silent: true }),
        apiFetch<{ data?: ReceiveOrderLine[] }>(`/api/reports/config/${API_KEYS.ro}`, { silent: true }),
        apiFetch<{ data?: PoKendalaNotesMap }>(`/api/reports/config/${API_KEYS.kendala}`, { silent: true }),
      ]);

      const [iJwp, iPo, iRo, iKen] = await Promise.all([
        idbGet<JwpScheduleRow[]>(IDB_KEYS.jwp).catch(() => null),
        idbGet<PurchaseOrderLine[]>(IDB_KEYS.po).catch(() => null),
        idbGet<ReceiveOrderLine[]>(IDB_KEYS.ro).catch(() => null),
        idbGet<PoKendalaNotesMap>(IDB_KEYS.kendala).catch(() => null),
      ]);

      const jwp =
        rJwp.ok && Array.isArray(rJwp.data?.data) ? rJwp.data.data : Array.isArray(iJwp) ? iJwp : [];
      const po =
        rPo.ok && Array.isArray(rPo.data?.data) ? rPo.data.data : Array.isArray(iPo) ? iPo : [];
      const ro =
        rRo.ok && Array.isArray(rRo.data?.data) ? rRo.data.data : Array.isArray(iRo) ? iRo : [];
      const kendala =
        rKen.ok && rKen.data?.data && typeof rKen.data.data === 'object'
          ? rKen.data.data
          : iKen && typeof iKen === 'object'
            ? iKen
            : {};

      memJwp = jwp;
      memPo = po;
      memRo = ro;
      memKendala = kendala;

      void Promise.all([
        idbSet(IDB_KEYS.jwp, jwp).catch(() => {}),
        idbSet(IDB_KEYS.po, po).catch(() => {}),
        idbSet(IDB_KEYS.ro, ro).catch(() => {}),
        idbSet(IDB_KEYS.kendala, kendala).catch(() => {}),
      ]);

      return { jwp, po, ro, kendala };
    } catch {
      // fall through to IDB
    }
  }

  const [iJwp, iPo, iRo, iKen] = await Promise.all([
    idbGet<JwpScheduleRow[]>(IDB_KEYS.jwp).catch(() => null),
    idbGet<PurchaseOrderLine[]>(IDB_KEYS.po).catch(() => null),
    idbGet<ReceiveOrderLine[]>(IDB_KEYS.ro).catch(() => null),
    idbGet<PoKendalaNotesMap>(IDB_KEYS.kendala).catch(() => null),
  ]);
  const jwp = memJwp ?? (Array.isArray(iJwp) ? iJwp : []);
  const po = memPo ?? (Array.isArray(iPo) ? iPo : []);
  const ro = memRo ?? (Array.isArray(iRo) ? iRo : []);
  const kendala = memKendala ?? (iKen && typeof iKen === 'object' ? iKen : {});
  memJwp = jwp;
  memPo = po;
  memRo = ro;
  memKendala = kendala;
  return { jwp, po, ro, kendala };
}

export async function saveJwpRows(rows: JwpScheduleRow[]): Promise<void> {
  memJwp = rows;
  await idbSet(IDB_KEYS.jwp, rows).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEYS.jwp}`, {
      method: 'PUT',
      body: JSON.stringify({ data: rows }),
      silent: true,
    });
  }
  notifyPoDataUpdated();
}

export async function savePurchaseOrders(rows: PurchaseOrderLine[]): Promise<void> {
  memPo = rows;
  await idbSet(IDB_KEYS.po, rows).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEYS.po}`, {
      method: 'PUT',
      body: JSON.stringify({ data: rows }),
      silent: true,
    });
  }
  notifyPoDataUpdated();
}

export async function saveReceiveOrders(rows: ReceiveOrderLine[]): Promise<void> {
  memRo = rows;
  await idbSet(IDB_KEYS.ro, rows).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEYS.ro}`, {
      method: 'PUT',
      body: JSON.stringify({ data: rows }),
      silent: true,
    });
  }
  notifyPoDataUpdated();
}

export async function saveKendalaNotes(notes: PoKendalaNotesMap): Promise<void> {
  memKendala = notes;
  await idbSet(IDB_KEYS.kendala, notes).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEYS.kendala}`, {
      method: 'PUT',
      body: JSON.stringify({ data: notes }),
      silent: true,
    });
  }
  notifyPoDataUpdated();
}

// ==================== NORMALIZERS & NUMBER/DATE PARSERS ====================

export function normalizeSupplierName(raw: string): string {
  return String(raw || '')
    .toUpperCase()
    .replace(/\b(PT|CV|UD|PD|TBK|CO|LTD|INC)\b\.?/g, ' ')
    .replace(/[^A-Z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function suppliersMatch(aRaw: string, bRaw: string): boolean {
  const a = normalizeSupplierName(aRaw);
  const b = normalizeSupplierName(bRaw);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.length >= 6 && b.length >= 6 && (a.includes(b) || b.includes(a))) return true;
  return false;
}

export function parseIdNumber(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  let str = String(raw ?? '').trim();
  if (!str || str === '-' || str === '#N/A') return 0;
  str = str.replace(/[Rp%$\s]/gi, '');
  const hasComma = str.includes(',');
  const hasDot = str.includes('.');
  if (hasComma && hasDot) {
    // Indonesian: 46.700,00 -> remove dots, comma to dot; US: 46,700.00 -> remove commas
    if (str.lastIndexOf(',') > str.lastIndexOf('.')) {
      str = str.replace(/\./g, '').replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasComma) {
    // e.g. 300,00 or -0,31 or 100,00 -> decimal comma
    const parts = str.split(',');
    if (parts.length === 2 && parts[1].length <= 2) {
      str = `${parts[0]}.${parts[1]}`;
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasDot) {
    // e.g. 2.000 -> thousands dot if 3 digits after last dot and multiple groups
    const parts = str.split('.');
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3 && parts[0].length <= 3)) {
      str = str.replace(/\./g, '');
    }
  }
  const n = Number(str);
  return Number.isFinite(n) ? n : 0;
}

export function parseFlexibleDateToISO(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getFullYear();
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const d = String(raw.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 20000 && raw < 80000) {
    // Excel serial date
    const utcMs = Math.round((raw - 25569) * 86400 * 1000);
    const dt = new Date(utcMs);
    if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
  }
  const s = String(raw).trim();
  if (!s) return '';
  // ISO: YYYY-MM-DD
  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return `${isoMatch[1]}-${isoMatch[2].padStart(2, '0')}-${isoMatch[3].padStart(2, '0')}`;
  }
  // DD/MM/YYYY (optional time)
  const dmyMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    const y = Number(dmyMatch[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
    // Fallback MM/DD/YYYY if first segment <= 12 and second > 12
    if (d >= 1 && d <= 12 && m >= 1 && m <= 31) {
      return `${y}-${String(d).padStart(2, '0')}-${String(m).padStart(2, '0')}`;
    }
  }
  return '';
}

export function parseDmyTimestampMs(raw: string): number | null {
  const s = String(raw || '').trim();
  const m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return null;
  const dt = new Date(
    Number(m[3]),
    Number(m[2]) - 1,
    Number(m[1]),
    Number(m[4]),
    Number(m[5]),
    Number(m[6] || 0)
  );
  return Number.isNaN(dt.getTime()) ? null : dt.getTime();
}

function normalizeHeaderCell(raw: unknown): string {
  return String(raw ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function readSheetMatrix(file: File): Promise<unknown[][]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const buf = reader.result;
        const wb = XLSX.read(buf, { type: 'array', cellDates: false, raw: true });
        const firstSheet = wb.SheetNames[0];
        if (!firstSheet) {
          resolve([]);
          return;
        }
        const ws = wb.Sheets[firstSheet];
        const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
          header: 1,
          defval: '',
          raw: true,
        });
        resolve(rows);
      } catch (e) {
        reject(e);
      }
    };
    reader.onerror = () => reject(new Error('Gagal membaca file Excel/CSV'));
    reader.readAsArrayBuffer(file);
  });
}

function findColIndex(headers: string[], candidates: string[]): number {
  for (const cand of candidates) {
    const exact = headers.indexOf(cand);
    if (exact >= 0) return exact;
  }
  for (const cand of candidates) {
    const partial = headers.findIndex((h) => h.includes(cand));
    if (partial >= 0) return partial;
  }
  return -1;
}

// ==================== FILE 3 PARSER: JWP (JADWAL PO) ====================

export const DAY_NAME_ID_LIST = [
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
  'Minggu',
] as const;

export function normalizeDayNameId(raw: string): string {
  const s = String(raw || '').trim().toLowerCase();
  if (s.startsWith('sen') || s === 'mon' || s === 'monday') return 'Senin';
  if (s.startsWith('sel') || s === 'tue' || s === 'tuesday') return 'Selasa';
  if (s.startsWith('rab') || s === 'wed' || s === 'wednesday') return 'Rabu';
  if (s.startsWith('kam') || s === 'thu' || s === 'thursday') return 'Kamis';
  if (s.startsWith('jum') || s === 'fri' || s === 'friday') return 'Jumat';
  if (s.startsWith('sab') || s === 'sat' || s === 'saturday') return 'Sabtu';
  if (s.startsWith('min') || s.startsWith('ahad') || s === 'sun' || s === 'sunday') return 'Minggu';
  return String(raw || '').trim();
}

export function dayNameToJsWeekday(dayName: string): number {
  switch (normalizeDayNameId(dayName)) {
    case 'Minggu':
      return 0;
    case 'Senin':
      return 1;
    case 'Selasa':
      return 2;
    case 'Rabu':
      return 3;
    case 'Kamis':
      return 4;
    case 'Jumat':
      return 5;
    case 'Sabtu':
      return 6;
    default:
      return -1;
  }
}

const JWP_MONTH_TOKEN_MAP: Record<string, number> = {
  jan: 1, januari: 1, january: 1,
  feb: 2, februari: 2, february: 2,
  mar: 3, maret: 3, march: 3,
  apr: 4, april: 4,
  mei: 5, may: 5,
  jun: 6, juni: 6, june: 6,
  jul: 7, juli: 7, july: 7,
  agu: 8, ags: 8, agustus: 8, aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  okt: 10, oktober: 10, oct: 10, october: 10,
  nov: 11, november: 11,
  des: 12, desember: 12, dec: 12, december: 12,
};

function parseJwpRecapPeriodKey(text: string): string {
  const s = String(text || '').trim();
  if (!s) return '';
  // e.g. "Periode: Desember 2026 | ..."
  const mName = s.toLowerCase().match(
    /(januari|january|jan|februari|february|feb|maret|march|mar|april|apr|mei|may|juni|june|jun|juli|july|jul|agustus|august|agu|ags|aug|september|sept|sep|oktober|october|okt|oct|november|nov|desember|december|des|dec)[\s\-]+(20\d{2})/
  );
  if (mName && JWP_MONTH_TOKEN_MAP[mName[1]]) {
    return `${mName[2]}-${String(JWP_MONTH_TOKEN_MAP[mName[1]]).padStart(2, '0')}`;
  }
  const ym = s.match(/\b(20\d{2})[-/](0?[1-9]|1[0-2])\b/);
  if (ym) return `${ym[1]}-${String(Number(ym[2])).padStart(2, '0')}`;
  const compact = s.match(/\b(20\d{2})(0[1-9]|1[0-2])\b/);
  if (compact) return `${compact[1]}-${compact[2]}`;
  return '';
}

function formatExcelJamPo(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number' && raw > 0 && raw < 1) {
    const totalMinutes = Math.round(raw * 24 * 60);
    const hh = Math.floor(totalMinutes / 60) % 24;
    const mm = totalMinutes % 60;
    return `${hh}:${String(mm).padStart(2, '0')}`;
  }
  return String(raw).trim();
}

function isScheduledPoMarker(raw: unknown): boolean {
  if (raw === null || raw === undefined) return false;
  const s = String(raw).trim().toLowerCase();
  if (!s || s === '-' || s === '0' || s === 'false' || s === 'tidak' || s === 'no') return false;
  return true;
}

export async function parseJwpFile(file: File): Promise<{
  rows: JwpScheduleRow[];
  skipped: number;
  detectedPeriodKey?: string;
  format: 'classic' | 'monthly-recap';
}> {
  const matrix = await readSheetMatrix(file);
  if (matrix.length === 0) return { rows: [], skipped: 0, format: 'classic' };

  let detectedPeriodKey = '';
  let headerIdx = -1;
  let headers: string[] = [];
  for (let r = 0; r < Math.min(20, matrix.length); r++) {
    const rawRow = matrix[r] || [];
    const joined = rawRow.map((c) => String(c ?? '')).join(' ');
    if (!detectedPeriodKey) {
      const pk = parseJwpRecapPeriodKey(joined);
      if (pk) detectedPeriodKey = pk;
    }
    const normalized = rawRow.map(normalizeHeaderCell);
    const hasSupplier = normalized.some((h) => h.includes('supplier'));
    const hasHariPo = normalized.some(
      (h) => h.includes('hari po') || h === 'pic' || h.includes('pic staf') || h.includes('siklus')
    );
    if (hasSupplier && hasHariPo) {
      headerIdx = r;
      headers = normalized;
      break;
    }
  }
  if (headerIdx < 0) {
    throw new Error(
      'Header tabel JWP tidak ditemukan. Pastikan format adalah Master JWP (No, Supplier, PIC, Hari PO, ...) atau REKAP JADWAL PO BULANAN (No, Supplier, PIC Staf, Hari PO, Jam PO, Frek/bln, Siklus, tanggal 1–31).'
    );
  }

  // Detect 2-row calendar matrix header (REKAP JADWAL PO BULANAN: row headerIdx has Sen/Sel/Rab..., row headerIdx+1 has 1..31)
  const dayColMap: Array<{ colIdx: number; day: number }> = [];
  let dataStartRow = headerIdx + 1;

  const extractDayColsFromRow = (row: unknown[]): Array<{ colIdx: number; day: number }> => {
    const out: Array<{ colIdx: number; day: number }> = [];
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (cell === '' || cell === null || cell === undefined) continue;
      const num = typeof cell === 'number' ? cell : /^\d{1,2}$/.test(String(cell).trim()) ? Number(String(cell).trim()) : NaN;
      if (Number.isInteger(num) && num >= 1 && num <= 31) {
        out.push({ colIdx: c, day: num });
      }
    }
    return out;
  };

  const nextRow = matrix[headerIdx + 1] || [];
  const nextRowDayCols = extractDayColsFromRow(nextRow);
  const sameRowDayCols = extractDayColsFromRow(matrix[headerIdx] || []);

  if (nextRowDayCols.length >= 25) {
    dayColMap.push(...nextRowDayCols);
    dataStartRow = headerIdx + 2;
  } else if (sameRowDayCols.length >= 25) {
    dayColMap.push(...sameRowDayCols);
    dataStartRow = headerIdx + 1;
  }

  const isMonthlyRecap =
    dayColMap.length >= 25 ||
    headers.some((h) => h.includes('frek/bln') || h.includes('siklus') || h.includes('total target po'));

  if (isMonthlyRecap && !detectedPeriodKey) {
    detectedPeriodKey = parseJwpRecapPeriodKey(file.name) || getTodayLocalISO().slice(0, 7);
  }

  const idxNo = findColIndex(headers, ['no', 'no.']);
  const idxSupplier = findColIndex(headers, ['supplier', 'supplier name', 'nama supplier']);
  const idxPic = findColIndex(headers, ['pic staf', 'pic staff', 'pic', 'md', 'buyer']);
  const idxHariPo = findColIndex(headers, ['hari po', 'jadwal po', 'po day']);
  const idxJamPo = findColIndex(headers, ['jam po', 'waktu po', 'jam']);
  const idxFrek = findColIndex(headers, ['frek/bln', 'frek / bln', 'frekuensi']);
  const idxSiklus = findColIndex(headers, ['siklus', 'cycle']);
  const idxTotalTarget = findColIndex(headers, ['total target po', 'target po']);
  const idxHariKirim = findColIndex(headers, ['hari kirim', 'jadwal kirim', 'delivery day']);
  const idxLeadTime = findColIndex(headers, ['lead time', 'leadtime', 'lt']);
  const idxPeriode = findColIndex(headers, ['periode (minggu)', 'periode minggu', 'periode']);
  const idxMingguKe = findColIndex(headers, ['minggu ke-', 'minggu ke', 'week']);
  const idxKet = findColIndex(headers, ['keterangan', 'catatan', 'note']);

  const rows: JwpScheduleRow[] = [];
  let skipped = 0;

  for (let r = dataStartRow; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const supplier = String(idxSupplier >= 0 ? row[idxSupplier] ?? '' : '').trim();
    if (
      !supplier ||
      supplier.toLowerCase() === 'supplier' ||
      supplier.toLowerCase().startsWith('total') ||
      supplier.toLowerCase().startsWith('grand total')
    ) {
      skipped++;
      continue;
    }
    const noVal = idxNo >= 0 ? Math.round(parseIdNumber(row[idxNo])) : rows.length + 1;
    const pic = String(idxPic >= 0 ? row[idxPic] ?? '' : '').trim().toUpperCase() || '-';
    const hariPo = normalizeDayNameId(String(idxHariPo >= 0 ? row[idxHariPo] ?? '' : ''));
    const jamPo = idxJamPo >= 0 ? formatExcelJamPo(row[idxJamPo]) : '';
    const frekPerBulan =
      idxFrek >= 0 && String(row[idxFrek] ?? '').trim() !== ''
        ? Math.round(parseIdNumber(row[idxFrek]) * 100) / 100
        : undefined;
    const siklus = String(idxSiklus >= 0 ? row[idxSiklus] ?? '' : '').trim();

    let periodeMinggu = Math.max(
      1,
      Math.round(parseIdNumber(idxPeriode >= 0 ? row[idxPeriode] : 0)) || 0
    );
    let mingguKeRaw = String(idxMingguKe >= 0 ? row[idxMingguKe] ?? '' : '').trim();

    // Parse "tiap 1 mg (ke-1)", "tiap 8 mg (ke-3)", "tiap 12 mg (ke-8)", "tiap 4 mg (ke-4)"
    if (siklus) {
      const mSiklus = siklus.match(/tiap\s*(\d+)\s*mg(?:\s*\(ke-?(\d+)\))?/i);
      if (mSiklus) {
        if (!periodeMinggu) periodeMinggu = Math.max(1, Number(mSiklus[1]) || 4);
        if (!mingguKeRaw && mSiklus[2]) mingguKeRaw = mSiklus[2];
      }
    }
    if (!periodeMinggu) periodeMinggu = 4;
    if (!mingguKeRaw) mingguKeRaw = '1';

    const hariKirim = normalizeDayNameId(String(idxHariKirim >= 0 ? row[idxHariKirim] ?? '' : ''));
    const leadTime = Math.max(0, Math.round(parseIdNumber(idxLeadTime >= 0 ? row[idxLeadTime] : 0)));
    const keterangan =
      String(idxKet >= 0 ? row[idxKet] ?? '' : '').trim() ||
      (siklus ? `${siklus}${jamPo ? ` · Jam ${jamPo}` : ''}` : '');

    let scheduledDatesByMonth: Record<string, string[]> | undefined;
    let targetPoByMonth: Record<string, number> | undefined;

    if (isMonthlyRecap && detectedPeriodKey && dayColMap.length > 0) {
      const [yy, mm] = detectedPeriodKey.split('-').map(Number);
      const maxDay = new Date(Date.UTC(yy, mm, 0)).getUTCDate();
      const datesInMonth: string[] = [];
      for (const dc of dayColMap) {
        if (dc.day > maxDay) continue;
        if (isScheduledPoMarker(row[dc.colIdx])) {
          datesInMonth.push(
            `${detectedPeriodKey}-${String(dc.day).padStart(2, '0')}`
          );
        }
      }
      datesInMonth.sort();
      scheduledDatesByMonth = { [detectedPeriodKey]: datesInMonth };
      const parsedTarget =
        idxTotalTarget >= 0 && String(row[idxTotalTarget] ?? '').trim() !== ''
          ? Math.max(0, Math.round(parseIdNumber(row[idxTotalTarget])))
          : datesInMonth.length;
      targetPoByMonth = { [detectedPeriodKey]: parsedTarget };
    }

    const id = isMonthlyRecap
      ? `jwp::${normalizeSupplierName(supplier)}::${hariPo || 'ALL'}`
      : `jwp::${normalizeSupplierName(supplier)}::${hariPo}::${mingguKeRaw}::${noVal}`;

    rows.push({
      id,
      no: noVal || rows.length + 1,
      supplier,
      pic,
      hariPo,
      hariKirim,
      leadTime,
      periodeMinggu,
      mingguKe: mingguKeRaw,
      keterangan,
      ...(jamPo ? { jamPo } : {}),
      ...(frekPerBulan !== undefined ? { frekPerBulan } : {}),
      ...(siklus ? { siklus } : {}),
      ...(scheduledDatesByMonth ? { scheduledDatesByMonth } : {}),
      ...(targetPoByMonth ? { targetPoByMonth } : {}),
    });
  }

  return {
    rows,
    skipped,
    ...(detectedPeriodKey ? { detectedPeriodKey } : {}),
    format: isMonthlyRecap ? 'monthly-recap' : 'classic',
  };
}

// ==================== FILE 2 PARSER: PURCHASE ORDERS (PO) ====================

export async function parsePurchaseOrderFile(file: File): Promise<{
  rows: PurchaseOrderLine[];
  site: string;
  dateRangeText: string;
  skipped: number;
}> {
  const matrix = await readSheetMatrix(file);
  if (matrix.length === 0) return { rows: [], site: '', dateRangeText: '', skipped: 0 };

  let site = '';
  let dateRangeText = '';
  let headerIdx = -1;
  let headers: string[] = [];

  for (let r = 0; r < Math.min(20, matrix.length); r++) {
    const row = matrix[r] || [];
    const normalized = row.map(normalizeHeaderCell);
    const first = normalized[0] || '';
    if (first.startsWith('site')) {
      site = canonicalizeSiteName(
        String(row[1] ?? row.slice(1).find((c) => String(c ?? '').trim()) ?? '').trim()
      );
    } else if (first.startsWith('date range')) {
      dateRangeText = String(row[1] ?? row.slice(1).find((c) => String(c ?? '').trim()) ?? '').trim();
    }
    const hasOrderNo = normalized.some((h) => h === 'order no.' || h === 'order no' || h === 'po no');
    const hasItemCode = normalized.some((h) => h === 'item code' || h === 'sku');
    if (hasOrderNo && hasItemCode) {
      headerIdx = r;
      headers = normalized;
      break;
    }
  }

  if (headerIdx < 0) {
    throw new Error(
      'Header tabel PURCHASE ORDERS tidak ditemukan. Pastikan kolom mencakup: Date, Order No., Supplier ID, Supplier Name, Item Code, Item Name, Qty, RO Qty, Service Level (%), Total Amount, RO Amount.'
    );
  }

  const col = (cands: string[]) => findColIndex(headers, cands);
  const cTxCode = col(['transaction code']);
  const cDate = col(['date']);
  const cOrderNo = col(['order no.', 'order no', 'purchase order no.', 'po no']);
  const cSupId = col(['supplier id']);
  const cSupName = col(['supplier name', 'supplier']);
  const cPayCode = col(['pay code']);
  const cItemCode = col(['item code', 'sku']);
  const cItemName = col(['item name', 'product name']);
  const cBrand = col(['item brand', 'brand']);
  const cQty = col(['qty']);
  const cShipQty = col(['shipment qty']);
  const cRoQty = col(['ro qty']);
  const cRetQty = col(['return qty']);
  const cBalQty = col(['balance qty']);
  const cSlPct = col(['service level (%)', 'service level']);
  const cUom = col(['uom', 'base uom']);
  const cPrice = col(['price']);
  const cForex = col(['forex amount']);
  const cAmount = col(['amount']);
  const cTaxable = col(['taxable']);
  const cVat = col(['vat']);
  const cNonTax = col(['nontaxable']);
  const cTotalAmt = col(['total amount']);
  const cRoAmt = col(['ro amount']);
  const cBalAmt = col(['balance amount']);
  const cStatus = col(['status']);
  const cPostTime = col(['post time']);
  const cPostedBy = col(['posted by']);
  const cAuthTime = col(['authorize time']);
  const cAuthBy = col(['authorized by']);

  const dedup = new Map<string, PurchaseOrderLine>();
  let skipped = 0;

  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const orderNo = String(cOrderNo >= 0 ? row[cOrderNo] ?? '' : '').trim();
    const itemCode = String(cItemCode >= 0 ? row[cItemCode] ?? '' : '').trim();
    const dateISO = parseFlexibleDateToISO(cDate >= 0 ? row[cDate] : '');
    if (!orderNo || !dateISO) {
      skipped++;
      continue;
    }

    const qty = parseIdNumber(cQty >= 0 ? row[cQty] : 0);
    const roQty = parseIdNumber(cRoQty >= 0 ? row[cRoQty] : 0);
    const returnQty = parseIdNumber(cRetQty >= 0 ? row[cRetQty] : 0);
    const balanceQty =
      cBalQty >= 0 && String(row[cBalQty] ?? '').trim() !== ''
        ? parseIdNumber(row[cBalQty])
        : Math.max(0, qty - roQty);
    const slRaw = parseIdNumber(cSlPct >= 0 ? row[cSlPct] : 0);
    const serviceLevelPct =
      slRaw > 0 || (cSlPct >= 0 && String(row[cSlPct] ?? '').trim() !== '')
        ? slRaw
        : qty > 0
          ? (roQty / qty) * 100
          : 0;

    const id = `po::${orderNo}::${itemCode || r}::${dateISO}`;
    dedup.set(id, {
      id,
      transactionCode: String(cTxCode >= 0 ? row[cTxCode] ?? '' : '').trim(),
      dateISO,
      orderNo,
      supplierId: String(cSupId >= 0 ? row[cSupId] ?? '' : '').trim(),
      supplierName: String(cSupName >= 0 ? row[cSupName] ?? '' : '').trim(),
      payCode: String(cPayCode >= 0 ? row[cPayCode] ?? '' : '').trim(),
      itemCode,
      itemName: String(cItemName >= 0 ? row[cItemName] ?? '' : '').trim(),
      itemBrand: String(cBrand >= 0 ? row[cBrand] ?? '' : '').trim(),
      qty,
      shipmentQty: parseIdNumber(cShipQty >= 0 ? row[cShipQty] : 0),
      roQty,
      returnQty,
      balanceQty,
      serviceLevelPct,
      uom: String(cUom >= 0 ? row[cUom] ?? '' : '').trim(),
      price: parseIdNumber(cPrice >= 0 ? row[cPrice] : 0),
      forexAmount: parseIdNumber(cForex >= 0 ? row[cForex] : 0),
      amount: parseIdNumber(cAmount >= 0 ? row[cAmount] : 0),
      taxable: parseIdNumber(cTaxable >= 0 ? row[cTaxable] : 0),
      vat: parseIdNumber(cVat >= 0 ? row[cVat] : 0),
      nontaxable: parseIdNumber(cNonTax >= 0 ? row[cNonTax] : 0),
      totalAmount: parseIdNumber(cTotalAmt >= 0 ? row[cTotalAmt] : 0),
      roAmount: parseIdNumber(cRoAmt >= 0 ? row[cRoAmt] : 0),
      balanceAmount: parseIdNumber(cBalAmt >= 0 ? row[cBalAmt] : 0),
      status: String(cStatus >= 0 ? row[cStatus] ?? '' : '').trim() || 'Open',
      postTime: String(cPostTime >= 0 ? row[cPostTime] ?? '' : '').trim(),
      postedBy: String(cPostedBy >= 0 ? row[cPostedBy] ?? '' : '').trim(),
      authorizeTime: String(cAuthTime >= 0 ? row[cAuthTime] ?? '' : '').trim(),
      authorizedBy: String(cAuthBy >= 0 ? row[cAuthBy] ?? '' : '').trim(),
      site,
    });
  }

  return { rows: Array.from(dedup.values()), site, dateRangeText, skipped };
}

// ==================== FILE 1 PARSER: RECEIVE ORDERS (RO) ====================

export async function parseReceiveOrderFile(file: File): Promise<{
  rows: ReceiveOrderLine[];
  site: string;
  dateRangeText: string;
  skipped: number;
}> {
  const matrix = await readSheetMatrix(file);
  if (matrix.length === 0) return { rows: [], site: '', dateRangeText: '', skipped: 0 };

  let site = '';
  let dateRangeText = '';
  let headerIdx = -1;
  let headers: string[] = [];

  for (let r = 0; r < Math.min(20, matrix.length); r++) {
    const row = matrix[r] || [];
    const normalized = row.map(normalizeHeaderCell);
    const first = normalized[0] || '';
    if (first.startsWith('site')) {
      site = canonicalizeSiteName(
        String(row[1] ?? row.slice(1).find((c) => String(c ?? '').trim()) ?? '').trim()
      );
    } else if (first.startsWith('date range')) {
      dateRangeText = String(row[1] ?? row.slice(1).find((c) => String(c ?? '').trim()) ?? '').trim();
    }
    const hasRoNo = normalized.some((h) => h.includes('receive order no'));
    const hasPoNo = normalized.some((h) => h.includes('purchase order no'));
    if (hasRoNo && hasPoNo) {
      headerIdx = r;
      headers = normalized;
      break;
    }
  }

  if (headerIdx < 0) {
    throw new Error(
      'Header tabel RECEIVE ORDERS tidak ditemukan. Pastikan kolom mencakup: Date, Receive Order No., Purchase Order No., Supplier ID, Supplier Name, Item Code, Item Name, Qty, Status.'
    );
  }

  const col = (cands: string[]) => findColIndex(headers, cands);
  const cTxCode = col(['transaction code']);
  const cDate = col(['date']);
  const cRoNo = col(['receive order no.', 'receive order no']);
  const cPoNo = col(['purchase order no.', 'purchase order no']);
  const cDoNo = col(['delivery order no.', 'delivery order no']);
  const cSupId = col(['supplier id']);
  const cSupName = col(['supplier name', 'supplier']);
  const cItemCode = col(['item code', 'sku']);
  const cItemName = col(['item name', 'product name']);
  const cQty = col(['qty']);
  const cPackUom = col(['pack uom']);
  const cBaseQty = col(['base qty']);
  const cBaseUom = col(['base uom']);
  const cStatus = col(['status']);
  const cPostTime = col(['post time']);
  const cPostedBy = col(['posted by']);
  const cRnPostTime = col(['rn post time']);
  const cRnPostedBy = col(['rn posted by']);
  const cUnloadTime = col(['unloading time']);
  const cUnloadBy = col(['unloading by']);
  const cFinUnloadTime = col(['finish unloading time']);
  const cFinUnloadBy = col(['finish unloading by']);
  const cRnClosedTime = col(['rn closed time']);
  const cRnClosedBy = col(['rn closed by']);

  const dedup = new Map<string, ReceiveOrderLine>();
  let skipped = 0;

  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const receiveOrderNo = String(cRoNo >= 0 ? row[cRoNo] ?? '' : '').trim();
    const purchaseOrderNo = String(cPoNo >= 0 ? row[cPoNo] ?? '' : '').trim();
    const itemCode = String(cItemCode >= 0 ? row[cItemCode] ?? '' : '').trim();
    const dateISO = parseFlexibleDateToISO(cDate >= 0 ? row[cDate] : '');
    if (!receiveOrderNo || !dateISO) {
      skipped++;
      continue;
    }

    const id = `ro::${receiveOrderNo}::${purchaseOrderNo}::${itemCode || r}`;
    dedup.set(id, {
      id,
      transactionCode: String(cTxCode >= 0 ? row[cTxCode] ?? '' : '').trim(),
      dateISO,
      receiveOrderNo,
      purchaseOrderNo,
      deliveryOrderNo: String(cDoNo >= 0 ? row[cDoNo] ?? '' : '').trim(),
      supplierId: String(cSupId >= 0 ? row[cSupId] ?? '' : '').trim(),
      supplierName: String(cSupName >= 0 ? row[cSupName] ?? '' : '').trim(),
      itemCode,
      itemName: String(cItemName >= 0 ? row[cItemName] ?? '' : '').trim(),
      qty: parseIdNumber(cQty >= 0 ? row[cQty] : 0),
      packUom: String(cPackUom >= 0 ? row[cPackUom] ?? '' : '').trim(),
      baseQty: parseIdNumber(cBaseQty >= 0 ? row[cBaseQty] : 0),
      baseUom: String(cBaseUom >= 0 ? row[cBaseUom] ?? '' : '').trim(),
      status: String(cStatus >= 0 ? row[cStatus] ?? '' : '').trim() || 'Posted',
      postTime: String(cPostTime >= 0 ? row[cPostTime] ?? '' : '').trim(),
      postedBy: String(cPostedBy >= 0 ? row[cPostedBy] ?? '' : '').trim(),
      rnPostTime: String(cRnPostTime >= 0 ? row[cRnPostTime] ?? '' : '').trim(),
      rnPostedBy: String(cRnPostedBy >= 0 ? row[cRnPostedBy] ?? '' : '').trim(),
      unloadingTime: String(cUnloadTime >= 0 ? row[cUnloadTime] ?? '' : '').trim(),
      unloadingBy: String(cUnloadBy >= 0 ? row[cUnloadBy] ?? '' : '').trim(),
      finishUnloadingTime: String(cFinUnloadTime >= 0 ? row[cFinUnloadTime] ?? '' : '').trim(),
      finishUnloadingBy: String(cFinUnloadBy >= 0 ? row[cFinUnloadBy] ?? '' : '').trim(),
      rnClosedTime: String(cRnClosedTime >= 0 ? row[cRnClosedTime] ?? '' : '').trim(),
      rnClosedBy: String(cRnClosedBy >= 0 ? row[cRnClosedBy] ?? '' : '').trim(),
      site,
    });
  }

  return { rows: Array.from(dedup.values()), site, dateRangeText, skipped };
}

// ==================== JWP SCHEDULE ENGINE ====================

export function getTodayLocalISO(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getWeekOfMonth(dateISO: string): number {
  const day = Number(dateISO.slice(8, 10)) || 1;
  return Math.floor((day - 1) / 7) + 1;
}

export function addDaysISO(dateISO: string, delta: number): string {
  const [y, m, d] = dateISO.split('-').map(Number);
  if (!y || !m || !d) return dateISO;
  const dt = new Date(Date.UTC(y, m - 1, d + delta));
  return dt.toISOString().slice(0, 10);
}

export function diffDaysISO(startISO: string, endISO: string): number {
  const a = new Date(`${startISO}T00:00:00Z`).getTime();
  const b = new Date(`${endISO}T00:00:00Z`).getTime();
  if (Number.isNaN(a) || Number.isNaN(b)) return 0;
  return Math.round((b - a) / 86400000);
}

export function getMonthDateRange(year: number, month1Based: number): { startISO: string; endISO: string } {
  const lastDay = new Date(Date.UTC(year, month1Based, 0)).getUTCDate();
  const mm = String(month1Based).padStart(2, '0');
  return {
    startISO: `${year}-${mm}-01`,
    endISO: `${year}-${mm}-${String(lastDay).padStart(2, '0')}`,
  };
}

export function getWeekDateRangeContaining(dateISO: string): { startISO: string; endISO: string } {
  const [y, m, d] = dateISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  const dow = dt.getUTCDay(); // 0=Sun..6=Sat
  const offsetToMon = dow === 0 ? -6 : 1 - dow;
  const startISO = addDaysISO(dateISO, offsetToMon);
  const endISO = addDaysISO(startISO, 6);
  return { startISO, endISO };
}

/**
 * Determine which weeks of a month (1..5) a JWP rule applies to based on `periodeMinggu` & `mingguKe`.
 */
export function resolveActiveWeeksForJwp(periodeMinggu: number, mingguKeRaw: string): Set<number> {
  const explicitNums = Array.from(String(mingguKeRaw || '').matchAll(/\d+/g))
    .map((m) => Number(m[0]))
    .filter((n) => n >= 1 && n <= 5);

  const p = Math.max(1, Math.round(periodeMinggu || 4));
  if (p === 1) {
    return new Set([1, 2, 3, 4, 5]);
  }
  if (explicitNums.length > 1) {
    return new Set(explicitNums);
  }
  const anchor = explicitNums[0] ?? 1;
  const out = new Set<number>();
  if (p === 2) {
    for (let w = anchor; w <= 5; w += 2) out.add(w);
    if (anchor > 2) {
      for (let w = anchor - 2; w >= 1; w -= 2) out.add(w);
    }
    return out;
  }
  if (p === 3) {
    out.add(anchor);
    if (anchor + 3 <= 5) out.add(anchor + 3);
    return out;
  }
  // Periode 4 minggu (bulanan) -> jatuh pada minggu ke-N
  out.add(Math.min(5, Math.max(1, anchor)));
  return out;
}

export function generateJwpOccurrencesForRange(params: {
  jwpRows: JwpScheduleRow[];
  poLines: PurchaseOrderLine[];
  startISO: string;
  endISO: string;
  todayISO?: string;
}): JwpScheduledOccurrence[] {
  const { jwpRows, poLines, startISO, endISO } = params;
  const todayISO = params.todayISO || getTodayLocalISO();

  // Group unique PO headers per supplier
  interface PoHeaderInfo {
    orderNo: string;
    dateISO: string;
    supplierName: string;
    normSupplier: string;
    totalAmount: number;
  }
  const poHeadersMap = new Map<string, PoHeaderInfo>();
  for (let i = 0; i < poLines.length; i++) {
    const line = poLines[i];
    if (!line.orderNo || !line.dateISO) continue;
    const prev = poHeadersMap.get(line.orderNo);
    if (prev) {
      prev.totalAmount += line.totalAmount || 0;
    } else {
      poHeadersMap.set(line.orderNo, {
        orderNo: line.orderNo,
        dateISO: line.dateISO,
        supplierName: line.supplierName,
        normSupplier: normalizeSupplierName(line.supplierName),
        totalAmount: line.totalAmount || 0,
      });
    }
  }
  const allPoHeaders = Array.from(poHeadersMap.values());

  // Enumerate calendar dates in [startISO..endISO] (cap 366 days)
  const dates: Array<{ iso: string; dow: number; wom: number }> = [];
  let cur = startISO;
  let guard = 0;
  while (cur <= endISO && guard < 366) {
    const [y, m, d] = cur.split('-').map(Number);
    const dt = new Date(Date.UTC(y, m - 1, d));
    dates.push({ iso: cur, dow: dt.getUTCDay(), wom: getWeekOfMonth(cur) });
    cur = addDaysISO(cur, 1);
    guard++;
  }

  const results: JwpScheduledOccurrence[] = [];

  for (let i = 0; i < jwpRows.length; i++) {
    const rule = jwpRows[i];
    const targetDow = dayNameToJsWeekday(rule.hariPo);
    const activeWeeks = resolveActiveWeeksForJwp(rule.periodeMinggu, rule.mingguKe);
    const explicitByMonth = rule.scheduledDatesByMonth;

    for (let dIdx = 0; dIdx < dates.length; dIdx++) {
      const dayInfo = dates[dIdx];
      const ym = dayInfo.iso.slice(0, 7);

      // If this month was explicitly imported from REKAP JADWAL PO BULANAN, obey its exact ● dates (even if empty [])
      if (explicitByMonth && Object.prototype.hasOwnProperty.call(explicitByMonth, ym)) {
        const monthDates = explicitByMonth[ym];
        if (!monthDates || !monthDates.includes(dayInfo.iso)) continue;
      } else {
        if (targetDow < 0) continue;
        if (dayInfo.dow !== targetDow) continue;
        if (!activeWeeks.has(dayInfo.wom)) continue;
      }

      const scheduledDateISO = dayInfo.iso;
      const estDeliveryDateISO = addDaysISO(scheduledDateISO, rule.leadTime || 0);

      // Match POs for this supplier within [-3, +4] days around scheduled date (or same month if monthly)
      const windowStart = addDaysISO(scheduledDateISO, -3);
      const windowEnd =
        rule.periodeMinggu >= 4
          ? addDaysISO(scheduledDateISO, 6)
          : addDaysISO(scheduledDateISO, 3);

      const matched = allPoHeaders.filter(
        (po) =>
          po.dateISO >= windowStart &&
          po.dateISO <= windowEnd &&
          suppliersMatch(rule.supplier, po.supplierName)
      );

      let status: JwpOccurrenceStatus;
      let isLatePo = false;
      if (matched.length > 0) {
        status = 'Sudah PO';
        const earliestPoDate = matched.reduce((min, p) => (p.dateISO < min ? p.dateISO : min), matched[0].dateISO);
        isLatePo = earliestPoDate > scheduledDateISO;
      } else if (scheduledDateISO === todayISO) {
        status = 'Harus PO Hari Ini';
      } else if (scheduledDateISO < todayISO) {
        status = 'Terlewat / Belum PO';
      } else {
        status = 'Jadwal Mendatang';
      }

      results.push({
        occurrenceId: `${rule.id}::${scheduledDateISO}`,
        jwpRow: rule,
        scheduledDateISO,
        weekOfMonth: dayInfo.wom,
        estDeliveryDateISO,
        status,
        matchedPoNos: matched.map((m) => m.orderNo),
        matchedPoDateISO: matched[0]?.dateISO || '',
        matchedPoAmount: matched.reduce((s, m) => s + m.totalAmount, 0),
        isLatePo,
      });
    }
  }

  results.sort((a, b) => {
    if (a.scheduledDateISO !== b.scheduledDateISO) {
      return a.scheduledDateISO.localeCompare(b.scheduledDateISO);
    }
    return a.jwpRow.supplier.localeCompare(b.jwpRow.supplier, 'id');
  });

  return results;
}

// ==================== MONITORING ANALYTICS ====================

export function computePoMonitoring(params: {
  jwpRows: JwpScheduleRow[];
  poLines: PurchaseOrderLine[];
  roLines: ReceiveOrderLine[];
  kendalaNotes: PoKendalaNotesMap;
  periodKey: string; // YYYY-MM
  startISO: string;
  endISO: string;
  todayISO?: string;
}): {
  supplierRows: PoMonitoringSupplierRow[];
  picRows: PoMonitoringPicRow[];
  totals: {
    targetPo: number;
    actualPo: number;
    pencapaianPoPct: number;
    totalKendala: number;
    avgServiceLevelPct: number;
    totalPoAmount: number;
    totalRoAmount: number;
    totalRoDocs: number;
  };
} {
  const { jwpRows, poLines, roLines, kendalaNotes, periodKey, startISO, endISO } = params;
  const todayISO = params.todayISO || getTodayLocalISO();

  const scopedPo = poLines.filter((l) => l.dateISO >= startISO && l.dateISO <= endISO);
  const scopedRo = roLines.filter((l) => l.dateISO >= startISO && l.dateISO <= endISO);

  const occurrences = generateJwpOccurrencesForRange({
    jwpRows,
    poLines: scopedPo,
    startISO,
    endISO,
    todayISO,
  });

  // Group JWP occurrences by normalized supplier
  interface MonAcc {
    key: string;
    supplier: string;
    supplierId: string;
    pic: string;
    hariPo: string;
    leadTimeJwp: number;
    targetPo: number;
    missedCount: number;
    lateCount: number;
    poNoSet: Set<string>;
    roNoSet: Set<string>;
    poQty: number;
    roQty: number;
    returnQty: number;
    balanceQty: number;
    slSum: number;
    slCount: number;
    lowSlLines: number;
    balanceLines: number;
    returnLines: number;
    totalPoAmount: number;
    totalRoAmount: number;
  }

  const accMap = new Map<string, MonAcc>();
  const findOrCreateAcc = (supplierName: string, defaults?: Partial<MonAcc>): MonAcc => {
    const norm = normalizeSupplierName(supplierName);
    // Try fuzzy match against existing JWP supplier keys first
    for (const [k, existing] of accMap.entries()) {
      if (k === norm || suppliersMatch(existing.supplier, supplierName)) {
        return existing;
      }
    }
    const created: MonAcc = {
      key: norm || supplierName.toUpperCase(),
      supplier: supplierName,
      supplierId: defaults?.supplierId || '',
      pic: defaults?.pic || 'NON-JWP',
      hariPo: defaults?.hariPo || '-',
      leadTimeJwp: defaults?.leadTimeJwp || 0,
      targetPo: 0,
      missedCount: 0,
      lateCount: 0,
      poNoSet: new Set(),
      roNoSet: new Set(),
      poQty: 0,
      roQty: 0,
      returnQty: 0,
      balanceQty: 0,
      slSum: 0,
      slCount: 0,
      lowSlLines: 0,
      balanceLines: 0,
      returnLines: 0,
      totalPoAmount: 0,
      totalRoAmount: 0,
    };
    accMap.set(created.key, created);
    return created;
  };

  // Seed from JWP occurrences in this period
  occurrences.forEach((occ) => {
    const acc = findOrCreateAcc(occ.jwpRow.supplier, {
      pic: occ.jwpRow.pic,
      hariPo: occ.jwpRow.hariPo,
      leadTimeJwp: occ.jwpRow.leadTime,
    });
    acc.targetPo += 1;
    if (occ.status === 'Terlewat / Belum PO') acc.missedCount += 1;
    if (occ.isLatePo) acc.lateCount += 1;
  });

  // Also map PIC from full JWP list for non-scheduled POs if supplier exists in JWP
  const jwpPicLookup = new Map<string, JwpScheduleRow>();
  jwpRows.forEach((r) => jwpPicLookup.set(normalizeSupplierName(r.supplier), r));

  // Accumulate PO lines
  scopedPo.forEach((line) => {
    const norm = normalizeSupplierName(line.supplierName);
    const jwpHint = jwpPicLookup.get(norm);
    const acc = findOrCreateAcc(line.supplierName, {
      supplierId: line.supplierId,
      pic: jwpHint?.pic || 'NON-JWP',
      hariPo: jwpHint?.hariPo || '-',
      leadTimeJwp: jwpHint?.leadTime || 0,
    });
    if (!acc.supplierId && line.supplierId) acc.supplierId = line.supplierId;
    if (line.orderNo) acc.poNoSet.add(line.orderNo);
    acc.poQty += line.qty || 0;
    acc.roQty += line.roQty || 0;
    acc.returnQty += line.returnQty || 0;
    acc.balanceQty += line.balanceQty || 0;
    acc.totalPoAmount += line.totalAmount || 0;
    acc.totalRoAmount += line.roAmount || 0;
    acc.slSum += line.serviceLevelPct || 0;
    acc.slCount += 1;
    if ((line.serviceLevelPct || 0) < 99.9 && line.qty > 0) acc.lowSlLines += 1;
    if ((line.balanceQty || 0) > 0.001) acc.balanceLines += 1;
    if ((line.returnQty || 0) > 0.001) acc.returnLines += 1;
  });

  // Accumulate RO lines
  const allRoDocs = new Set<string>();
  scopedRo.forEach((ro) => {
    if (ro.receiveOrderNo) allRoDocs.add(ro.receiveOrderNo);
    const norm = normalizeSupplierName(ro.supplierName);
    const jwpHint = jwpPicLookup.get(norm);
    const acc = findOrCreateAcc(ro.supplierName, {
      supplierId: ro.supplierId,
      pic: jwpHint?.pic || 'NON-JWP',
      hariPo: jwpHint?.hariPo || '-',
      leadTimeJwp: jwpHint?.leadTime || 0,
    });
    if (!acc.supplierId && ro.supplierId) acc.supplierId = ro.supplierId;
    if (ro.receiveOrderNo) acc.roNoSet.add(ro.receiveOrderNo);
  });

  const supplierRows: PoMonitoringSupplierRow[] = [];
  accMap.forEach((acc) => {
    const actualPo = acc.poNoSet.size;
    const pencapaianPoPct =
      acc.targetPo > 0 ? (actualPo / acc.targetPo) * 100 : actualPo > 0 ? 100 : 0;
    const avgSl = acc.slCount > 0 ? acc.slSum / acc.slCount : actualPo > 0 ? 100 : 0;

    const kendalaDetails: string[] = [];
    let autoKendala = 0;
    if (acc.missedCount > 0) {
      autoKendala += acc.missedCount;
      kendalaDetails.push(`Belum PO (${acc.missedCount})`);
    }
    if (acc.lateCount > 0) {
      autoKendala += acc.lateCount;
      kendalaDetails.push(`PO Terlambat (${acc.lateCount})`);
    }
    if (acc.balanceLines > 0) {
      autoKendala += 1;
      kendalaDetails.push(`Balance Qty > 0 (${acc.balanceLines} item)`);
    }
    if (acc.returnLines > 0) {
      autoKendala += 1;
      kendalaDetails.push(`Retur (${acc.returnLines} item)`);
    }
    if (acc.lowSlLines > 0 && acc.balanceLines === 0) {
      autoKendala += 1;
      kendalaDetails.push(`SL < 100% (${acc.lowSlLines} item)`);
    }

    const noteKey = `${periodKey}::${acc.key}`;
    const manual = kendalaNotes[noteKey];
    const manualKendalaCount = Math.max(0, Number(manual?.extraKendalaCount) || 0);
    const manualNote = manual?.note || '';
    if (manualKendalaCount > 0) {
      kendalaDetails.push(`Kendala Manual (${manualKendalaCount})`);
    }

    const totalKendala = autoKendala + manualKendalaCount;
    const statusLabel: PoMonitoringSupplierRow['statusLabel'] =
      acc.targetPo === 0
        ? 'Di Luar JWP'
        : actualPo >= acc.targetPo
          ? 'Tercapai'
          : actualPo > 0
            ? 'Sebagian'
            : 'Belum PO';

    supplierRows.push({
      key: acc.key,
      supplier: acc.supplier,
      supplierId: acc.supplierId,
      pic: acc.pic,
      hariPo: acc.hariPo,
      leadTimeJwp: acc.leadTimeJwp,
      targetPo: acc.targetPo,
      actualPo,
      pencapaianPoPct,
      poNos: Array.from(acc.poNoSet).sort(),
      roCount: acc.roNoSet.size,
      poQty: acc.poQty,
      roQty: acc.roQty,
      returnQty: acc.returnQty,
      balanceQty: acc.balanceQty,
      serviceLevelPct: avgSl,
      totalPoAmount: acc.totalPoAmount,
      totalRoAmount: acc.totalRoAmount,
      autoKendalaCount: autoKendala,
      manualKendalaCount,
      totalKendala,
      kendalaDetails,
      manualNote,
      statusLabel,
    });
  });

  supplierRows.sort((a, b) => {
    if (b.totalKendala !== a.totalKendala) return b.totalKendala - a.totalKendala;
    if (b.targetPo !== a.targetPo) return b.targetPo - a.targetPo;
    return a.supplier.localeCompare(b.supplier, 'id');
  });

  // Group per PIC
  const picMap = new Map<
    string,
    {
      supplierCount: number;
      targetPo: number;
      actualPo: number;
      totalKendala: number;
      slSum: number;
      slCnt: number;
      totalPoAmount: number;
      totalRoAmount: number;
    }
  >();

  supplierRows.forEach((r) => {
    const p = picMap.get(r.pic) ?? {
      supplierCount: 0,
      targetPo: 0,
      actualPo: 0,
      totalKendala: 0,
      slSum: 0,
      slCnt: 0,
      totalPoAmount: 0,
      totalRoAmount: 0,
    };
    p.supplierCount += 1;
    p.targetPo += r.targetPo;
    p.actualPo += r.actualPo;
    p.totalKendala += r.totalKendala;
    if (r.actualPo > 0) {
      p.slSum += r.serviceLevelPct;
      p.slCnt += 1;
    }
    p.totalPoAmount += r.totalPoAmount;
    p.totalRoAmount += r.totalRoAmount;
    picMap.set(r.pic, p);
  });

  const picRows: PoMonitoringPicRow[] = Array.from(picMap.entries())
    .map(([pic, p]) => ({
      pic,
      supplierCount: p.supplierCount,
      targetPo: p.targetPo,
      actualPo: p.actualPo,
      pencapaianPoPct: p.targetPo > 0 ? (p.actualPo / p.targetPo) * 100 : p.actualPo > 0 ? 100 : 0,
      totalKendala: p.totalKendala,
      avgServiceLevelPct: p.slCnt > 0 ? p.slSum / p.slCnt : 0,
      totalPoAmount: p.totalPoAmount,
      totalRoAmount: p.totalRoAmount,
    }))
    .sort((a, b) => b.targetPo - a.targetPo || a.pic.localeCompare(b.pic, 'id'));

  const totTarget = supplierRows.reduce((s, r) => s + r.targetPo, 0);
  const totActual = supplierRows.reduce((s, r) => s + r.actualPo, 0);
  const totKendala = supplierRows.reduce((s, r) => s + r.totalKendala, 0);
  const totPoAmt = supplierRows.reduce((s, r) => s + r.totalPoAmount, 0);
  const totRoAmt = supplierRows.reduce((s, r) => s + r.totalRoAmount, 0);
  const slActiveRows = supplierRows.filter((r) => r.actualPo > 0);
  const avgSl =
    slActiveRows.length > 0
      ? slActiveRows.reduce((s, r) => s + r.serviceLevelPct, 0) / slActiveRows.length
      : 0;

  return {
    supplierRows,
    picRows,
    totals: {
      targetPo: totTarget,
      actualPo: totActual,
      pencapaianPoPct: totTarget > 0 ? (totActual / totTarget) * 100 : totActual > 0 ? 100 : 0,
      totalKendala: totKendala,
      avgServiceLevelPct: avgSl,
      totalPoAmount: totPoAmt,
      totalRoAmount: totRoAmt,
      totalRoDocs: allRoDocs.size,
    },
  };
}

// ==================== REPORT ANALYTICS (PO + RO + LEAD TIME + UNLOADING) ====================

export function computePoReportAnalytics(params: {
  jwpRows: JwpScheduleRow[];
  poLines: PurchaseOrderLine[];
  roLines: ReceiveOrderLine[];
  startISO: string;
  endISO: string;
}): {
  supplierSummaries: PoReportSupplierSummary[];
  scopedPoLines: PurchaseOrderLine[];
  scopedRoLines: ReceiveOrderLine[];
  kpis: {
    uniquePoCount: number;
    uniqueRoCount: number;
    totalPoAmount: number;
    totalRoAmount: number;
    balanceAmount: number;
    fillRateQtyPct: number;
    avgServiceLevelPct: number;
    avgActualLeadTimeDays: number | null;
    avgUnloadingMinutes: number | null;
  };
} {
  const { jwpRows, poLines, roLines, startISO, endISO } = params;
  const scopedPoLines = poLines.filter((l) => l.dateISO >= startISO && l.dateISO <= endISO);
  const scopedRoLines = roLines.filter((l) => l.dateISO >= startISO && l.dateISO <= endISO);

  // Map PO number -> PO dateISO (from ALL PO lines so ROs referencing previous-month PO still get exact lead time!)
  const poDateByNo = new Map<string, string>();
  poLines.forEach((l) => {
    if (l.orderNo && l.dateISO && !poDateByNo.has(l.orderNo)) {
      poDateByNo.set(l.orderNo, l.dateISO);
    }
  });

  const jwpBySup = new Map<string, JwpScheduleRow>();
  jwpRows.forEach((r) => jwpBySup.set(normalizeSupplierName(r.supplier), r));

  interface RepAcc {
    supplier: string;
    supplierId: string;
    pic: string;
    leadTimeJwp: number | null;
    poSet: Set<string>;
    roSet: Set<string>;
    skuSet: Set<string>;
    poQty: number;
    roQty: number;
    returnQty: number;
    balanceQty: number;
    slSum: number;
    slCnt: number;
    totalPoAmount: number;
    totalRoAmount: number;
    balanceAmount: number;
    ltDaysSum: number;
    ltDaysCnt: number;
    unloadMinSum: number;
    unloadMinCnt: number;
  }

  const map = new Map<string, RepAcc>();
  const getAcc = (supName: string, supId: string): RepAcc => {
    const norm = normalizeSupplierName(supName);
    let acc = map.get(norm);
    if (!acc) {
      const jwp = jwpBySup.get(norm);
      acc = {
        supplier: supName || '-',
        supplierId: supId || '',
        pic: jwp?.pic || '-',
        leadTimeJwp: jwp ? jwp.leadTime : null,
        poSet: new Set(),
        roSet: new Set(),
        skuSet: new Set(),
        poQty: 0,
        roQty: 0,
        returnQty: 0,
        balanceQty: 0,
        slSum: 0,
        slCnt: 0,
        totalPoAmount: 0,
        totalRoAmount: 0,
        balanceAmount: 0,
        ltDaysSum: 0,
        ltDaysCnt: 0,
        unloadMinSum: 0,
        unloadMinCnt: 0,
      };
      map.set(norm, acc);
    }
    if (!acc.supplierId && supId) acc.supplierId = supId;
    return acc;
  };

  const uniquePoSet = new Set<string>();
  let totPoQty = 0;
  let totRoQty = 0;
  let totPoAmt = 0;
  let totRoAmt = 0;
  let totBalAmt = 0;
  let totSlSum = 0;
  let totSlCnt = 0;

  scopedPoLines.forEach((l) => {
    const acc = getAcc(l.supplierName, l.supplierId);
    if (l.orderNo) {
      acc.poSet.add(l.orderNo);
      uniquePoSet.add(l.orderNo);
    }
    if (l.itemCode) acc.skuSet.add(l.itemCode);
    acc.poQty += l.qty || 0;
    acc.roQty += l.roQty || 0;
    acc.returnQty += l.returnQty || 0;
    acc.balanceQty += l.balanceQty || 0;
    acc.totalPoAmount += l.totalAmount || 0;
    acc.totalRoAmount += l.roAmount || 0;
    acc.balanceAmount += l.balanceAmount || 0;
    acc.slSum += l.serviceLevelPct || 0;
    acc.slCnt += 1;

    totPoQty += l.qty || 0;
    totRoQty += l.roQty || 0;
    totPoAmt += l.totalAmount || 0;
    totRoAmt += l.roAmount || 0;
    totBalAmt += l.balanceAmount || 0;
    totSlSum += l.serviceLevelPct || 0;
    totSlCnt += 1;
  });

  const uniqueRoSet = new Set<string>();
  let globalLtSum = 0;
  let globalLtCnt = 0;
  let globalUnloadSum = 0;
  let globalUnloadCnt = 0;
  const seenRoLeadTime = new Set<string>();

  scopedRoLines.forEach((r) => {
    const acc = getAcc(r.supplierName, r.supplierId);
    if (r.receiveOrderNo) {
      acc.roSet.add(r.receiveOrderNo);
      uniqueRoSet.add(r.receiveOrderNo);
    }
    if (r.itemCode) acc.skuSet.add(r.itemCode);

    // Lead time actual (RO Date - PO Date) once per RO+PO pair
    const pairKey = `${r.receiveOrderNo}::${r.purchaseOrderNo}`;
    if (!seenRoLeadTime.has(pairKey)) {
      seenRoLeadTime.add(pairKey);
      const poDate = poDateByNo.get(r.purchaseOrderNo);
      if (poDate && r.dateISO) {
        const diff = diffDaysISO(poDate, r.dateISO);
        if (diff >= 0 && diff <= 60) {
          acc.ltDaysSum += diff;
          acc.ltDaysCnt += 1;
          globalLtSum += diff;
          globalLtCnt += 1;
        }
      }
      const uStart = parseDmyTimestampMs(r.unloadingTime);
      const uEnd = parseDmyTimestampMs(r.finishUnloadingTime);
      if (uStart !== null && uEnd !== null && uEnd >= uStart) {
        const mins = (uEnd - uStart) / 60000;
        if (mins <= 720) {
          acc.unloadMinSum += mins;
          acc.unloadMinCnt += 1;
          globalUnloadSum += mins;
          globalUnloadCnt += 1;
        }
      }
    }
  });

  const supplierSummaries: PoReportSupplierSummary[] = Array.from(map.values())
    .map((a) => ({
      supplier: a.supplier,
      supplierId: a.supplierId,
      pic: a.pic,
      poCount: a.poSet.size,
      roCount: a.roSet.size,
      skuCount: a.skuSet.size,
      poQty: a.poQty,
      roQty: a.roQty,
      returnQty: a.returnQty,
      balanceQty: a.balanceQty,
      fillRateQtyPct: a.poQty > 0 ? (a.roQty / a.poQty) * 100 : 0,
      avgServiceLevelPct: a.slCnt > 0 ? a.slSum / a.slCnt : 0,
      totalPoAmount: a.totalPoAmount,
      totalRoAmount: a.totalRoAmount,
      balanceAmount: a.balanceAmount,
      leadTimeJwp: a.leadTimeJwp,
      avgActualLeadTimeDays: a.ltDaysCnt > 0 ? a.ltDaysSum / a.ltDaysCnt : null,
      avgUnloadingMinutes: a.unloadMinCnt > 0 ? a.unloadMinSum / a.unloadMinCnt : null,
    }))
    .sort((a, b) => b.totalPoAmount - a.totalPoAmount || a.supplier.localeCompare(b.supplier, 'id'));

  return {
    supplierSummaries,
    scopedPoLines,
    scopedRoLines,
    kpis: {
      uniquePoCount: uniquePoSet.size,
      uniqueRoCount: uniqueRoSet.size,
      totalPoAmount: totPoAmt,
      totalRoAmount: totRoAmt,
      balanceAmount: totBalAmt,
      fillRateQtyPct: totPoQty > 0 ? (totRoQty / totPoQty) * 100 : 0,
      avgServiceLevelPct: totSlCnt > 0 ? totSlSum / totSlCnt : 0,
      avgActualLeadTimeDays: globalLtCnt > 0 ? globalLtSum / globalLtCnt : null,
      avgUnloadingMinutes: globalUnloadCnt > 0 ? globalUnloadSum / globalUnloadCnt : null,
    },
  };
}

// ==================== EXCEL TEMPLATE & EXPORT HELPERS ====================

export function downloadJwpTemplateXlsx(): void {
  const rows = [
    {
      No: 1,
      Supplier: 'EL WAHA CO',
      PIC: 'DITO',
      'Hari PO': 'Selasa',
      'Hari Kirim': 'Jumat',
      'Lead Time': 3,
      'Periode (minggu)': 4,
      'Minggu ke-': 1,
      Keterangan: 'Opsi tambahan',
    },
    {
      No: 2,
      Supplier: 'PT PRAMBANAN KENCANA',
      PIC: 'DITO',
      'Hari PO': 'Rabu',
      'Hari Kirim': 'Sabtu',
      'Lead Time': 3,
      'Periode (minggu)': 2,
      'Minggu ke-': 1,
      Keterangan: 'Jadwal 2 mingguan (Minggu 1 & 3)',
    },
  ];
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'JWP_Jadwal_PO');
  XLSX.writeFile(wb, 'Template_JWP_Jadwal_PO.xlsx');
}

export function exportJsonToXlsx(rows: Record<string, unknown>[], sheetName: string, fileName: string): void {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  XLSX.writeFile(wb, fileName);
}
