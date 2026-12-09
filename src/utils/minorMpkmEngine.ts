import * as XLSX from 'xlsx';
import { Branch } from '../types/retail';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { normalizeItemCodeLoose } from './gmMetrics';
import { parseLocaleNumber, round2 } from './excelImport';

export interface MinorMpkmStoreParam {
  minor: number | null;
  mpkm: number | null;
  nPlus: number | null;
  leadTime: number | null;
  asq?: number | null;
}

export interface MinorMpkmItemRecord {
  itemCode: string;
  itemName: string;
  tag: string;
  baseUom?: string;
  asq: number | null;
  bySite: Record<string, MinorMpkmStoreParam>; // keyed by siteId (branch.id or custom site slug)
}

export interface MinorMpkmSiteColumn {
  siteId: string;
  siteName: string;
  shortLabel: string;
  branchId?: string;
}

export interface MinorMpkmPeriodData {
  periodKey: string; // YYYY-MM
  extraSites: MinorMpkmSiteColumn[];
  records: Record<string, MinorMpkmItemRecord>; // keyed by normalizeItemCodeLoose(itemCode)
  updatedAtISO: string;
  lastImportFileName?: string;
}

export type MinorMpkmStoreMap = Record<string, MinorMpkmPeriodData>;

const IDB_KEY = 'inv_minor_mpkm_store_v1';
const API_KEY = 'inv_minor_mpkm_store';
export const MINOR_MPKM_SYNC_EVENT = 'mdmkt:minor-mpkm-updated';

let memStore: MinorMpkmStoreMap | null = null;

function notifyUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(MINOR_MPKM_SYNC_EVENT));
  }
}

export async function loadMinorMpkmStore(): Promise<MinorMpkmStoreMap> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: MinorMpkmStoreMap }>(`/api/reports/config/${API_KEY}`, {
        silent: true,
      });
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        memStore = res.data.data;
        void idbSet(IDB_KEY, memStore).catch(() => {});
        return memStore;
      }
    } catch {
      // fall through to IDB
    }
  }
  const cached = await idbGet<MinorMpkmStoreMap>(IDB_KEY).catch(() => null);
  const resolved = memStore ?? (cached && typeof cached === 'object' ? cached : {});
  memStore = resolved;
  return resolved;
}

export async function saveMinorMpkmStore(store: MinorMpkmStoreMap): Promise<void> {
  memStore = store;
  await idbSet(IDB_KEY, store).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: store }),
      silent: true,
    });
  }
  notifyUpdated();
}

export function normalizeSiteKey(raw: string): string {
  return String(raw || '')
    .toLowerCase()
    .replace(/\b(outlet|cabang|toko|store|pt|cv|ud)\b\.?/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function makeCustomSiteId(siteName: string): string {
  const slug = String(siteName || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 48);
  return `site::${slug || 'default'}`;
}

export function makeShortSiteLabel(siteName: string): string {
  const clean = String(siteName || '').trim();
  if (!clean) return 'Site';
  const stripped = clean
    .replace(/^outlet\s+/i, '')
    .replace(/^cabang\s+/i, '')
    .replace(/^toko\s+/i, '')
    .replace(/^pt\.?\s+/i, '')
    .trim();
  if (stripped.length <= 16) return stripped;
  const words = stripped.split(/\s+/);
  if (words.length >= 2) {
    const abbr = words.map((w) => w.slice(0, 4)).join(' ');
    if (abbr.length <= 18) return abbr;
  }
  return `${stripped.slice(0, 15)}…`;
}

export function matchSiteToBranch(siteName: string, branches: Branch[]): Branch | null {
  const norm = normalizeSiteKey(siteName);
  if (!norm) return null;
  for (const b of branches) {
    const bn = normalizeSiteKey(b.name);
    const bc = normalizeSiteKey(b.code);
    if (bn && (bn === norm || bn.includes(norm) || norm.includes(bn))) return b;
    if (bc && (bc === norm || norm.includes(bc))) return b;
  }
  return null;
}

export interface ParsedMaxQtyRow {
  itemCode: string;
  itemName: string;
  tag: string;
  baseUom: string;
  minor: number | null;
  mpkm: number | null;
  nPlus: number | null;
  leadTime: number | null;
  asq: number | null;
  stockQty?: number | null;
  status?: string;
  // Optional multi-store map when importing custom wide template
  bySiteName?: Record<string, MinorMpkmStoreParam>;
}

export interface ParsedMaxQtyFileResult {
  fileName: string;
  format: 'max-qty-determination' | 'price-list-report' | 'multi-store-template';
  siteName: string;
  systemName: string;
  periodKey: string; // YYYY-MM or ''
  rows: ParsedMaxQtyRow[];
  detectedSites: string[];
}

function normalizeHeader(cell: unknown): string {
  return String(cell ?? '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function parsePeriodToYYYYMM(raw: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s || s === '-') return '';
  // YYYYMM e.g. "202612"
  const compact = s.match(/^(20\d{2})(0[1-9]|1[0-2])$/);
  if (compact) return `${compact[1]}-${compact[2]}`;
  // YYYY-MM or YYYY/MM
  const ym = s.match(/^(20\d{2})[-/](0?[1-9]|1[0-2])$/);
  if (ym) return `${ym[1]}-${String(Number(ym[2])).padStart(2, '0')}`;
  // MM/YYYY or MM-YYYY
  const my = s.match(/^(0?[1-9]|1[0-2])[-/](20\d{2})$/);
  if (my) return `${my[2]}-${String(Number(my[1])).padStart(2, '0')}`;
  // DD/MM/YYYY
  const dmy = s.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](20\d{2})/);
  if (dmy) {
    const mo = Number(dmy[2]);
    if (mo >= 1 && mo <= 12) return `${dmy[3]}-${String(mo).padStart(2, '0')}`;
  }
  // Month name + Year e.g. "Desember 2026"
  const MONTHS: Record<string, string> = {
    jan: '01', januari: '01', january: '01',
    feb: '02', februari: '02', february: '02',
    mar: '03', maret: '03', march: '03',
    apr: '04', april: '04',
    mei: '05', may: '05',
    jun: '06', juni: '06', june: '06',
    jul: '07', juli: '07', july: '07',
    agu: '08', ags: '08', agustus: '08', aug: '08', august: '08',
    sep: '09', sept: '09', september: '09',
    okt: '10', oktober: '10', oct: '10', october: '10',
    nov: '11', november: '11',
    des: '12', desember: '12', dec: '12', december: '12',
  };
  const mName = s.toLowerCase().match(/([a-z]+)[\s\-]+(20\d{2})/);
  if (mName && MONTHS[mName[1]]) {
    return `${mName[2]}-${MONTHS[mName[1]]}`;
  }
  return '';
}

function readOptionalNum(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  const s = String(raw).trim();
  if (!s || s === '-' || s === '#N/A') return null;
  const n = parseLocaleNumber(raw);
  return Number.isFinite(n) ? round2(n) : null;
}

function readSheetMatrix(file: File): Promise<unknown[][]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: 'array', cellDates: false });
        const ws = wb.Sheets[wb.SheetNames[0]];
        if (!ws) {
          resolve([]);
          return;
        }
        const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
          header: 1,
          defval: '',
          raw: true,
        });
        resolve(rows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Gagal membaca file Excel/CSV.'));
    reader.readAsArrayBuffer(file);
  });
}

export async function parseMaxQtyDeterminationFile(file: File): Promise<ParsedMaxQtyFileResult> {
  const matrix = await readSheetMatrix(file);
  if (matrix.length === 0) {
    throw new Error('File kosong atau tidak dapat dibaca.');
  }

  let siteName = '';
  let systemName = '';
  let periodKey = '';
  let headerIdx = -1;
  let headers: string[] = [];
  let rawHeaders: string[] = [];

  const getRightValue = (row: unknown[], colIdx: number): string => {
    const cell = String(row[colIdx] ?? '').trim();
    const colon = cell.indexOf(':');
    if (colon >= 0) {
      const after = cell.slice(colon + 1).trim();
      if (after && after !== '-') return after;
    }
    for (let c = colIdx + 1; c < Math.min(row.length, colIdx + 5); c++) {
      const val = String(row[c] ?? '').trim();
      if (val && !/^(system|site|period|periode|export date)\s*:?$/i.test(val)) {
        return val;
      }
    }
    return '';
  };

  for (let r = 0; r < Math.min(20, matrix.length); r++) {
    const row = matrix[r] ?? [];
    const normRow = row.map(normalizeHeader);

    const hasItemCode = normRow.some((h) => h === 'item code' || h === 'sku' || h === 'kode item');
    const hasItemName = normRow.some((h) => h === 'item name' || h === 'nama produk' || h === 'product name');
    const hasParam = normRow.some(
      (h) =>
        h.includes('mqd') ||
        h.includes('min order') ||
        h.includes('minor') ||
        h.includes('mpkm') ||
        h.includes('lead time') ||
        h === 'n+'
    );

    if ((hasItemCode || hasItemName) && hasParam) {
      headerIdx = r;
      headers = normRow;
      rawHeaders = row.map((c) => String(c ?? '').trim());
      break;
    }

    // Scan metadata pairs on rows above header (supports multiple pairs on the same row, e.g., System: Finished Goods | Site: PT. Usaha Utama Bersaudara)
    for (let c = 0; c < Math.min(row.length, 10); c++) {
      const cell = String(row[c] ?? '').trim();
      if (!cell) continue;
      if (/^site\s*:?/i.test(cell)) {
        const v = getRightValue(row, c);
        if (v && v !== '-') siteName = v;
      } else if (/^system\s*:?/i.test(cell)) {
        const v = getRightValue(row, c);
        if (v && v !== '-') systemName = v;
      } else if (/^(period|periode)\s*:?/i.test(cell)) {
        const v = getRightValue(row, c);
        const pk = parsePeriodToYYYYMM(v);
        if (pk) periodKey = pk;
      } else if (/^export\s*date\s*:?/i.test(cell) && !periodKey) {
        const v = getRightValue(row, c);
        const pk = parsePeriodToYYYYMM(v);
        if (pk) periodKey = pk;
      }
    }
  }

  if (headerIdx < 0) {
    throw new Error(
      'Header tabel MAX QTY DETERMINATION / Minor-MPKM tidak ditemukan. Pastikan terdapat kolom Item Code, Item Name, MQD Man / MPKM, dan Min Order Man / Minor.'
    );
  }

  const findExactOrPartial = (cands: string[]): number => {
    for (const c of cands) {
      const i = headers.indexOf(c);
      if (i >= 0) return i;
    }
    for (const c of cands) {
      const i = headers.findIndex((h) => h.includes(c));
      if (i >= 0) return i;
    }
    return -1;
  };

  const idxCode = findExactOrPartial(['item code', 'sku', 'kode item', 'itemcode']);
  const idxName = findExactOrPartial(['item name', 'nama produk', 'product name', 'nama item']);
  const idxTag = findExactOrPartial(['item tag', 'tag']);
  const idxUom = findExactOrPartial(['base uom', 'uom', 'satuan']);
  const idxAsq = findExactOrPartial(['avg sales', 'asq', 'avg sales qty']);

  // Check if this is a multi-store wide template (e.g., "Minor - Outlet A", "MPKM - Outlet A", "N+ - Outlet A", "Lead Time - Outlet A")
  const wideCols: Array<{
    colIdx: number;
    metric: 'minor' | 'mpkm' | 'nPlus' | 'leadTime';
    site: string;
  }> = [];

  rawHeaders.forEach((rawH, idx) => {
    if (idx === idxCode || idx === idxName || idx === idxTag || idx === idxUom || idx === idxAsq) return;
    const m = rawH.match(/^(minor|mpkm|mqd\s*man|n\+|lead\s*time)\s*[-:|]\s*(.+)$/i);
    if (m) {
      const keyRaw = m[1].toLowerCase().replace(/\s+/g, '');
      const site = m[2].trim();
      const metric: 'minor' | 'mpkm' | 'nPlus' | 'leadTime' =
        keyRaw === 'minor'
          ? 'minor'
          : keyRaw === 'n+'
            ? 'nPlus'
            : keyRaw.startsWith('lead')
              ? 'leadTime'
              : 'mpkm';
      wideCols.push({ colIdx: idx, metric, site });
    }
  });

  if (wideCols.length >= 2) {
    const siteOrder = Array.from(new Set(wideCols.map((w) => w.site)));
    const rows: ParsedMaxQtyRow[] = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] ?? [];
      const rawCode = String(idxCode >= 0 ? row[idxCode] ?? '' : '').trim();
      const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
      const itemName = String(idxName >= 0 ? row[idxName] ?? '' : '').trim();
      if (!itemCode && !itemName) continue;
      if (itemCode.toLowerCase().startsWith('total')) continue;

      const bySiteName: Record<string, MinorMpkmStoreParam> = {};
      for (const wc of wideCols) {
        const v = readOptionalNum(row[wc.colIdx]);
        if (v === null) continue;
        if (!bySiteName[wc.site]) {
          bySiteName[wc.site] = { minor: null, mpkm: null, nPlus: null, leadTime: null };
        }
        bySiteName[wc.site][wc.metric] = v;
      }

      rows.push({
        itemCode: itemCode || itemName,
        itemName: itemName || itemCode,
        tag: String(idxTag >= 0 ? row[idxTag] ?? '' : '').trim().toUpperCase(),
        baseUom: String(idxUom >= 0 ? row[idxUom] ?? '' : '').trim(),
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
        asq: idxAsq >= 0 ? readOptionalNum(row[idxAsq]) : null,
        bySiteName,
      });
    }

    return {
      fileName: file.name,
      format: 'multi-store-template',
      siteName: siteOrder.join(', '),
      systemName,
      periodKey,
      rows,
      detectedSites: siteOrder,
    };
  }

  // Standard single-site ERP report: MAX QTY DETERMINATION or PRICE LIST REPORT
  const idxMqdMan = findExactOrPartial(['mqd man', 'mpkm']);
  const idxMqdGen = findExactOrPartial(['mqd gen', 'pkm']);
  const idxMinOrderMan = findExactOrPartial(['min order man', 'minor']);
  const idxMinOrderGen = findExactOrPartial(['min order gen']);
  const idxMinDisplay = findExactOrPartial(['min display']);
  const idxNPlus = findExactOrPartial(['n+', 'n plus', 'nplus']);
  const idxLeadTime = findExactOrPartial(['lead time', 'leadtime', 'lt']);
  const idxStockQty = findExactOrPartial(['stock qty', 'stok']);
  const idxStatus = findExactOrPartial(['status']);

  // Also detect site suffix inside headers like "Minor Outlet Gayungsari" or "MQD Man Outlet Gayungsari"
  if (!siteName) {
    for (const rawH of rawHeaders) {
      const m = rawH.match(/^(?:minor|mqd\s*man)\s+(.+)$/i);
      if (m && m[1].trim()) {
        siteName = m[1].trim();
        break;
      }
    }
  }

  const isPriceList = headers.some((h) => h.startsWith('cogs') || h.startsWith('unit price'));

  const rows: ParsedMaxQtyRow[] = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const rawCode = String(idxCode >= 0 ? row[idxCode] ?? '' : '').trim();
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    const itemName = String(idxName >= 0 ? row[idxName] ?? '' : '').trim();
    if (!itemCode && !itemName) continue;
    const lowerCode = itemCode.toLowerCase();
    if (lowerCode === 'item code' || lowerCode === 'sku' || lowerCode.startsWith('total')) continue;

    const mqdMan = idxMqdMan >= 0 ? readOptionalNum(row[idxMqdMan]) : null;
    const mqdGen = idxMqdGen >= 0 ? readOptionalNum(row[idxMqdGen]) : null;
    const minOrderMan = idxMinOrderMan >= 0 ? readOptionalNum(row[idxMinOrderMan]) : null;
    const minOrderGen = idxMinOrderGen >= 0 ? readOptionalNum(row[idxMinOrderGen]) : null;
    const minDisplay = idxMinDisplay >= 0 ? readOptionalNum(row[idxMinDisplay]) : null;

    const mpkm = mqdMan !== null ? mqdMan : mqdGen;
    const minor =
      minOrderMan !== null
        ? minOrderMan
        : minOrderGen !== null && minOrderGen > 0
          ? minOrderGen
          : minDisplay;

    rows.push({
      itemCode: itemCode || itemName,
      itemName: itemName || itemCode,
      tag: String(idxTag >= 0 ? row[idxTag] ?? '' : '').trim().toUpperCase(),
      baseUom: String(idxUom >= 0 ? row[idxUom] ?? '' : '').trim(),
      minor,
      mpkm,
      nPlus: idxNPlus >= 0 ? readOptionalNum(row[idxNPlus]) : null,
      leadTime: idxLeadTime >= 0 ? readOptionalNum(row[idxLeadTime]) : null,
      asq: idxAsq >= 0 ? readOptionalNum(row[idxAsq]) : null,
      stockQty: idxStockQty >= 0 ? readOptionalNum(row[idxStockQty]) : null,
      status: idxStatus >= 0 ? String(row[idxStatus] ?? '').trim() : undefined,
    });
  }

  return {
    fileName: file.name,
    format: isPriceList ? 'price-list-report' : 'max-qty-determination',
    siteName: siteName || file.name.replace(/\.[^.]+$/, ''),
    systemName,
    periodKey,
    rows,
    detectedSites: siteName ? [siteName] : [],
  };
}

export function downloadMinorMpkmTemplateXlsx(branches: Branch[]): void {
  const sampleBranches = branches.slice(0, 3);
  const headers: string[] = ['Item Code', 'Item Name', 'Item Tag', 'ASQ'];
  for (const b of sampleBranches) headers.push(`Minor - ${b.name}`);
  for (const b of sampleBranches) headers.push(`MPKM - ${b.name}`);
  for (const b of sampleBranches) headers.push(`N+ - ${b.name}`);
  for (const b of sampleBranches) headers.push(`Lead Time - ${b.name}`);

  const row1: Array<string | number> = ['1006100', 'PAK GONDO ABON SAPI 100GR', 'B', 1.5];
  sampleBranches.forEach(() => row1.push(5));
  sampleBranches.forEach(() => row1.push(12));
  sampleBranches.forEach(() => row1.push(0));
  sampleBranches.forEach(() => row1.push(7));

  const ws = XLSX.utils.aoa_to_sheet([headers, row1]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Minor_MPKM');
  XLSX.writeFile(wb, 'Template_Minor_MPKM_Per_Toko.xlsx');
}

export function buildEmptyPeriodData(periodKey: string): MinorMpkmPeriodData {
  return {
    periodKey,
    extraSites: [],
    records: {},
    updatedAtISO: new Date().toISOString(),
  };
}

export function resolveRecordKey(itemCode: string): string {
  return normalizeItemCodeLoose(itemCode) || String(itemCode || '').trim().toLowerCase();
}
