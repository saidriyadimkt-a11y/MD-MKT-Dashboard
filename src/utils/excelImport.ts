import * as XLSX from 'xlsx';
import {
  Branch,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  ItemTarget,
  Product,
  SalesTarget,
  Transaction,
  TransactionItem,
} from '../types/retail';
import {
  TagProductRule,
  buildMasterTagItemIndex,
  getCanonicalTagForRoleGroup,
  normalizeRoleCategoryGroupName,
  normalizeTagCode,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from './tagProductRules';
import { canonicalizeSiteName } from './branchFilter';

/**
 * Round numeric decimals to maximum 2 decimal places to shrink stored payload size.
 */
export function round2(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Math.round((val + Number.EPSILON) * 100) / 100;
}

/**
 * Parse numbers that might be in Indonesian format ("109.909,91" or "122.000,00")
 * or standard English format ("109909.91") or raw Excel number.
 */
export function parseLocaleNumber(raw: unknown): number {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : 0;
  }
  if (raw === null || raw === undefined) return 0;
  let str = String(raw).trim();
  if (!str || str === '-') return 0;

  let isNegative = false;
  if (/^\(.*\)$/.test(str)) {
    isNegative = true;
    str = str.slice(1, -1).trim();
  }

  // Strip currency prefix and percentage sign
  str = str.replace(/rp/gi, '').replace(/%/g, '').trim();
  if (str.startsWith('-')) {
    isNegative = !isNegative;
    str = str.slice(1).trim();
  }
  if (!str || str === '-') return 0;

  // Detect Indonesian format: e.g. "109.909,91" or "122.000,00" or "225.225"
  const hasComma = str.includes(',');
  const hasDot = str.includes('.');

  if (hasComma && hasDot) {
    const lastComma = str.lastIndexOf(',');
    const lastDot = str.lastIndexOf('.');
    if (lastComma > lastDot) {
      // Indonesian: dot is thousand sep, comma is decimal
      str = str.replace(/\./g, '').replace(',', '.');
    } else {
      // US: comma is thousand sep, dot is decimal
      str = str.replace(/,/g, '');
    }
  } else if (hasComma && !hasDot) {
    // Check if comma looks like decimal (1, 2, or 4+ digits after comma) vs 3-digit thousand sep
    const parts = str.split(',');
    if (parts.length === 2 && parts[1].length !== 3) {
      str = str.replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasDot && !hasComma) {
    // Indonesian thousand separator has 1–3 digits before the first dot (e.g. "46.800", "225.225", "1.225.000").
    // Avoid stripping the decimal point on US/ERP floats with 4+ integer digits & 3 decimals (e.g. "109909.909").
    const dotParts = str.split('.');
    if (
      dotParts.length > 2 ||
      (dotParts.length === 2 && dotParts[1].length === 3 && dotParts[0].length >= 1 && dotParts[0].length <= 3)
    ) {
      str = str.replace(/\./g, '');
    }
  }

  const parsed = Number(str);
  if (!Number.isFinite(parsed)) return 0;
  return isNegative ? -parsed : parsed;
}

const MONTH_TOKEN_MAP: Record<string, number> = {
  jan: 1, januari: 1, january: 1,
  feb: 2, februari: 2, february: 2,
  mar: 3, maret: 3, march: 3,
  apr: 4, april: 4,
  may: 5, mei: 5,
  jun: 6, juni: 6, june: 6,
  jul: 7, juli: 7, july: 7,
  aug: 8, agu: 8, ags: 8, agustus: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, okt: 10, oktober: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, des: 12, desember: 12, december: 12,
};

function formatValidUTCDateISO(year: number, month: number, day: number): string {
  if (year < 2000 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return '';
  const dt = new Date(Date.UTC(year, month - 1, day));
  if (
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() + 1 !== month ||
    dt.getUTCDate() !== day
  ) {
    return '';
  }
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

/**
 * Parse Excel serial numbers, JS Date instances, ISO dates, DD/MM/YYYY, DD-MM-YY,
 * and month-name dates (EN/ID), with optional time suffixes, into YYYY-MM-DD (or '').
 */
export function parseAnyDateISO(raw: unknown): string {
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return formatValidUTCDateISO(raw.getFullYear(), raw.getMonth() + 1, raw.getDate());
  }

  if (typeof raw === 'number' && raw > 20000 && raw < 90000) {
    const utcDays = Math.floor(raw - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (Number.isNaN(dt.getTime())) return '';
    return dt.toISOString().slice(0, 10);
  }

  let str = String(raw ?? '').trim();
  if (!str) return '';

  // Strip trailing time component if attached (e.g. "01/11/2026 14:30:00" or "2026-11-01T00:00:00Z")
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}[T\s]/.test(str)) {
    str = str.split(/[T\s]/)[0];
  } else if (/^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}\s+\d{1,2}:\d{2}/.test(str)) {
    str = str.split(/\s+/)[0];
  }

  // Reject summary/group label strings that contain "items" or "total" unless specifically extracted elsewhere
  const lower = str.toLowerCase();
  if (lower.includes('items') || lower.startsWith('total') || lower.startsWith('grand total')) {
    return '';
  }

  // YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (isoMatch) {
    return formatValidUTCDateISO(Number(isoMatch[1]), Number(isoMatch[2]), Number(isoMatch[3]));
  }

  // DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, or 2-digit year DD/MM/YY
  const dmyMatch = str.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$/);
  if (dmyMatch) {
    const p1 = Number(dmyMatch[1]);
    const p2 = Number(dmyMatch[2]);
    let yyyy = Number(dmyMatch[3]);
    if (yyyy < 100) yyyy += 2000;
    // Standard Indonesian DD/MM/YYYY, swap only if p2 > 12 (US MM/DD/YYYY)
    if (p2 > 12 && p1 <= 12) {
      return formatValidUTCDateISO(yyyy, p1, p2);
    }
    return formatValidUTCDateISO(yyyy, p2, p1);
  }

  // DD MMM YYYY / DD-MMM-YY / DD MMM, YYYY (EN or ID month names)
  const dMonYMatch = str.match(/^(\d{1,2})[\s/\-.]+([a-zA-Z]+)[\s/\-.,]+(\d{2,4})(?:\s+\d{1,2}:\d{2}.*)?$/);
  if (dMonYMatch) {
    const day = Number(dMonYMatch[1]);
    const mon = MONTH_TOKEN_MAP[dMonYMatch[2].toLowerCase()];
    let yyyy = Number(dMonYMatch[3]);
    if (yyyy < 100) yyyy += 2000;
    if (mon) {
      return formatValidUTCDateISO(yyyy, mon, day);
    }
  }

  // Month-Year formats e.g. "Jan-25", "Januari 2025", "2025-01", "01/2025" -> 1st of month
  const monYMatch = str.match(/^([a-zA-Z]+)[\s/\-.]+(\d{2,4})$/);
  if (monYMatch) {
    const mon = MONTH_TOKEN_MAP[monYMatch[1].toLowerCase()];
    let yyyy = Number(monYMatch[2]);
    if (yyyy < 100) yyyy += 2000;
    if (mon) {
      return formatValidUTCDateISO(yyyy, mon, 1);
    }
  }

  const ymMatch = str.match(/^(\d{4})[-/](\d{1,2})$/);
  if (ymMatch) {
    return formatValidUTCDateISO(Number(ymMatch[1]), Number(ymMatch[2]), 1);
  }

  const myMatch = str.match(/^(0?[1-9]|1[0-2])[-/](\d{4})$/);
  if (myMatch) {
    return formatValidUTCDateISO(Number(myMatch[2]), Number(myMatch[1]), 1);
  }

  // Numeric string representing Excel serial (e.g. "46327")
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    const serial = Number(str);
    if (serial > 20000 && serial < 90000) {
      const utcDays = Math.floor(serial - 25569);
      const dt = new Date(utcDays * 86400 * 1000);
      if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
    }
  }

  return '';
}

/**
 * Parse DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY, Date object, or Excel serial date into YYYY-MM-DD
 */
export function parseFlexDateISO(raw: unknown, fallbackISO = '2026-11-18'): string {
  const parsed = parseAnyDateISO(raw);
  if (parsed) return parsed;
  const str = String(raw ?? '').trim();
  if (str) {
    const d = new Date(str);
    if (!Number.isNaN(d.getTime()) && d.getFullYear() >= 2000 && d.getFullYear() <= 2100) {
      return formatValidUTCDateISO(d.getFullYear(), d.getMonth() + 1, d.getDate()) || fallbackISO;
    }
  }
  return fallbackISO;
}

function normKey(s: unknown): string {
  return String(s ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function findColIndex(
  headers: string[],
  candidates: string[],
  excludeIndices?: Set<number>
): number {
  const normalizedHeaders = headers.map(normKey);
  // Pass 1: Exact normalized match
  for (const cand of candidates) {
    const target = normKey(cand);
    if (!target) continue;
    const idx = normalizedHeaders.findIndex(
      (h, i) => !(excludeIndices && excludeIndices.has(i)) && h === target
    );
    if (idx !== -1) return idx;
  }
  // Pass 2: Whole-word token match for short tokens (<= 3 chars like 'tag', 'qty', 'sku')
  // Prevents false positives like 'tag' matching inside 'percentage', 'stage', or 'postage'
  for (const cand of candidates) {
    const target = normKey(cand);
    if (!target) continue;
    if (target.length <= 3) {
      const escaped = target.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const wordRe = new RegExp(`(?:^|[\\s_\\-./(\\[])` + escaped + `(?:$|[\\s_\\-./)\\]])`, 'i');
      const idx = headers.findIndex(
        (raw, i) => !(excludeIndices && excludeIndices.has(i)) && wordRe.test(String(raw ?? ''))
      );
      if (idx !== -1) return idx;
    } else {
      const idx = normalizedHeaders.findIndex(
        (h, i) => !(excludeIndices && excludeIndices.has(i)) && h.includes(target)
      );
      if (idx !== -1) return idx;
    }
  }
  return -1;
}

function isRowEmptyFast(row: unknown[] | undefined): boolean {
  if (!row || row.length === 0) return true;
  for (let i = 0; i < row.length; i++) {
    const c = row[i];
    if (c !== '' && c !== null && c !== undefined) {
      if (typeof c === 'number' || typeof c === 'boolean') return false;
      if (String(c).trim() !== '') return false;
    }
  }
  return true;
}

/**
 * Fast single-pass RFC-4180 CSV/TSV parser (5x-10x faster than SheetJS for large CSV files).
 */
function parseCsvTextFast(text: string): unknown[][] {
  const cleanText = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  // Detect delimiter from first non-empty line (comma vs semicolon vs tab)
  const firstNewline = cleanText.indexOf('\n');
  const firstLine = firstNewline >= 0 ? cleanText.slice(0, firstNewline) : cleanText;
  let commaCnt = 0;
  let semiCnt = 0;
  let tabCnt = 0;
  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === ',') commaCnt++;
    else if (ch === ';') semiCnt++;
    else if (ch === '\t') tabCnt++;
  }
  const delim = tabCnt > commaCnt && tabCnt > semiCnt ? '\t' : semiCnt > commaCnt ? ';' : ',';

  const rows: unknown[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  const len = cleanText.length;

  for (let i = 0; i < len; i++) {
    const ch = cleanText[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < len && cleanText[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (i + 1 < len && cleanText[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function extractDenseRowsFast(sheet: XLSX.WorkSheet): unknown[][] | null {
  const denseData = (sheet as unknown as { '!data'?: Array<Array<{ v?: unknown; w?: string } | undefined> | undefined> })['!data'];
  if (!Array.isArray(denseData)) return null;
  const rowCount = denseData.length;
  const out: unknown[][] = new Array(rowCount);
  for (let r = 0; r < rowCount; r++) {
    const srcRow = denseData[r];
    if (!srcRow || srcRow.length === 0) {
      out[r] = [];
      continue;
    }
    const cols = srcRow.length;
    const dstRow = new Array<unknown>(cols);
    for (let c = 0; c < cols; c++) {
      const cell = srcRow[c];
      dstRow[c] = cell === undefined || cell === null ? '' : cell.v !== undefined ? cell.v : cell.w ?? '';
    }
    out[r] = dstRow;
  }
  return out;
}

export function readSpreadsheetMatrixFromBuffer(
  buffer: ArrayBuffer,
  fileName: string
): {
  sheetNames: string[];
  rows: unknown[][];
} {
  const lowerName = fileName.toLowerCase();
  if (lowerName.endsWith('.csv') || lowerName.endsWith('.tsv') || lowerName.endsWith('.txt')) {
    const text = new TextDecoder('utf-8').decode(buffer);
    const rows = parseCsvTextFast(text);
    return { sheetNames: ['CSV'], rows };
  }

  // dense: true stores cells as compact array-of-arrays (uses ~60% less RAM & 2x-3x faster parse)
  const workbook = XLSX.read(buffer, {
    type: 'array',
    cellDates: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
    sheetStubs: false,
    dense: true,
  });

  let chosenRows: unknown[][] = [];
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet) continue;
    const rows =
      extractDenseRowsFast(sheet) ??
      XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: '',
        raw: true,
      });
    // Early-exit non-empty check instead of scanning all 100k+ rows
    let nonEmptyCount = 0;
    for (let r = 0; r < rows.length; r++) {
      if (!isRowEmptyFast(rows[r])) {
        nonEmptyCount++;
        if (nonEmptyCount >= 2) break;
      }
    }
    if (chosenRows.length === 0) chosenRows = rows;
    if (nonEmptyCount >= 2) {
      chosenRows = rows;
      break;
    }
  }

  return { sheetNames: workbook.SheetNames, rows: chosenRows };
}

/**
 * Read ALL non-empty sheets from an Excel/CSV buffer (used for multi-sheet SPD/STD/APC workbooks
 * such as separate sheets for SPD, STD, APC or 2024 & 2025).
 */
export function readAllSpreadsheetSheetsFromBuffer(
  buffer: ArrayBuffer,
  fileName: string
): Array<{ sheetName: string; rows: unknown[][] }> {
  const lowerName = fileName.toLowerCase();
  if (lowerName.endsWith('.csv') || lowerName.endsWith('.tsv') || lowerName.endsWith('.txt')) {
    const text = new TextDecoder('utf-8').decode(buffer);
    return [{ sheetName: 'CSV', rows: parseCsvTextFast(text) }];
  }

  const workbook = XLSX.read(buffer, {
    type: 'array',
    cellDates: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
    sheetStubs: false,
    dense: true,
  });

  const sheets: Array<{ sheetName: string; rows: unknown[][] }> = [];
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet) continue;
    const rows =
      extractDenseRowsFast(sheet) ??
      XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: '',
        raw: true,
      });
    let nonEmptyCount = 0;
    for (let r = 0; r < rows.length; r++) {
      if (!isRowEmptyFast(rows[r])) {
        nonEmptyCount++;
        if (nonEmptyCount >= 2) break;
      }
    }
    if (nonEmptyCount >= 2) {
      sheets.push({ sheetName: name, rows });
    }
  }
  return sheets;
}

export async function readSpreadsheetMatrix(file: File): Promise<{
  sheetNames: string[];
  rows: unknown[][];
}> {
  const lowerName = file.name.toLowerCase();
  if (lowerName.endsWith('.csv') || lowerName.endsWith('.tsv') || lowerName.endsWith('.txt')) {
    const text = await file.text();
    const rows = parseCsvTextFast(text);
    return { sheetNames: ['CSV'], rows };
  }

  const buffer = await file.arrayBuffer();
  return readSpreadsheetMatrixFromBuffer(buffer, file.name);
}

function detectHeaderRow(rows: unknown[][], signatureKeys: string[]): {
  headerIndex: number;
  headers: string[];
  metadataSite: string;
} {
  let metadataSite = '';
  const normSigs = signatureKeys.map(normKey);
  for (let r = 0; r < Math.min(20, rows.length); r++) {
    const row = rows[r] || [];
    // Scan ALL columns for metadata "Site:" (e.g. A2="System:", B2="Finished Goods", C2="Site:", D2="Outlet Ngagel")
    if (!metadataSite) {
      for (let c = 0; c < row.length; c++) {
        const rawCell = String(row[c] ?? '').trim();
        const lowerCell = rawCell.toLowerCase();
        if (!lowerCell) continue;
        if (/^site\s*:?$/.test(lowerCell) || /^cabang\s*:?$/.test(lowerCell) || /^toko\s*:?$/.test(lowerCell) || /^outlet\s*:?$/.test(lowerCell)) {
          for (let nc = c + 1; nc < Math.min(row.length, c + 4); nc++) {
            const candidate = String(row[nc] ?? '').trim();
            if (candidate) {
              metadataSite = candidate;
              break;
            }
          }
          if (metadataSite) break;
        } else if (/^(site|cabang|toko|outlet)\s*:\s*\S+/.test(lowerCell)) {
          const afterColon = rawCell.split(':').slice(1).join(':').trim();
          if (afterColon) {
            metadataSite = afterColon;
            break;
          }
        }
      }
    }
    const normalizedCells = row.map(normKey);
    // Count DISTINCT columns matching signature keys so a single metadata cell like
    // "Out of Stock Date:" doesn't double-match both "Out of Stock Date" and "Date".
    let matchedCols = 0;
    for (let c = 0; c < normalizedCells.length; c++) {
      const cell = normalizedCells[c];
      if (!cell) continue;
      for (let s = 0; s < normSigs.length; s++) {
        const sig = normSigs[s];
        if (cell === sig || cell.includes(sig)) {
          matchedCols++;
          break;
        }
      }
    }
        if (matchedCols >= 2) {
      return {
        headerIndex: r,
        headers: row.map((c) => String(c ?? '').trim()),
        metadataSite: canonicalizeSiteName(metadataSite),
      };
    }
  }

  const fallbackHeaders = (rows[0] || []).map((c) => String(c ?? '').trim());
  return { headerIndex: 0, headers: fallbackHeaders, metadataSite: canonicalizeSiteName(metadataSite) };
}

function computeSiteAcronym(raw: string): string {
  const cleaned = raw
    .trim()
    .toLowerCase()
    .replace(/\b(pt|cv|ud|tbk|persero|outlet|cabang|toko|store|warehouse|gudang|dc)\b\.?/gi, ' ')
    .replace(/[^a-z0-9\s]/g, ' ')
    .trim();
  if (!cleaned) return '';
  const words = cleaned.split(/\s+/).filter(Boolean);
  if (words.length < 2) return '';
  return words.map((w) => w[0]).join('');
}

function createBranchMatcher(branches: Branch[]): (siteRaw: string) => string {
  const defaultId = branches[0]?.id ?? 'br-ngl';
  const prepared = branches.map((b) => {
    const lowerName = b.name.toLowerCase().trim();
    const shortName = lowerName
      .replace(/^(outlet|cabang|toko|warehouse|gudang)\s+/i, '')
      .trim();
    const acronym = computeSiteAcronym(b.name);
    return {
      id: b.id,
      lowerId: b.id.toLowerCase(),
      lowerCode: b.code.toLowerCase().trim(),
      lowerName,
      shortName,
      acronym,
    };
  });
  const cache = new Map<string, string>();

  return (siteRaw: string): string => {
    const clean = canonicalizeSiteName(siteRaw).trim().toLowerCase();
    if (!clean) return defaultId;
    const cached = cache.get(clean);
    if (cached !== undefined) return cached;

    const cleanAcronym = computeSiteAcronym(clean);
    const cleanNoPrefix = clean
      .replace(/^(outlet|cabang|toko|warehouse|gudang)\s+/i, '')
      .trim();

    let resolved = defaultId;
    // Pass 1: exact matches on id, code, full name, shortName, or acronym (e.g. "PT. Usaha Utama Bersaudara" -> "uub")
    for (let i = 0; i < prepared.length; i++) {
      const b = prepared[i];
      if (
        b.lowerId === clean ||
        b.lowerCode === clean ||
        b.lowerName === clean ||
        (b.shortName.length >= 2 && b.shortName === cleanNoPrefix) ||
        (cleanAcronym.length >= 2 &&
          (cleanAcronym === b.shortName ||
            cleanAcronym === b.lowerCode ||
            cleanAcronym === b.lowerName ||
            (b.acronym && cleanAcronym === b.acronym)))
      ) {
        resolved = b.id;
        cache.set(clean, resolved);
        return resolved;
      }
    }

    // Pass 2: substring containment matches
    for (let i = 0; i < prepared.length; i++) {
      const b = prepared[i];
      if (
        b.lowerName.includes(clean) ||
        (b.shortName.length >= 2 && clean.includes(b.shortName))
      ) {
        resolved = b.id;
        break;
      }
    }
    cache.set(clean, resolved);
    return resolved;
  };
}

function matchBranchId(siteRaw: string, branches: Branch[]): string {
  return createBranchMatcher(branches)(siteRaw);
}

/* -------------------------------------------------------------------------- */
/* 1. Parse Master Product (.xlsx/.xls/.csv)                                  */
/* -------------------------------------------------------------------------- */
export interface ParsedMasterProductResult {
  products: Product[];
  skippedRows: number;
}

export function parseMasterProductRows(
  rows: unknown[][],
  branches: Branch[],
  existingProducts: Product[],
  tagRulesOverride?: TagProductRule[],
  masterTagRowsOverride?: Array<Record<string, string>>
): ParsedMasterProductResult {
  const { headerIndex, headers } = detectHeaderRow(rows, ['itemcode', 'sku', 'dept', 'category']);

  const idxItemCode = findColIndex(headers, ['Item Code', 'itemcode', 'kodeitem', 'code']);
  const idxSku = findColIndex(headers, ['SKU', 'SKU/Product', 'skucode', 'skuproduct']);
  const idxName = findColIndex(headers, ['Product Name', 'Item Name', 'SKU/Product', 'Product', 'Nama Produk', 'Nama']);
  const idxDept = findColIndex(headers, ['Dept', 'Department', 'Item Division', 'Division']);
  const idxSubdept = findColIndex(headers, ['Subdept', 'Subdepartment', 'Item Department']);
  const idxCat = findColIndex(headers, ['Category', 'Item Family', 'Kategori']);
  const idxSubcat = findColIndex(headers, ['Subcategory', 'Sub Category', 'Subcategory Name']);
  const idxBrand = findColIndex(headers, ['Brand', 'Item Brand']);
  const idxUom = findColIndex(headers, ['UOM', 'Base UOM', 'Satuan']);
  const idxCost = findColIndex(headers, ['HPP', 'Cost Price', 'Harga Beli', 'Cost']);
  const idxSell = findColIndex(headers, ['Sell Price', 'Harga Jual', 'Price']);
  const idxMin = findColIndex(headers, ['Min Stock', 'Min Stok', 'Minimum']);
  const idxTag = findColIndex(headers, [
    'Tag Product',
    'Tag Produk',
    'Product Tag',
    'Item Tag',
    'Tag Item',
    'Tag Toko',
    'Tagging',
    'Tagging Produk',
    'Status Tag',
    'Kode Tag',
    'Kode Tag Produk',
    'Tag Barang',
    'Tag',
  ]);
  const idxRoleGroup = findColIndex(headers, [
    'Role of Category',
    'Role Category',
    'Category Role',
    'Role Group',
    'Group Role',
  ]);
  const idxStatus = findColIndex(headers, ['Status', 'Status Produk', 'Active']);
  const tagRules = tagRulesOverride ?? readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(tagRules, masterTagRowsOverride);

  // Pre-index existing products in O(M) by both SKU and legacy itemCode so every row lookup is O(1)
  const existingByCode = new Map<string, Product>();
  const normLoose = (c: string) => {
    let s = c.trim().toLowerCase();
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    if (s.startsWith('sku-') || s.startsWith('prd-')) s = s.slice(4);
    return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
  };
  for (let i = 0; i < existingProducts.length; i++) {
    const ep = existingProducts[i];
    if (ep.sku) {
      existingByCode.set(ep.sku.trim().toLowerCase(), ep);
      existingByCode.set(normLoose(ep.sku), ep);
    }
    if (ep.itemCode) {
      existingByCode.set(ep.itemCode.trim().toLowerCase(), ep);
      existingByCode.set(normLoose(ep.itemCode), ep);
    }
  }
  const branchIds = branches.map((b) => b.id);
  const nowStamp = Date.now();

  const products: Product[] = [];
  let skippedRows = 0;

  const cleanCode = (val: unknown): string => {
    const s = String(val ?? '').trim();
    return /^\d+\.0+$/.test(s) ? s.replace(/\.0+$/, '') : s;
  };

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    // Automatically read SKU first, and if empty/absent, automatically map Item Code into SKU
    const rawSkuCell = idxSku >= 0 ? cleanCode(row[idxSku]) : '';
    const rawItemCodeCell = idxItemCode >= 0 ? cleanCode(row[idxItemCode]) : '';
    const fallbackFirstCell = idxSku < 0 && idxItemCode < 0 ? cleanCode(row[0]) : '';
    const resolvedSku = rawSkuCell || rawItemCodeCell || fallbackFirstCell;
    const rawName = String(idxName >= 0 ? row[idxName] : '').trim();

    if (!resolvedSku || !rawName) {
      skippedRows++;
      continue;
    }

    const existing =
      existingByCode.get(resolvedSku.toLowerCase()) ??
      existingByCode.get(normLoose(resolvedSku)) ??
      (rawItemCodeCell
        ? existingByCode.get(rawItemCodeCell.toLowerCase()) ??
          existingByCode.get(normLoose(rawItemCodeCell))
        : undefined);

    const sku = resolvedSku;
    const itemCode = resolvedSku;
    const dept = String(idxDept >= 0 && row[idxDept] ? row[idxDept] : existing?.dept ?? 'FOOD').trim().toUpperCase();
    const subdept = String(idxSubdept >= 0 && row[idxSubdept] ? row[idxSubdept] : existing?.subdept ?? 'GENERAL').trim().toUpperCase();
    const category = String(idxCat >= 0 && row[idxCat] ? row[idxCat] : existing?.category ?? 'GENERAL').trim().toUpperCase();
    const subcategory = String(idxSubcat >= 0 && row[idxSubcat] ? row[idxSubcat] : existing?.subcategory ?? 'GENERAL').trim().toUpperCase();

    const sellPrice = round2(
      idxSell >= 0 && String(row[idxSell] ?? '').trim() !== ''
        ? parseLocaleNumber(row[idxSell])
        : existing?.sellPrice ?? 0
    );
    const hasExplicitCost = idxCost >= 0 && String(row[idxCost] ?? '').trim() !== '';
    const costPrice = round2(
      hasExplicitCost
        ? Math.max(0, parseLocaleNumber(row[idxCost]))
        : existing?.costPrice ?? (sellPrice > 0 ? Math.round(sellPrice * 0.7) : 0)
    );

    const rawTagCell = idxTag >= 0 ? normalizeTagCode(cleanCode(row[idxTag]), tagRules) : '';
    const rawRoleCell =
      idxRoleGroup >= 0 ? normalizeRoleCategoryGroupName(String(row[idxRoleGroup] ?? '')) : '';
    const masterTagHit = masterTagIndex.lookup(resolvedSku, rawItemCodeCell || resolvedSku, rawName);
    const rawTag =
      rawTagCell ||
      masterTagHit?.tag ||
      getCanonicalTagForRoleGroup(rawRoleCell) ||
      normalizeTagCode(existing?.tag, tagRules);
    const rawStatusStr = idxStatus >= 0 ? String(row[idxStatus] ?? '').trim().toLowerCase() : '';
    const status: 'Active' | 'Inactive' = rawStatusStr
      ? rawStatusStr === 'inactive' || rawStatusStr === 'nonaktif' || rawStatusStr === 'non active' || rawStatusStr === 'tidak aktif'
        ? 'Inactive'
        : 'Active'
      : existing?.status ?? 'Active';

    const stockByBranch: Record<string, number> = { ...(existing?.stockByBranch ?? {}) };
    for (let b = 0; b < branchIds.length; b++) {
      const bid = branchIds[b];
      if (stockByBranch[bid] === undefined) stockByBranch[bid] = 20;
    }

    products.push({
      id: existing?.id ?? `prd-${sku}-${nowStamp}-${r}`,
      itemCode,
      sku,
      name: rawName,
      dept,
      subdept,
      category,
      subcategory,
      brand: idxBrand >= 0 ? String(row[idxBrand] ?? '').trim() : existing?.brand,
      baseUom: idxUom >= 0 && row[idxUom] ? String(row[idxUom]).trim() : existing?.baseUom ?? 'PC',
      costPrice,
      sellPrice,
      ...(existing?.dailyCostByDate ? { dailyCostByDate: existing.dailyCostByDate } : {}),
      ...(existing?.dailySellPriceByDate
        ? { dailySellPriceByDate: existing.dailySellPriceByDate }
        : {}),
      minStock: idxMin >= 0 && parseLocaleNumber(row[idxMin]) > 0 ? parseLocaleNumber(row[idxMin]) : existing?.minStock ?? 15,
      tag: rawTag,
      status,
      imageUrl: existing?.imageUrl,
      stockByBranch,
    });
  }

  return { products, skippedRows };
}

/* -------------------------------------------------------------------------- */
/* 2. Parse CUSTOMER INVOICES & HISTORY SALES (2024/2025/2026)                */
/* -------------------------------------------------------------------------- */
export interface MatchedSubcategoryHierarchy {
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
}

export interface SubcategoryHierarchyIndex {
  lookup: (subcategoryRaw: string) => MatchedSubcategoryHierarchy | null;
}

/**
 * Pre-indexed O(1) subcategory hierarchy resolver (eliminates O(N*M) scans during large sales imports & dashboard renders).
 */
export function createSubcategoryHierarchyIndex(
  masterProducts: Product[]
): SubcategoryHierarchyIndex {
  const exactMap = new Map<string, MatchedSubcategoryHierarchy>();
  const normMap = new Map<string, MatchedSubcategoryHierarchy>();
  const uniqueSubcats: Array<{ lower: string; hierarchy: MatchedSubcategoryHierarchy }> = [];
  const uniqueCatSubdepts: Array<{
    catLower: string;
    subLower: string;
    hierarchy: MatchedSubcategoryHierarchy;
  }> = [];
  const seenCatSub = new Set<string>();

  for (let i = 0; i < masterProducts.length; i++) {
    const p = masterProducts[i];
    const h: MatchedSubcategoryHierarchy = {
      dept: p.dept,
      subdept: p.subdept,
      category: p.category,
      subcategory: p.subcategory,
    };
    const subLower = (p.subcategory || '').trim().toLowerCase();
    if (subLower && !exactMap.has(subLower)) {
      exactMap.set(subLower, h);
      const nKey = normKey(subLower);
      if (nKey && !normMap.has(nKey)) normMap.set(nKey, h);
      if (subLower.length >= 4) {
        uniqueSubcats.push({ lower: subLower, hierarchy: h });
      }
    }
    const catLower = (p.category || '').trim().toLowerCase();
    const sdLower = (p.subdept || '').trim().toLowerCase();
    const csKey = `${catLower}|${sdLower}`;
    if (!seenCatSub.has(csKey) && (catLower.length >= 4 || sdLower.length >= 4)) {
      seenCatSub.add(csKey);
      uniqueCatSubdepts.push({ catLower, subLower: sdLower, hierarchy: h });
    }
  }

  const resultCache = new Map<string, MatchedSubcategoryHierarchy | null>();

  const lookup = (subcategoryRaw: string): MatchedSubcategoryHierarchy | null => {
    const clean = subcategoryRaw.trim();
    if (!clean) return null;
    const lower = clean.toLowerCase();
    if (resultCache.has(lower)) return resultCache.get(lower) ?? null;

    // 1. Exact O(1) match
    const exact = exactMap.get(lower);
    if (exact) {
      resultCache.set(lower, exact);
      return exact;
    }

    // 2. Normalized alphanumeric O(1) match
    const normTarget = normKey(lower);
    if (normTarget) {
      const normMatch = normMap.get(normTarget);
      if (normMatch) {
        resultCache.set(lower, normMatch);
        return normMatch;
      }
    }

    // 3. Longest partial containment on deduplicated unique subcategories
    let best: MatchedSubcategoryHierarchy | null = null;
    let bestScore = 0;
    for (let i = 0; i < uniqueSubcats.length; i++) {
      const entry = uniqueSubcats[i];
      if (lower.includes(entry.lower) || entry.lower.includes(lower)) {
        const score = Math.min(entry.lower.length, lower.length);
        if (score > bestScore) {
          bestScore = score;
          best = entry.hierarchy;
        }
      }
    }
    if (best) {
      const resolved: MatchedSubcategoryHierarchy = {
        dept: best.dept,
        subdept: best.subdept,
        category: best.category,
        subcategory: clean.toUpperCase(),
      };
      resultCache.set(lower, resolved);
      return resolved;
    }

    // 4. Deduplicated category/subdept containment match
    for (let i = 0; i < uniqueCatSubdepts.length; i++) {
      const entry = uniqueCatSubdepts[i];
      if (
        (entry.catLower.length >= 4 && lower.includes(entry.catLower)) ||
        (entry.subLower.length >= 4 && lower.includes(entry.subLower))
      ) {
        const resolved: MatchedSubcategoryHierarchy = {
          dept: entry.hierarchy.dept,
          subdept: entry.hierarchy.subdept,
          category: entry.hierarchy.category,
          subcategory: clean.toUpperCase(),
        };
        resultCache.set(lower, resolved);
        return resolved;
      }
    }

    resultCache.set(lower, null);
    return null;
  };

  return { lookup };
}

export function findHierarchyBySubcategory(
  subcategoryRaw: string,
  masterProducts: Product[]
): MatchedSubcategoryHierarchy | null {
  return createSubcategoryHierarchyIndex(masterProducts).lookup(subcategoryRaw);
}

export interface ParsedInvoicesResult {
  transactions: Transaction[];
  autoCreatedProducts: Product[];
  lineCount: number;
  mappedLineCount: number;
  subcatMappedCount: number;
  skippedZeroRows: number;
  unmappedCodes: string[];
  detectedSite: string;
  coveredDates: string[];
  isHistoryFormat: boolean;
}

function isMissingItemCodeToken(code: string): boolean {
  const c = code.trim().toLowerCase();
  return (
    !c ||
    c === '#n/a' ||
    c === 'n/a' ||
    c === 'na' ||
    c === '#value!' ||
    c === '#ref!' ||
    c === '#name?' ||
    c === 'null' ||
    c === '-'
  );
}

function makeSyntheticHistoryCode(itemName: string, rowIdx: number): string {
  const slug = itemName
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 22);
  return slug ? `HIST-${slug}` : `HIST-ROW-${rowIdx}`;
}

export function parseCustomerInvoicesRows(
  rows: unknown[][],
  branches: Branch[],
  masterProducts: Product[],
  defaultBranchId?: string,
  tagRulesOverride?: TagProductRule[],
  masterTagRowsOverride?: Array<Record<string, string>>
): ParsedInvoicesResult {
  const { headerIndex, headers, metadataSite } = detectHeaderRow(rows, [
    'Order No.',
    'Order No',
    'Invoice',
    'Periode',
    'SKU',
    'Item Code',
    'Item Name',
    'Sales Qty',
    'Subcategory Name',
    'Net Sales DPP',
    'Total',
  ]);

  const idxDate = findColIndex(headers, [
    'Date',
    'DO Date',
    'Tanggal',
    'Tgl Faktur',
    'Invoice Date',
    'Periode',
    'Period',
  ]);
  const idxOrder = findColIndex(headers, ['Order No.', 'Order No', 'OrderNo', 'No Struk', 'Invoice', 'Faktur']);
  const idxCustId = findColIndex(headers, ['Customer ID', 'Cust ID']);
  const idxCustName = findColIndex(headers, ['Customer Name', 'Customer', 'Pelanggan']);
  const idxItemCode = findColIndex(headers, ['SKU', 'Item Code', 'ItemCode', 'Kode', 'Kode Item']);
  const idxItemName = findColIndex(headers, ['Item Name', 'Product Name', 'Nama Barang', 'Nama Item']);
  const idxSubcategory = findColIndex(headers, [
    'Subcategory Name',
    'Subcategory',
    'Sub Category',
    'Sub Kategori',
  ]);
  const idxQty = findColIndex(headers, ['Base Qty', 'Sales Qty', 'Qty', 'Pack Qty', 'Qty_Trx']);
  const idxUom = findColIndex(headers, ['Base UOM', 'UOM']);
  const idxPrice = findColIndex(headers, ['Price', 'Harga']);
  const idxDiscount = findColIndex(headers, ['Discount', 'Disc']);
  const idxDpp = findColIndex(headers, ['Net Sales DPP', 'Sales DPP', 'NS DPP', 'DPP', 'Net Sales', 'Amount']);
  const idxVat = findColIndex(headers, ['VAT', 'PPN', 'Tax']);
  const idxHpp = findColIndex(headers, ['Total HPP', 'HPP', 'COGS', 'Cost']);
  const idxProfit = findColIndex(headers, ['PROFIT EXC PPN', 'Gross Profit', 'Profit', 'GP']);
  const usedAmountCols = new Set<number>(
    [idxDpp, idxVat, idxHpp, idxProfit, idxQty].filter((idx) => idx >= 0)
  );
  const idxTotal = findColIndex(headers, ['Total', 'Grand Total', 'Net Total', 'Sales Total'], usedAmountCols);
  const idxSite = findColIndex(headers, ['LOKASI', 'Lokasi', 'Location', 'Site', 'Cabang', 'Toko', 'Outlet', 'Branch', 'Store']);
  const idxPayment = findColIndex(headers, ['Payment', 'Metode']);
  const idxSaleTag = findColIndex(headers, [
    'Tag Product',
    'Tag Produk',
    'Product Tag',
    'Item Tag',
    'Tag Item',
    'Tag Toko',
    'Tagging',
    'Kode Tag',
    'Tag',
  ]);
  const idxSaleRoleGroup = findColIndex(headers, [
    'Role of Category',
    'Role Category',
    'Category Role',
    'Role Group',
    'Group Role',
  ]);

  const isHistoryFormat = idxOrder < 0;
  const tagRules = tagRulesOverride ?? readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(tagRules, masterTagRowsOverride);

  // Extract metadata Date Range start if available as fallback date
  let lastValidDateISO = new Date().toISOString().slice(0, 10);
  for (let r = 0; r < headerIndex; r++) {
    const line = (rows[r] || []).map((c) => String(c ?? '')).join(' ');
    const embedded = line.match(/(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4})/);
    if (embedded) {
      const parsed = parseAnyDateISO(embedded[1]);
      if (parsed) {
        lastValidDateISO = parsed;
        break;
      }
    }
  }

  const productByCode = new Map<string, Product>();
  const productByLooseCode = new Map<string, Product>();
  const productByCompactCode = new Map<string, Product>();
  const productByName = new Map<string, Product>();
  const normCodeExact = (c: string) => {
    const s = c.trim().toLowerCase();
    return /^\d+\.0+$/.test(s) ? s.replace(/\.0+$/, '') : s;
  };
  const normCodeLoose = (c: string) => {
    let s = normCodeExact(c);
    if (s.startsWith('sku-') || s.startsWith('prd-')) s = s.slice(4);
    return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
  };
  const normCodeCompact = (c: string) => {
    const s = normCodeLoose(c).replace(/[^a-z0-9]/g, '');
    return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
  };
  const normName = (n: string) =>
    n
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9\s]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  const setPreferredProduct = (map: Map<string, Product>, key: string, candidate: Product) => {
    if (!key) return;
    const existing = map.get(key);
    if (!existing) {
      map.set(key, candidate);
      return;
    }
    const existingHasTag = Boolean(existing.tag && existing.tag.trim());
    const candidateHasTag = Boolean(candidate.tag && candidate.tag.trim());
    if (candidateHasTag || !existingHasTag) {
      map.set(key, candidate);
    }
  };
  for (let i = 0; i < masterProducts.length; i++) {
    const p = masterProducts[i];
    if (p.itemCode) {
      const k = normCodeExact(p.itemCode);
      setPreferredProduct(productByCode, k, p);
      setPreferredProduct(productByLooseCode, normCodeLoose(k), p);
      setPreferredProduct(productByCompactCode, normCodeCompact(k), p);
    }
    if (p.sku) {
      const k = normCodeExact(p.sku);
      setPreferredProduct(productByCode, k, p);
      setPreferredProduct(productByLooseCode, normCodeLoose(k), p);
      setPreferredProduct(productByCompactCode, normCodeCompact(k), p);
    }
    if (p.name) setPreferredProduct(productByName, normName(p.name), p);
  }
  const subcatIndex = createSubcategoryHierarchyIndex(masterProducts);
  const resolveBranch = createBranchMatcher(branches);
  const dateCache = new Map<string, string>();
  const branchIds = branches.map((b) => b.id);
  const nowStamp = Date.now();

  const autoProductMap = new Map<string, Product>();
  const orderMap = new Map<string, Transaction>();
  const unmappedSet = new Set<string>();
  let lineCount = 0;
  let mappedLineCount = 0;
  let subcatMappedCount = 0;
  let skippedZeroRows = 0;

  const fallbackBranchId =
    (defaultBranchId && branches.some((b) => b.id === defaultBranchId)
      ? defaultBranchId
      : '') ||
    branches[0]?.id ||
    'br-ngl';

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const isSummaryLabel = (val: string) => {
      const low = val.trim().toLowerCase();
      return (
        low === 'total' ||
        low === 'grand total' ||
        low === 'subtotal' ||
        low === 'sub total' ||
        low === 'jumlah' ||
        low.startsWith('total ') ||
        low.startsWith('grand total') ||
        low.startsWith('subtotal') ||
        low.startsWith('sub total')
      );
    };

    const firstCellLower = String(row[0] ?? '').trim().toLowerCase();
    if (isSummaryLabel(firstCellLower)) {
      continue;
    }

    const rawItemCodeCell = String(idxItemCode >= 0 ? row[idxItemCode] : '').trim();
    const rawItemCode = /^\d+\.0+$/.test(rawItemCodeCell)
      ? rawItemCodeCell.replace(/\.0+$/, '')
      : rawItemCodeCell;
    const rawItemName = String(idxItemName >= 0 ? row[idxItemName] : '').trim();
    const rawSubcategory = String(idxSubcategory >= 0 ? row[idxSubcategory] : '').trim();
    const rawOrderNo = String(idxOrder >= 0 ? row[idxOrder] : '').trim();

    if (
      isSummaryLabel(rawOrderNo) ||
      isSummaryLabel(rawItemCode) ||
      isSummaryLabel(rawItemName)
    ) {
      continue;
    }

    if (isMissingItemCodeToken(rawItemCode) && !rawItemName) continue;
    if (idxOrder >= 0 && !rawOrderNo && !rawItemName) continue;

    const rawDate = idxDate >= 0 ? row[idxDate] : '';
    const dateCacheKey = typeof rawDate === 'number' ? `#${rawDate}` : String(rawDate ?? '');
    let parsedDate = dateCache.get(dateCacheKey);
    if (parsedDate === undefined) {
      parsedDate = parseAnyDateISO(rawDate);
      dateCache.set(dateCacheKey, parsedDate);
    }
    if (parsedDate) {
      lastValidDateISO = parsedDate;
    }
    const dateISO = parsedDate || parseFlexDateISO(rawDate, lastValidDateISO);

    const rawQty = idxQty >= 0 ? parseLocaleNumber(row[idxQty]) : 1;
    const unitPriceRaw = idxPrice >= 0 ? parseLocaleNumber(row[idxPrice]) : 0;
    const discount = parseLocaleNumber(idxDiscount >= 0 ? row[idxDiscount] : 0);
    const hasDppCol = idxDpp >= 0 && String(row[idxDpp] ?? '').trim() !== '';
    const dppRaw = hasDppCol ? parseLocaleNumber(row[idxDpp]) : 0;
    const vat = parseLocaleNumber(idxVat >= 0 ? row[idxVat] : 0);
    const totalRaw = idxTotal >= 0 ? parseLocaleNumber(row[idxTotal]) : 0;
    const hasHppCol = idxHpp >= 0 && String(row[idxHpp] ?? '').trim() !== '';
    const totalHppRaw = hasHppCol ? parseLocaleNumber(row[idxHpp]) : 0;
    const hasProfitCol = idxProfit >= 0 && String(row[idxProfit] ?? '').trim() !== '';
    const profitRaw = hasProfitCol ? parseLocaleNumber(row[idxProfit]) : 0;

    // Resolve product from Master Produk by exact Item Code, leading-zero-normalized Code, compact alphanumeric Code, then normalized Name
    const hasValidCode = !isMissingItemCodeToken(rawItemCode);
    const exactCodeKey = hasValidCode ? normCodeExact(rawItemCode) : '';
    let masterProd = exactCodeKey
      ? productByCode.get(exactCodeKey) ??
        productByLooseCode.get(normCodeLoose(exactCodeKey)) ??
        productByCompactCode.get(normCodeCompact(exactCodeKey))
      : undefined;
    if (!masterProd && rawItemName) {
      masterProd = productByName.get(normName(rawItemName));
    }

    const effectiveItemCode = masterProd
      ? masterProd.itemCode
      : hasValidCode
        ? rawItemCode
        : makeSyntheticHistoryCode(rawItemName, r);

    const effectiveUnitPrice =
      idxPrice >= 0 && unitPriceRaw !== 0
        ? unitPriceRaw
        : masterProd?.sellPrice ?? (rawQty !== 0 && dppRaw !== 0 ? dppRaw / rawQty : 0);

    // Skip only truly empty/zero rows; preserve negative retur/credit notes and zero-DPP bonus rows that carry HPP/Profit
    if (
      rawQty === 0 &&
      dppRaw === 0 &&
      totalRaw === 0 &&
      totalHppRaw === 0 &&
      profitRaw === 0
    ) {
      skippedZeroRows++;
      continue;
    }
    const qty = rawQty;

    // Net Sales MUST use DPP (NS - PPN), preserving negative values for returns/adjustments and 0 for bonus items.
    // Guard against source Excel files where the "DPP"/"Amount" column erroneously carries gross Total (inc PPN):
    // 1. If VAT is present and dppRaw === totalRaw (e.g. Oct 2026 export), derive DPP = totalRaw - vat.
    // 2. If file has no HPP/Profit columns (invoice export, not history sales), VAT is 0, and dppRaw === totalRaw,
    //    strip 11% PPN so Net Sales DPP stays consistent across months (e.g. Jan-Apr 2026 export).
    let effectiveVat = vat;
    let dpp: number;
    if (hasDppCol) {
      const dppEqualsTotal = totalRaw !== 0 && Math.abs(dppRaw - totalRaw) <= 1;
      if (dppEqualsTotal && vat !== 0 && Math.abs(totalRaw) > Math.abs(vat)) {
        dpp = totalRaw - vat;
      } else if (dppEqualsTotal && vat === 0 && !hasHppCol && !hasProfitCol) {
        dpp = totalRaw / 1.11;
        effectiveVat = totalRaw - dpp;
      } else {
        dpp = dppRaw;
      }
    } else if (totalRaw !== 0) {
      if (vat !== 0 && Math.abs(totalRaw) >= Math.abs(vat)) {
        dpp = totalRaw - vat;
      } else {
        dpp = totalRaw / 1.11;
        if (vat === 0) effectiveVat = totalRaw - dpp;
      }
    } else {
      dpp = qty * effectiveUnitPrice - discount;
    }
    const total = totalRaw !== 0 ? totalRaw : dpp + effectiveVat;

    if (dpp === 0 && total === 0 && totalHppRaw === 0 && profitRaw === 0) {
      skippedZeroRows++;
      continue;
    }

    const resolvedUnitPrice =
      effectiveUnitPrice > 0 ? effectiveUnitPrice : qty !== 0 ? Math.abs(dpp / qty) : Math.abs(dpp);

    // Lookup Dept/Subdept/Category via pre-indexed Master Produk subcategory (O(1))
    let subcatMatch: MatchedSubcategoryHierarchy | null = null;
    if (!masterProd && rawSubcategory) {
      subcatMatch = subcatIndex.lookup(rawSubcategory);
    }

    lineCount++;
    if (masterProd) {
      mappedLineCount++;
    } else if (subcatMatch) {
      mappedLineCount++;
      subcatMappedCount++;
    } else {
      unmappedSet.add(effectiveItemCode);
    }

    const masterTagHit = masterTagIndex.lookup(
      masterProd?.sku || rawItemCode,
      masterProd?.itemCode || effectiveItemCode,
      rawItemName || masterProd?.name
    );
    const rawSaleTag = idxSaleTag >= 0 ? normalizeTagCode(String(row[idxSaleTag] ?? ''), tagRules) : '';
    const rawSaleRole =
      idxSaleRoleGroup >= 0 ? normalizeRoleCategoryGroupName(String(row[idxSaleRoleGroup] ?? '')) : '';
    const resolvedItemTag = normalizeTagCode(
      masterTagHit?.tag || masterProd?.tag || rawSaleTag || '',
      tagRules
    );
    const resolvedItemRoleGroup =
      resolveRoleCategoryGroup(resolvedItemTag, tagRules) ||
      masterTagHit?.roleGroup ||
      rawSaleRole ||
      '';

    // Auto-build Master Produk entry when real Item Code is not in Master but hierarchy was matched from subcategory
    if (!masterProd && hasValidCode && subcatMatch && !autoProductMap.has(exactCodeKey)) {
      const unitCost =
        hasHppCol && qty !== 0 && totalHppRaw !== 0
          ? round2(Math.abs(totalHppRaw / qty))
          : 0;
      const stockByBranch: Record<string, number> = {};
      for (let b = 0; b < branchIds.length; b++) {
        stockByBranch[branchIds[b]] = 0;
      }
      const newProd: Product = {
        id: `prd-${rawItemCode}-${nowStamp}-${r}`,
        itemCode: rawItemCode,
        sku: rawItemCode,
        name: rawItemName || rawItemCode,
        dept: subcatMatch.dept,
        subdept: subcatMatch.subdept,
        category: subcatMatch.category,
        subcategory: subcatMatch.subcategory,
        baseUom: String(idxUom >= 0 && row[idxUom] ? row[idxUom] : 'PC').trim(),
        costPrice: unitCost,
        sellPrice: Math.round(resolvedUnitPrice),
        minStock: 10,
        tag: resolvedItemTag,
        stockByBranch,
      };
      autoProductMap.set(exactCodeKey, newProd);
      setPreferredProduct(productByCode, exactCodeKey, newProd);
      setPreferredProduct(productByLooseCode, normCodeLoose(exactCodeKey), newProd);
    }

    const siteStr = String(idxSite >= 0 ? row[idxSite] : metadataSite).trim();
    const branchId = siteStr ? resolveBranch(siteStr) : fallbackBranchId;
    const customerId = String(idxCustId >= 0 ? row[idxCustId] : 'NONMEMBER').trim() || 'NONMEMBER';
    const customerName = String(idxCustName >= 0 ? row[idxCustName] : 'Nonmember').trim() || 'Nonmember';

    const orderNo = rawOrderNo || `HIST-${dateISO}-${branchId}-${r}`;

    const roundedDiscount = round2(discount);
    const roundedVat = round2(effectiveVat);
    const roundedDpp = round2(dpp);
    const roundedTotal = round2(total);
    const roundedUnitPrice = round2(resolvedUnitPrice);
    const roundedCostAmount = hasHppCol ? round2(totalHppRaw) : undefined;
    const roundedGrossProfit = hasProfitCol
      ? round2(profitRaw)
      : hasHppCol
        ? round2(roundedDpp - totalHppRaw)
        : undefined;

    const item: TransactionItem = {
      productId: masterProd?.id ?? `unmapped-${effectiveItemCode}`,
      itemCode: effectiveItemCode,
      productName: rawItemName || masterProd?.name || effectiveItemCode,
      sku: masterProd?.sku ?? effectiveItemCode,
      qty,
      baseUom: String(idxUom >= 0 && row[idxUom] ? row[idxUom] : masterProd?.baseUom ?? 'PC').trim(),
      unitPrice: roundedUnitPrice,
      discount: roundedDiscount,
      dpp: roundedDpp,
      vat: roundedVat,
      total: roundedTotal,
      imageUrl: masterProd?.imageUrl,
      subcategory:
        masterProd?.subcategory ??
        subcatMatch?.subcategory ??
        (rawSubcategory ? rawSubcategory.toUpperCase() : undefined),
      dept: masterProd?.dept ?? subcatMatch?.dept,
      subdept: masterProd?.subdept ?? subcatMatch?.subdept,
      category: masterProd?.category ?? subcatMatch?.category,
      costAmount: roundedCostAmount,
      grossProfit: roundedGrossProfit,
      ...(resolvedItemTag ? { tag: resolvedItemTag } : {}),
      ...(resolvedItemRoleGroup ? { roleGroup: resolvedItemRoleGroup } : {}),
    };

    const orderKey = `${dateISO}::${branchId.trim().toLowerCase()}::${orderNo.trim().toLowerCase()}`;
    const existingTx = orderMap.get(orderKey);
    const paymentRaw = String(idxPayment >= 0 ? row[idxPayment] : '').toUpperCase();
    const paymentMethod =
      paymentRaw.includes('TUNAI') || paymentRaw.includes('CASH')
        ? 'Tunai'
        : paymentRaw.includes('DEBIT')
          ? 'Debit'
          : paymentRaw.includes('WALLET')
            ? 'E-Wallet'
            : 'QRIS';

    if (existingTx) {
      existingTx.items.push(item);
      existingTx.totalAmount = round2(existingTx.totalAmount + roundedTotal);
      existingTx.totalDpp = round2(existingTx.totalDpp + roundedDpp);
    } else {
      orderMap.set(orderKey, {
        id: `tx-imp-${dateISO}-${branchId}-${orderNo}`,
        receiptNo: orderNo,
        dateISO,
        timeStr: '12:00',
        hour: 12,
        branchId,
        customerId,
        customerName,
        cashierName: isHistoryFormat ? 'Import History Sales' : 'Import ERP',
        paymentMethod,
        status: 'Selesai',
        items: [item],
        totalAmount: roundedTotal,
        totalDpp: roundedDpp,
      });
    }
  }

  const transactions = Array.from(orderMap.values());
  const coveredDates = Array.from(new Set(transactions.map((t) => t.dateISO))).sort();
  const autoCreatedProducts = Array.from(autoProductMap.values());

  return {
    transactions,
    autoCreatedProducts,
    lineCount,
    mappedLineCount,
    subcatMappedCount,
    skippedZeroRows,
    unmappedCodes: Array.from(unmappedSet),
    detectedSite: metadataSite || branches.find((b) => b.id === fallbackBranchId)?.name || 'Default Outlet',
    coveredDates,
    isHistoryFormat,
  };
}

/* -------------------------------------------------------------------------- */
/* 3. Parse Target per Item + GM% & Target SPD per Toko                       */
/* -------------------------------------------------------------------------- */
export interface ParsedTargetsResult {
  itemTargets: ItemTarget[];
  branchTargets: SalesTarget[];
}

export function parseTargetsRows(
  rows: unknown[][],
  branches: Branch[],
  existingBranchTargets: SalesTarget[]
): ParsedTargetsResult {
  const { headerIndex, headers } = detectHeaderRow(rows, ['SKU', 'Item Code', 'Target', 'GM', 'SPD', 'Site', 'Cabang']);

  const idxItemCode = findColIndex(headers, ['SKU', 'Item Code', 'ItemCode', 'Kode Item']);
  const idxSite = findColIndex(headers, ['Site', 'Cabang', 'Toko', 'Outlet', 'Branch']);
  const idxTargetNs = findColIndex(headers, ['Target NS', 'Target Sales', 'TRGT NS', 'Target Omzet']);
  const idxTargetGm = findColIndex(headers, ['Target GM%', 'GM%', 'Target GM', 'Margin %']);
  const idxTargetGp = findColIndex(headers, ['Target GP', 'TRGT GP']);

  const idxSpd = findColIndex(headers, ['Target SPD', 'SPD Target', 'SPD']);
  const idxStd = findColIndex(headers, ['Target STD', 'STD Target', 'STD']);
  const idxApc = findColIndex(headers, ['Target APC', 'APC Target', 'APC']);

  const itemTargets: ItemTarget[] = [];
  const branchTargetMap = new Map<string, SalesTarget>();
  existingBranchTargets.forEach((t) => branchTargetMap.set(t.branchId, { ...t }));
  const resolveBranch = createBranchMatcher(branches);

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const rawCode = idxItemCode >= 0 ? String(row[idxItemCode] ?? '').trim() : '';
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    const siteRaw = idxSite >= 0 ? String(row[idxSite] ?? '').trim() : '';
    const branchId = siteRaw && siteRaw.toLowerCase() !== 'all' ? resolveBranch(siteRaw) : 'all';

    if (itemCode) {
      const targetNs = round2(parseLocaleNumber(idxTargetNs >= 0 ? row[idxTargetNs] : 0));
      const targetGmPct = round2(parseLocaleNumber(idxTargetGm >= 0 ? row[idxTargetGm] : 30));
      const rawGp = idxTargetGp >= 0 ? parseLocaleNumber(row[idxTargetGp]) : 0;
      const targetGp = rawGp > 0 ? round2(rawGp) : round2((targetNs * targetGmPct) / 100);

      if (targetNs > 0 || targetGp > 0) {
        itemTargets.push({
          id: `itgt-${itemCode}-${branchId}`,
          itemCode,
          branchId,
          targetNs,
          targetGp,
          targetGmPct,
        });
      }
    }

    if (idxSpd >= 0 && branchId !== 'all') {
      const spd = round2(parseLocaleNumber(row[idxSpd]));
      const std = round2(idxStd >= 0 ? parseLocaleNumber(row[idxStd]) : 12);
      const apc = idxApc >= 0 && parseLocaleNumber(row[idxApc]) > 0
        ? round2(parseLocaleNumber(row[idxApc]))
        : std > 0
          ? Math.round(spd / std)
          : 120000;

      if (spd > 0) {
        branchTargetMap.set(branchId, {
          branchId,
          dailySpdTarget: spd,
          dailyStdTarget: Math.max(1, std),
          apcTarget: apc,
        });
      }
    }
  }

  return {
    itemTargets,
    branchTargets: Array.from(branchTargetMap.values()),
  };
}

/* -------------------------------------------------------------------------- */
/* 4. Parse Daily Stock Snapshot (Stok Harian per Toko & Item Code)           */
/* -------------------------------------------------------------------------- */
export interface ParsedDailyStockResult {
  snapshots: DailyStockSnapshot[];
  mappedCount: number;
  unmappedCodes: string[];
  coveredDates: string[];
  isOosReport?: boolean;
  isOosByItemMatrix?: boolean;
  scannedItemCount?: number;
  detectedSite?: string;
  detectedPeriod?: string;
}

function parseMonthYearFromText(raw: string): { year: number; month: number } | null {
  const clean = String(raw ?? '').trim();
  if (!clean) return null;

  // Match "November 2026", "Nov-26", "Nov 2026", "Mei 2026", etc.
  const nameMatch = clean.match(/\b([a-zA-Z]{3,12})[\s\-/.,]+(\d{2,4})\b/);
  if (nameMatch) {
    const m = MONTH_TOKEN_MAP[nameMatch[1].toLowerCase()];
    let y = Number(nameMatch[2]);
    if (y < 100) y += 2000;
    if (m && y >= 2000 && y <= 2100) return { year: y, month: m };
  }

  // Match "2026-11" or "2026/11"
  const ymMatch = clean.match(/\b(20\d{2})[-/](\d{1,2})\b/);
  if (ymMatch) {
    const y = Number(ymMatch[1]);
    const m = Number(ymMatch[2]);
    if (m >= 1 && m <= 12) return { year: y, month: m };
  }

  // Match "11/2026" or "01/11/2026"
  const dmyMatch = clean.match(/\b(?:\d{1,2}[-/.])?(\d{1,2})[-/.](20\d{2})\b/);
  if (dmyMatch) {
    const m = Number(dmyMatch[1]);
    const y = Number(dmyMatch[2]);
    if (m >= 1 && m <= 12) return { year: y, month: m };
  }

  return null;
}

function isOosYesFlag(raw: unknown): boolean {
  if (raw === true || raw === 1) return true;
  const s = String(raw ?? '').trim().toUpperCase();
  return s === 'YES' || s === 'Y' || s === 'YA' || s === 'TRUE' || s === '1' || s === 'OOS';
}

/**
 * Auto-parser for internal ERP wide-matrix "OUT OF STOCK BY ITEM" export:
 *   Row 1: OUT OF STOCK BY ITEM
 *   Row 2: System: | Finished Goods | Site: | PT. Usaha Utama Bersaudara
 *   Row 3: Period: | November 2026
 *   Row 5: Item Code | Item Name | Base UOM | Status | 1 | | 2 | | ... | 30 |
 *   Row 6:           |           |          |        | Tag | OOS | Tag | OOS | ...
 *   Row 7+: 1006101  | BUMBU GULE 100 GR | Pack | Active | B | NO | ... | B | YES | ...
 */
function tryParseOosByItemMatrixRows(
  rows: unknown[][],
  branches: Branch[],
  masterProducts: Product[],
  fileName?: string
): ParsedDailyStockResult | null {
  let headerRowIdx = -1;
  let subHeaderRowIdx = -1;
  let metadataSite = '';
  let detectedPeriodText = '';
  let detectedPeriodYM: { year: number; month: number } | null = null;
  let dayCols: Array<{ day: number; tagCol: number; oosCol: number }> = [];

  const maxScan = Math.min(20, rows.length);
  for (let r = 0; r < maxScan; r++) {
    const row = rows[r] || [];

    // Extract metadata Site: & Period:
    for (let c = 0; c < row.length; c++) {
      const cellStr = String(row[c] ?? '').trim();
      if (!cellStr) continue;
      const lower = cellStr.toLowerCase();

      if (!metadataSite) {
        if (/^(site|cabang|toko|outlet)\s*:?$/.test(lower)) {
          for (let nc = c + 1; nc < Math.min(row.length, c + 4); nc++) {
            const val = String(row[nc] ?? '').trim();
            if (val) {
              metadataSite = val;
              break;
            }
          }
        } else if (/^(site|cabang|toko|outlet)\s*:\s*\S+/.test(lower)) {
          metadataSite = cellStr.split(':').slice(1).join(':').trim();
        }
      }

      if (!detectedPeriodYM) {
        if (/^(period|periode)\s*:?$/.test(lower)) {
          for (let nc = c + 1; nc < Math.min(row.length, c + 4); nc++) {
            const val = String(row[nc] ?? '').trim();
            if (val) {
              const parsedYM = parseMonthYearFromText(val);
              if (parsedYM) {
                detectedPeriodYM = parsedYM;
                detectedPeriodText = val;
                break;
              }
            }
          }
        } else if (/^(period|periode)\s*:\s*\S+/.test(lower)) {
          const val = cellStr.split(':').slice(1).join(':').trim();
          const parsedYM = parseMonthYearFromText(val);
          if (parsedYM) {
            detectedPeriodYM = parsedYM;
            detectedPeriodText = val;
          }
        }
      }
    }

    // Check if Row r has Item Code + multiple numeric day columns (1..31),
    // and Row r+1 has repeating Tag / OOS sub-headers
    const normRow = row.map(normKey);
    const hasItemCode = normRow.some((k) => k === 'itemcode' || k === 'sku' || k === 'kodeitem');
    if (!hasItemCode || r + 1 >= rows.length) continue;

    const nextRow = rows[r + 1] || [];
    const normNext = nextRow.map(normKey);
    const oosSubCount = normNext.filter((k) => k === 'oos').length;
    if (oosSubCount < 3) continue;

    // Map day numbers (Row r) to their paired Tag & OOS column indices (Row r+1)
    const colsLen = Math.max(row.length, nextRow.length);
    const byDay = new Map<number, { day: number; tagCol: number; oosCol: number }>();
    let currentDay = 0;

    for (let c = 0; c < colsLen; c++) {
      const topRaw = String(row[c] ?? '').trim();
      if (/^\d{1,2}(\.0+)?$/.test(topRaw)) {
        const dNum = Math.round(Number(topRaw));
        if (dNum >= 1 && dNum <= 31) {
          currentDay = dNum;
          if (!byDay.has(dNum)) {
            byDay.set(dNum, { day: dNum, tagCol: -1, oosCol: -1 });
          }
        }
      }
      if (currentDay > 0) {
        const subKey = normNext[c] ?? '';
        const entry = byDay.get(currentDay)!;
        if (subKey === 'tag' && entry.tagCol < 0) {
          entry.tagCol = c;
        } else if (subKey === 'oos' && entry.oosCol < 0) {
          entry.oosCol = c;
        }
      }
    }

    const validDayCols = Array.from(byDay.values())
      .filter((d) => d.oosCol >= 0)
      .sort((a, b) => a.day - b.day);

    if (validDayCols.length >= 3) {
      headerRowIdx = r;
      subHeaderRowIdx = r + 1;
      dayCols = validDayCols;
      break;
    }
  }

  if (headerRowIdx < 0 || dayCols.length === 0) {
    return null;
  }

  // Fallback Period from filename or current date
  if (!detectedPeriodYM && fileName) {
    detectedPeriodYM = parseMonthYearFromText(fileName);
  }
  const now = new Date();
  const periodYear = detectedPeriodYM?.year ?? now.getFullYear();
  const periodMonth = detectedPeriodYM?.month ?? now.getMonth() + 1;

  // Fallback Site from filename against known branches
  let fallbackSiteStr = metadataSite;
  if (!fallbackSiteStr && fileName) {
    const cleanFile = fileName.toLowerCase();
    for (let i = 0; i < branches.length; i++) {
      const b = branches[i];
      const shortName = b.name.toLowerCase().replace(/^(outlet|cabang)\s+/i, '').trim();
      if (
        (shortName.length >= 2 && cleanFile.includes(shortName)) ||
        (b.code && b.code.length >= 2 && cleanFile.includes(b.code.toLowerCase()))
      ) {
        fallbackSiteStr = b.name;
        break;
      }
    }
  }

  const headers = (rows[headerRowIdx] || []).map((c) => String(c ?? '').trim());
  const idxItemCode = findColIndex(headers, ['Item Code', 'ItemCode', 'SKU', 'Kode Item', 'Kode']);
  const idxItemName = findColIndex(headers, ['Item Name', 'Product Name', 'Nama Produk', 'Nama Item']);
  const idxStatus = findColIndex(headers, ['Status', 'Item Status']);
  const idxSiteCol = findColIndex(headers, ['Site', 'Cabang', 'Toko', 'Outlet', 'Branch', 'Store']);

  const codeSet = new Set<string>();
  for (let i = 0; i < masterProducts.length; i++) {
    const p = masterProducts[i];
    if (p.sku) codeSet.add(p.sku.trim().toLowerCase());
    if (p.itemCode) codeSet.add(p.itemCode.trim().toLowerCase());
  }

  const resolveBranch = createBranchMatcher(branches);
  const unmapped = new Set<string>();
  const snapshots: DailyStockSnapshot[] = [];
  const validDayDates: Array<{ day: number; dateISO: string; tagCol: number; oosCol: number }> = [];

  for (let i = 0; i < dayCols.length; i++) {
    const dc = dayCols[i];
    const dateISO = formatValidUTCDateISO(periodYear, periodMonth, dc.day);
    if (dateISO) {
      validDayDates.push({ ...dc, dateISO });
    }
  }

  let scannedItemCount = 0;
  let mappedCount = 0;

  for (let r = subHeaderRowIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const rawCode = String(idxItemCode >= 0 ? row[idxItemCode] : '').trim();
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    if (
      !itemCode ||
      itemCode.toLowerCase().startsWith('total') ||
      itemCode.toLowerCase() === 'item code'
    ) {
      continue;
    }

    scannedItemCount++;
    const itemName = idxItemName >= 0 ? String(row[idxItemName] ?? '').trim() : '';
    const statusRaw = idxStatus >= 0 ? String(row[idxStatus] ?? '').trim() : '';
    const siteStr = String(idxSiteCol >= 0 ? row[idxSiteCol] : fallbackSiteStr).trim();
    const branchId = resolveBranch(siteStr);
    const isMapped = codeSet.has(itemCode.toLowerCase());
    if (!isMapped) unmapped.add(itemCode);

    for (let d = 0; d < validDayDates.length; d++) {
      const col = validDayDates[d];
      const oosRaw = row[col.oosCol];
      if (!isOosYesFlag(oosRaw)) continue;

      const rawTag =
        col.tagCol >= 0
          ? String(row[col.tagCol] ?? '')
              .trim()
              .replace(/\.0+$/, '')
              .toUpperCase()
          : '';

      if (isMapped) mappedCount++;

      snapshots.push({
        dateISO: col.dateISO,
        branchId,
        itemCode,
        qty: 0,
        ...(itemName ? { itemName } : {}),
        ...(rawTag ? { tag: rawTag } : {}),
        ...(statusRaw ? { status: statusRaw } : {}),
        isOosReport: true,
      });
    }
  }

  const coveredDates = validDayDates.map((d) => d.dateISO);

  return {
    snapshots,
    mappedCount,
    unmappedCodes: Array.from(unmapped),
    coveredDates,
    isOosReport: true,
    isOosByItemMatrix: true,
    scannedItemCount,
    detectedSite: fallbackSiteStr || undefined,
    detectedPeriod:
      detectedPeriodText ||
      `${String(periodMonth).padStart(2, '0')}/${periodYear}`,
  };
}

export function parseDailyStockRows(
  rows: unknown[][],
  branches: Branch[],
  masterProducts: Product[],
  fileName?: string
): ParsedDailyStockResult {
  // 1. Auto-detect wide-matrix "OUT OF STOCK BY ITEM" internal ERP export first
  const matrixParsed = tryParseOosByItemMatrixRows(rows, branches, masterProducts, fileName);
  if (matrixParsed) {
    return matrixParsed;
  }

  // 2. Fallback to flat "OUT OF STOCK" / standard "Stok Harian" rows
  const { headerIndex, headers, metadataSite } = detectHeaderRow(rows, [
    'Out of Stock Date',
    'Item Code',
    'Item Name',
    'Base Qty',
    'SKU',
    'Qty',
    'Stok',
    'Date',
    'Tanggal',
  ]);

  const idxDate = findColIndex(headers, [
    'Out of Stock Date',
    'OOS Date',
    'Date',
    'Tanggal',
  ]);
  const idxSite = findColIndex(headers, ['Site', 'Cabang', 'Toko', 'Outlet', 'Branch', 'Store']);
  const idxItemCode = findColIndex(headers, ['Item Code', 'ItemCode', 'SKU', 'Kode']);
  const idxItemName = findColIndex(headers, ['Item Name', 'Product Name', 'Nama Produk', 'Nama Item']);
  const idxQty = findColIndex(headers, ['Base Qty', 'BaseQty', 'Qty', 'Stok', 'Stock', 'Ending Stock', 'Saldo']);
  const idxTag = findColIndex(headers, ['Tag', 'Kode Tag', 'Tag Product', 'Tag Produk']);
  const idxTagValue = findColIndex(headers, ['Tag Value', 'Tag Description', 'Deskripsi Tag']);
  const idxStatus = findColIndex(headers, ['Status', 'Item Status']);

  // Detect internal ERP "OUT OF STOCK" export format (e.g. Row 1: "OUT OF STOCK" or header "Out of Stock Date")
  let hasOosTitle = false;
  for (let r = 0; r <= Math.min(headerIndex, 6); r++) {
    const rowText = (rows[r] || []).map((c) => String(c ?? '').trim().toLowerCase()).join(' ');
    if (rowText.includes('out of stock')) {
      hasOosTitle = true;
      break;
    }
  }
  const isOosReport =
    hasOosTitle ||
    headers.some((h) => normKey(h).includes('outofstock') || normKey(h) === 'oosdate');

  // If Site metadata wasn't present in rows, try inferring from fileName against known branches
  let fallbackSiteStr = metadataSite;
  if (!fallbackSiteStr && fileName) {
    const cleanFile = fileName.toLowerCase();
    for (let i = 0; i < branches.length; i++) {
      const b = branches[i];
      const shortName = b.name.toLowerCase().replace(/^(outlet|cabang)\s+/i, '').trim();
      if (
        (shortName.length >= 2 && cleanFile.includes(shortName)) ||
        (b.code && b.code.length >= 2 && cleanFile.includes(b.code.toLowerCase()))
      ) {
        fallbackSiteStr = b.name;
        break;
      }
    }
  }

  const codeSet = new Set<string>();
  for (let i = 0; i < masterProducts.length; i++) {
    const p = masterProducts[i];
    if (p.sku) codeSet.add(p.sku.trim().toLowerCase());
    if (p.itemCode) codeSet.add(p.itemCode.trim().toLowerCase());
  }
  const resolveBranch = createBranchMatcher(branches);
  const dateCache = new Map<string, string>();
  const unmapped = new Set<string>();
  const snapshots: DailyStockSnapshot[] = [];
  let mappedCount = 0;
  let lastValidDateISO = new Date().toISOString().slice(0, 10);

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const rawCode = String(idxItemCode >= 0 ? row[idxItemCode] : '').trim();
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    if (!itemCode || itemCode.toLowerCase().startsWith('total') || itemCode.toLowerCase() === 'item code') continue;

    // Skip blank/unfilled Qty cells on standard stock sheets; on OOS reports default blank qty to 0
    if (!isOosReport && idxQty >= 0 && String(row[idxQty] ?? '').trim() === '') continue;

    const rawDate = idxDate >= 0 ? row[idxDate] : '';
    const dateCacheKey = typeof rawDate === 'number' ? `#${rawDate}` : String(rawDate ?? '');
    let parsedDate = dateCache.get(dateCacheKey);
    if (parsedDate === undefined) {
      parsedDate = parseAnyDateISO(rawDate);
      dateCache.set(dateCacheKey, parsedDate);
    }
    if (parsedDate) lastValidDateISO = parsedDate;
    const dateISO = parsedDate || parseFlexDateISO(rawDate, lastValidDateISO);

    const siteStr = String(idxSite >= 0 ? row[idxSite] : fallbackSiteStr).trim();
    const branchId = resolveBranch(siteStr);
    const qty = Math.max(0, Math.round(parseLocaleNumber(idxQty >= 0 ? row[idxQty] : 0)));

    const itemName = idxItemName >= 0 ? String(row[idxItemName] ?? '').trim() : '';
    const rawTag = idxTag >= 0 ? String(row[idxTag] ?? '').trim().replace(/\.0+$/, '').toUpperCase() : '';
    const tagValue = idxTagValue >= 0 ? String(row[idxTagValue] ?? '').trim() : '';
    const statusRaw = idxStatus >= 0 ? String(row[idxStatus] ?? '').trim() : '';

    if (codeSet.has(itemCode.toLowerCase())) {
      mappedCount++;
    } else {
      unmapped.add(itemCode);
    }

    snapshots.push({
      dateISO,
      branchId,
      itemCode,
      qty,
      ...(itemName ? { itemName } : {}),
      ...(rawTag ? { tag: rawTag } : {}),
      ...(tagValue ? { tagValue } : {}),
      ...(statusRaw ? { status: statusRaw } : {}),
      ...(isOosReport ? { isOosReport: true } : {}),
    });
  }

  const coveredDates = Array.from(new Set(snapshots.map((s) => s.dateISO))).sort();

  return {
    snapshots,
    mappedCount,
    unmappedCodes: Array.from(unmapped),
    coveredDates,
    isOosReport,
    detectedSite: fallbackSiteStr || undefined,
  };
}

/* -------------------------------------------------------------------------- */
/* 5. Parse DAILY SALES PERFORMANCE (SPD, STD & APC Export ERP)               */
/* -------------------------------------------------------------------------- */
function parseStrictDateISO(raw: unknown): string {
  return parseAnyDateISO(raw);
}

function extractGroupDateFromLabel(text: string): string {
  const match = text.match(/(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}|\d{1,2}[\s-][a-zA-Z]{3,}[\s-]\d{2,4})/);
  return match ? parseAnyDateISO(match[1]) : '';
}

function inferCityFromSiteName(siteName: string): string {
  const lower = siteName.toLowerCase();
  if (lower.includes('malang')) return 'Malang';
  if (lower.includes('sidoarjo')) return 'Sidoarjo';
  if (lower.includes('gresik')) return 'Gresik';
  if (lower.includes('jakarta') || lower.includes('kemang')) return 'Jakarta';
  if (lower.includes('bandung') || lower.includes('dago')) return 'Bandung';
  return 'Surabaya';
}

function findBranchExactOrAlias(siteRaw: string, list: Branch[]): Branch | undefined {
  const clean = siteRaw.trim().toLowerCase();
  if (!clean) return undefined;
  const cleanNoPrefix = clean.replace(/^(outlet|cabang)\s+/i, '').trim();

  return list.find((b) => {
    const bName = b.name.trim().toLowerCase();
    const bNoPrefix = bName.replace(/^(outlet|cabang)\s+/i, '').trim();
    return (
      b.id.toLowerCase() === clean ||
      b.code.toLowerCase() === clean ||
      bName === clean ||
      (cleanNoPrefix.length >= 3 && bNoPrefix === cleanNoPrefix)
    );
  });
}

function makeBranchIdFromSite(siteName: string, usedIds: Set<string>): string {
  const slug = siteName
    .toLowerCase()
    .replace(/^(outlet|cabang)\s+/i, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 20) || 'outlet';
  let candidate = `br-${slug}`;
  let i = 2;
  while (usedIds.has(candidate)) {
    candidate = `br-${slug}-${i}`;
    i++;
  }
  usedIds.add(candidate);
  return candidate;
}

interface MetricBlockCols {
  actual: number;
  lm: number;
  ly: number;
  growthLm: number;
  growthLy: number;
}

function resolveMetricBlock(
  headers: string[],
  startCol: number,
  endColExclusive: number
): MetricBlockCols {
  const block: MetricBlockCols = {
    actual: startCol,
    lm: -1,
    ly: -1,
    growthLm: -1,
    growthLy: -1,
  };

  for (let c = startCol; c < endColExclusive; c++) {
    const k = normKey(headers[c]);
    if (k === 'actual' || k.endsWith('actual') || k === 'aktual' || k.endsWith('aktual')) {
      block.actual = c;
    } else if (
      (k.includes('growth') || k.includes('grt') || k.includes('pertumbuhan')) &&
      (k.includes('month') || k.includes('lm') || k.includes('bulan'))
    ) {
      block.growthLm = c;
    } else if (
      (k.includes('growth') || k.includes('grt') || k.includes('pertumbuhan')) &&
      (k.includes('year') || k.includes('ly') || k.includes('tahun'))
    ) {
      block.growthLy = c;
    } else if (
      k === 'lastmonth' ||
      k === 'lm' ||
      k === 'bulanlalu' ||
      k.includes('lastmonth') ||
      k.includes('bulanlalu') ||
      k.endsWith('lm')
    ) {
      block.lm = c;
    } else if (
      k === 'lastyear' ||
      k === 'ly' ||
      k === 'tahunlalu' ||
      k.includes('lastyear') ||
      k.includes('tahunlalu') ||
      k.endsWith('ly')
    ) {
      block.ly = c;
    }
  }

  return block;
}

export interface ParsedDailySalesPerfResult {
  records: DailySalesPerfRecord[];
  discoveredBranches: Branch[];
  distinctDates: string[];
  outletNames: string[];
  skippedSubtotalRows: number;
  skippedZeroRows: number;
  detectedPeriod: string;
  totalSpdActual: number;
  totalStdActual: number;
  avgApcActual: number;
}

type PivotPerfMetric = 'spd' | 'std' | 'apc';

function detectPivotMetricToken(raw: unknown): PivotPerfMetric | null {
  const k = normKey(raw);
  if (!k) return null;
  if (
    k === 'std' ||
    k === 'stdactual' ||
    k === 'struk' ||
    k === 'strukperday' ||
    k === 'transaksi' ||
    k === 'trx' ||
    k === 'jmlstruk' ||
    k === 'jumlahstruk' ||
    k === 'tc'
  ) {
    return 'std';
  }
  if (
    k === 'spd' ||
    k === 'spdactual' ||
    k === 'salesperday' ||
    k === 'ns' ||
    k === 'netsales' ||
    k === 'sales' ||
    k === 'omzet' ||
    k === 'omset' ||
    k === 'dpp'
  ) {
    return 'spd';
  }
  if (
    k === 'apc' ||
    k === 'apcactual' ||
    k === 'averagepurchase' ||
    k === 'avgpurchase' ||
    k === 'basket' ||
    k === 'basketsize'
  ) {
    return 'apc';
  }
  return null;
}

function isIgnoredPivotHeader(raw: unknown): boolean {
  const k = normKey(raw);
  if (!k) return true;
  return (
    k === 'months' ||
    k === 'month' ||
    k === 'bulan' ||
    k === 'bln' ||
    k === 'tanggal' ||
    k === 'tgl' ||
    k === 'date' ||
    k === 'dodate' ||
    k === 'tglhjr' ||
    k === 'tglhijriyah' ||
    k === 'tglhijri' ||
    k === 'hijriyah' ||
    k === 'hijri' ||
    k === 'day' ||
    k === 'hari' ||
    k === 'total' ||
    k === 'grandtotal' ||
    k === 'subtotal' ||
    k === 'allstore' ||
    k === 'allstores' ||
    k === 'all' ||
    k === 'samestore' ||
    k === 'newstore' ||
    k === 'average' ||
    k === 'avg' ||
    k === 'ratarata' ||
    k === 'keterangan' ||
    k === 'event' ||
    k === 'notes' ||
    k === 'note' ||
    k === 'no' ||
    k === 'tahun' ||
    k === 'year' ||
    k.startsWith('total') ||
    k.startsWith('grandtotal') ||
    k.startsWith('subtotal')
  );
}

function parseMonthHintCell(raw: unknown): number {
  const str = String(raw ?? '').trim().toLowerCase();
  if (!str) return 0;
  if (MONTH_TOKEN_MAP[str]) return MONTH_TOKEN_MAP[str];
  const firstWord = str.split(/[\s\-_/.,]+/)[0];
  if (firstWord && MONTH_TOKEN_MAP[firstWord]) return MONTH_TOKEN_MAP[firstWord];
  return 0;
}

function parsePivotDateISO(
  raw: unknown,
  monthHint: number,
  preferMDY: boolean
): string {
  if (raw instanceof Date || typeof raw === 'number') {
    return parseAnyDateISO(raw);
  }
  let str = String(raw ?? '').trim();
  if (!str) return '';
  if (/^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}\s+\d{1,2}:\d{2}/.test(str)) {
    str = str.split(/\s+/)[0];
  }
  const m = str.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$/);
  if (m) {
    const p1 = Number(m[1]);
    const p2 = Number(m[2]);
    let yyyy = Number(m[3]);
    if (yyyy < 100) yyyy += 2000;

    // 1. Disambiguate using Months column hint (e.g. Months="Jan" + "1/2/2024" -> 2024-01-02)
    if (monthHint >= 1 && monthHint <= 12) {
      if (p1 === monthHint && p2 !== monthHint && p2 <= 31) {
        return formatValidUTCDateISO(yyyy, p1, p2);
      }
      if (p2 === monthHint && p1 !== monthHint && p1 <= 31) {
        return formatValidUTCDateISO(yyyy, p2, p1);
      }
    }
    // 2. Unambiguous component > 12
    if (p2 > 12 && p1 <= 12) {
      return formatValidUTCDateISO(yyyy, p1, p2);
    }
    if (p1 > 12 && p2 <= 12) {
      return formatValidUTCDateISO(yyyy, p2, p1);
    }
    // 3. Column-wide detected order (MDY vs DMY)
    return preferMDY
      ? formatValidUTCDateISO(yyyy, p1, p2)
      : formatValidUTCDateISO(yyyy, p2, p1);
  }
  return parseAnyDateISO(raw);
}

function tryParsePivotDailySalesPerformanceRows(
  rows: unknown[][],
  existingBranches: Branch[],
  sheetName = ''
): ParsedDailySalesPerfResult | null {
  interface PivotColumnDef {
    colIdx: number;
    storeName: string;
    metric: PivotPerfMetric;
  }

  let headerIndex = -1;
  let dataStartRow = -1;
  let idxDate = -1;
  let idxMonth = -1;
  let pivotCols: PivotColumnDef[] = [];

  const sheetMetricHint: PivotPerfMetric | null = (() => {
    const lower = sheetName.toLowerCase();
    if (/\bstd\b|struk/.test(lower)) return 'std';
    if (/\bspd\b|sales/.test(lower)) return 'spd';
    if (/\bapc\b/.test(lower)) return 'apc';
    return null;
  })();

  const maxScan = Math.min(35, rows.length);
  for (let r = 0; r < maxScan; r++) {
    const row = rows[r] || [];
    if (isRowEmptyFast(row)) continue;
    const normCells = row.map(normKey);

    // Must NOT be a flat ERP table with a row-level Site/Outlet column
    const hasFlatSiteCol = normCells.some(
      (c) =>
        c === 'site' ||
        c === 'outlet' ||
        c === 'cabang' ||
        c === 'branch' ||
        c === 'store' ||
        c === 'toko'
    );
    if (hasFlatSiteCol) continue;

    // Locate Gregorian date column (TANGGAL / DATE / DO DATE), never TGL HJR / HIJRIYAH
    const dateCol = normCells.findIndex(
      (c) => c === 'tanggal' || c === 'date' || c === 'dodate' || c === 'tgl'
    );
    if (dateCol < 0) continue;

    const monthCol = normCells.findIndex(
      (c) => c === 'months' || c === 'month' || c === 'bulan' || c === 'bln'
    );

    // Strategy A: 2-row multi-header (Row r = store names, Row r+1 = STD / SPD / APC sub-headers)
    const subRow = r + 1 < rows.length ? rows[r + 1] || [] : [];
    const subCols: PivotColumnDef[] = [];
    const colCount = Math.max(row.length, subRow.length);
    let activeStoreName = '';

    for (let c = 0; c < colCount; c++) {
      const topRaw = String(row[c] ?? '').trim();
      const subMetric = detectPivotMetricToken(subRow[c]);

      if (topRaw) {
        if (isIgnoredPivotHeader(topRaw)) {
          activeStoreName = '';
        } else {
          activeStoreName = topRaw;
        }
      }

      if (subMetric && activeStoreName) {
        subCols.push({
          colIdx: c,
          storeName: activeStoreName,
          metric: subMetric,
        });
      }
    }

    if (subCols.length > 0) {
      headerIndex = r;
      dataStartRow = r + 2;
      idxDate = dateCol;
      idxMonth = monthCol;
      pivotCols = subCols;
      break;
    }

    // Strategy B: 1-row header with combined "STORE STD" or plain store columns + sheet name hint
    const singleCols: PivotColumnDef[] = [];
    for (let c = 0; c < row.length; c++) {
      if (c === dateCol || c === monthCol) continue;
      const topRaw = String(row[c] ?? '').trim();
      if (!topRaw || isIgnoredPivotHeader(topRaw)) continue;

      const combinedMatch = topRaw.match(
        /^(.*?)\s*[-_/(\s]+(SPD|STD|APC|STRUK)\)?$/i
      );
      if (combinedMatch && combinedMatch[1].trim()) {
        const mTok = detectPivotMetricToken(combinedMatch[2]);
        if (mTok && !isIgnoredPivotHeader(combinedMatch[1])) {
          singleCols.push({
            colIdx: c,
            storeName: combinedMatch[1].trim(),
            metric: mTok,
          });
          continue;
        }
      }

      if (sheetMetricHint) {
        singleCols.push({
          colIdx: c,
          storeName: topRaw,
          metric: sheetMetricHint,
        });
      }
    }

    if (singleCols.length > 0) {
      headerIndex = r;
      dataStartRow = r + 1;
      idxDate = dateCol;
      idxMonth = monthCol;
      pivotCols = singleCols;
      break;
    }
  }

  if (headerIndex < 0 || pivotCols.length === 0 || idxDate < 0) {
    return null;
  }

  // Auto-detect MDY vs DMY for string dates in the TANGGAL column
  let mdyVotes = 0;
  let dmyVotes = 0;
  let prevP1 = -1;
  let prevP2 = -1;
  const probeLimit = Math.min(rows.length, dataStartRow + 80);
  for (let r = dataStartRow; r < probeLimit; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;
    const rawDate = row[idxDate];
    if (typeof rawDate !== 'string') continue;
    const m = rawDate.trim().match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})/);
    if (!m) continue;
    const p1 = Number(m[1]);
    const p2 = Number(m[2]);
    if (p2 > 12 && p1 <= 12) mdyVotes += 5;
    if (p1 > 12 && p2 <= 12) dmyVotes += 5;

    const mHint = idxMonth >= 0 ? parseMonthHintCell(row[idxMonth]) : 0;
    if (mHint > 0) {
      if (p1 === mHint && p2 !== mHint) mdyVotes += 3;
      if (p2 === mHint && p1 !== mHint) dmyVotes += 3;
    }

    if (prevP1 >= 0) {
      if (p1 === prevP1 && p2 === prevP2 + 1) mdyVotes += 2;
      if (p2 === prevP2 && p1 === prevP1 + 1) dmyVotes += 2;
    }
    prevP1 = p1;
    prevP2 = p2;
  }
  const preferMDY = mdyVotes > dmyVotes;

  const usedBranchIds = new Set(existingBranches.map((b) => b.id));
  const discoveredMap = new Map<string, Branch>();
  const resolvePivotBranch = (storeName: string): Branch => {
    const existing =
      findBranchExactOrAlias(storeName, existingBranches) ??
      discoveredMap.get(storeName.toLowerCase());
    if (existing) return existing;
    const id = makeBranchIdFromSite(storeName, usedBranchIds);
    const nextNum = existingBranches.length + discoveredMap.size + 1;
    const created: Branch = {
      id,
      code: `OUT-${String(nextNum).padStart(2, '0')}`,
      name: storeName,
      city: inferCityFromSiteName(storeName),
      manager: 'Kepala Toko',
      storeType: 'Same Store',
      status: 'aktif',
    };
    discoveredMap.set(storeName.toLowerCase(), created);
    return created;
  };

  // Map canonical key -> accumulated values across store columns on that date
  const recordMap = new Map<string, DailySalesPerfRecord>();
  let skippedSubtotalRows = 0;
  let skippedZeroRows = 0;
  const detectedMetrics = new Set<PivotPerfMetric>();
  pivotCols.forEach((c) => detectedMetrics.add(c.metric));

  for (let r = dataStartRow; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const rawMonth = idxMonth >= 0 ? row[idxMonth] : '';
    const monthStrLower = String(rawMonth ?? '').trim().toLowerCase();
    const rawDate = row[idxDate];
    const dateStrLower = String(rawDate ?? '').trim().toLowerCase();

    if (
      monthStrLower.startsWith('total') ||
      monthStrLower.startsWith('grand total') ||
      monthStrLower.startsWith('subtotal') ||
      dateStrLower.startsWith('total') ||
      dateStrLower.startsWith('grand total') ||
      dateStrLower.startsWith('subtotal')
    ) {
      skippedSubtotalRows++;
      continue;
    }

    const monthHint = idxMonth >= 0 ? parseMonthHintCell(rawMonth) : 0;
    const dateISO = parsePivotDateISO(rawDate, monthHint, preferMDY);
    if (!dateISO) {
      skippedSubtotalRows++;
      continue;
    }

    // Group all pivot columns on this row by storeName
    const rowByStore = new Map<string, { spd: number; std: number; apc: number }>();
    for (let i = 0; i < pivotCols.length; i++) {
      const col = pivotCols[i];
      const rawVal = row[col.colIdx];
      if (rawVal === '' || rawVal === null || rawVal === undefined) continue;
      const val = parseLocaleNumber(rawVal);
      if (val <= 0) continue;

      let bucket = rowByStore.get(col.storeName);
      if (!bucket) {
        bucket = { spd: 0, std: 0, apc: 0 };
        rowByStore.set(col.storeName, bucket);
      }
      if (col.metric === 'spd') bucket.spd = val;
      else if (col.metric === 'std') bucket.std = val;
      else if (col.metric === 'apc') bucket.apc = val;
    }

    if (rowByStore.size === 0) {
      skippedZeroRows++;
      continue;
    }

    rowByStore.forEach((vals, storeName) => {
      if (vals.spd <= 0 && vals.std <= 0 && vals.apc <= 0) {
        skippedZeroRows++;
        return;
      }
      const branch = resolvePivotBranch(storeName);
      const canonicalId = `${branch.id}::${dateISO}`;
      const prev = recordMap.get(canonicalId);

      const spdActual = round2(vals.spd > 0 ? vals.spd : prev?.spdActual ?? 0);
      const stdActual = round2(vals.std > 0 ? vals.std : prev?.stdActual ?? 0);
      const apcRaw = vals.apc > 0 ? vals.apc : prev?.apcActual ?? 0;
      const apcActual = round2(
        apcRaw > 0 ? apcRaw : spdActual > 0 && stdActual > 0 ? spdActual / stdActual : 0
      );

      recordMap.set(canonicalId, {
        id: canonicalId,
        dateISO,
        dayLabel: dateISO,
        branchId: branch.id,
        siteName: branch.name,
        source: 'imported',
        spdActual,
        spdLm: prev?.spdLm ?? 0,
        spdLy: prev?.spdLy ?? 0,
        spdGrowthLmPct: prev?.spdGrowthLmPct ?? null,
        spdGrowthLyPct: prev?.spdGrowthLyPct ?? null,
        stdActual,
        stdLm: prev?.stdLm ?? 0,
        stdLy: prev?.stdLy ?? 0,
        stdGrowthLmPct: prev?.stdGrowthLmPct ?? null,
        stdGrowthLyPct: prev?.stdGrowthLyPct ?? null,
        apcActual,
        apcLm: prev?.apcLm ?? 0,
        apcLy: prev?.apcLy ?? 0,
        apcGrowthLmPct: prev?.apcGrowthLmPct ?? null,
        apcGrowthLyPct: prev?.apcGrowthLyPct ?? null,
      });
    });
  }

  const records = Array.from(recordMap.values()).sort((a, b) => {
    if (a.dateISO !== b.dateISO) return a.dateISO.localeCompare(b.dateISO);
    return a.siteName.localeCompare(b.siteName);
  });

  const distinctDates = Array.from(new Set(records.map((r) => r.dateISO))).sort();
  const outletNames = Array.from(new Set(records.map((r) => r.siteName)));
  const totalSpdActual = records.reduce((s, r) => s + r.spdActual, 0);
  const totalStdActual = records.reduce((s, r) => s + r.stdActual, 0);
  const avgApcActual = totalStdActual > 0 ? totalSpdActual / totalStdActual : 0;

  const metricSummary = Array.from(detectedMetrics)
    .map((m) => m.toUpperCase())
    .join('/');
  const years = Array.from(new Set(distinctDates.map((d) => d.slice(0, 4)))).sort();
  const yearLabel =
    years.length === 1
      ? years[0]
      : years.length > 1
        ? `${years[0]}–${years[years.length - 1]}`
        : '';

  return {
    records,
    discoveredBranches: Array.from(discoveredMap.values()),
    distinctDates,
    outletNames,
    skippedSubtotalRows,
    skippedZeroRows,
    detectedPeriod: `Format Pivot ${metricSummary}${yearLabel ? ` (${yearLabel})` : ''}`,
    totalSpdActual,
    totalStdActual,
    avgApcActual,
  };
}

export function parseDailySalesPerformanceRows(
  rows: unknown[][],
  existingBranches: Branch[],
  sheetName = ''
): ParsedDailySalesPerfResult {
  // First try pivot/crosstab format (Months | TANGGAL | TGL HJR | Hijriyah | <STORE> / <STD|SPD|APC>)
  const pivotResult = tryParsePivotDailySalesPerformanceRows(rows, existingBranches, sheetName);
  if (pivotResult && pivotResult.records.length > 0) {
    return pivotResult;
  }

  let detectedPeriod = '';
  let headerIndex = -1;

  for (let r = 0; r < Math.min(35, rows.length); r++) {
    const row = rows[r] || [];
    const col0 = String(row[0] ?? '').trim().toLowerCase();
    if (col0.startsWith('period') || col0.startsWith('periode')) {
      detectedPeriod = String(row[1] ?? row[2] ?? '').trim();
    }
    const normCells = row.map(normKey);
    const hasSite = normCells.some(
      (c) => c === 'site' || c === 'outlet' || c === 'cabang' || c === 'branch' || c === 'store' || c === 'toko'
    );
    const hasDate = normCells.some(
      (c) => c === 'dodate' || c === 'date' || c === 'tanggal' || c === 'tgl'
    );
    const actualCount = normCells.filter((c) => c === 'actual' || c.includes('spd')).length;
    if ((hasSite && hasDate) || (hasDate && actualCount >= 2)) {
      headerIndex = r;
      break;
    }
  }

  if (headerIndex === -1) {
    headerIndex = 0;
  }

  const headers = (rows[headerIndex] || []).map((c) => String(c ?? '').trim());
  const groupRow = headerIndex > 0 ? (rows[headerIndex - 1] || []).map((c) => String(c ?? '').trim()) : [];

  const idxSite = findColIndex(headers, ['Site', 'Outlet', 'Cabang', 'Branch', 'Store', 'Toko']);
  const idxDate = findColIndex(headers, ['DO Date', 'Date', 'Tanggal', 'Tgl']);
  const idxDay = findColIndex(headers, ['DO Day', 'Day', 'Hari']);

  // Detect SPD, STD, APC block boundaries via Group Header Row first, fallback to "Actual" occurrences
  const normGroup = groupRow.map((g) => g.toLowerCase());
  const spdGroupIdx = normGroup.findIndex((g) => g.includes('sales per day') || g.includes('(spd)'));
  const stdGroupIdx = normGroup.findIndex((g) => g.includes('struk per day') || g.includes('(std)'));
  const apcGroupIdx = normGroup.findIndex(
    (g) => g.includes('average purchase') || g.includes('(apc)')
  );

  let spdStart = spdGroupIdx;
  let stdStart = stdGroupIdx;
  let apcStart = apcGroupIdx;

  if (spdStart < 0 || stdStart < 0 || apcStart < 0) {
    const actualPositions: number[] = [];
    headers.forEach((h, i) => {
      if (normKey(h) === 'actual') actualPositions.push(i);
    });
    if (actualPositions.length >= 3) {
      spdStart = spdStart >= 0 ? spdStart : actualPositions[0];
      stdStart = stdStart >= 0 ? stdStart : actualPositions[1];
      apcStart = apcStart >= 0 ? apcStart : actualPositions[2];
    } else {
      // Fallback compact columns: SPD, STD, APC directly
      const colSpd = findColIndex(headers, ['SPD', 'SPD Actual', 'Net Sales']);
      const colStd = findColIndex(headers, ['STD', 'STD Actual', 'Transaksi']);
      const colApc = findColIndex(headers, ['APC', 'APC Actual']);
      spdStart = colSpd >= 0 ? colSpd : 3;
      stdStart = colStd >= 0 ? colStd : spdStart + 1;
      apcStart = colApc >= 0 ? colApc : stdStart + 1;
    }
  }

  const spdBlock = resolveMetricBlock(headers, spdStart, Math.max(spdStart + 1, stdStart));
  const stdBlock = resolveMetricBlock(headers, stdStart, Math.max(stdStart + 1, apcStart));
  const apcBlock = resolveMetricBlock(headers, apcStart, headers.length);

  const usedBranchIds = new Set(existingBranches.map((b) => b.id));
  const discoveredMap = new Map<string, Branch>();
  const siteTotals = new Map<string, { lySpd: number; lyStd: number }>();

  const rawRecords: DailySalesPerfRecord[] = [];
  let skippedSubtotalRows = 0;
  let skippedZeroRows = 0;
  let currentGroupDateISO = '';

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;

    const siteRaw = String(idxSite >= 0 ? row[idxSite] : row[0] ?? '').trim();
    const lowerSite = siteRaw.toLowerCase();
    const rawDateCell = idxDate >= 0 ? row[idxDate] : row[1];
    const dateCellStr = String(rawDateCell ?? '').trim().toLowerCase();

    // Capture date from grouped header / summary rows like "DO Date: 2026-11-01 - 6 items"
    if (lowerSite.startsWith('do date') || dateCellStr.startsWith('do date') || lowerSite.includes('items')) {
      const grpDate = extractGroupDateFromLabel(`${siteRaw} ${String(rawDateCell ?? '')}`);
      if (grpDate) currentGroupDateISO = grpDate;
      skippedSubtotalRows++;
      continue;
    }

    // Skip subtotal / grand total rows or pure Excel serial numbers accidentally placed in Site column
    if (
      !siteRaw ||
      /^\d{4,6}(\.\d+)?$/.test(siteRaw) ||
      lowerSite.startsWith('total') ||
      lowerSite.startsWith('grand total') ||
      lowerSite.startsWith('subtotal')
    ) {
      skippedSubtotalRows++;
      continue;
    }

    const parsedDate = parseStrictDateISO(rawDateCell);
    const dateISO = parsedDate || (String(rawDateCell ?? '').trim() === '' ? currentGroupDateISO : '');
    if (!dateISO) {
      skippedSubtotalRows++;
      continue;
    }
    currentGroupDateISO = dateISO;

    const dayLabel = idxDay >= 0 ? String(row[idxDay] ?? '').trim() : '';

    const spdActual = parseLocaleNumber(row[spdBlock.actual]);
    const spdLm = spdBlock.lm >= 0 ? parseLocaleNumber(row[spdBlock.lm]) : 0;
    const spdLy = spdBlock.ly >= 0 ? parseLocaleNumber(row[spdBlock.ly]) : 0;

    const stdActual = parseLocaleNumber(row[stdBlock.actual]);
    const stdLm = stdBlock.lm >= 0 ? parseLocaleNumber(row[stdBlock.lm]) : 0;
    const stdLy = stdBlock.ly >= 0 ? parseLocaleNumber(row[stdBlock.ly]) : 0;

    const apcRaw = parseLocaleNumber(row[apcBlock.actual]);
    const apcActual = apcRaw > 0 ? apcRaw : stdActual > 0 ? spdActual / stdActual : 0;

    // Ignore rows where actual sales/transaction values are 0 (e.g. future dates up to end of month)
    if (spdActual <= 0 && stdActual <= 0 && apcActual <= 0) {
      skippedZeroRows++;
      continue;
    }

    // Match or discover branch only for rows with actual data (> 0)
    let matchedBranch =
      findBranchExactOrAlias(siteRaw, existingBranches) ??
      discoveredMap.get(siteRaw.toLowerCase());

    if (!matchedBranch) {
      const id = makeBranchIdFromSite(siteRaw, usedBranchIds);
      const nextNum = existingBranches.length + discoveredMap.size + 1;
      matchedBranch = {
        id,
        code: `OUT-${String(nextNum).padStart(2, '0')}`,
        name: siteRaw,
        city: inferCityFromSiteName(siteRaw),
        manager: 'Kepala Toko',
        storeType: 'Same Store',
        status: 'aktif',
      };
      discoveredMap.set(siteRaw.toLowerCase(), matchedBranch);
    }

    const spdGrowthLmPct =
      spdBlock.growthLm >= 0 && String(row[spdBlock.growthLm] ?? '').trim() !== ''
        ? parseLocaleNumber(row[spdBlock.growthLm])
        : spdLm > 0
          ? ((spdActual - spdLm) / spdLm) * 100
          : null;
    const spdGrowthLyPct =
      spdBlock.growthLy >= 0 && String(row[spdBlock.growthLy] ?? '').trim() !== ''
        ? parseLocaleNumber(row[spdBlock.growthLy])
        : spdLy > 0
          ? ((spdActual - spdLy) / spdLy) * 100
          : null;

    const stdGrowthLmPct =
      stdBlock.growthLm >= 0 && String(row[stdBlock.growthLm] ?? '').trim() !== ''
        ? parseLocaleNumber(row[stdBlock.growthLm])
        : stdLm > 0
          ? ((stdActual - stdLm) / stdLm) * 100
          : null;
    const stdGrowthLyPct =
      stdBlock.growthLy >= 0 && String(row[stdBlock.growthLy] ?? '').trim() !== ''
        ? parseLocaleNumber(row[stdBlock.growthLy])
        : stdLy > 0
          ? ((stdActual - stdLy) / stdLy) * 100
          : null;

    const apcLmRaw = apcBlock.lm >= 0 ? parseLocaleNumber(row[apcBlock.lm]) : 0;
    const apcLm = apcLmRaw > 0 ? apcLmRaw : stdLm > 0 ? spdLm / stdLm : 0;
    const apcLyRaw = apcBlock.ly >= 0 ? parseLocaleNumber(row[apcBlock.ly]) : 0;
    const apcLy = apcLyRaw > 0 ? apcLyRaw : stdLy > 0 ? spdLy / stdLy : 0;
    const apcGrowthLmPct =
      apcBlock.growthLm >= 0 && String(row[apcBlock.growthLm] ?? '').trim() !== ''
        ? parseLocaleNumber(row[apcBlock.growthLm])
        : apcLm > 0
          ? ((apcActual - apcLm) / apcLm) * 100
          : null;
    const apcGrowthLyPct =
      apcBlock.growthLy >= 0 && String(row[apcBlock.growthLy] ?? '').trim() !== ''
        ? parseLocaleNumber(row[apcBlock.growthLy])
        : apcLy > 0
          ? ((apcActual - apcLy) / apcLy) * 100
          : null;

    const prevStat = siteTotals.get(matchedBranch.id) ?? { lySpd: 0, lyStd: 0 };
    prevStat.lySpd += spdLy;
    prevStat.lyStd += stdLy;
    siteTotals.set(matchedBranch.id, prevStat);

    rawRecords.push({
      id: `${matchedBranch.id}::${dateISO}`,
      dateISO,
      dayLabel,
      branchId: matchedBranch.id,
      siteName: matchedBranch.name,
      source: 'imported',
      spdActual: round2(spdActual),
      spdLm: round2(spdLm),
      spdLy: round2(spdLy),
      spdGrowthLmPct: spdGrowthLmPct !== null ? round2(spdGrowthLmPct) : null,
      spdGrowthLyPct: spdGrowthLyPct !== null ? round2(spdGrowthLyPct) : null,
      stdActual: round2(stdActual),
      stdLm: round2(stdLm),
      stdLy: round2(stdLy),
      stdGrowthLmPct: stdGrowthLmPct !== null ? round2(stdGrowthLmPct) : null,
      stdGrowthLyPct: stdGrowthLyPct !== null ? round2(stdGrowthLyPct) : null,
      apcActual: round2(apcActual),
      apcLm: round2(apcLm),
      apcLy: round2(apcLy),
      apcGrowthLmPct: apcGrowthLmPct !== null ? round2(apcGrowthLmPct) : null,
      apcGrowthLyPct: apcGrowthLyPct !== null ? round2(apcGrowthLyPct) : null,
    });
  }

  // Classify newly discovered branches with 0 LY data as 'New Store'
  const discoveredBranches = Array.from(discoveredMap.values()).map((b) => {
    const stat = siteTotals.get(b.id);
    const isNew = stat ? stat.lySpd === 0 && stat.lyStd === 0 : false;
    return { ...b, storeType: isNew ? ('New Store' as const) : ('Same Store' as const) };
  });

  // Deduplicate same branchId+dateISO canonically (keep latest occurrence)
  const dedupMap = new Map<string, DailySalesPerfRecord>();
  rawRecords.forEach((rec) => {
    const canonicalId = `${rec.branchId.trim()}::${rec.dateISO.trim()}`;
    dedupMap.set(canonicalId, rec.id === canonicalId ? rec : { ...rec, id: canonicalId });
  });
  const records = Array.from(dedupMap.values()).sort((a, b) => {
    if (a.dateISO !== b.dateISO) return a.dateISO.localeCompare(b.dateISO);
    return a.siteName.localeCompare(b.siteName);
  });

  const distinctDates = Array.from(new Set(records.map((r) => r.dateISO))).sort();
  const outletNames = Array.from(new Set(records.map((r) => r.siteName)));
  const totalSpdActual = records.reduce((s, r) => s + r.spdActual, 0);
  const totalStdActual = records.reduce((s, r) => s + r.stdActual, 0);
  const avgApcActual = totalStdActual > 0 ? totalSpdActual / totalStdActual : 0;

  return {
    records,
    discoveredBranches,
    distinctDates,
    outletNames,
    skippedSubtotalRows,
    skippedZeroRows,
    detectedPeriod,
    totalSpdActual,
    totalStdActual,
    avgApcActual,
  };
}

/**
 * Parse ALL sheets in a workbook for DAILY SALES PERFORMANCE (supports multi-sheet workbooks
 * like separate SPD / STD / APC sheets or separate 2024 / 2025 sheets) and merge by (branchId, dateISO).
 */
export function parseDailySalesPerformanceSheets(
  sheets: Array<{ sheetName: string; rows: unknown[][] }>,
  existingBranches: Branch[]
): ParsedDailySalesPerfResult {
  if (sheets.length <= 1) {
    return parseDailySalesPerformanceRows(
      sheets[0]?.rows ?? [],
      existingBranches,
      sheets[0]?.sheetName ?? ''
    );
  }

  const combinedBranches = [...existingBranches];
  const discoveredById = new Map<string, Branch>();
  const mergedMap = new Map<string, DailySalesPerfRecord>();
  let skippedSubtotalRows = 0;
  let skippedZeroRows = 0;
  const periodParts: string[] = [];

  for (const sheet of sheets) {
    const res = parseDailySalesPerformanceRows(sheet.rows, combinedBranches, sheet.sheetName);
    if (res.records.length === 0) continue;

    skippedSubtotalRows += res.skippedSubtotalRows;
    skippedZeroRows += res.skippedZeroRows;
    if (res.detectedPeriod) periodParts.push(res.detectedPeriod);

    for (const b of res.discoveredBranches) {
      if (!discoveredById.has(b.id) && !combinedBranches.some((eb) => eb.id === b.id)) {
        discoveredById.set(b.id, b);
        combinedBranches.push(b);
      }
    }

    for (const rec of res.records) {
      const key = `${rec.branchId.trim()}::${rec.dateISO.trim()}`;
      const prev = mergedMap.get(key);
      if (!prev) {
        mergedMap.set(key, rec.id === key ? rec : { ...rec, id: key });
      } else {
        const spdActual = rec.spdActual > 0 ? rec.spdActual : prev.spdActual;
        const stdActual = rec.stdActual > 0 ? rec.stdActual : prev.stdActual;
        const rawApc = rec.apcActual > 0 ? rec.apcActual : prev.apcActual;
        const apcActual =
          rawApc > 0
            ? rawApc
            : spdActual > 0 && stdActual > 0
              ? round2(spdActual / stdActual)
              : 0;
        mergedMap.set(key, {
          ...prev,
          id: key,
          spdActual,
          stdActual,
          apcActual,
          spdLm: rec.spdLm > 0 ? rec.spdLm : prev.spdLm,
          spdLy: rec.spdLy > 0 ? rec.spdLy : prev.spdLy,
          stdLm: rec.stdLm > 0 ? rec.stdLm : prev.stdLm,
          stdLy: rec.stdLy > 0 ? rec.stdLy : prev.stdLy,
          apcLm: rec.apcLm > 0 ? rec.apcLm : prev.apcLm,
          apcLy: rec.apcLy > 0 ? rec.apcLy : prev.apcLy,
          spdGrowthLmPct: rec.spdGrowthLmPct ?? prev.spdGrowthLmPct,
          spdGrowthLyPct: rec.spdGrowthLyPct ?? prev.spdGrowthLyPct,
          stdGrowthLmPct: rec.stdGrowthLmPct ?? prev.stdGrowthLmPct,
          stdGrowthLyPct: rec.stdGrowthLyPct ?? prev.stdGrowthLyPct,
          apcGrowthLmPct: rec.apcGrowthLmPct ?? prev.apcGrowthLmPct,
          apcGrowthLyPct: rec.apcGrowthLyPct ?? prev.apcGrowthLyPct,
        });
      }
    }
  }

  const records = Array.from(mergedMap.values()).sort((a, b) => {
    if (a.dateISO !== b.dateISO) return a.dateISO.localeCompare(b.dateISO);
    return a.siteName.localeCompare(b.siteName);
  });
  const distinctDates = Array.from(new Set(records.map((r) => r.dateISO))).sort();
  const outletNames = Array.from(new Set(records.map((r) => r.siteName)));
  const totalSpdActual = records.reduce((s, r) => s + r.spdActual, 0);
  const totalStdActual = records.reduce((s, r) => s + r.stdActual, 0);
  const avgApcActual = totalStdActual > 0 ? totalSpdActual / totalStdActual : 0;

  return {
    records,
    discoveredBranches: Array.from(discoveredById.values()),
    distinctDates,
    outletNames,
    skippedSubtotalRows,
    skippedZeroRows,
    detectedPeriod: Array.from(new Set(periodParts)).join(' + '),
    totalSpdActual,
    totalStdActual,
    avgApcActual,
  };
}

export interface ParsedHargaRow {
  itemCode: string;
  productName: string;
  costPrice: number;
  sellPrice: number;
  wholesalePrice?: number;
  dailyValuesByDate?: Record<string, number>;
  dailyCostByDate?: Record<string, number>;
  dailySellPriceByDate?: Record<string, number>;
  dailyWholesalePriceByDate?: Record<string, number>;
}

export interface ParsedMasterHargaResult {
  rows: ParsedHargaRow[];
  format: 'daily-matrix' | 'flat';
  detectedMetric: 'hpp' | 'price' | 'grosir' | 'both';
  dates: string[];
  reportSite?: string;
  reportExportDateISO?: string;
  isPriceListReport?: boolean;
}

function extractDateFromFileNameISO(fileName: string): string {
  const name = String(fileName || '');
  if (!name) return '';
  // YYYY-MM-DD or YYYY_MM_DD or YYYY.MM.DD
  const iso = name.match(/(20\d{2})[-_./](0?[1-9]|1[0-2])[-_./](0?[1-9]|[12]\d|3[01])/);
  if (iso) {
    return formatValidUTCDateISO(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  }
  // DD-MM-YYYY or DD_MM_YYYY
  const dmy = name.match(/(0?[1-9]|[12]\d|3[01])[-_./](0?[1-9]|1[0-2])[-_./](20\d{2})/);
  if (dmy) {
    return formatValidUTCDateISO(Number(dmy[3]), Number(dmy[2]), Number(dmy[1]));
  }
  // Compact YYYYMMDD
  const compact = name.match(/\b(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b/);
  if (compact) {
    return formatValidUTCDateISO(Number(compact[1]), Number(compact[2]), Number(compact[3]));
  }
  return '';
}

export function parseMasterHargaRows(
  rows: unknown[][],
  fileName = ''
): ParsedMasterHargaResult {
  // Scan top rows to find the header row containing ITEM CODE / SKU / ITEM NAME or price/date columns
  const { headerIndex, headers } = detectHeaderRow(rows, [
    'ITEM CODE',
    'SKU',
    'ITEM NAME',
    'PRODUCT NAME',
    'COGS',
    'Unit Price',
    'Customer ID',
    'AVG COST',
    'Harga Jual',
    'H.Jual Retail',
    'H.Jual Grosir',
    'Harga Grosir',
    'H.Grs',
    'HPP',
    'Sell Price',
  ]);
  const rawHeaderRow = rows[headerIndex] ?? [];

  // Extract report metadata from rows above the table header (e.g. ERP "PRICE LIST REPORT")
  let reportSite = '';
  let reportExportDateISO = '';
  let reportPeriodDateISO = '';
  let isPriceListReport = false;

  const extractMetaRightValue = (row: unknown[], labelCellIdx: number): unknown => {
    const rawLabel = String(row[labelCellIdx] ?? '').trim();
    const colonIdx = rawLabel.indexOf(':');
    if (colonIdx >= 0) {
      const inlineVal = rawLabel.slice(colonIdx + 1).trim();
      if (inlineVal && inlineVal !== '-') return inlineVal;
    }
    for (let c = labelCellIdx + 1; c < Math.min(row.length, labelCellIdx + 6); c++) {
      const v = row[c];
      if (v !== null && v !== undefined && String(v).trim() !== '') {
        return v;
      }
    }
    return '';
  };

  for (let r = 0; r < Math.min(headerIndex, 12); r++) {
    const row = rows[r] ?? [];
    for (let c = 0; c < Math.min(row.length, 8); c++) {
      const cellStr = String(row[c] ?? '').trim();
      if (!cellStr) continue;
      const lower = cellStr.toLowerCase();
      if (lower.includes('price list report') || lower.includes('pricelist report')) {
        isPriceListReport = true;
      } else if (/^(site|outlet|cabang|store)\s*:?/i.test(cellStr)) {
        const val = String(extractMetaRightValue(row, c) ?? '').trim();
        if (val && val !== '-') reportSite = val;
      } else if (/^(export\s*date|tanggal\s*export|tgl\s*export|tanggal\s*tarik)\s*:?/i.test(cellStr)) {
        const val = extractMetaRightValue(row, c);
        const parsed = parseAnyDateISO(val);
        if (parsed) reportExportDateISO = parsed;
      } else if (/^(period|periode)\s*:?/i.test(cellStr)) {
        const val = extractMetaRightValue(row, c);
        const parsed = parseAnyDateISO(val);
        if (parsed) reportPeriodDateISO = parsed;
      }
    }
  }
  const effectiveReportDateISO =
    reportExportDateISO || reportPeriodDateISO || extractDateFromFileNameISO(fileName);

  const idxCode = findColIndex(headers, ['SKU', 'Item Code', 'ItemCode', 'Kode Item', 'Kode']);
  const idxName = findColIndex(headers, [
    'Item Name',
    'Product Name',
    'Nama Produk',
    'Nama Item',
    'Product',
    'Name',
  ]);

  // Detect horizontal date columns (e.g. 1-Nov-26, 2-Nov-26, Excel serial dates, 01/11/2026, 2026-11-01)
  const dateCols: Array<{ colIdx: number; dateISO: string }> = [];
  for (let c = 0; c < rawHeaderRow.length; c++) {
    if (c === idxCode || c === idxName) continue;
    const rawCell = rawHeaderRow[c];
    if (rawCell === '' || rawCell === null || rawCell === undefined) continue;
    const dateISO = parseAnyDateISO(rawCell);
    if (dateISO) {
      dateCols.push({ colIdx: c, dateISO });
    }
  }

  // Case 1: Daily Matrix Format (ITEM CODE | ITEM NAME | 1-Nov-26 | 2-Nov-26 | ...)
  if (dateCols.length >= 1) {
    const preHeaderText = rows
      .slice(0, headerIndex + 1)
      .map((r) => (r || []).map((c) => String(c ?? '')).join(' '))
      .join(' ');
    const hintSource = `${fileName} ${preHeaderText}`.toLowerCase();
    const looksLikeGrosir =
      /\b(grosir|h\.?\s*grs|wholesale|h\.?\s*jual\s*grosir)\b/i.test(hintSource) &&
      !/\b(avg\s*cost|hpp|modal)\b/i.test(hintSource);
    const looksLikeSellPrice =
      !looksLikeGrosir &&
      /\b(harga\s*jual|h\.?\s*jual|sell\s*price|selling\s*price|retail\s*price|price\s*list|daftar\s*price)\b/i.test(
        hintSource
      ) &&
      !/\b(avg\s*cost|hpp|cost|modal)\b/i.test(hintSource);
    const detectedMetric: 'hpp' | 'price' | 'grosir' = looksLikeGrosir
      ? 'grosir'
      : looksLikeSellPrice
        ? 'price'
        : 'hpp';

    const distinctDates = Array.from(new Set(dateCols.map((d) => d.dateISO))).sort();
    const map = new Map<string, ParsedHargaRow>();

    for (let r = headerIndex + 1; r < rows.length; r++) {
      const row = rows[r];
      if (isRowEmptyFast(row)) continue;
      const fallbackCodeIdx = idxCode >= 0 ? idxCode : 0;
      const rawCode = String(row[fallbackCodeIdx] ?? '').trim();
      const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
      if (!itemCode) continue;
      const lowerCode = itemCode.toLowerCase();
      if (lowerCode.startsWith('total') || lowerCode.startsWith('grand total') || lowerCode === 'item code' || lowerCode === 'sku') {
        continue;
      }

      const productName = String(idxName >= 0 ? row[idxName] : '').trim();
      const mapKey = lowerCode;
      const existing = map.get(mapKey);
      const dailyValues: Record<string, number> = existing?.dailyValuesByDate
        ? { ...existing.dailyValuesByDate }
        : {};
      let latestDate = '';
      let latestVal = 0;

      for (let dc = 0; dc < dateCols.length; dc++) {
        const { colIdx, dateISO } = dateCols[dc];
        const rawVal = row[colIdx];
        if (rawVal === '' || rawVal === null || rawVal === undefined) continue;
        const val = Math.max(0, round2(parseLocaleNumber(rawVal)));
        if (val > 0) {
          dailyValues[dateISO] = val;
          if (!latestDate || dateISO >= latestDate) {
            latestDate = dateISO;
            latestVal = val;
          }
        }
      }

      const dateKeys = Object.keys(dailyValues);
      if (dateKeys.length === 0) continue;

      if (!latestDate) {
        dateKeys.sort();
        latestDate = dateKeys[dateKeys.length - 1];
        latestVal = dailyValues[latestDate] ?? 0;
      }

      map.set(mapKey, {
        itemCode,
        productName: productName || existing?.productName || '',
        costPrice: detectedMetric === 'hpp' ? latestVal : existing?.costPrice ?? 0,
        sellPrice: detectedMetric === 'price' ? latestVal : existing?.sellPrice ?? 0,
        wholesalePrice: detectedMetric === 'grosir' ? latestVal : existing?.wholesalePrice ?? 0,
        dailyValuesByDate: dailyValues,
        ...(detectedMetric === 'hpp'
          ? { dailyCostByDate: dailyValues }
          : detectedMetric === 'grosir'
            ? { dailyWholesalePriceByDate: dailyValues }
            : { dailySellPriceByDate: dailyValues }),
      });
    }

    return {
      rows: Array.from(map.values()),
      format: 'daily-matrix',
      detectedMetric,
      dates: distinctDates,
    };
  }

  // Case 2: Classic Flat Format OR ERP "PRICE LIST REPORT" (COGS <Site> & Unit Price <Site> + Export Date)
  // Avoid matching metadata timestamp columns like "Active Date" or "Last Update Tag" as price date!
  const idxDate = headers.findIndex((h) => {
    const clean = String(h ?? '').trim().toLowerCase();
    if (!clean) return false;
    if (
      clean.includes('active') ||
      clean.includes('update') ||
      clean.includes('create') ||
      clean.includes('expir') ||
      clean.includes('register')
    ) {
      return false;
    }
    return (
      clean === 'tanggal' ||
      clean === 'date' ||
      clean === 'tgl' ||
      clean === 'price date' ||
      clean === 'tanggal harga' ||
      clean === 'tgl harga' ||
      clean === 'effective date'
    );
  });

  // Collect all COGS/HPP, H.Jual Grosir, and Unit Price/H.Jual Retail columns (supports dynamic site suffixes like "COGS Outlet Gayungsari" & "Unit Price Outlet Gayungsari")
  const costCols: number[] = [];
  const grosirCols: number[] = [];
  const sellCols: number[] = [];
  headers.forEach((rawH, idx) => {
    if (idx === idxCode || idx === idxName || idx === idxDate) return;
    const h = String(rawH ?? '').trim().toLowerCase();
    if (!h) return;
    if (/^(cogs|hpp|avg\s*cost|harga\s*beli|h\.?\s*beli|cost\s*price|cost|modal)(\b|$)/i.test(h)) {
      if (!h.includes('%') && !h.includes('center')) {
        costCols.push(idx);
      }
      return;
    }
    if (
      /^(h\.?\s*jual\s*grosir|harga\s*jual\s*grosir|harga\s*grosir|h\.?\s*grs|h\s*grs|wholesale\s*price|grosir)(\b|$)/i.test(
        h
      )
    ) {
      grosirCols.push(idx);
      return;
    }
    if (
      /^(unit\s*price|h\.?\s*jual\s*retail|harga\s*jual\s*retail|retail\s*price|harga\s*jual|h\.?\s*jual|sell(ing)?\s*price|price|harga)(\b|$)/i.test(
        h
      )
    ) {
      if (!h.includes('%') && !h.includes('grosir') && !h.includes('beli')) {
        sellCols.push(idx);
      }
    }
  });

  // Fallback to classic findColIndex if regex didn't catch a localized header
  if (costCols.length === 0) {
    const fallbackCost = findColIndex(headers, ['Avg Cost', 'COGS', 'HPP', 'Harga Beli', 'Cost Price', 'Cost', 'Modal']);
    if (fallbackCost >= 0) costCols.push(fallbackCost);
  }
  if (grosirCols.length === 0) {
    const fallbackGrosir = findColIndex(headers, [
      'H.Jual Grosir',
      'Harga Jual Grosir',
      'Harga Grosir',
      'H.Grs',
      'H Grs',
      'Wholesale Price',
      'Grosir',
    ]);
    if (fallbackGrosir >= 0) grosirCols.push(fallbackGrosir);
  }
  if (sellCols.length === 0) {
    const fallbackSell = findColIndex(headers, [
      'Unit Price',
      'H.Jual Retail',
      'Harga Jual Retail',
      'Retail Price',
      'Harga Jual',
      'Sell Price',
      'Price',
      'Harga',
    ]);
    if (fallbackSell >= 0 && !grosirCols.includes(fallbackSell) && !costCols.includes(fallbackSell)) {
      sellCols.push(fallbackSell);
    }
  }

  const readAvgPositive = (row: unknown[], colIndices: number[]): number => {
    if (colIndices.length === 0) return 0;
    let sum = 0;
    let cnt = 0;
    for (let i = 0; i < colIndices.length; i++) {
      const v = Math.max(0, round2(parseLocaleNumber(row[colIndices[i]])));
      if (v > 0) {
        sum += v;
        cnt++;
      }
    }
    return cnt > 0 ? round2(sum / cnt) : 0;
  };

  if (
    costCols.some((c) => /^cogs\b/i.test(String(headers[c] ?? '').trim())) &&
    sellCols.some((c) => /^unit\s*price\b/i.test(String(headers[c] ?? '').trim()))
  ) {
    isPriceListReport = true;
  }

  const map = new Map<string, ParsedHargaRow>();
  const dateSet = new Set<string>();
  let anyCost = false;
  let anySell = false;
  let anyGrosir = false;

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;
    const rawCode = String(idxCode >= 0 ? row[idxCode] : row[0] ?? '').trim();
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    if (!itemCode) continue;
    const lowerCode = itemCode.toLowerCase();
    if (lowerCode.startsWith('total') || lowerCode.startsWith('grand total') || lowerCode === 'item code' || lowerCode === 'sku') {
      continue;
    }
    const productName = String(idxName >= 0 ? row[idxName] : '').trim();
    const costPrice = readAvgPositive(row, costCols);
    const wholesalePrice = readAvgPositive(row, grosirCols);
    const sellPrice = readAvgPositive(row, sellCols);
    if (costPrice === 0 && sellPrice === 0 && wholesalePrice === 0) continue;

    if (costPrice > 0) anyCost = true;
    if (sellPrice > 0) anySell = true;
    if (wholesalePrice > 0) anyGrosir = true;

    const dateISO =
      (idxDate >= 0 ? parseAnyDateISO(row[idxDate]) : '') || effectiveReportDateISO;
    const mapKey = lowerCode;
    const prev = map.get(mapKey);

    let dailyCostObj = prev?.dailyCostByDate ? { ...prev.dailyCostByDate } : undefined;
    let dailySellObj = prev?.dailySellPriceByDate ? { ...prev.dailySellPriceByDate } : undefined;
    let dailyGrosirObj = prev?.dailyWholesalePriceByDate
      ? { ...prev.dailyWholesalePriceByDate }
      : undefined;

    if (dateISO) {
      dateSet.add(dateISO);
      if (costPrice > 0) {
        dailyCostObj = { ...(dailyCostObj ?? {}), [dateISO]: costPrice };
      }
      if (sellPrice > 0) {
        dailySellObj = { ...(dailySellObj ?? {}), [dateISO]: sellPrice };
      }
      if (wholesalePrice > 0) {
        dailyGrosirObj = { ...(dailyGrosirObj ?? {}), [dateISO]: wholesalePrice };
      }
    }

    map.set(mapKey, {
      itemCode,
      productName: productName || prev?.productName || '',
      costPrice: costPrice > 0 ? costPrice : prev?.costPrice ?? 0,
      sellPrice: sellPrice > 0 ? sellPrice : prev?.sellPrice ?? 0,
      wholesalePrice: wholesalePrice > 0 ? wholesalePrice : prev?.wholesalePrice ?? 0,
      ...(dailyCostObj ? { dailyCostByDate: dailyCostObj } : {}),
      ...(dailySellObj ? { dailySellPriceByDate: dailySellObj } : {}),
      ...(dailyGrosirObj ? { dailyWholesalePriceByDate: dailyGrosirObj } : {}),
    });
  }

  const flatDetectedMetric: 'hpp' | 'price' | 'grosir' | 'both' =
    anyGrosir && !anyCost && !anySell
      ? 'grosir'
      : anySell && !anyCost && !anyGrosir
        ? 'price'
        : anyCost && !anySell && !anyGrosir
          ? 'hpp'
          : 'both';

  return {
    rows: Array.from(map.values()),
    format: 'flat',
    detectedMetric: flatDetectedMetric,
    dates: Array.from(dateSet).sort(),
    ...(reportSite ? { reportSite } : {}),
    ...(effectiveReportDateISO ? { reportExportDateISO: effectiveReportDateISO } : {}),
    ...(isPriceListReport ? { isPriceListReport: true } : {}),
  };
}

export interface ParsedGenericMasterTable {
  headers: string[];
  rows: Array<Record<string, string>>;
}

export function parseGenericMasterRows(
  rows: unknown[][],
  hintKeywords: string[]
): ParsedGenericMasterTable {
  const { headerIndex, headers } = detectHeaderRow(rows, hintKeywords);
  const cleanHeaders = headers
    .map((h, idx) => String(h ?? '').trim() || `Kolom ${idx + 1}`)
    .slice(0, 20);

  const parsedRows: Array<Record<string, string>> = [];
  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (isRowEmptyFast(row)) continue;
    const obj: Record<string, string> = {};
    let hasNonEmpty = false;
    cleanHeaders.forEach((h, cIdx) => {
      const val = String(row[cIdx] ?? '').trim();
      if (val) hasNonEmpty = true;
      obj[h] = val;
    });
    if (hasNonEmpty) parsedRows.push(obj);
  }

  return {
    headers: cleanHeaders,
    rows: parsedRows,
  };
}

/* -------------------------------------------------------------------------- */
/* 6. Downloadable Excel (.xlsx) Templates for Each Import Type               */
/* -------------------------------------------------------------------------- */
export function downloadTemplateXLSX(
  type:
    | 'master-product'
    | 'customer-invoices'
    | 'targets'
    | 'daily-stock'
    | 'oos-report'
    | 'daily-sales-perf'
    | 'master-harga'
    | 'master-member'
    | 'master-social-media'
    | 'master-event-cs'
    | 'master-tag-product'
): void {
  let aoa: Array<Array<string | number>> = [];
  let filename = 'template.xlsx';

  if (type === 'master-product') {
    filename = 'template-master-produk.xlsx';
    aoa = [
      ['SKU', 'Product Name', 'Dept', 'Subdept', 'Category', 'Subcategory', 'HPP', 'Tag', 'Status'],
      ['1908121', 'AL-QURAN TJWDWRN TGG ASSAMAD', 'BOOKS', 'HOLY BOOKS', 'HOLY BOOKS', 'HOLY BOOKS', 46800, 'A', 'Active'],
      ['2407128', 'MINYAK ZAITUN BORGES EV 250 ML', 'FOOD', 'PHARMACEUTICAL & HONEY', 'TRADITIONAL MEDICINE', 'OLIVE OIL', 74500, 'O', 'Active'],
      ['1704127', 'KURMA BAM BARARI', 'FRESH FOOD', 'KURMA', 'KURMA PREMIUM', 'KURMA BAM', 35800, 'F', 'Active'],
    ];
  } else if (type === 'master-harga') {
    filename = 'template-master-avg-cost-harian.xlsx';
    aoa = [
      ['ITEM CODE', 'ITEM NAME', '1-Nov-26', '2-Nov-26', '3-Nov-26', '4-Nov-26', '5-Nov-26'],
      ['1006100', 'ABON MANIS', 25895, 25895, 25895, 25895, 25895],
      ['1006101', 'BUMBU GULE 1 ONS', 40000, 40000, 40000, 40000, 40000],
      ['1006102', 'BUMBU GULE 1/2 ONS', 20000, 20000, 20000, 20000, 20000],
      ['1006103', 'CELAK RANI', 11138, 11138, 11138, 11138, 11138],
    ];
  } else if (type === 'master-member') {
    filename = 'template-master-member.xlsx';
    aoa = [
      ['Site', 'Register Period', 'Register Date', 'Customer ID', 'Customer Name', 'Total Points'],
      ['Outlet Ngagel', '2026-02', '2026-02-14', 'CU35995', 'Anifai Rahmawati', 1420],
      ['Outlet Nyamplungan', '2026-11', '2026-11-05', 'CU51008', 'Farhan Alamsyah', 185],
    ];
  } else if (type === 'master-social-media') {
    filename = 'template-master-social-media.xlsx';
    aoa = [
      ['Platform', 'Nama Akun', 'Handle', 'Outlet / Scope', 'PIC', 'Status'],
      ['Meta (Instagram)', 'Lawang Agung Official', '@lawangagung.id', 'All Store', 'Tim Marketing', 'Aktif'],
      ['TikTok', 'Lawang Agung Live', '@lawangagung.live', 'All Store', 'Tim Live', 'Aktif'],
    ];
  } else if (type === 'master-event-cs') {
    filename = 'template-master-event-cs.xlsx';
    aoa = [
      ['Kode', 'Tipe', 'Nama Event / Kategori CS', 'Outlet', 'PIC', 'Status'],
      ['EVT-001', 'Event', 'Bazar Ramadan & Kurma Fair', 'Outlet Ngagel', 'Rina Wijaya', 'Aktif'],
      ['CS-001', 'Customer Service', 'Komplain Pengiriman & Retur', 'All Store', 'CS Center', 'Aktif'],
    ];
  } else if (type === 'master-tag-product') {
    filename = 'template-master-tag-product.xlsx';
    aoa = [
      ['SKU', 'Product Name', 'Tag Product', 'Prioritas', 'Keterangan'],
      ['2407128', 'MINYAK ZAITUN BORGES EV 250 ML', 'Best Seller', 'Tinggi', 'Produk unggulan margin sehat'],
      ['1704127', 'KURMA BAM BARARI', 'Seasonal', 'Tinggi', 'Fokus kampanye Ramadan'],
    ];
  } else if (type === 'customer-invoices') {
    filename = 'template-customer-invoices.xlsx';
    aoa = [
      ['CUSTOMER INVOICES'],
      ['Date Range:', '01/11/2026 - 19/11/2026'],
      ['Site:', 'Outlet Ngagel'],
      [],
      ['Date', 'Order No.', 'Customer ID', 'Customer Name', 'SKU', 'Item Name', 'Base Qty', 'Base UOM', 'Price', 'Discount', 'DPP', 'VAT', 'Total'],
      ['18/11/2026', '0602202611180001', 'CU35995', 'anifai', '2407128', 'MINYAK ZAITUN BORGES EV 250 ML', 1, 'PC', 109909.91, 0, 109909.91, 12090.09, 122000],
      ['18/11/2026', '0602202611180001', 'CU35995', 'anifai', '1704127', 'KURMA BAM BARARI', 2, 'PK', 50450.45, 0, 100900.90, 11099.10, 112000],
    ];
  } else if (type === 'targets') {
    filename = 'template-target-item-gm-spd.xlsx';
    aoa = [
      ['Site', 'SKU', 'Target NS', 'Target GM%', 'Target GP', 'Target SPD', 'Target STD', 'Target APC'],
      ['Outlet Ngagel', '2407128', 25000000, 31.5, 7875000, 18500000, 145, 127586],
      ['Outlet Ngagel', '1704127', 42000000, 28.9, 12138000, 18500000, 145, 127586],
      ['Outlet Jemursari', '2507112', 19000000, 32.0, 6080000, 14200000, 115, 123478],
    ];
  } else if (type === 'daily-sales-perf') {
    filename = 'template-daily-sales-performance-spd-std-apc.xlsx';
    aoa = [
      ['DAILY SALES PERFORMANCE'],
      ['Period:', 'November 2026'],
      ['Site:', 'Outlet Nyamplungan, Outlet Gayungsari, Outlet Malang, Outlet Sidoarjo, Outlet Gresik, Outlet Ngagel'],
      [],
      ['', '', '', 'Sales per Day (SPD)', '', '', '', '', 'Struk per Day (STD)', '', '', '', '', 'Average Purchase per Customer (APC)', '', '', '', ''],
      ['Site', 'DO Date', 'DO Day', 'Actual', 'Last Month', 'Last Year', 'Growth Last Month (%)', 'Growth Last Year (%)', 'Actual', 'Last Month', 'Last Year', 'Growth Last Month (%)', 'Growth Last Year (%)', 'Actual', 'Last Month', 'Last Year', 'Growth Last Month (%)', 'Growth Last Year (%)'],
      ['Outlet Nyamplungan', '01/11/2026', '1 Sunday', 10825675.57, 11693693.67, 21860600, -7.42, -50.48, 31, 40, 54, -22.50, -42.59, 349215.34, 292342.34, 404825.93, 19.45, -13.74],
      ['Outlet Gayungsari', '01/11/2026', '1 Sunday', 25150540.50, 10652702.67, 34799400, 136.10, -27.73, 63, 55, 76, 14.55, -17.11, 399214.93, 193685.50, 457886.84, 106.12, -12.81],
      ['Outlet Malang', '01/11/2026', '1 Sunday', 7027927.88, 3883783.80, 5769900, 80.96, 21.80, 28, 16, 19, 75.00, 47.37, 250997.42, 242736.49, 303678.95, 3.40, -17.35],
      ['Outlet Sidoarjo', '01/11/2026', '1 Sunday', 9225675.60, 4619819.77, 13185820, 99.70, -30.03, 40, 29, 54, 37.93, -25.93, 230641.89, 159304.13, 244181.85, 44.78, -5.55],
      ['Outlet Gresik', '01/11/2026', '1 Sunday', 1976576.60, 4847297.28, 5610000.19, -59.22, -64.77, 12, 22, 17, -45.45, -29.41, 164714.72, 220331.69, 330000.01, -25.24, -50.09],
      ['Outlet Ngagel', '01/11/2026', '1 Sunday', 5141801.82, 6971621.65, 0, -26.25, 100.00, 23, 15, 0, 53.33, 100.00, 223556.60, 464774.78, 0, -51.90, 100.00],
    ];
  } else if (type === 'oos-report') {
    filename = 'template-report-oos-by-item.xlsx';
    const dayHeaderRow: Array<string | number> = ['Item Code', 'Item Name', 'Base UOM', 'Status'];
    const subHeaderRow: Array<string | number> = ['', '', '', ''];
    const sample1: Array<string | number> = ['1006100', 'PAK GONDO ABON SAPI 100GR', 'Piece', 'Active'];
    const sample2: Array<string | number> = ['1006101', 'BUMBU GULE 100 GR', 'Pack', 'Active'];
    const sample3: Array<string | number> = ['2405142', 'ZAM-ZAM MINI', 'Piece', 'Active'];
    for (let d = 1; d <= 30; d++) {
      dayHeaderRow.push(d, '');
      subHeaderRow.push('Tag', 'OOS');
      sample1.push('B', 'NO');
      sample2.push('B', d === 26 ? 'YES' : 'NO');
      sample3.push('F', d === 1 || d === 2 ? 'YES' : 'NO');
    }
    aoa = [
      ['OUT OF STOCK BY ITEM'],
      ['System:', 'Finished Goods', 'Site:', 'PT. Usaha Utama Bersaudara'],
      ['Period:', 'November 2026'],
      [],
      dayHeaderRow,
      subHeaderRow,
      sample1,
      sample2,
      sample3,
    ];
    const wsOos = XLSX.utils.aoa_to_sheet(aoa);
    const merges: XLSX.Range[] = [
      { s: { r: 4, c: 0 }, e: { r: 5, c: 0 } },
      { s: { r: 4, c: 1 }, e: { r: 5, c: 1 } },
      { s: { r: 4, c: 2 }, e: { r: 5, c: 2 } },
      { s: { r: 4, c: 3 }, e: { r: 5, c: 3 } },
    ];
    for (let d = 0; d < 30; d++) {
      const colStart = 4 + d * 2;
      merges.push({ s: { r: 4, c: colStart }, e: { r: 4, c: colStart + 1 } });
    }
    wsOos['!merges'] = merges;
    const wbOos = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbOos, wsOos, 'OUT OF STOCK BY ITEM');
    XLSX.writeFile(wbOos, filename);
    return;
  } else {
    filename = 'template-stok-harian.xlsx';
    aoa = [
      ['Tanggal', 'Site', 'SKU', 'Qty'],
      ['19/11/2026', 'Outlet Ngagel', '2407128', 24],
      ['19/11/2026', 'Outlet Ngagel', '1704127', 0],
      ['19/11/2026', 'Outlet Jemursari', '2507112', 12],
    ];
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Data');
  XLSX.writeFile(wb, filename);
}

/**
 * Export current Master Toko list as a ready-to-use Excel default template (.xlsx)
 */
export function exportBranchesTemplateXLSX(branches: Branch[]): void {
  const aoa: Array<Array<string>> = [
    ['Kode', 'Nama Outlet / Lokasi', 'Kategori', 'Kota', 'Klasifikasi (MTD/YTD)', 'Kepala Toko / PIC', 'Status'],
    ...branches.map((b) => [
      b.code,
      b.name,
      b.category === 'Warehouse' ? 'Warehouse' : 'Toko',
      b.city,
      b.storeType,
      b.manager,
      b.status === 'aktif' ? 'Aktif' : 'Nonaktif',
    ]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Master Toko Default');
  XLSX.writeFile(wb, 'template-master-toko-default.xlsx');
}
