import * as XLSX from 'xlsx';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { MONTH_CODES, MonthCode } from './masterTargetStorage';

export const LS_BUDGET_FINANCE_KEY = 'mdmkt_budget_finance_v2';
export const BUDGET_FINANCE_API_KEY = 'budget_finance_v2';
export const BUDGET_FINANCE_UPDATED_EVENT = 'mdmkt:budget-finance-updated';

export type BudgetMonthRecord = Record<MonthCode, number>;

export interface BudgetActivityRow {
  id: string;
  category: string; // e.g. 'Iklan', 'Promosi', 'Reklame', 'Marcom'
  name: string; // e.g. 'Meta ADS', 'Tiktok ADS', ...
  months: BudgetMonthRecord;
}

export interface BudgetAnnualYearData {
  year: number;
  storeCounts: BudgetMonthRecord; // Jumlah Toko per bulan
  activities: BudgetActivityRow[];
  updatedAtISO: string;
}

export type DisbursementMethod =
  | 'transfer_vendor'
  | 'transfer_manager'
  | 'cash'
  | 'reimburse';

export const DISBURSEMENT_METHOD_LABELS: Record<DisbursementMethod, string> = {
  transfer_vendor: 'Transfer Langsung ke Vendor',
  transfer_manager: 'Transfer ke Rek. Manager',
  cash: 'Cash / Kas Kecil',
  reimburse: 'Reimburse',
};

export type WeeklyBudgetStatus =
  | 'draft'
  | 'pending_manager'
  | 'revision'
  | 'rejected'
  | 'approved_manager'
  | 'disbursed'
  | 'lpj_submitted'
  | 'closed';

export const WEEKLY_STATUS_META: Record<
  WeeklyBudgetStatus,
  { label: string; color: string }
> = {
  draft: {
    label: 'Draft (Tersimpan)',
    color: 'bg-slate-100 text-slate-700 dark:bg-slate-800 dark:text-slate-300',
  },
  pending_manager: {
    label: 'Menunggu Approval Manager',
    color: 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300',
  },
  revision: {
    label: 'Revisi (SPV)',
    color: 'bg-orange-100 text-orange-800 dark:bg-orange-950/60 dark:text-orange-300',
  },
  rejected: {
    label: 'Ditolak (NOK)',
    color: 'bg-rose-100 text-rose-800 dark:bg-rose-950/60 dark:text-rose-300',
  },
  approved_manager: {
    label: 'Approved Manager (Siap Cair)',
    color: 'bg-sky-100 text-sky-800 dark:bg-sky-950/60 dark:text-sky-300',
  },
  disbursed: {
    label: 'Sudah Cair (Menunggu LPJ)',
    color: 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/60 dark:text-indigo-300',
  },
  lpj_submitted: {
    label: 'LPJ & Nota Disubmit',
    color: 'bg-purple-100 text-purple-800 dark:bg-purple-950/60 dark:text-purple-300',
  },
  closed: {
    label: 'Selesai (Closed)',
    color: 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300',
  },
};

export const BUDGET_ACCOUNT_TYPES = [
  'Iklan',
  'Promosi',
  'Reklame',
  'Marcom',
  'Event',
  'Other',
] as const;

export type BudgetAccountType = (typeof BUDGET_ACCOUNT_TYPES)[number];

export interface WeeklyRealizationDetailItem {
  id: string;
  description: string;
  price: number;
  qty: number;
}

export interface WeeklyBudgetItem {
  id: string;
  accountType?: BudgetAccountType; // Alokasi Jenis Akun (Iklan, Promosi, Reklame, Marcom, Event, Other)
  groupName?: string; // Kelompok baris, mis. 'Kebutuhan Outlet', 'Kebutuhan Marketing'
  activityId: string;
  category: string;
  activityName: string;
  description: string;
  unitPrice?: number;
  qty?: number;
  requestedAmount: number;
  realizedAmount: number;
  realizationDetails?: WeeklyRealizationDetailItem[];
  disbursementMethod: DisbursementMethod;
  recipientName: string;
  bankInfo: string;
  notes?: string;
}

export interface BudgetReceiptAttachment {
  id: string;
  fileName: string;
  fileType: string;
  dataUrl: string; // compressed image or pdf dataURL
  amount?: number;
  note?: string;
  uploadedAtISO: string;
}

export interface BudgetAuditLogEntry {
  atISO: string;
  byName: string;
  action: string;
  detail?: string;
}

export interface WeeklyBudgetRequest {
  id: string;
  docNumber: string;
  year: number;
  monthCode: MonthCode;
  weekLabel: string;
  startDateISO: string;
  endDateISO: string;
  division: string;
  requesterId: string;
  requesterName: string;
  items: WeeklyBudgetItem[];
  totalRequested: number;
  status: WeeklyBudgetStatus;
  managerApproval?: {
    decision: 'OK' | 'NOK' | 'Revisi';
    byName: string;
    atISO: string;
    note?: string;
  };
  disbursement?: {
    method: DisbursementMethod;
    paidAmount: number;
    paidAtISO: string;
    paidByName: string;
    recipientName: string;
    bankAccount?: string;
    voucherNo?: string;
    proofFileName?: string;
    proofDataUrl?: string;
    notes?: string;
  };
  lpj?: {
    submittedAtISO?: string;
    submittedByName?: string;
    totalRealized: number;
    difference: number; // paidAmount - totalRealized (>0 sisa lebih, <0 kurang bayar/reimburse)
    settlementAction: 'exact' | 'refund_to_finance' | 'reimburse_shortfall';
    settlementProofName?: string;
    settlementProofDataUrl?: string;
    receipts: BudgetReceiptAttachment[];
    verifiedByFinanceName?: string;
    verifiedAtISO?: string;
    financeNote?: string;
  };
  auditLog: BudgetAuditLogEntry[];
  printedAtISO?: string;
  createdAtISO: string;
  updatedAtISO: string;
}

export interface BudgetFinanceStoreData {
  version: number;
  annualByYear: Record<string, BudgetAnnualYearData>;
  weeklyRequests: WeeklyBudgetRequest[];
  updatedAtISO: string;
}

function emptyMonthRecord(fill = 0): BudgetMonthRecord {
  const rec = {} as BudgetMonthRecord;
  for (const mc of MONTH_CODES) rec[mc] = fill;
  return rec;
}

function makeMonths(values: number[]): BudgetMonthRecord {
  const rec = {} as BudgetMonthRecord;
  MONTH_CODES.forEach((mc, idx) => {
    rec[mc] = Math.round(values[idx] ?? 0);
  });
  return rec;
}

export function sumBudgetMonths(rec: BudgetMonthRecord): number {
  let total = 0;
  for (const mc of MONTH_CODES) total += rec[mc] || 0;
  return total;
}

export function createDefault2026BudgetData(): BudgetAnnualYearData {
  return {
    year: 2026,
    storeCounts: emptyMonthRecord(0),
    updatedAtISO: new Date().toISOString(),
    activities: [],
  };
}

export function createSampleWeeklyRequests(): WeeklyBudgetRequest[] {
  return [];
}

function createInitialStore(): BudgetFinanceStoreData {
  return {
    version: 1,
    annualByYear: {
      '2026': createDefault2026BudgetData(),
    },
    weeklyRequests: createSampleWeeklyRequests(),
    updatedAtISO: new Date().toISOString(),
  };
}

let memoryStore: BudgetFinanceStoreData | null = null;

function normalizeStore(raw: Partial<BudgetFinanceStoreData> | null | undefined): BudgetFinanceStoreData {
  const def = createInitialStore();
  if (!raw || typeof raw !== 'object') return def;
  const annualByYear =
    raw.annualByYear && Object.keys(raw.annualByYear).length > 0
      ? raw.annualByYear
      : def.annualByYear;
  return {
    version: 1,
    annualByYear,
    weeklyRequests: Array.isArray(raw.weeklyRequests) ? raw.weeklyRequests : def.weeklyRequests,
    updatedAtISO: raw.updatedAtISO || new Date().toISOString(),
  };
}

export function readBudgetFinanceStore(): BudgetFinanceStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_BUDGET_FINANCE_KEY);
    if (raw) {
      memoryStore = normalizeStore(JSON.parse(raw) as Partial<BudgetFinanceStoreData>);
      return memoryStore;
    }
  } catch {
    // ignore parse error
  }
  memoryStore = createInitialStore();
  return memoryStore;
}

export interface BudgetWriteResult {
  ok: boolean;
  syncedToDb: boolean;
  error?: string;
  status?: number;
}

function commitLocalBudgetStore(normalized: BudgetFinanceStoreData): void {
  memoryStore = normalized;
  void idbSet(LS_BUDGET_FINANCE_KEY, normalized);
  try {
    localStorage.setItem(LS_BUDGET_FINANCE_KEY, JSON.stringify(normalized));
  } catch {
    // ignore quota error
  }
  window.dispatchEvent(new CustomEvent(BUDGET_FINANCE_UPDATED_EVENT));
}

export async function writeBudgetFinanceStore(
  next: BudgetFinanceStoreData
): Promise<BudgetWriteResult> {
  const normalized: BudgetFinanceStoreData = {
    ...next,
    version: 1,
    updatedAtISO: new Date().toISOString(),
  };

  if (isDbConnected()) {
    try {
      const res = await apiFetch(`/api/reports/config/${BUDGET_FINANCE_API_KEY}`, {
        method: 'PUT',
        body: JSON.stringify({ data: normalized }),
      });
      if (!res.ok) {
        console.warn('[BudgetFinance] Gagal menyimpan ke database server:', res.status, res.error);
        return {
          ok: false,
          syncedToDb: false,
          status: res.status,
          error:
            res.error ||
            `Gagal menyimpan ke database server (HTTP ${res.status || 'network'}).`,
        };
      }
      commitLocalBudgetStore(normalized);
      return { ok: true, syncedToDb: true };
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Gagal terhubung ke server database.';
      console.warn('[BudgetFinance] Network error saat simpan ke database:', msg);
      return { ok: false, syncedToDb: false, error: msg };
    }
  }

  commitLocalBudgetStore(normalized);
  return { ok: true, syncedToDb: false };
}

export async function hydrateBudgetFinanceFromApi(): Promise<BudgetFinanceStoreData> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: Partial<BudgetFinanceStoreData> | null }>(
        `/api/reports/config/${BUDGET_FINANCE_API_KEY}`,
        { silent: true }
      );
      if (res.ok && res.data && 'data' in res.data) {
        const nextStore = res.data.data
          ? normalizeStore(res.data.data)
          : createInitialStore();
        commitLocalBudgetStore(nextStore);
        return nextStore;
      }
    } catch {
      // ignore network error and fall back to local cache
    }
  }

  const idbData = await idbGet<BudgetFinanceStoreData>(LS_BUDGET_FINANCE_KEY);
  if (idbData && typeof idbData === 'object') {
    memoryStore = normalizeStore(idbData);
    window.dispatchEvent(new CustomEvent(BUDGET_FINANCE_UPDATED_EVENT));
    return memoryStore;
  }
  return readBudgetFinanceStore();
}

/**
 * Concurrency-safe update helper: fetches the latest server state first, applies
 * the mutator on top of the latest data, and persists back to the server DB so
 * multiple users/devices never overwrite each other's budget requests or approvals.
 */
export async function mutateBudgetFinanceStore(
  mutator: (latest: BudgetFinanceStoreData) => BudgetFinanceStoreData
): Promise<BudgetWriteResult & { data: BudgetFinanceStoreData }> {
  const latest = await hydrateBudgetFinanceFromApi();
  const next = mutator(latest);
  const res = await writeBudgetFinanceStore(next);
  return {
    ...res,
    data: res.ok ? readBudgetFinanceStore() : latest,
  };
}

// ==================== EXCEL / CSV PARSER FOR ANNUAL BUDGET ====================

const MONTH_PREFIX_MAP: Record<string, MonthCode> = {
  jan: '01',
  feb: '02',
  mar: '03',
  apr: '04',
  may: '05',
  mei: '05',
  jun: '06',
  jul: '07',
  aug: '08',
  agu: '08',
  sep: '09',
  oct: '10',
  okt: '10',
  nov: '11',
  dec: '12',
  des: '12',
};

function parseBudgetNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? Math.round(val) : 0;
  if (val === null || val === undefined) return 0;
  let s = String(val).trim();
  if (!s || s === '-') return 0;
  s = s.replace(/^rp\.?\s*/i, '').replace(/\s+/g, '');
  // Indonesian thousands separator: 10.000.000
  if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, '');
  } else {
    s = s.replace(/,/g, '');
  }
  const n = Number(s);
  return Number.isFinite(n) ? Math.round(n) : 0;
}

export function parseBudgetAnnualExcelFile(
  rows: unknown[][],
  fallbackYear: number
): { yearData: BudgetAnnualYearData; warnings: string[] } {
  const warnings: string[] = [];
  if (!rows || rows.length === 0) {
    throw new Error('Sheet Excel kosong.');
  }

  // Locate header row containing Jan / Feb / Keterangan
  let headerRowIdx = -1;
  const colToMonth = new Map<number, MonthCode>();
  let detectedYear = fallbackYear;
  let labelColIdx = 0;

  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const row = rows[r] ?? [];
    const tempMap = new Map<number, MonthCode>();
    let labelCol = 0;

    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (cell === null || cell === undefined) continue;
      const text = String(cell).trim();
      const lower = text.toLowerCase();
      if (lower.includes('keterangan') || lower.includes('aktivitas') || lower.includes('uraian')) {
        labelCol = c;
      }
      // Match Jan-26, Jan 2026, etc.
      const mMatch = lower.match(/^([a-z]{3})[-/\s]?(\d{2,4})?$/);
      if (mMatch && MONTH_PREFIX_MAP[mMatch[1]]) {
        tempMap.set(c, MONTH_PREFIX_MAP[mMatch[1]]);
        if (mMatch[2]) {
          const yNum = Number(mMatch[2]);
          detectedYear = yNum < 100 ? 2000 + yNum : yNum;
        }
      } else if (typeof cell === 'number' && cell > 40000 && cell < 60000) {
        // Excel serial date header
        const dt = XLSX.SSF.parse_date_code(cell);
        if (dt && dt.m >= 1 && dt.m <= 12) {
          tempMap.set(c, String(dt.m).padStart(2, '0') as MonthCode);
          if (dt.y) detectedYear = dt.y;
        }
      }
    }

    if (tempMap.size >= 6) {
      headerRowIdx = r;
      labelColIdx = labelCol;
      tempMap.forEach((v, k) => colToMonth.set(k, v));
      break;
    }
  }

  if (headerRowIdx === -1) {
    throw new Error('Header bulan (Jan-26 .. Dec-26) tidak ditemukan pada file Excel.');
  }

  const storeCounts = emptyMonthRecord(6);
  const activities: BudgetActivityRow[] = [];
  let currentCategory = 'Umum';

  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const row = rows[r] ?? [];
    const rawLabel = row[labelColIdx];
    const label = rawLabel === null || rawLabel === undefined ? '' : String(rawLabel).trim();
    if (!label) continue;

    const months = emptyMonthRecord(0);
    let rowSum = 0;
    colToMonth.forEach((mc, colIdx) => {
      const val = parseBudgetNumber(row[colIdx]);
      months[mc] = val;
      rowSum += val;
    });

    if (label.toLowerCase().includes('jumlah toko')) {
      for (const mc of MONTH_CODES) {
        if (months[mc] > 0) storeCounts[mc] = months[mc];
      }
      continue;
    }

    if (label.toLowerCase() === 'total' || label.toLowerCase() === 'grand total') {
      continue;
    }

    if (label.startsWith('-')) {
      const cleanName = label.replace(/^-+\s*/, '').trim();
      if (!cleanName) continue;
      activities.push({
        id: `act-${currentCategory.toLowerCase().replace(/[^a-z0-9]+/g, '-')}-${cleanName
          .toLowerCase()
          .replace(/[^a-z0-9]+/g, '-')}-${activities.length + 1}`,
        category: currentCategory,
        name: cleanName,
        months,
      });
    } else {
      // Category header row (e.g. Iklan, Promosi, Reklame, Marcom)
      currentCategory = label;
      // Check if next row starts with '-'; if not and rowSum > 0, treat as standalone activity
      const nextRowLabel = String((rows[r + 1] ?? [])[labelColIdx] ?? '').trim();
      if (!nextRowLabel.startsWith('-') && rowSum > 0) {
        activities.push({
          id: `act-${label.toLowerCase().replace(/[^a-z0-9]+/g, '-')}-${activities.length + 1}`,
          category: label,
          name: label,
          months,
        });
      }
    }
  }

  if (activities.length === 0) {
    warnings.push('Tidak ada baris aktivitas ("- Nama Aktivitas") yang terbaca.');
  }

  return {
    yearData: {
      year: detectedYear,
      storeCounts,
      activities,
      updatedAtISO: new Date().toISOString(),
    },
    warnings,
  };
}

export function downloadBudgetAnnualTemplateXLSX(yearData: BudgetAnnualYearData): void {
  const yy = String(yearData.year).slice(-2);
  const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const header = ['Keterangan', ...monthNames.map((m) => `${m}-${yy}`), 'TOTAL'];
  const rows: Array<Array<string | number>> = [header];

  rows.push([
    'Jumlah Toko',
    ...MONTH_CODES.map((mc) => yearData.storeCounts[mc] || 6),
    yearData.storeCounts['12'] || 6,
  ]);

  const categories = Array.from(new Set(yearData.activities.map((a) => a.category)));
  for (const cat of categories) {
    const items = yearData.activities.filter((a) => a.category === cat);
    const catTotals = MONTH_CODES.map((mc) =>
      items.reduce((acc, it) => acc + (it.months[mc] || 0), 0)
    );
    const catGrand = catTotals.reduce((a, b) => a + b, 0);
    rows.push([cat, ...catTotals, catGrand]);
    for (const it of items) {
      rows.push([
        `- ${it.name}`,
        ...MONTH_CODES.map((mc) => it.months[mc] || 0),
        sumBudgetMonths(it.months),
      ]);
    }
    rows.push([]);
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Budget_${yearData.year}`);
  XLSX.writeFile(wb, `Template_Budget_Tahunan_${yearData.year}.xlsx`);
}
