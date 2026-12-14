import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { getTodayISO } from './currentDate';

export const KPI_MAX_ROWS = 12;
export const KPI_MAX_WEIGHT_PCT = 100;
export const KPI_DEFAULT_GRACE_DAYS = 5;

export const KPI_MONTH_NAMES_ID = [
  'JANUARI',
  'FEBRUARI',
  'MARET',
  'APRIL',
  'MEI',
  'JUNI',
  'JULI',
  'AGUSTUS',
  'SEPTEMBER',
  'OKTOBER',
  'NOVEMBER',
  'DESEMBER',
] as const;

export type KpiTargetUnit = '%' | 'Rp' | 'Qty' | 'Hari' | 'Skor' | 'Text';

export type KpiMeasurementGroup =
  | 'Corporate Measurement'
  | 'Functional Measurement'
  | 'Individual Measurement';

export const KPI_MEASUREMENT_GROUPS: readonly KpiMeasurementGroup[] = [
  'Corporate Measurement',
  'Functional Measurement',
  'Individual Measurement',
] as const;

export function normalizeKpiMeasurementGroup(raw?: string | null): KpiMeasurementGroup {
  const s = (raw || '').trim().toLowerCase();
  if (s.includes('corp')) return 'Corporate Measurement';
  if (s.includes('indiv')) return 'Individual Measurement';
  return 'Functional Measurement';
}

export interface KpiScaleCriteria {
  s5: string;
  s4: string;
  s3: string;
  s2: string;
  s1: string;
}

export interface KpiPlanItem {
  id: string;
  measurementGroup?: KpiMeasurementGroup;
  programKerja: string;
  targetValue: number;
  targetDisplay: string;
  targetUnit: KpiTargetUnit;
  tolokUkur: KpiScaleCriteria;
  deskripsi: string;
  sumberData: string;
  formula: string;
  /** BOBOT (A) in percentage (e.g. 7.5 for 7.5%) — input once in Plan stage, locked after approval */
  bobotPct: number;
}

export interface KpiMonthlyRowEntry {
  /** C: score 1..5 */
  tolokUkurScore: number | null;
  /** Actual achievement value for the month */
  totalPencapaian: number | null;
  kendala: string;
  solusi: string;
}

export interface KpiMonthlyPeriodRecord {
  periodKey: string; // 'YYYY-MM'
  entries: Record<string, KpiMonthlyRowEntry>;
  updatedAtISO?: string;
  updatedBy?: string;
  /** Super Admin manual unlock for a closed/expired monthly period */
  manualUnlockedBy?: string;
  manualUnlockedAtISO?: string;
  manualUnlockReason?: string;
  /** Optional custom deadline (YYYY-MM-DD) */
  inputDeadlineISO?: string;
}

export type KpiApprovalStatus = 'draft' | 'pending_approval' | 'approved' | 'revision';

export interface KpiEmployeeSheet {
  employeeKey: string;
  employeeName: string;
  employeeRole?: string;
  employeeJobTitle?: string;
  year: number;
  items: KpiPlanItem[];
  approvalStatus: KpiApprovalStatus;
  submittedAtISO?: string;
  submittedBy?: string;
  approvedAtISO?: string;
  approvedBy?: string;
  revisionNote?: string;
  planUnlockedBy?: string;
  planUnlockedAtISO?: string;
  planUnlockReason?: string;
  monthly: Record<string, KpiMonthlyPeriodRecord>;
  updatedAtISO: string;
}

export interface KpiStoreData {
  version: 1;
  graceDaysAfterMonthEnd: number;
  /** Keyed by `${employeeKey}::${year}` */
  sheets: Record<string, KpiEmployeeSheet>;
  updatedAtISO: string;
}

export type MonthlyLockState = 'open' | 'unlocked_by_admin' | 'locked_expired' | 'locked_upcoming';

export interface MonthlyLockInfo {
  state: MonthlyLockState;
  canEditMonthly: boolean;
  periodStartISO: string;
  deadlineISO: string;
  label: string;
  reason?: string;
}

const LS_KPI_KEY = 'mdmkt_kpi_module_v1';
const IDB_KPI_KEY = 'kpi_module_v1';
const API_KPI_KEY = 'kpi_module_v1';
export const KPI_UPDATED_EVENT = 'mdmkt:kpi-updated';

let memoryCache: KpiStoreData | null = null;

export function normalizeEmployeeKey(usernameOrId: string): string {
  return String(usernameOrId || '')
    .trim()
    .toLowerCase();
}

export function makeKpiSheetKey(employeeKey: string, year: number): string {
  return `${normalizeEmployeeKey(employeeKey)}::${year}`;
}

export function formatKpiPeriodLabel(periodKey: string): string {
  const [yStr, mStr] = String(periodKey || '').split('-');
  const y = Number(yStr);
  const m = Number(mStr);
  if (!y || !m || m < 1 || m > 12) return periodKey;
  return `${KPI_MONTH_NAMES_ID[m - 1]} ${String(y).slice(-2)}`;
}

export function defaultScaleCriteria(): KpiScaleCriteria {
  return {
    s5: '> 105%',
    s4: '> 100% - 105%',
    s3: '100%',
    s2: '90% - < 100%',
    s1: '< 90%',
  };
}

export function createEmptyKpiItem(seq = 1): KpiPlanItem {
  return {
    id: `kpi-${Date.now()}-${Math.random().toString(36).slice(2, 7)}-${seq}`,
    programKerja: '',
    targetValue: 100,
    targetDisplay: '100%',
    targetUnit: '%',
    tolokUkur: defaultScaleCriteria(),
    deskripsi: '',
    sumberData: '',
    formula: '(Aktual / Target) x 100%',
    bobotPct: 0,
  };
}

export function createEmptyKpiSheet(params: {
  employeeKey: string;
  employeeName: string;
  employeeRole?: string;
  employeeJobTitle?: string;
  year: number;
}): KpiEmployeeSheet {
  return {
    employeeKey: normalizeEmployeeKey(params.employeeKey),
    employeeName: params.employeeName,
    employeeRole: params.employeeRole,
    employeeJobTitle: params.employeeJobTitle,
    year: params.year,
    items: [],
    approvalStatus: 'draft',
    monthly: {},
    updatedAtISO: new Date().toISOString(),
  };
}

export function createEmptyKpiStore(): KpiStoreData {
  return {
    version: 1,
    graceDaysAfterMonthEnd: KPI_DEFAULT_GRACE_DAYS,
    sheets: {},
    updatedAtISO: '',
  };
}

export function readKpiStore(): KpiStoreData {
  if (memoryCache) return memoryCache;
  try {
    const raw = localStorage.getItem(LS_KPI_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<KpiStoreData>;
      if (parsed && typeof parsed.sheets === 'object' && parsed.sheets !== null) {
        const sanitized: KpiStoreData = {
          version: 1,
          graceDaysAfterMonthEnd:
            typeof parsed.graceDaysAfterMonthEnd === 'number' &&
            Number.isFinite(parsed.graceDaysAfterMonthEnd)
              ? Math.max(0, Math.min(31, Math.round(parsed.graceDaysAfterMonthEnd)))
              : KPI_DEFAULT_GRACE_DAYS,
          sheets: parsed.sheets as Record<string, KpiEmployeeSheet>,
          updatedAtISO: typeof parsed.updatedAtISO === 'string' ? parsed.updatedAtISO : '',
        };
        memoryCache = sanitized;
        return sanitized;
      }
    }
  } catch {
    // ignore storage errors
  }
  const empty = createEmptyKpiStore();
  memoryCache = empty;
  return empty;
}

export function writeKpiStore(next: KpiStoreData): KpiStoreData {
  const payload: KpiStoreData = {
    version: 1,
    graceDaysAfterMonthEnd:
      typeof next.graceDaysAfterMonthEnd === 'number' &&
      Number.isFinite(next.graceDaysAfterMonthEnd)
        ? Math.max(0, Math.min(31, Math.round(next.graceDaysAfterMonthEnd)))
        : KPI_DEFAULT_GRACE_DAYS,
    sheets: next.sheets,
    updatedAtISO: new Date().toISOString(),
  };
  memoryCache = payload;
  try {
    localStorage.setItem(LS_KPI_KEY, JSON.stringify(payload));
  } catch {
    // ignore quota errors; IndexedDB + PostgreSQL retain copy
  }
  void idbSet(IDB_KPI_KEY, payload);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(KPI_UPDATED_EVENT, { detail: payload }));
  }
  if (isDbConnected()) {
    void apiFetch(`/api/reports/config/${API_KPI_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: payload }),
      silent: true,
    });
  }
  return payload;
}

export async function loadKpiStoreAsync(): Promise<KpiStoreData> {
  let latest = readKpiStore();
  try {
    const idbVal = await idbGet<KpiStoreData>(IDB_KPI_KEY);
    if (idbVal && typeof idbVal.sheets === 'object' && idbVal.sheets !== null) {
      if (!latest.updatedAtISO || (idbVal.updatedAtISO && idbVal.updatedAtISO > latest.updatedAtISO)) {
        latest = idbVal;
        memoryCache = idbVal;
        try {
          localStorage.setItem(LS_KPI_KEY, JSON.stringify(idbVal));
        } catch {}
      }
    }
  } catch {
    // ignore IDB errors
  }
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: Partial<KpiStoreData> | null }>(
        `/api/reports/config/${API_KPI_KEY}`,
        { silent: true }
      );
      const remote = res.ok ? res.data?.data : null;
      if (remote && typeof remote.sheets === 'object' && remote.sheets !== null) {
        const sanitized: KpiStoreData = {
          version: 1,
          graceDaysAfterMonthEnd:
            typeof remote.graceDaysAfterMonthEnd === 'number' &&
            Number.isFinite(remote.graceDaysAfterMonthEnd)
              ? Math.max(0, Math.min(31, Math.round(remote.graceDaysAfterMonthEnd)))
              : KPI_DEFAULT_GRACE_DAYS,
          sheets: remote.sheets as Record<string, KpiEmployeeSheet>,
          updatedAtISO: typeof remote.updatedAtISO === 'string' ? remote.updatedAtISO : '',
        };
        if (
          !latest.updatedAtISO ||
          (sanitized.updatedAtISO && sanitized.updatedAtISO >= latest.updatedAtISO)
        ) {
          latest = sanitized;
          memoryCache = sanitized;
          try {
            localStorage.setItem(LS_KPI_KEY, JSON.stringify(sanitized));
          } catch {}
          void idbSet(IDB_KPI_KEY, sanitized);
        }
      }
    } catch {
      // fallback to local/IDB
    }
  }
  return latest;
}

/**
 * Compute A x C (strictly read-only weighted score):
 * Bobot (A)% * Tolok Ukur Score (C) / 100
 * Example: Bobot 10% (10) x Score 4 = 0.40 (max sum across 100% bobot = 5.00).
 */
export function computeKpiAxC(bobotPct: number, scoreC: number | null | undefined): number {
  if (scoreC === null || scoreC === undefined || !Number.isFinite(scoreC) || scoreC <= 0) {
    return 0;
  }
  const safeBobot = Number.isFinite(bobotPct) ? Math.max(0, bobotPct) : 0;
  const safeScore = Math.min(5, Math.max(1, scoreC));
  return (safeBobot / 100) * safeScore;
}

/**
 * Compute Acv% = (Total Pencapaian / Target) * 100
 * Safe against zero / null / non-finite values.
 */
export function computeKpiAcvPct(
  totalPencapaian: number | null | undefined,
  targetValue: number
): number | null {
  if (
    totalPencapaian === null ||
    totalPencapaian === undefined ||
    !Number.isFinite(totalPencapaian)
  ) {
    return null;
  }
  if (!Number.isFinite(targetValue) || targetValue <= 0) return null;
  const pct = (totalPencapaian / targetValue) * 100;
  return Number.isFinite(pct) ? pct : null;
}

export function getKpiScoreCategory(totalAxC: number): {
  label: string;
  badgeClass: string;
} {
  if (totalAxC >= 4.5) {
    return {
      label: 'Istimewa',
      badgeClass:
        'bg-emerald-100 text-emerald-800 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800',
    };
  }
  if (totalAxC >= 3.75) {
    return {
      label: 'Baik',
      badgeClass:
        'bg-sky-100 text-sky-800 border-sky-300 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800',
    };
  }
  if (totalAxC >= 3.0) {
    return {
      label: 'Sesuai Target',
      badgeClass:
        'bg-amber-100 text-amber-800 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800',
    };
  }
  if (totalAxC > 0) {
    return {
      label: 'Perlu Perbaikan',
      badgeClass:
        'bg-rose-100 text-rose-800 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800',
    };
  }
  return {
    label: 'Belum Dinilai',
    badgeClass:
      'bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-400 dark:border-slate-700',
  };
}

function addDaysISO(iso: string, deltaDays: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  if (!y || !m || !d) return iso;
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  return dt.toISOString().slice(0, 10);
}

/**
 * Determine whether monthly Pencapaian input for `periodKey` ('YYYY-MM') is open or auto-locked.
 * - Automatically OPEN from YYYY-MM-01 through (last day of month + graceDaysAfterMonthEnd).
 * - Automatically LOCKED after the deadline passes (or before the period starts).
 * - Super Admin manual unlock overrides expiration lock cleanly.
 */
export function getMonthlyInputLockInfo(
  periodKey: string,
  monthlyRec: KpiMonthlyPeriodRecord | undefined,
  graceDaysAfterMonthEnd = KPI_DEFAULT_GRACE_DAYS,
  todayISO: string = getTodayISO()
): MonthlyLockInfo {
  const [yStr, mStr] = String(periodKey || '').split('-');
  const y = Number(yStr) || new Date().getFullYear();
  const m = Math.max(1, Math.min(12, Number(mStr) || 1));
  const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const periodStartISO = `${y}-${String(m).padStart(2, '0')}-01`;
  const monthEndISO = `${y}-${String(m).padStart(2, '0')}-${String(lastDay).padStart(2, '0')}`;
  const deadlineISO =
    monthlyRec?.inputDeadlineISO || addDaysISO(monthEndISO, Math.max(0, graceDaysAfterMonthEnd));

  if (monthlyRec?.manualUnlockedBy) {
    return {
      state: 'unlocked_by_admin',
      canEditMonthly: true,
      periodStartISO,
      deadlineISO,
      label: 'Dibuka Super Admin',
      reason: monthlyRec.manualUnlockReason,
    };
  }

  if (todayISO < periodStartISO) {
    return {
      state: 'locked_upcoming',
      canEditMonthly: false,
      periodStartISO,
      deadlineISO,
      label: 'Belum Masuk Periode',
    };
  }

  if (todayISO <= deadlineISO) {
    return {
      state: 'open',
      canEditMonthly: true,
      periodStartISO,
      deadlineISO,
      label: 'Periode Terbuka',
    };
  }

  return {
    state: 'locked_expired',
    canEditMonthly: false,
    periodStartISO,
    deadlineISO,
    label: 'Periode Terkunci',
  };
}
