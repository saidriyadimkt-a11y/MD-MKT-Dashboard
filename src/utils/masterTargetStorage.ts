import { apiFetch, isDbConnected } from '../lib/apiClient';
import type { TargetChannel } from '../data/erpNavigation';
import { Branch, CalendarComparisonMode, DailySalesPerfRecord } from '../types/retail';
import { resolveMappedLyDate } from './hijriCalendar';
import { idbGet, idbSet } from './indexedDb';
import { resolvePerfNetSales } from './salesDedup';

export type MonthCode =
  | '01'
  | '02'
  | '03'
  | '04'
  | '05'
  | '06'
  | '07'
  | '08'
  | '09'
  | '10'
  | '11'
  | '12';

export const MONTH_CODES: MonthCode[] = [
  '01',
  '02',
  '03',
  '04',
  '05',
  '06',
  '07',
  '08',
  '09',
  '10',
  '11',
  '12',
];

export const MONTH_SHORT_EN = [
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
] as const;

export type TargetScopeKey = 'all' | 'same' | 'new';

export type TargetMetricRowKey =
  | 'storeCount'
  | 'hk'
  | 'jhk'
  | 'struk'
  | 'ns'
  | 'gp'
  | 'gmPct'
  | 'spd'
  | 'std'
  | 'apc';

export interface MonthlyTargetCell {
  storeCount: number;
  hk: number;
  struk: number;
  ns: number;
  gp: number;
}

export interface ScopeMonthOverride {
  storeCount?: number;
  hk?: number;
  jhk?: number;
  struk?: number;
}

export interface AnnualActualOverride {
  storeCount?: number;
  hk?: number;
  jhk?: number;
  struk?: number;
  ns?: number;
  gp?: number;
}

export interface MasterTargetYearData {
  /** Per-branch monthly budget cells: branchId -> monthCode ('01'..'12') -> MonthlyTargetCell */
  branches: Record<string, Record<string, MonthlyTargetCell>>;
  /** Optional extra Same Store budget bucket (used when 0 Same Store branches exist, e.g. Marketplace) */
  sameStoreExtra?: Record<string, MonthlyTargetCell>;
  /** Optional extra New Store budget bucket (for planned new stores or when 0 New Store branches exist) */
  newStoreExtra?: Record<string, MonthlyTargetCell>;
  /** Optional scope-level overrides for # Store / HK / JHK / STRUK */
  scopeOverrides?: {
    all?: Record<string, ScopeMonthOverride>;
    same?: Record<string, ScopeMonthOverride>;
    new?: Record<string, ScopeMonthOverride>;
  };
  /** Optional manual overrides on Actual (year-1) monthly columns */
  actualOverrides?: {
    all?: Record<string, Partial<MonthlyTargetCell>>;
    same?: Record<string, Partial<MonthlyTargetCell>>;
    new?: Record<string, Partial<MonthlyTargetCell>>;
    branches?: Record<string, Record<string, Partial<MonthlyTargetCell>>>;
  };
  /** Optional annual-only Actual (year-1) overrides imported from Excel when monthly Actual cols are absent */
  annualActualOverrides?: {
    all?: AnnualActualOverride;
    same?: AnnualActualOverride;
    new?: AnnualActualOverride;
    branches?: Record<string, AnnualActualOverride>;
  };
  updatedAtISO?: string;
}

export interface MasterTargetStoreData {
  version: 1;
  years: Record<string, MasterTargetYearData>;
}

export interface ComputedTargetColumn {
  storeCount: number;
  hk: number;
  jhk: number;
  struk: number;
  ns: number;
  gp: number;
  gmPct: number;
  spd: number;
  std: number;
  apc: number;
}

export const LS_MASTER_TARGET_KEY = 'mdmkt_master_target_budget_v1';
export const LS_MASTER_TARGET_MP_KEY = 'mdmkt_master_target_budget_marketplace_v1';
export const MASTER_TARGET_API_KEY = 'master_target_budget';
export const MASTER_TARGET_MP_API_KEY = 'master_target_budget_marketplace';
export const MASTER_TARGET_UPDATED_EVENT = 'mdmkt:master-target-updated';

const memoryStoreByChannel: Record<TargetChannel, MasterTargetStoreData | null> = {
  store: null,
  marketplace: null,
};

function resolveStorageKeys(channel: TargetChannel = 'store'): {
  lsKey: string;
  apiKey: string;
} {
  return channel === 'marketplace'
    ? { lsKey: LS_MASTER_TARGET_MP_KEY, apiKey: MASTER_TARGET_MP_API_KEY }
    : { lsKey: LS_MASTER_TARGET_KEY, apiKey: MASTER_TARGET_API_KEY };
}

function createEmptyStore(): MasterTargetStoreData {
  return { version: 1, years: {} };
}

export function createEmptyYearData(): MasterTargetYearData {
  return {
    branches: {},
    sameStoreExtra: {},
    newStoreExtra: {},
    scopeOverrides: { all: {}, same: {}, new: {} },
    actualOverrides: { all: {}, same: {}, new: {}, branches: {} },
    annualActualOverrides: { all: undefined, same: undefined, new: undefined, branches: {} },
  };
}

export function getCalendarDaysInMonth(year: number, monthIndex1Based: number): number {
  return new Date(year, monthIndex1Based, 0).getDate();
}

export function getActiveRetailBranches(branches: Branch[]): Branch[] {
  return branches.filter((b) => {
    if (b.status === 'nonaktif') return false;
    const isWh =
      (b.category ?? '').toLowerCase() === 'warehouse' ||
      b.name.toLowerCase().includes('warehouse') ||
      b.code.toLowerCase().startsWith('wh');
    return !isWh;
  });
}

export const MARKETPLACE_PLATFORM_BRANCHES: Branch[] = [
  {
    id: 'mp-shopee',
    code: 'SHP',
    name: 'Shopee',
    city: 'Marketplace',
    manager: 'Marketplace',
    storeType: 'Same Store',
    status: 'aktif',
  },
  {
    id: 'mp-tiktok-tokped',
    code: 'TTK',
    name: 'TikTok / Tokped',
    city: 'Marketplace',
    manager: 'Marketplace',
    storeType: 'Same Store',
    status: 'aktif',
  },
];

export function getDefaultBranchMonthCell(year: number, monthCode: MonthCode): MonthlyTargetCell {
  const mIdx = Number.parseInt(monthCode, 10) || 1;
  return {
    storeCount: 1,
    hk: getCalendarDaysInMonth(year, mIdx),
    struk: 0,
    ns: 0,
    gp: 0,
  };
}

export function computeDerivedMetrics(
  storeCount: number,
  hk: number,
  jhk: number,
  struk: number,
  ns: number,
  gp: number,
  dailyDivisor?: number
): ComputedTargetColumn {
  const safeStore = Number.isFinite(storeCount) ? Math.max(0, storeCount) : 0;
  const safeHk = Number.isFinite(hk) ? Math.max(0, hk) : 0;
  const safeJhk = Number.isFinite(jhk) ? Math.max(0, jhk) : 0;
  const safeStruk = Number.isFinite(struk) ? Math.max(0, struk) : 0;
  const safeNs = Number.isFinite(ns) ? Math.max(0, ns) : 0;
  const safeGp = Number.isFinite(gp) ? gp : 0;
  const safeDailyDivisor =
    dailyDivisor !== undefined && Number.isFinite(dailyDivisor)
      ? Math.max(0, dailyDivisor)
      : safeJhk;

  return {
    storeCount: safeStore,
    hk: safeHk,
    jhk: safeJhk,
    struk: safeStruk,
    ns: safeNs,
    gp: safeGp,
    gmPct: safeNs > 0 ? (safeGp / safeNs) * 100 : 0,
    spd: safeDailyDivisor > 0 ? safeNs / safeDailyDivisor : 0,
    std: safeDailyDivisor > 0 ? safeStruk / safeDailyDivisor : 0,
    apc: safeStruk > 0 ? safeNs / safeStruk : 0,
  };
}

export function aggregateAnnualColumn(
  months: ComputedTargetColumn[],
  options?: { useHkForDailyMetrics?: boolean }
): ComputedTargetColumn {
  let maxStores = 0;
  let totalHk = 0;
  let totalJhk = 0;
  let totalStruk = 0;
  let totalNs = 0;
  let totalGp = 0;

  for (const m of months) {
    if (m.storeCount > maxStores) maxStores = m.storeCount;
    totalHk += m.hk;
    totalJhk += m.jhk;
    totalStruk += m.struk;
    totalNs += m.ns;
    totalGp += m.gp;
  }

  return computeDerivedMetrics(
    maxStores,
    totalHk,
    totalJhk,
    totalStruk,
    totalNs,
    totalGp,
    options?.useHkForDailyMetrics ? totalHk : undefined
  );
}

function getBranchCell(
  yearData: MasterTargetYearData | undefined,
  year: number,
  branchId: string,
  monthCode: MonthCode
): MonthlyTargetCell {
  const saved = yearData?.branches?.[branchId]?.[monthCode];
  if (saved) {
    return {
      storeCount: Number.isFinite(saved.storeCount) ? saved.storeCount : 1,
      hk: Number.isFinite(saved.hk) ? saved.hk : getCalendarDaysInMonth(year, Number(monthCode)),
      struk: Number.isFinite(saved.struk) ? saved.struk : 0,
      ns: Number.isFinite(saved.ns) ? saved.ns : 0,
      gp: Number.isFinite(saved.gp) ? saved.gp : 0,
    };
  }
  return getDefaultBranchMonthCell(year, monthCode);
}

/**
 * Compute monthly Budget column for a single branch or aggregate scope ('all' | 'same' | 'new').
 */
export function computeBudgetMonthColumn(params: {
  yearData: MasterTargetYearData | undefined;
  year: number;
  monthCode: MonthCode;
  branches: Branch[];
  scope: TargetScopeKey | { branchId: string };
  channel?: TargetChannel;
}): ComputedTargetColumn {
  const { yearData, year, monthCode, branches, scope, channel = 'store' } = params;
  const mIdx = Number.parseInt(monthCode, 10) || 1;
  const defaultHk = getCalendarDaysInMonth(year, mIdx);

  if (typeof scope === 'object') {
    const cell = getBranchCell(yearData, year, scope.branchId, monthCode);
    const jhk = cell.storeCount * cell.hk;
    return computeDerivedMetrics(cell.storeCount, cell.hk, jhk, cell.struk, cell.ns, cell.gp);
  }

  // Marketplace All Platform: strictly auto-summed from detail platforms (Shopee + TikTok / Tokped).
  // Daily metrics for All Platform use total marketplace daily throughput (SPD = Total NS / HK, STD = Total Struk / HK, APC = Total NS / Total Struk)
  // so SPD_all = SPD_shopee + SPD_tiktok, STD_all = STD_shopee + STD_tiktok, and STD_all * APC_all = SPD_all.
  if (channel === 'marketplace' && scope === 'all') {
    const platformBranches =
      branches.length > 0 ? getActiveRetailBranches(branches) : MARKETPLACE_PLATFORM_BRANCHES;
    let storeSum = 0;
    let maxHk = 0;
    let jhkSum = 0;
    let strukSum = 0;
    let nsSum = 0;
    let gpSum = 0;

    for (const b of platformBranches) {
      const c = getBranchCell(yearData, year, b.id, monthCode);
      storeSum += c.storeCount;
      if (c.hk > maxHk) maxHk = c.hk;
      jhkSum += c.storeCount * c.hk;
      strukSum += c.struk;
      nsSum += c.ns;
      gpSum += c.gp;
    }

    const finalHk = maxHk > 0 ? maxHk : defaultHk;
    return computeDerivedMetrics(storeSum, finalHk, jhkSum, strukSum, nsSum, gpSum, finalHk);
  }

  const retailBranches = getActiveRetailBranches(branches);
  const sameBranches = retailBranches.filter((b) => b.storeType !== 'New Store');
  const newBranches = retailBranches.filter((b) => b.storeType === 'New Store');

  const computeGroup = (
    groupBranches: Branch[],
    groupKey: 'same' | 'new',
    includeExtra: boolean
  ): ComputedTargetColumn => {
    let storeSum = 0;
    let hkSample = 0;
    let jhkSum = 0;
    let strukSum = 0;
    let nsSum = 0;
    let gpSum = 0;

    for (const b of groupBranches) {
      const c = getBranchCell(yearData, year, b.id, monthCode);
      storeSum += c.storeCount;
      if (hkSample === 0 && c.hk > 0) hkSample = c.hk;
      jhkSum += c.storeCount * c.hk;
      strukSum += c.struk;
      nsSum += c.ns;
      gpSum += c.gp;
    }

    if (includeExtra) {
      const extraBucket = groupKey === 'same' ? yearData?.sameStoreExtra : yearData?.newStoreExtra;
      const extra = extraBucket?.[monthCode];
      if (extra) {
        storeSum += extra.storeCount || 0;
        if (hkSample === 0 && extra.hk > 0) hkSample = extra.hk;
        jhkSum += (extra.storeCount || 0) * (extra.hk || defaultHk);
        strukSum += extra.struk || 0;
        nsSum += extra.ns || 0;
        gpSum += extra.gp || 0;
      }
    }

    const ov = yearData?.scopeOverrides?.[groupKey]?.[monthCode];
    const finalStore = ov?.storeCount !== undefined ? ov.storeCount : storeSum;
    const finalHk = ov?.hk !== undefined ? ov.hk : hkSample || defaultHk;
    const finalJhk =
      ov?.jhk !== undefined
        ? ov.jhk
        : ov?.storeCount !== undefined || ov?.hk !== undefined
          ? finalStore * finalHk
          : jhkSum;
    const finalStruk = ov?.struk !== undefined ? ov.struk : strukSum;

    return computeDerivedMetrics(finalStore, finalHk, finalJhk, finalStruk, nsSum, gpSum);
  };

  if (scope === 'same') {
    return computeGroup(sameBranches, 'same', true);
  }
  if (scope === 'new') {
    return computeGroup(newBranches, 'new', true);
  }

  // All Store = Same Store + New Store
  const sameCol = computeGroup(sameBranches, 'same', true);
  const newCol = computeGroup(newBranches, 'new', true);
  const ovAll = yearData?.scopeOverrides?.all?.[monthCode];
  const storeCount =
    ovAll?.storeCount !== undefined ? ovAll.storeCount : sameCol.storeCount + newCol.storeCount;
  const hk = ovAll?.hk !== undefined ? ovAll.hk : sameCol.hk || newCol.hk || defaultHk;
  const jhk =
    ovAll?.jhk !== undefined
      ? ovAll.jhk
      : ovAll?.storeCount !== undefined || ovAll?.hk !== undefined
        ? storeCount * hk
        : sameCol.jhk + newCol.jhk;
  const struk = ovAll?.struk !== undefined ? ovAll.struk : sameCol.struk + newCol.struk;

  return computeDerivedMetrics(
    storeCount,
    hk,
    jhk,
    struk,
    sameCol.ns + newCol.ns,
    sameCol.gp + newCol.gp
  );
}

/**
 * Compute monthly Actual columns for a given actualYear from canonical DailySalesPerfRecord[],
 * respecting optional manual actualOverrides stored in yearData.
 */
export function computeActualYearMatrix(params: {
  actualYear: number;
  dailyPerfRecords: DailySalesPerfRecord[];
  branches: Branch[];
  scope: TargetScopeKey | { branchId: string };
  yearData?: MasterTargetYearData;
  calendarMode?: CalendarComparisonMode;
  hijriCalendarMap?: Parameters<typeof resolveMappedLyDate>[1];
}): { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn } {
  const {
    actualYear,
    dailyPerfRecords,
    branches,
    scope,
    yearData,
    calendarMode = 'masehi',
    hijriCalendarMap = new Map(),
  } = params;
  const yearPrefix = `${actualYear}-`;
  const retailBranches = getActiveRetailBranches(branches);
  const branchById = new Map(retailBranches.map((b) => [b.id, b]));

  const matchingBranchIds = new Set<string>();
  if (typeof scope === 'object') {
    matchingBranchIds.add(scope.branchId);
  } else {
    for (const b of retailBranches) {
      if (scope === 'all') matchingBranchIds.add(b.id);
      else if (scope === 'same' && b.storeType !== 'New Store') matchingBranchIds.add(b.id);
      else if (scope === 'new' && b.storeType === 'New Store') matchingBranchIds.add(b.id);
    }
  }

  // Group records by month -> per branch active dates, struk, ns, gp
  const monthAccum: Record<
    MonthCode,
    {
      branchDates: Map<string, Set<string>>;
      distinctDates: Set<string>;
      struk: number;
      ns: number;
      gp: number;
    }
  > = {} as Record<MonthCode, {
    branchDates: Map<string, Set<string>>;
    distinctDates: Set<string>;
    struk: number;
    ns: number;
    gp: number;
  }>;

  for (const mc of MONTH_CODES) {
    monthAccum[mc] = {
      branchDates: new Map(),
      distinctDates: new Set(),
      struk: 0,
      ns: 0,
      gp: 0,
    };
  }

  if (calendarMode === 'hijriyah') {
    const perfByDate = new Map<string, DailySalesPerfRecord[]>();
    for (const rec of dailyPerfRecords) {
      if (!rec.dateISO) continue;
      if (!matchingBranchIds.has(rec.branchId)) continue;
      if (!branchById.has(rec.branchId) && typeof scope !== 'object') continue;
      const list = perfByDate.get(rec.dateISO);
      if (list) list.push(rec);
      else perfByDate.set(rec.dateISO, [rec]);
    }

    const targetYear = actualYear + 1;
    for (const mc of MONTH_CODES) {
      const bucket = monthAccum[mc];
      const daysInTargetMonth = getCalendarDaysInMonth(targetYear, Number(mc));
      for (let d = 1; d <= daysInTargetMonth; d++) {
        const targetDateISO = `${targetYear}-${mc}-${String(d).padStart(2, '0')}`;
        const lyDateISO = resolveMappedLyDate(targetDateISO, hijriCalendarMap, 'hijriyah');
        const matched = perfByDate.get(lyDateISO);
        if (!matched) continue;
        for (const rec of matched) {
          const ns = resolvePerfNetSales(rec);
          const gp =
            typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
              ? rec.grossProfitActual
              : 0;
          const struk =
            typeof rec.stdActual === 'number' && Number.isFinite(rec.stdActual) ? rec.stdActual : 0;

          if (ns > 0 || struk > 0 || gp !== 0) {
            bucket.distinctDates.add(rec.dateISO);
            let bDates = bucket.branchDates.get(rec.branchId);
            if (!bDates) {
              bDates = new Set<string>();
              bucket.branchDates.set(rec.branchId, bDates);
            }
            bDates.add(rec.dateISO);
          }
          bucket.struk += struk;
          bucket.ns += ns;
          bucket.gp += gp;
        }
      }
    }
  } else {
    for (const rec of dailyPerfRecords) {
      if (!rec.dateISO || !rec.dateISO.startsWith(yearPrefix)) continue;
      if (!matchingBranchIds.has(rec.branchId)) continue;
      if (!branchById.has(rec.branchId) && typeof scope !== 'object') continue;

      const mc = rec.dateISO.slice(5, 7) as MonthCode;
      const bucket = monthAccum[mc];
      if (!bucket) continue;

      const ns = resolvePerfNetSales(rec);
      const gp =
        typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
          ? rec.grossProfitActual
          : 0;
      const struk =
        typeof rec.stdActual === 'number' && Number.isFinite(rec.stdActual) ? rec.stdActual : 0;

      if (ns > 0 || struk > 0 || gp !== 0) {
        bucket.distinctDates.add(rec.dateISO);
        let bDates = bucket.branchDates.get(rec.branchId);
        if (!bDates) {
          bDates = new Set<string>();
          bucket.branchDates.set(rec.branchId, bDates);
        }
        bDates.add(rec.dateISO);
      }
      bucket.struk += struk;
      bucket.ns += ns;
      bucket.gp += gp;
    }
  }

  const months = {} as Record<MonthCode, ComputedTargetColumn>;
  const list: ComputedTargetColumn[] = [];

  for (const mc of MONTH_CODES) {
    const b = monthAccum[mc];
    const autoStoreCount = b.branchDates.size;
    const autoHk = b.distinctDates.size;
    let autoJhk = 0;
    b.branchDates.forEach((dates) => {
      autoJhk += dates.size;
    });

    const ov: Partial<MonthlyTargetCell> | undefined =
      calendarMode === 'hijriyah'
        ? undefined
        : typeof scope === 'object'
          ? yearData?.actualOverrides?.branches?.[scope.branchId]?.[mc]
          : yearData?.actualOverrides?.[scope]?.[mc];

    const finalStore = ov?.storeCount !== undefined ? ov.storeCount : autoStoreCount;
    const finalHk = ov?.hk !== undefined ? ov.hk : autoHk;
    const finalJhk =
      ov?.storeCount !== undefined || ov?.hk !== undefined
        ? finalStore * finalHk
        : autoJhk;
    const finalStruk = ov?.struk !== undefined ? ov.struk : b.struk;
    const finalNs = ov?.ns !== undefined ? ov.ns : b.ns;
    const finalGp = ov?.gp !== undefined ? ov.gp : b.gp;

    const col = computeDerivedMetrics(
      finalStore,
      finalHk,
      finalJhk,
      finalStruk,
      finalNs,
      finalGp
    );
    months[mc] = col;
    list.push(col);
  }

  let total = aggregateAnnualColumn(list);
  const annualOv =
    typeof scope === 'object'
      ? yearData?.annualActualOverrides?.branches?.[scope.branchId]
      : yearData?.annualActualOverrides?.[scope];
  if (annualOv) {
    total = computeDerivedMetrics(
      annualOv.storeCount !== undefined ? annualOv.storeCount : total.storeCount,
      annualOv.hk !== undefined ? annualOv.hk : total.hk,
      annualOv.jhk !== undefined ? annualOv.jhk : total.jhk,
      annualOv.struk !== undefined ? annualOv.struk : total.struk,
      annualOv.ns !== undefined ? annualOv.ns : total.ns,
      annualOv.gp !== undefined ? annualOv.gp : total.gp
    );
  }

  return {
    months,
    total,
  };
}

function dispatchMasterTargetUpdated(channel: TargetChannel = 'store'): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent(MASTER_TARGET_UPDATED_EVENT, { detail: { channel } })
    );
  }
}

export function readMasterTargetStore(channel: TargetChannel = 'store'): MasterTargetStoreData {
  if (memoryStoreByChannel[channel]) return memoryStoreByChannel[channel]!;
  const { lsKey } = resolveStorageKeys(channel);
  try {
    const raw = localStorage.getItem(lsKey);
    if (raw) {
      const parsed = JSON.parse(raw) as MasterTargetStoreData;
      if (parsed && typeof parsed === 'object' && parsed.years && typeof parsed.years === 'object') {
        memoryStoreByChannel[channel] = { version: 1, years: parsed.years };
        return memoryStoreByChannel[channel]!;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryStoreByChannel[channel] = createEmptyStore();
  return memoryStoreByChannel[channel]!;
}

export async function writeMasterTargetStore(
  next: MasterTargetStoreData,
  channel: TargetChannel = 'store'
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const { lsKey, apiKey } = resolveStorageKeys(channel);
  const normalized: MasterTargetStoreData = {
    version: 1,
    years: next.years ?? {},
  };
  memoryStoreByChannel[channel] = normalized;
  void idbSet(lsKey, normalized);
  try {
    localStorage.setItem(lsKey, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchMasterTargetUpdated(channel);

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${apiKey}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn(`[Master Target ${channel}] Gagal menyimpan ke PostgreSQL:`, res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateMasterTargetFromApi(
  channel: TargetChannel = 'store'
): Promise<void> {
  const { lsKey, apiKey } = resolveStorageKeys(channel);
  const idbData = await idbGet<MasterTargetStoreData>(lsKey);
  if (idbData && typeof idbData === 'object' && idbData.years) {
    memoryStoreByChannel[channel] = { version: 1, years: idbData.years };
    try {
      localStorage.setItem(lsKey, JSON.stringify(memoryStoreByChannel[channel]));
    } catch {}
  }

  if (!isDbConnected()) {
    dispatchMasterTargetUpdated(channel);
    return;
  }

  const res = await apiFetch<{ data?: MasterTargetStoreData | null }>(
    `/api/reports/config/${apiKey}`,
    { silent: true }
  );
  if (res.ok && res.data?.data && typeof res.data.data === 'object' && res.data.data.years) {
    memoryStoreByChannel[channel] = { version: 1, years: res.data.data.years };
    void idbSet(lsKey, memoryStoreByChannel[channel]);
    try {
      localStorage.setItem(lsKey, JSON.stringify(memoryStoreByChannel[channel]));
    } catch {}
  }
  dispatchMasterTargetUpdated(channel);
}

/**
 * Resolve Master Target Net Sales (Rp, full value) for a given (year, month 1..12) and Simulasi Target scope.
 * Used by Target > Simulasi Target (Store & Marketplace) to pre-populate Target NS (Rp) before Generate Target.
 */
export function getMasterTargetNsForScope(
  year: number,
  month1Based: number,
  scope: 'same-store' | 'new-store' | 'all-store',
  branches: Branch[],
  storeData?: MasterTargetStoreData,
  channel: TargetChannel = 'store'
): number {
  const store = storeData ?? readMasterTargetStore(channel);
  const yearData = store.years[String(year)];
  if (!yearData) return 0;
  const mc = String(month1Based).padStart(2, '0') as MonthCode;
  if (!MONTH_CODES.includes(mc)) return 0;

  const targetScope: TargetScopeKey =
    scope === 'same-store' ? 'same' : scope === 'new-store' ? 'new' : 'all';

  const col = computeBudgetMonthColumn({
    yearData,
    year,
    monthCode: mc,
    branches,
    scope: targetScope,
    channel,
  });

  return Math.max(0, Math.round(col.ns));
}

// ==================== MASTER TARGET EXCEL MATRIX IMPORTER ====================

const MONTH_NAME_TO_CODE: Record<string, MonthCode> = {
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
  may: '05',
  mei: '05',
  jun: '06',
  juni: '06',
  june: '06',
  jul: '07',
  juli: '07',
  july: '07',
  aug: '08',
  agu: '08',
  agustus: '08',
  august: '08',
  sep: '09',
  sept: '09',
  september: '09',
  oct: '10',
  okt: '10',
  oktober: '10',
  october: '10',
  nov: '11',
  november: '11',
  dec: '12',
  des: '12',
  desember: '12',
  december: '12',
};

export function parseMasterTargetNumber(val: unknown, isPercent = false): number | null {
  if (val === undefined || val === null) return null;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return null;
    if (isPercent && val > 0 && val <= 1) return val * 100;
    return val;
  }
  const raw = String(val)
    .replace(/rp/gi, '')
    .replace(/\u00a0/g, '')
    .trim();
  if (!raw || raw === '-' || raw === '—') return null;
  const hasPct = raw.includes('%');
  const cleaned = raw.replace(/%/g, '').replace(/\s+/g, '');
  if (!cleaned) return null;

  // Indonesian thousands separator format: e.g. "36.363.152.959", "2.112", "1.070.000.000,50"
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    const n = Number(cleaned.replace(/\./g, '').replace(',', '.'));
    if (!Number.isFinite(n)) return null;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  // Indonesian decimal comma only: e.g. "32,52" or "0,00"
  if (/^-?\d+,\d+$/.test(cleaned)) {
    const n = Number(cleaned.replace(',', '.'));
    if (!Number.isFinite(n)) return null;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  // English thousands comma format: e.g. "1,250,000.50"
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    const n = Number(cleaned.replace(/,/g, ''));
    if (!Number.isFinite(n)) return null;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  const n = Number(cleaned.replace(/,/g, ''));
  if (!Number.isFinite(n)) return null;
  return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
}

function parseMonthHeaderCell(cell: unknown): { monthCode: MonthCode; year: number | null } | null {
  if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
    const mc = String(cell.getUTCMonth() + 1).padStart(2, '0') as MonthCode;
    return { monthCode: mc, year: cell.getUTCFullYear() };
  }
  if (typeof cell === 'number' && Number.isFinite(cell) && cell > 30000 && cell < 70000) {
    // Excel serial date (days since 1899-12-30)
    const utcMs = Date.UTC(1899, 11, 30) + Math.round(cell) * 86_400_000;
    const dt = new Date(utcMs);
    if (!Number.isNaN(dt.getTime())) {
      const mc = String(dt.getUTCMonth() + 1).padStart(2, '0') as MonthCode;
      return { monthCode: mc, year: dt.getUTCFullYear() };
    }
  }
  const raw = String(cell ?? '').trim();
  if (!raw) return null;
  const lower = raw.toLowerCase();

  // e.g. "Jan-27", "Jan 27", "Jan-2027", "Mei-27", "2027-01"
  const isoMatch = /^(\d{4})[-/](\d{1,2})$/.exec(lower);
  if (isoMatch) {
    const yr = Number(isoMatch[1]);
    const mo = Number(isoMatch[2]);
    if (mo >= 1 && mo <= 12) {
      return { monthCode: String(mo).padStart(2, '0') as MonthCode, year: yr };
    }
  }

  const mMatch = /^([a-z]+)(?:[\s\-/']+?(\d{2,4}))?$/.exec(lower);
  if (mMatch) {
    const mc = MONTH_NAME_TO_CODE[mMatch[1]];
    if (mc) {
      let yr: number | null = null;
      if (mMatch[2]) {
        const yNum = Number(mMatch[2]);
        yr = yNum < 100 ? 2000 + yNum : yNum;
      }
      return { monthCode: mc, year: yr };
    }
  }

  return null;
}

function classifyIndicatorRow(labelRaw: unknown): TargetMetricRowKey | null {
  const s = String(labelRaw ?? '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
  if (!s) return null;
  if (s === '# store' || s === '#store' || s === 'store' || s === 'jml store' || s === 'jumlah store' || s === '# outlet') {
    return 'storeCount';
  }
  if (s === 'hk' || s === 'hari kerja') return 'hk';
  if (s === 'jhk' || s === 'jumlah hari kerja') return 'jhk';
  if (s === 'struk' || s === 'jumlah struk' || s === 'transaksi' || s === 'total struk') return 'struk';
  if (s === 'ns' || s === 'net sales' || s === 'netsales') return 'ns';
  if (s === 'gp' || s === 'gross profit') return 'gp';
  if (s === 'gm%' || s === 'gm %' || s === 'gm' || s === 'gross margin %') return 'gmPct';
  if (s === 'spd') return 'spd';
  if (s === 'std') return 'std';
  if (s === 'apc') return 'apc';
  return null;
}

export interface ParsedMasterTargetMonthValues {
  storeCount?: number;
  hk?: number;
  jhk?: number;
  struk?: number;
  ns?: number;
  gp?: number;
  gmPct?: number;
  spd?: number;
  std?: number;
  apc?: number;
}

export interface ParsedMasterTargetBlock {
  rawTitle: string;
  targetScope: TargetScopeKey | 'branch';
  matchedBranchId?: string;
  matchedBranchName?: string;
  budgetYear: number | null;
  actualYear: number | null;
  budgetMonths: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>>;
  actualMonths: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>>;
  annualActual?: AnnualActualOverride;
  annualBudgetSummary: {
    storeCount: number;
    hk: number;
    jhk: number;
    struk: number;
    ns: number;
    gp: number;
    gmPct: number;
  };
}

export interface ParsedMasterTargetImport {
  detectedYear: number;
  blocks: ParsedMasterTargetBlock[];
  hasAllStore: boolean;
  hasSameStore: boolean;
  hasNewStore: boolean;
  branchBlockCount: number;
  hasAnnualActual: boolean;
  hasMonthlyActual: boolean;
}

function classifySectionTitle(
  titleRaw: string,
  branches: Branch[]
): { targetScope: TargetScopeKey | 'branch'; branch?: Branch } | null {
  const cleaned = titleRaw.trim();
  if (!cleaned) return null;
  const lower = cleaned.toLowerCase().replace(/\s+/g, ' ');
  if (lower.startsWith('all store') || lower === 'all' || lower.startsWith('all marketplace') || lower.startsWith('all channel')) {
    return { targetScope: 'all' };
  }
  if (lower.startsWith('same store') || lower === 'same' || lower.startsWith('existing')) {
    return { targetScope: 'same' };
  }
  if (lower.startsWith('new store') || lower === 'new' || lower.startsWith('toko baru')) {
    return { targetScope: 'new' };
  }
  // Try matching a branch name or code
  const norm = (s: string) =>
    s
      .toLowerCase()
      .replace(/\(.*?\)/g, '')
      .replace(/^(outlet|cabang|toko)\s+/i, '')
      .replace(/[^a-z0-9]/g, '');
  const titleNorm = norm(cleaned);
  if (titleNorm.length >= 2) {
    const matched = branches.find((b) => {
      const bn = norm(b.name);
      const bc = norm(b.code);
      return bn === titleNorm || bc === titleNorm || (bn.length >= 3 && titleNorm.includes(bn)) || (titleNorm.length >= 3 && bn.includes(titleNorm));
    });
    if (matched) return { targetScope: 'branch', branch: matched };
  }
  return null;
}

function finalizeMonthValues(
  raw: ParsedMasterTargetMonthValues,
  year: number,
  mc: MonthCode
): ParsedMasterTargetMonthValues {
  const out: ParsedMasterTargetMonthValues = { ...raw };
  const defaultHk = getCalendarDaysInMonth(year, Number(mc));
  const hk = out.hk ?? defaultHk;
  const jhk =
    out.jhk !== undefined
      ? out.jhk
      : out.storeCount !== undefined
        ? out.storeCount * hk
        : undefined;
  if (out.ns === undefined && out.spd !== undefined && jhk !== undefined && jhk > 0) {
    out.ns = Math.round(out.spd * jhk);
  }
  if (out.gp === undefined && out.ns !== undefined && out.gmPct !== undefined) {
    out.gp = Math.round(out.ns * (out.gmPct / 100));
  }
  if (out.struk === undefined && out.std !== undefined && jhk !== undefined && jhk > 0) {
    out.struk = Math.round(out.std * jhk);
  }
  return out;
}

/**
 * Parse Master Target Excel sheets in stacked or multi-sheet matrix format:
 *   All Store / SAME STORE / NEW STORE / (or per-store blocks)
 *   INDIKATOR | ACTUAL 2026 | BUDGET2027 | [optional spacer] | Jan-27 .. Dec-27 [| Jan-26 .. Dec-26]
 */
export function parseMasterTargetSheets(
  sheets: Array<{ sheetName: string; rows: unknown[][] }>,
  branches: Branch[],
  fallbackYear: number
): ParsedMasterTargetImport {
  const blocks: ParsedMasterTargetBlock[] = [];
  let globalDetectedYear: number | null = null;

  for (const sheet of sheets) {
    const rows = sheet.rows;
    if (!rows || rows.length === 0) continue;

    // Find every row whose first non-empty cell is "INDIKATOR"
    const headerRowIndices: Array<{ rowIdx: number; labelCol: number }> = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      for (let c = 0; c < Math.min(row.length, 4); c++) {
        const txt = String(row[c] ?? '')
          .trim()
          .toLowerCase();
        if (txt === 'indikator' || txt === 'indicator') {
          headerRowIndices.push({ rowIdx: r, labelCol: c });
          break;
        }
      }
    }

    for (let hIdx = 0; hIdx < headerRowIndices.length; hIdx++) {
      const { rowIdx, labelCol } = headerRowIndices[hIdx];
      const nextHeaderIdx =
        hIdx + 1 < headerRowIndices.length ? headerRowIndices[hIdx + 1].rowIdx : rows.length;
      const headerRow = rows[rowIdx];

      // Look upward (1..3 rows above INDIKATOR) for section title (All Store / SAME STORE / NEW STORE / Outlet)
      let sectionRawTitle = '';
      for (let up = rowIdx - 1; up >= Math.max(0, rowIdx - 3); up--) {
        const upRow = rows[up];
        if (!Array.isArray(upRow)) continue;
        const firstVal = String(upRow[labelCol] ?? upRow[0] ?? '').trim();
        if (firstVal && !classifyIndicatorRow(firstVal)) {
          sectionRawTitle = firstVal;
          break;
        }
      }
      if (!sectionRawTitle) {
        sectionRawTitle = sheet.sheetName;
      }

      const sectionInfo =
        classifySectionTitle(sectionRawTitle, branches) ??
        classifySectionTitle(sheet.sheetName, branches);
      if (!sectionInfo) continue;

      // Parse column mappings from headerRow
      let actualTotalCol = -1;
      let budgetTotalCol = -1;
      let actualYear: number | null = null;
      let budgetYear: number | null = null;
      const monthCols: Array<{ colIdx: number; monthCode: MonthCode; year: number | null }> = [];

      for (let c = labelCol + 1; c < headerRow.length; c++) {
        const cell = headerRow[c];
        const txt = String(cell ?? '').trim();
        if (!txt && typeof cell !== 'number' && !(cell instanceof Date)) continue;

        const budgetMatch = /^budget\s*(\d{4})?$/i.exec(txt);
        if (budgetMatch) {
          budgetTotalCol = c;
          if (budgetMatch[1]) budgetYear = Number(budgetMatch[1]);
          continue;
        }
        const actualMatch = /^actual\s*(\d{4})?$/i.exec(txt);
        if (actualMatch) {
          actualTotalCol = c;
          if (actualMatch[1]) actualYear = Number(actualMatch[1]);
          continue;
        }

        const mh = parseMonthHeaderCell(cell);
        if (mh) {
          monthCols.push({ colIdx: c, monthCode: mh.monthCode, year: mh.year });
        }
      }

      // Infer budgetYear from monthCols if header didn't include 4-digit year
      if (budgetYear === null) {
        const yearsSeen = monthCols
          .map((m) => m.year)
          .filter((y): y is number => y !== null);
        if (yearsSeen.length > 0) {
          budgetYear = Math.max(...yearsSeen);
        } else if (actualYear !== null) {
          budgetYear = actualYear + 1;
        }
      }
      const effectiveYear = budgetYear ?? globalDetectedYear ?? fallbackYear;
      if (budgetYear !== null && globalDetectedYear === null) {
        globalDetectedYear = budgetYear;
      }

      // Partition monthCols into budgetMonthCols vs actualMonthCols
      const budgetMonthColMap = new Map<MonthCode, number>();
      const actualMonthColMap = new Map<MonthCode, number>();
      for (const mc of monthCols) {
        if (mc.year !== null && mc.year < effectiveYear) {
          if (!actualMonthColMap.has(mc.monthCode)) actualMonthColMap.set(mc.monthCode, mc.colIdx);
        } else if (!budgetMonthColMap.has(mc.monthCode)) {
          budgetMonthColMap.set(mc.monthCode, mc.colIdx);
        } else if (!actualMonthColMap.has(mc.monthCode)) {
          actualMonthColMap.set(mc.monthCode, mc.colIdx);
        }
      }

      const budgetMonthsRaw: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>> = {};
      const actualMonthsRaw: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>> = {};
      const annualActualRaw: AnnualActualOverride = {};
      let hasAnnualActualAny = false;

      // Scan rows below headerRow until next section or next INDIKATOR
      for (let r = rowIdx + 1; r < nextHeaderIdx; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        const firstCell = String(row[labelCol] ?? row[0] ?? '').trim();
        if (!firstCell) continue;

        const metricKey = classifyIndicatorRow(firstCell);
        if (!metricKey) {
          // Stop if we hit the next section header (e.g. "SAME STORE" / "NEW STORE")
          if (classifySectionTitle(firstCell, branches)) break;
          continue;
        }

        const isPct = metricKey === 'gmPct';

        budgetMonthColMap.forEach((colIdx, mc) => {
          const val = parseMasterTargetNumber(row[colIdx], isPct);
          if (val !== null) {
            if (!budgetMonthsRaw[mc]) budgetMonthsRaw[mc] = {};
            budgetMonthsRaw[mc]![metricKey] = val;
          }
        });

        actualMonthColMap.forEach((colIdx, mc) => {
          const val = parseMasterTargetNumber(row[colIdx], isPct);
          if (val !== null) {
            if (!actualMonthsRaw[mc]) actualMonthsRaw[mc] = {};
            actualMonthsRaw[mc]![metricKey] = val;
          }
        });

        if (actualTotalCol >= 0) {
          const val = parseMasterTargetNumber(row[actualTotalCol], isPct);
          if (
            val !== null &&
            (metricKey === 'storeCount' ||
              metricKey === 'hk' ||
              metricKey === 'jhk' ||
              metricKey === 'struk' ||
              metricKey === 'ns' ||
              metricKey === 'gp')
          ) {
            annualActualRaw[metricKey] = Math.round(val);
            hasAnnualActualAny = true;
          }
        }
      }

      // Finalize monthly values & compute summary
      const budgetMonths: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>> = {};
      const actualMonths: Partial<Record<MonthCode, ParsedMasterTargetMonthValues>> = {};

      let sumStoreMax = 0;
      let sumHk = 0;
      let sumJhk = 0;
      let sumStruk = 0;
      let sumNs = 0;
      let sumGp = 0;

      for (const mc of MONTH_CODES) {
        if (budgetMonthsRaw[mc]) {
          const fin = finalizeMonthValues(budgetMonthsRaw[mc]!, effectiveYear, mc);
          budgetMonths[mc] = fin;
          if ((fin.storeCount ?? 0) > sumStoreMax) sumStoreMax = fin.storeCount ?? 0;
          sumHk += fin.hk ?? 0;
          sumJhk += fin.jhk ?? (fin.storeCount ?? 0) * (fin.hk ?? 0);
          sumStruk += fin.struk ?? 0;
          sumNs += fin.ns ?? 0;
          sumGp += fin.gp ?? 0;
        }
        if (actualMonthsRaw[mc]) {
          actualMonths[mc] = finalizeMonthValues(actualMonthsRaw[mc]!, effectiveYear - 1, mc);
        }
      }

      // Only include blocks that actually had budget or actual values
      if (
        Object.keys(budgetMonths).length === 0 &&
        Object.keys(actualMonths).length === 0 &&
        !hasAnnualActualAny
      ) {
        continue;
      }

      blocks.push({
        rawTitle: sectionRawTitle,
        targetScope: sectionInfo.targetScope,
        matchedBranchId: sectionInfo.branch?.id,
        matchedBranchName: sectionInfo.branch?.name,
        budgetYear: effectiveYear,
        actualYear: actualYear ?? effectiveYear - 1,
        budgetMonths,
        actualMonths,
        annualActual: hasAnnualActualAny ? annualActualRaw : undefined,
        annualBudgetSummary: {
          storeCount: Math.round(sumStoreMax),
          hk: Math.round(sumHk),
          jhk: Math.round(sumJhk),
          struk: Math.round(sumStruk),
          ns: Math.round(sumNs),
          gp: Math.round(sumGp),
          gmPct: sumNs > 0 ? (sumGp / sumNs) * 100 : 0,
        },
      });
    }
  }

  return {
    detectedYear: globalDetectedYear ?? fallbackYear,
    blocks,
    hasAllStore: blocks.some((b) => b.targetScope === 'all'),
    hasSameStore: blocks.some((b) => b.targetScope === 'same'),
    hasNewStore: blocks.some((b) => b.targetScope === 'new'),
    branchBlockCount: blocks.filter((b) => b.targetScope === 'branch').length,
    hasAnnualActual: blocks.some((b) => Boolean(b.annualActual)),
    hasMonthlyActual: blocks.some((b) => Object.keys(b.actualMonths).length > 0),
  };
}

export async function parseMasterTargetExcelFile(
  file: File,
  branches: Branch[],
  fallbackYear: number
): Promise<ParsedMasterTargetImport> {
  const XLSX = await import('xlsx');
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const sheets = wb.SheetNames.map((sheetName) => {
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: '',
      raw: true,
    });
    return { sheetName, rows };
  });
  return parseMasterTargetSheets(sheets, branches, fallbackYear);
}

function distributeAcrossMasterBranches(
  totalValue: number,
  targetBranches: Branch[],
  weights: number[]
): number[] {
  const count = targetBranches.length;
  if (count === 0) return [];
  const roundedTotal = Math.round(totalValue);
  let wSum = weights.reduce((s, w) => s + Math.max(0, w), 0);
  const effectiveWeights = wSum > 0 ? weights.map((w) => Math.max(0, w)) : targetBranches.map(() => 1);
  if (wSum <= 0) wSum = count;

  const shares = new Array<number>(count).fill(0);
  let running = 0;
  let maxIdx = 0;
  for (let i = 0; i < count; i++) {
    if (effectiveWeights[i] > effectiveWeights[maxIdx]) maxIdx = i;
    const share = Math.round((roundedTotal * effectiveWeights[i]) / wSum);
    shares[i] = share;
    running += share;
  }
  const diff = roundedTotal - running;
  if (diff !== 0) shares[maxIdx] += diff;
  return shares;
}

/**
 * Apply parsed Master Target blocks into MasterTargetYearData cleanly while preserving exact Excel numbers
 * for All Store, SAME STORE, NEW STORE, and any matched per-store blocks.
 */
export function applyMasterTargetImportToYearData(params: {
  existingYearData: MasterTargetYearData | undefined;
  parsed: ParsedMasterTargetImport;
  targetYear: number;
  branches: Branch[];
  includeActualFromExcel?: boolean;
}): MasterTargetYearData {
  const { existingYearData, parsed, targetYear, branches, includeActualFromExcel = true } = params;
  const retailBranches = getActiveRetailBranches(branches);
  const sameBranches = retailBranches.filter((b) => b.storeType !== 'New Store');
  const newBranches = retailBranches.filter((b) => b.storeType === 'New Store');

  const yd: MasterTargetYearData = {
    branches: Object.fromEntries(
      Object.entries(existingYearData?.branches ?? {}).map(([bId, mMap]) => [
        bId,
        Object.fromEntries(Object.entries(mMap).map(([mc, cell]) => [mc, { ...cell }])),
      ])
    ),
    sameStoreExtra: Object.fromEntries(
      Object.entries(existingYearData?.sameStoreExtra ?? {}).map(([mc, cell]) => [mc, { ...cell }])
    ),
    newStoreExtra: Object.fromEntries(
      Object.entries(existingYearData?.newStoreExtra ?? {}).map(([mc, cell]) => [mc, { ...cell }])
    ),
    scopeOverrides: {
      all: Object.fromEntries(
        Object.entries(existingYearData?.scopeOverrides?.all ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      same: Object.fromEntries(
        Object.entries(existingYearData?.scopeOverrides?.same ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      new: Object.fromEntries(
        Object.entries(existingYearData?.scopeOverrides?.new ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
    },
    actualOverrides: {
      all: Object.fromEntries(
        Object.entries(existingYearData?.actualOverrides?.all ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      same: Object.fromEntries(
        Object.entries(existingYearData?.actualOverrides?.same ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      new: Object.fromEntries(
        Object.entries(existingYearData?.actualOverrides?.new ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      branches: Object.fromEntries(
        Object.entries(existingYearData?.actualOverrides?.branches ?? {}).map(([bId, mMap]) => [
          bId,
          Object.fromEntries(Object.entries(mMap).map(([mc, ov]) => [mc, { ...ov }])),
        ])
      ),
    },
    annualActualOverrides: {
      all: existingYearData?.annualActualOverrides?.all
        ? { ...existingYearData.annualActualOverrides.all }
        : undefined,
      same: existingYearData?.annualActualOverrides?.same
        ? { ...existingYearData.annualActualOverrides.same }
        : undefined,
      new: existingYearData?.annualActualOverrides?.new
        ? { ...existingYearData.annualActualOverrides.new }
        : undefined,
      branches: Object.fromEntries(
        Object.entries(existingYearData?.annualActualOverrides?.branches ?? {}).map(([bId, ov]) => [
          bId,
          { ...ov },
        ])
      ),
    },
    updatedAtISO: new Date().toISOString(),
  };

  const ensureCell = (bId: string, mc: MonthCode): MonthlyTargetCell => {
    if (!yd.branches[bId]) yd.branches[bId] = {};
    if (!yd.branches[bId][mc]) yd.branches[bId][mc] = getDefaultBranchMonthCell(targetYear, mc);
    return yd.branches[bId][mc];
  };

  const branchBlocks = parsed.blocks.filter((b) => b.targetScope === 'branch' && b.matchedBranchId);
  const sameBlock = parsed.blocks.find((b) => b.targetScope === 'same');
  const newBlock = parsed.blocks.find((b) => b.targetScope === 'new');
  const allBlock = parsed.blocks.find((b) => b.targetScope === 'all');

  // 1. Apply explicit per-branch blocks first (if present in Excel)
  for (const blk of branchBlocks) {
    const bId = blk.matchedBranchId!;
    for (const mc of MONTH_CODES) {
      const bm = blk.budgetMonths[mc];
      if (bm) {
        const cell = ensureCell(bId, mc);
        if (bm.storeCount !== undefined) cell.storeCount = Math.max(0, Math.round(bm.storeCount));
        if (bm.hk !== undefined) cell.hk = Math.max(0, Math.round(bm.hk));
        if (bm.struk !== undefined) cell.struk = Math.max(0, Math.round(bm.struk));
        if (bm.ns !== undefined) cell.ns = Math.max(0, Math.round(bm.ns));
        if (bm.gp !== undefined) cell.gp = Math.round(bm.gp);
      }
      if (includeActualFromExcel && blk.actualMonths[mc]) {
        const am = blk.actualMonths[mc]!;
        if (!yd.actualOverrides!.branches![bId]) yd.actualOverrides!.branches![bId] = {};
        yd.actualOverrides!.branches![bId][mc] = {
          ...(am.storeCount !== undefined ? { storeCount: Math.round(am.storeCount) } : {}),
          ...(am.hk !== undefined ? { hk: Math.round(am.hk) } : {}),
          ...(am.struk !== undefined ? { struk: Math.round(am.struk) } : {}),
          ...(am.ns !== undefined ? { ns: Math.round(am.ns) } : {}),
          ...(am.gp !== undefined ? { gp: Math.round(am.gp) } : {}),
        };
      }
    }
    if (includeActualFromExcel && blk.annualActual && Object.keys(blk.actualMonths).length === 0) {
      yd.annualActualOverrides!.branches![bId] = { ...blk.annualActual };
    }
  }

  // Helper to apply aggregate block ('same' | 'new') onto its group branches (or extra bucket if 0 branches)
  const applyGroupBlock = (
    blk: ParsedMasterTargetBlock,
    groupKey: 'same' | 'new',
    groupBranches: Branch[]
  ) => {
    const extraTarget = groupKey === 'same' ? yd.sameStoreExtra! : yd.newStoreExtra!;
    const hasBranchSpecificInGroup = branchBlocks.some(
      (bb) => bb.matchedBranchId && groupBranches.some((gb) => gb.id === bb.matchedBranchId)
    );

    for (const mc of MONTH_CODES) {
      const bm = blk.budgetMonths[mc];
      if (bm) {
        const defaultHk = getCalendarDaysInMonth(targetYear, Number(mc));
        const hkVal = bm.hk !== undefined ? Math.max(0, Math.round(bm.hk)) : defaultHk;
        const storeVal = bm.storeCount !== undefined ? Math.max(0, Math.round(bm.storeCount)) : undefined;
        const jhkVal = bm.jhk !== undefined ? Math.max(0, Math.round(bm.jhk)) : undefined;
        const strukVal = bm.struk !== undefined ? Math.max(0, Math.round(bm.struk)) : 0;
        const nsVal = bm.ns !== undefined ? Math.max(0, Math.round(bm.ns)) : 0;
        const gpVal = bm.gp !== undefined ? Math.round(bm.gp) : 0;

        // Always store exact scope structural overrides so # Store / HK / JHK match Excel 100%
        yd.scopeOverrides![groupKey]![mc] = {
          ...(storeVal !== undefined ? { storeCount: storeVal } : {}),
          hk: hkVal,
          ...(jhkVal !== undefined ? { jhk: jhkVal } : {}),
        };

        if (!hasBranchSpecificInGroup) {
          if (groupBranches.length > 0) {
            // Clear extra bucket so there's zero double counting
            delete extraTarget[mc];
            const baseWeights = groupBranches.map((b) =>
              Math.max(0, yd.branches[b.id]?.[mc]?.ns ?? 0)
            );
            const nsShares = distributeAcrossMasterBranches(nsVal, groupBranches, baseWeights);
            const gpShares = distributeAcrossMasterBranches(
              gpVal,
              groupBranches,
              nsShares.some((x) => x > 0) ? nsShares : baseWeights
            );
            const strukShares = distributeAcrossMasterBranches(
              strukVal,
              groupBranches,
              nsShares.some((x) => x > 0) ? nsShares : baseWeights
            );
            groupBranches.forEach((b, idx) => {
              const cell = ensureCell(b.id, mc);
              cell.storeCount = nsVal > 0 || strukVal > 0 || (storeVal ?? 1) > 0 ? 1 : 0;
              cell.hk = hkVal;
              cell.ns = nsShares[idx] ?? 0;
              cell.gp = gpShares[idx] ?? 0;
              cell.struk = strukShares[idx] ?? 0;
            });
          } else {
            extraTarget[mc] = {
              storeCount: storeVal ?? 0,
              hk: hkVal,
              struk: strukVal,
              ns: nsVal,
              gp: gpVal,
            };
          }
        }
      }

      if (includeActualFromExcel && blk.actualMonths[mc]) {
        const am = blk.actualMonths[mc]!;
        yd.actualOverrides![groupKey]![mc] = {
          ...(am.storeCount !== undefined ? { storeCount: Math.round(am.storeCount) } : {}),
          ...(am.hk !== undefined ? { hk: Math.round(am.hk) } : {}),
          ...(am.struk !== undefined ? { struk: Math.round(am.struk) } : {}),
          ...(am.ns !== undefined ? { ns: Math.round(am.ns) } : {}),
          ...(am.gp !== undefined ? { gp: Math.round(am.gp) } : {}),
        };
      }
    }

    if (includeActualFromExcel && blk.annualActual && Object.keys(blk.actualMonths).length === 0) {
      yd.annualActualOverrides![groupKey] = { ...blk.annualActual };
    }
  };

  if (sameBlock) {
    applyGroupBlock(sameBlock, 'same', sameBranches);
  }
  if (newBlock) {
    applyGroupBlock(newBlock, 'new', newBranches);
  }

  // 3. Apply All Store block:
  //    - If SAME STORE or NEW STORE blocks were also imported, All Store sets exact structural/STRUK overrides
  //      (so All Store table matches Excel cell-for-cell while keeping Same + New sum intact).
  //    - If ONLY All Store block exists in Excel (no Same/New blocks), distribute All Store across retailBranches.
  if (allBlock) {
    const hasSplitBlocks = Boolean(sameBlock || newBlock || branchBlocks.length > 0);
    for (const mc of MONTH_CODES) {
      const bm = allBlock.budgetMonths[mc];
      if (bm) {
        const defaultHk = getCalendarDaysInMonth(targetYear, Number(mc));
        const hkVal = bm.hk !== undefined ? Math.max(0, Math.round(bm.hk)) : defaultHk;
        const storeVal = bm.storeCount !== undefined ? Math.max(0, Math.round(bm.storeCount)) : undefined;
        const jhkVal = bm.jhk !== undefined ? Math.max(0, Math.round(bm.jhk)) : undefined;
        const strukVal = bm.struk !== undefined ? Math.max(0, Math.round(bm.struk)) : undefined;
        const nsVal = bm.ns !== undefined ? Math.max(0, Math.round(bm.ns)) : 0;
        const gpVal = bm.gp !== undefined ? Math.round(bm.gp) : 0;

        yd.scopeOverrides!.all![mc] = {
          ...(storeVal !== undefined ? { storeCount: storeVal } : {}),
          hk: hkVal,
          ...(jhkVal !== undefined ? { jhk: jhkVal } : {}),
          ...(strukVal !== undefined ? { struk: strukVal } : {}),
        };

        if (!hasSplitBlocks) {
          if (retailBranches.length > 0) {
            delete yd.sameStoreExtra![mc];
            delete yd.newStoreExtra![mc];
            const baseWeights = retailBranches.map((b) =>
              Math.max(0, yd.branches[b.id]?.[mc]?.ns ?? 0)
            );
            const nsShares = distributeAcrossMasterBranches(nsVal, retailBranches, baseWeights);
            const gpShares = distributeAcrossMasterBranches(
              gpVal,
              retailBranches,
              nsShares.some((x) => x > 0) ? nsShares : baseWeights
            );
            const strukShares = distributeAcrossMasterBranches(
              strukVal ?? 0,
              retailBranches,
              nsShares.some((x) => x > 0) ? nsShares : baseWeights
            );
            retailBranches.forEach((b, idx) => {
              const cell = ensureCell(b.id, mc);
              cell.hk = hkVal;
              cell.ns = nsShares[idx] ?? 0;
              cell.gp = gpShares[idx] ?? 0;
              cell.struk = strukShares[idx] ?? 0;
            });
          } else {
            yd.sameStoreExtra![mc] = {
              storeCount: storeVal ?? 0,
              hk: hkVal,
              struk: strukVal ?? 0,
              ns: nsVal,
              gp: gpVal,
            };
          }
        }
      }

      if (includeActualFromExcel && allBlock.actualMonths[mc]) {
        const am = allBlock.actualMonths[mc]!;
        yd.actualOverrides!.all![mc] = {
          ...(am.storeCount !== undefined ? { storeCount: Math.round(am.storeCount) } : {}),
          ...(am.hk !== undefined ? { hk: Math.round(am.hk) } : {}),
          ...(am.struk !== undefined ? { struk: Math.round(am.struk) } : {}),
          ...(am.ns !== undefined ? { ns: Math.round(am.ns) } : {}),
          ...(am.gp !== undefined ? { gp: Math.round(am.gp) } : {}),
        };
      }
    }

    if (
      includeActualFromExcel &&
      allBlock.annualActual &&
      Object.keys(allBlock.actualMonths).length === 0
    ) {
      yd.annualActualOverrides!.all = { ...allBlock.annualActual };
    }
  }

  return yd;
}

export async function downloadMasterTargetImportTemplateXLSX(params: {
  year: number;
  channel: TargetChannel;
  allBudget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
  allActual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
  sameBudget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
  sameActual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
  newBudget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
  newActual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
}): Promise<void> {
  const XLSX = await import('xlsx');
  const { year, channel, allBudget, allActual, sameBudget, sameActual, newBudget, newActual } =
    params;
  const prevYear = year - 1;
  const yy = String(year).slice(-2);

  const metricSpecs: Array<{
    key: TargetMetricRowKey;
    label: string;
    isPct?: boolean;
    blankBefore?: boolean;
  }> = [
    { key: 'storeCount', label: '# Store' },
    { key: 'hk', label: 'HK' },
    { key: 'jhk', label: 'JHK' },
    { key: 'struk', label: 'STRUK', blankBefore: true },
    { key: 'ns', label: 'NS' },
    { key: 'gp', label: 'GP' },
    { key: 'gmPct', label: 'GM%', isPct: true },
    { key: 'spd', label: 'SPD' },
    { key: 'std', label: 'STD' },
    { key: 'apc', label: 'APC' },
  ];

  const buildStackedBlock = (
    title: string,
    budget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn },
    actual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn }
  ): Array<Array<string | number>> => {
    const out: Array<Array<string | number>> = [
      [title],
      ['INDIKATOR', `ACTUAL ${prevYear}`, `BUDGET${year}`, '', ...MONTH_SHORT_EN.map((m) => `${m}-${yy}`)],
    ];
    for (const spec of metricSpecs) {
      if (spec.blankBefore) out.push([]);
      const fmt = (v: number) =>
        spec.isPct ? `${v.toFixed(2).replace('.', ',')}%` : Math.round(v);
      out.push([
        spec.label,
        fmt(actual.total[spec.key]),
        fmt(budget.total[spec.key]),
        '',
        ...MONTH_CODES.map((mc) => fmt(budget.months[mc][spec.key])),
      ]);
    }
    return out;
  };

  const rows: Array<Array<string | number>> = [
    ...buildStackedBlock('All Store', allBudget, allActual),
    [],
    [],
    ...buildStackedBlock('SAME STORE', sameBudget, sameActual),
    [],
    [],
    ...buildStackedBlock('NEW STORE', newBudget, newActual),
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), `Target ${year}`);
  const suffix = channel === 'marketplace' ? 'Marketplace' : 'Store';
  XLSX.writeFile(wb, `Template_Master_Target_${suffix}_${year}.xlsx`);
}
