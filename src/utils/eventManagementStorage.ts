import { apiFetch, isDbConnected } from '../lib/apiClient';
import { AppUserAccount, DailySalesPerfRecord, Transaction } from '../types/retail';
import { idbGet, idbSet } from './indexedDb';
import { computeWeightedGmPct, resolveLineNsAndGp } from './gmMetrics';
import { resolvePerfNetSales } from './salesDedup';

export type EventProposalStatus =
  | 'pending_manager'
  | 'approved'
  | 'rejected'
  | 'revision'
  | 'completed';

export type EventHistoryAction =
  | 'submitted'
  | 'resubmitted'
  | 'approved'
  | 'rejected'
  | 'revision'
  | 'sales_recorded';

export interface EventApprovalHistoryEntry {
  id: string;
  action: EventHistoryAction;
  byUserId: string;
  byUserName: string;
  byRole: string;
  note?: string;
  atISO: string;
}

export interface EventSalesAchievement {
  actualNs: number;
  actualStd: number;
  actualApc: number;
  actualSpd: number;
  actualGmPct: number;
  actualAudience?: number;
  actualCost?: number;
  notes?: string;
  recordedByUserId: string;
  recordedByName: string;
  recordedAtISO: string;
}

export interface EventCostItem {
  id: string;
  itemName: string;
  amount: number;
}

export interface EventProposalRecord {
  id: string;
  proposalCode: string;
  eventName: string;
  eventType: string;
  location: string;
  startDateISO: string;
  endDateISO: string;
  durationDays: number;
  picName: string;
  picMembers?: string[];
  targetAudience: string;
  targetNs: number;
  targetStd: number;
  targetApc: number;
  targetSpd: number;
  targetGmPct: number;
  estimatedCostItems?: EventCostItem[];
  estimatedTotalCost?: number;
  estimatedGp?: number;
  estimatedProfit?: number;
  submissionDateISO: string;
  submissionMonthKey: string;
  notes?: string;
  status: EventProposalStatus;
  submittedByUserId: string;
  submittedByUsername: string;
  submittedByName: string;
  managerDecisionNote?: string;
  decidedByUserId?: string;
  decidedByName?: string;
  decidedAtISO?: string;
  salesAchievement?: EventSalesAchievement;
  history: EventApprovalHistoryEntry[];
  createdAtISO: string;
  updatedAtISO: string;
}

export type EventNotificationType = 'approval_needed' | 'approved' | 'rejected' | 'revision';

export interface EventNotificationItem {
  id: string;
  proposalId: string;
  eventName: string;
  type: EventNotificationType;
  targetScope: 'manager' | 'user';
  targetUserId?: string;
  targetUsername?: string;
  title: string;
  message: string;
  createdAtISO: string;
  readByUserIds: string[];
}

export interface EventManagementStoreData {
  version: 1;
  proposals: EventProposalRecord[];
  notifications: EventNotificationItem[];
  updatedAtISO?: string;
}

export const LS_EVENT_MANAGEMENT_KEY = 'mdmkt_event_management_v1';
export const EVENT_MANAGEMENT_API_KEY = 'event_management_v1';
export const EVENT_MANAGEMENT_UPDATED_EVENT = 'mdmkt:event-management-updated';

let memoryStore: EventManagementStoreData | null = null;

function createEmptyStore(): EventManagementStoreData {
  return {
    version: 1,
    proposals: [],
    notifications: [],
  };
}

function dispatchEventManagementUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(EVENT_MANAGEMENT_UPDATED_EVENT));
  }
}

export function readEventManagementStore(): EventManagementStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_EVENT_MANAGEMENT_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<EventManagementStoreData>;
      if (parsed && typeof parsed === 'object') {
        memoryStore = {
          version: 1,
          proposals: Array.isArray(parsed.proposals) ? parsed.proposals : [],
          notifications: Array.isArray(parsed.notifications) ? parsed.notifications : [],
          updatedAtISO: parsed.updatedAtISO,
        };
        return memoryStore;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryStore = createEmptyStore();
  return memoryStore;
}

export async function writeEventManagementStore(
  next: EventManagementStoreData
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: EventManagementStoreData = {
    version: 1,
    proposals: Array.isArray(next.proposals) ? next.proposals : [],
    notifications: Array.isArray(next.notifications) ? next.notifications.slice(0, 200) : [],
    updatedAtISO: new Date().toISOString(),
  };

  memoryStore = normalized;
  void idbSet(LS_EVENT_MANAGEMENT_KEY, normalized);
  try {
    localStorage.setItem(LS_EVENT_MANAGEMENT_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchEventManagementUpdated();

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${EVENT_MANAGEMENT_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[Event Management] Gagal menyimpan ke PostgreSQL:', res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateEventManagementFromApi(): Promise<EventManagementStoreData> {
  const idbData = await idbGet<EventManagementStoreData>(LS_EVENT_MANAGEMENT_KEY);
  if (idbData && typeof idbData === 'object' && Array.isArray(idbData.proposals)) {
    memoryStore = {
      version: 1,
      proposals: idbData.proposals,
      notifications: Array.isArray(idbData.notifications) ? idbData.notifications : [],
      updatedAtISO: idbData.updatedAtISO,
    };
    try {
      localStorage.setItem(LS_EVENT_MANAGEMENT_KEY, JSON.stringify(memoryStore));
    } catch {
      // Ignore quota
    }
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: Partial<EventManagementStoreData> | null }>(
      `/api/reports/config/${EVENT_MANAGEMENT_API_KEY}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object') {
      const remote = res.data.data;
      memoryStore = {
        version: 1,
        proposals: Array.isArray(remote.proposals) ? remote.proposals : [],
        notifications: Array.isArray(remote.notifications) ? remote.notifications : [],
        updatedAtISO: remote.updatedAtISO,
      };
      void idbSet(LS_EVENT_MANAGEMENT_KEY, memoryStore);
      try {
        localStorage.setItem(LS_EVENT_MANAGEMENT_KEY, JSON.stringify(memoryStore));
      } catch {
        // Ignore quota
      }
    }
  }

  const resolved = readEventManagementStore();
  dispatchEventManagementUpdated();
  return resolved;
}

// ==================== ROLE & CALCULATION HELPERS ====================

export function isEventManagerUser(
  user?: Pick<AppUserAccount, 'role' | 'jobTitle' | 'permissions'> | null
): boolean {
  if (!user) return false;
  const roleLower = String(user.role || '').toLowerCase();
  const titleLower = String(user.jobTitle || '').toLowerCase();
  if (
    roleLower === 'super_admin' ||
    roleLower === 'area_manager' ||
    roleLower.includes('manager') ||
    roleLower.includes('mgr') ||
    titleLower.includes('manager') ||
    titleLower.includes('mgr')
  ) {
    return true;
  }
  return Boolean(user.permissions?.canManageUsers);
}

export function calcEventDurationDays(startISO: string, endISO: string): number {
  if (!startISO || !endISO) return 1;
  const s = new Date(`${startISO.slice(0, 10)}T00:00:00Z`).getTime();
  const e = new Date(`${endISO.slice(0, 10)}T00:00:00Z`).getTime();
  if (Number.isNaN(s) || Number.isNaN(e) || e < s) return 1;
  return Math.max(1, Math.round((e - s) / 86_400_000) + 1);
}

export function calcEventAutoSpd(std: number, apc: number, durationDays: number): number {
  const safeStd = Math.max(0, Number(std) || 0);
  const safeApc = Math.max(0, Number(apc) || 0);
  const safeDays = Math.max(1, Number(durationDays) || 1);
  if (safeStd <= 0 || safeApc <= 0) return 0;
  return Math.round((safeStd * safeApc) / safeDays);
}

export function generateProposalCode(
  submissionDateISO: string,
  existingProposals: EventProposalRecord[]
): string {
  const ym = (submissionDateISO || new Date().toISOString().slice(0, 10))
    .slice(0, 7)
    .replace('-', '');
  const prefix = `EVT-${ym}-`;
  let maxSeq = 0;
  for (const p of existingProposals) {
    if (p.proposalCode?.startsWith(prefix)) {
      const num = Number.parseInt(p.proposalCode.slice(prefix.length), 10);
      if (Number.isFinite(num) && num > maxSeq) maxSeq = num;
    }
  }
  return `${prefix}${String(maxSeq + 1).padStart(3, '0')}`;
}

/**
 * Resolve actual achieved GM% for a given YYYY-MM month from dailyPerfRecords / transactions.
 * Falls back cleanly to latest available month's GM% or 30% if no sales data exists yet.
 */
export function resolveActualGmPctForMonth(
  monthKey: string,
  dailyPerfRecords: DailySalesPerfRecord[],
  transactions: Transaction[],
  fallbackGmPct = 30
): { gmPct: number; sourceMonthKey: string | null } {
  const aggByMonth = new Map<string, { ns: number; gp: number }>();

  for (let i = 0; i < dailyPerfRecords.length; i++) {
    const rec = dailyPerfRecords[i];
    if (!rec.dateISO || rec.dateISO.length < 7) continue;
    const ns = resolvePerfNetSales(rec);
    const gp =
      typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
        ? rec.grossProfitActual
        : 0;
    if (ns <= 0 || gp === 0) continue;
    const mk = rec.dateISO.slice(0, 7);
    const prev = aggByMonth.get(mk) ?? { ns: 0, gp: 0 };
    prev.ns += ns;
    prev.gp += gp;
    aggByMonth.set(mk, prev);
  }

  const exactPerf = aggByMonth.get(monthKey);
  if (exactPerf && exactPerf.ns > 0 && exactPerf.gp > 0) {
    return {
      gmPct: Number(computeWeightedGmPct(exactPerf.gp, exactPerf.ns).toFixed(2)),
      sourceMonthKey: monthKey,
    };
  }

  // Fallback: check transactions for the exact monthKey
  let txNs = 0;
  let txGp = 0;
  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    if (tx.status === 'Retur' || !tx.dateISO || !tx.dateISO.startsWith(monthKey)) continue;
    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const { ns, gp } = resolveLineNsAndGp(it, 0, false, tx.dateISO);
      if (ns > 0) {
        txNs += ns;
        txGp += gp;
      }
    }
  }
  if (txNs > 0 && txGp > 0) {
    return {
      gmPct: Number(computeWeightedGmPct(txGp, txNs).toFixed(2)),
      sourceMonthKey: monthKey,
    };
  }

  // Fallback: latest available month in dailyPerfRecords with valid GM%
  const sortedMonths = Array.from(aggByMonth.keys()).sort().reverse();
  for (const mk of sortedMonths) {
    const entry = aggByMonth.get(mk);
    if (entry && entry.ns > 0 && entry.gp > 0) {
      return {
        gmPct: Number(computeWeightedGmPct(entry.gp, entry.ns).toFixed(2)),
        sourceMonthKey: mk,
      };
    }
  }

  return { gmPct: fallbackGmPct, sourceMonthKey: null };
}

export function getUnreadEventNotificationsForUser(
  store: EventManagementStoreData,
  user?: Pick<AppUserAccount, 'id' | 'username' | 'role' | 'jobTitle' | 'permissions'> | null
): EventNotificationItem[] {
  if (!user) return [];
  const isMgr = isEventManagerUser(user);
  const uid = user.id;
  const uname = String(user.username || '').toLowerCase();

  return store.notifications.filter((n) => {
    if (n.readByUserIds.includes(uid)) return false;
    if (n.targetScope === 'manager') {
      if (!isMgr) return false;
      // Only show pending approval alerts while the proposal is still waiting for manager
      const prop = store.proposals.find((p) => p.id === n.proposalId);
      return Boolean(prop && prop.status === 'pending_manager');
    }
    const matchesUser =
      (n.targetUserId && n.targetUserId === uid) ||
      (n.targetUsername && n.targetUsername.toLowerCase() === uname);
    return Boolean(matchesUser);
  });
}

export async function markEventNotificationsRead(
  notificationIds: string[],
  userId: string
): Promise<void> {
  if (!userId || notificationIds.length === 0) return;
  const idSet = new Set(notificationIds);
  const store = readEventManagementStore();
  let changed = false;
  const nextNotifications = store.notifications.map((n) => {
    if (!idSet.has(n.id) || n.readByUserIds.includes(userId)) return n;
    changed = true;
    return { ...n, readByUserIds: [...n.readByUserIds, userId] };
  });
  if (changed) {
    await writeEventManagementStore({ ...store, notifications: nextNotifications });
  }
}
