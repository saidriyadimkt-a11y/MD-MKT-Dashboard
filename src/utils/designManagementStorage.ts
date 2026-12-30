import { apiFetch } from '../lib/apiClient';
import { getTodayISO } from './currentDate';
import type { AppUserAccount } from '../types/retail';

export const DESIGN_MANAGEMENT_CONFIG_KEY = 'design_management_v1';
export const DESIGN_MANAGEMENT_LOCAL_KEY = 'mdmkt_design_management_v1';
export const DESIGN_MANAGEMENT_UPDATED_EVENT = 'mdmkt:design-management-updated';

export type DesignUrgency =
  | 'Very Urgent (1-2 Hari)'
  | 'Urgent (Max 3 Hari)'
  | 'Not Urgent (>3 Hari)';

export type DesignRequestStatus = 'Pending' | 'Progress' | 'Done';

export type DesignApprovalStatus = 'Waiting SPV Approval' | 'Approved' | 'Rejected';

export interface DesignRequestRecord {
  id: string;
  no: number;
  requestDateISO: string;
  urgency: DesignUrgency;
  job: string;
  assignee: string;
  brief: string;
  deadlineISO: string;
  assetLink: string;
  finalProductLink: string;
  releaseJpegDataUrl?: string;
  releaseJpegName?: string;
  pic: string;
  status: DesignRequestStatus;
  approvalStatus?: DesignApprovalStatus;
  spvApprovedBy?: string;
  spvApprovedAtISO?: string;
  spvRejectionReason?: string;
  designerNote?: string;
  targetAccISO: string;
  actualAccISO: string;
  createdAtISO: string;
  updatedAtISO: string;
}

export function isDesignSpvApprover(
  user?: Pick<AppUserAccount, 'role' | 'jobTitle' | 'permissions'> | null
): boolean {
  if (!user) return false;
  const roleLower = String(user.role || '').toLowerCase();
  const titleLower = String(user.jobTitle || '').toLowerCase();
  if (
    roleLower === 'super_admin' ||
    roleLower === 'area_manager' ||
    roleLower.includes('spv') ||
    roleLower.includes('supervisor') ||
    roleLower.includes('manager') ||
    roleLower.includes('mgr') ||
    titleLower.includes('spv') ||
    titleLower.includes('supervisor') ||
    titleLower.includes('manager') ||
    titleLower.includes('mgr')
  ) {
    return true;
  }
  return Boolean(user.permissions?.canManageUsers);
}

export interface DesignManagementStoreData {
  requests: DesignRequestRecord[];
}

export const DEFAULT_DESIGN_ASSIGNEES = ['Eva', 'Juwita', 'Caca', 'Jaya', 'Novi'];
export const DEFAULT_DESIGN_PICS = ['Satria', 'Safira'];

export function addDaysToISO(baseISO: string, days: number): string {
  if (!baseISO || !/^\d{4}-\d{2}-\d{2}$/.test(baseISO)) return getTodayISO();
  const [y, m, d] = baseISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + days));
  return dt.toISOString().slice(0, 10);
}

export function diffDaysISO(laterISO: string, earlierISO: string): number | null {
  if (
    !laterISO ||
    !earlierISO ||
    !/^\d{4}-\d{2}-\d{2}$/.test(laterISO) ||
    !/^\d{4}-\d{2}-\d{2}$/.test(earlierISO)
  ) {
    return null;
  }
  const [y1, m1, d1] = laterISO.split('-').map(Number);
  const [y2, m2, d2] = earlierISO.split('-').map(Number);
  const t1 = Date.UTC(y1, m1 - 1, d1);
  const t2 = Date.UTC(y2, m2 - 1, d2);
  return Math.round((t1 - t2) / 86_400_000);
}

export interface DesignSlaMetrics {
  targetDateISO: string;
  durationDays: number | null;
  targetDays: number | null;
  varianceDays: number | null;
  timeliness: 'Tepat Waktu' | 'Terlambat' | 'Proses' | 'Belum Selesai';
}

export function calcDesignSlaMetrics(rec: DesignRequestRecord): DesignSlaMetrics {
  const targetDateISO = rec.targetAccISO || rec.deadlineISO || '';
  const durationDays = rec.actualAccISO
    ? diffDaysISO(rec.actualAccISO, rec.requestDateISO)
    : null;
  const targetDays = targetDateISO ? diffDaysISO(targetDateISO, rec.requestDateISO) : null;

  if (rec.status === 'Done' && rec.actualAccISO && targetDateISO) {
    const variance = diffDaysISO(rec.actualAccISO, targetDateISO);
    return {
      targetDateISO,
      durationDays,
      targetDays,
      varianceDays: variance,
      timeliness: variance !== null && variance <= 0 ? 'Tepat Waktu' : 'Terlambat',
    };
  }
  if (rec.status === 'Done') {
    return {
      targetDateISO,
      durationDays,
      targetDays,
      varianceDays: null,
      timeliness: 'Tepat Waktu',
    };
  }
  if (rec.status === 'Progress') {
    return {
      targetDateISO,
      durationDays: null,
      targetDays,
      varianceDays: null,
      timeliness: 'Proses',
    };
  }
  return {
    targetDateISO,
    durationDays: null,
    targetDays,
    varianceDays: null,
    timeliness: 'Belum Selesai',
  };
}

function normalizeStore(raw: unknown): DesignManagementStoreData {
  if (!raw || typeof raw !== 'object') {
    return { requests: [] };
  }
  const obj = raw as Partial<DesignManagementStoreData>;
  const requests = Array.isArray(obj.requests)
    ? obj.requests
        .filter((r): r is DesignRequestRecord => Boolean(r && typeof r === 'object' && r.id))
        .map((r) => ({
          ...r,
          approvalStatus:
            r.approvalStatus ??
            (r.status === 'Done' || r.status === 'Progress'
              ? ('Approved' as const)
              : ('Waiting SPV Approval' as const)),
        }))
    : [];
  return { requests };
}

export function readDesignManagementStore(): DesignManagementStoreData {
  try {
    const raw = localStorage.getItem(DESIGN_MANAGEMENT_LOCAL_KEY);
    if (!raw) return { requests: [] };
    return normalizeStore(JSON.parse(raw));
  } catch {
    return { requests: [] };
  }
}

export function writeDesignManagementStore(
  data: DesignManagementStoreData,
  syncToServer = true
): void {
  const normalized = normalizeStore(data);
  try {
    localStorage.setItem(DESIGN_MANAGEMENT_LOCAL_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore storage quota errors
  }
  window.dispatchEvent(new CustomEvent(DESIGN_MANAGEMENT_UPDATED_EVENT));
  if (syncToServer) {
    void apiFetch(`/api/reports/config/${DESIGN_MANAGEMENT_CONFIG_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
  }
}

export async function hydrateDesignManagementFromApi(): Promise<DesignManagementStoreData> {
  try {
    const res = await apiFetch<{ data?: unknown }>(
      `/api/reports/config/${DESIGN_MANAGEMENT_CONFIG_KEY}`
    );
    if (res.ok && res.data?.data) {
      const normalized = normalizeStore(res.data.data);
      try {
        localStorage.setItem(DESIGN_MANAGEMENT_LOCAL_KEY, JSON.stringify(normalized));
      } catch {
        // Ignore
      }
      window.dispatchEvent(new CustomEvent(DESIGN_MANAGEMENT_UPDATED_EVENT));
      return normalized;
    }
  } catch {
    // Fallback to local cache
  }
  return readDesignManagementStore();
}
