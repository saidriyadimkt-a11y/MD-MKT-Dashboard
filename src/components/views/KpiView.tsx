import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Award,
  Calendar,
  CheckCircle2,
  Clock,
  Download,
  FileSpreadsheet,
  Lock,
  Plus,
  RotateCcw,
  Save,
  Send,
  ShieldCheck,
  Trash2,
  Unlock,
  Upload,
  UserCheck,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserEditData, canUserUnlockKpiPeriod } from '../../utils/permissionUtils';
import { getTodayISO, resolveActiveYearMonth } from '../../utils/currentDate';
import { exportWorkbookXLSX } from '../../utils/promoMerchEngine';
import { parseKpiExcelFile } from '../../utils/kpiExcelImport';
import {
  KpiExportUserSheetInput,
  exportKpiWorkbookMultiUser,
} from '../../utils/kpiExcelExport';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import {
  KPI_MAX_ROWS,
  KPI_MAX_WEIGHT_PCT,
  KPI_MEASUREMENT_GROUPS,
  KPI_MONTH_NAMES_ID,
  KPI_UPDATED_EVENT,
  KpiApprovalStatus,
  KpiEmployeeSheet,
  KpiMeasurementGroup,
  KpiMonthlyPeriodRecord,
  KpiMonthlyRowEntry,
  KpiPlanItem,
  KpiStoreData,
  KpiTargetUnit,
  computeKpiAcvPct,
  computeKpiAxC,
  createEmptyKpiItem,
  createEmptyKpiSheet,
  formatKpiPeriodLabel,
  getKpiScoreCategory,
  getMonthlyInputLockInfo,
  loadKpiStoreAsync,
  makeKpiSheetKey,
  normalizeEmployeeKey,
  normalizeKpiMeasurementGroup,
  readKpiStore,
  writeKpiStore,
} from '../../utils/kpiStorage';

const AVAILABLE_YEARS = [2025, 2026, 2027, 2028];
const TARGET_UNITS: KpiTargetUnit[] = ['%', 'Rp', 'Qty', 'Hari', 'Skor', 'Text'];
type KpiResizableColKey = 'deskripsi' | 'sumberData' | 'formula' | 'kendala' | 'solusi';
const LS_KPI_COL_WIDTHS_KEY = 'mdmkt_kpi_col_widths_v1';

function readSavedKpiColWidths(): Partial<Record<KpiResizableColKey, number>> {
  try {
    const raw = localStorage.getItem(LS_KPI_COL_WIDTHS_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    const out: Partial<Record<KpiResizableColKey, number>> = {};
    (['deskripsi', 'sumberData', 'formula', 'kendala', 'solusi'] as const).forEach((k) => {
      const n = Number(parsed[k]);
      if (Number.isFinite(n) && n >= 120 && n <= 640) {
        out[k] = Math.round(n);
      }
    });
    return out;
  } catch {
    return {};
  }
}

function estimateWrappedRows(text: string, colWidthPx: number, minRows = 3): number {
  const clean = (text || '').trim();
  if (!clean) return minRows;
  const charsPerLine = Math.max(16, Math.floor((colWidthPx - 24) / 6.3));
  const lines = clean
    .split('\n')
    .reduce((acc, seg) => acc + Math.max(1, Math.ceil(seg.length / charsPerLine)), 0);
  return Math.min(8, Math.max(minRows, lines));
}

function formatShortDateTime(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso.slice(0, 10);
  return d.toLocaleDateString('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

const GROUP_BAND_STYLE: Record<
  KpiMeasurementGroup,
  { bgClass: string; textClass: string; borderClass: string }
> = {
  'Corporate Measurement': {
    bgClass: 'bg-[#38BDF8] dark:bg-sky-500',
    textClass: 'text-slate-950',
    borderClass: 'border-[#0284C7] dark:border-sky-600',
  },
  'Functional Measurement': {
    bgClass: 'bg-[#00FF00] dark:bg-[#22C55E]',
    textClass: 'text-slate-950',
    borderClass: 'border-[#16A34A] dark:border-emerald-600',
  },
  'Individual Measurement': {
    bgClass: 'bg-[#FF0000] dark:bg-red-600',
    textClass: 'text-white',
    borderClass: 'border-[#B91C1C] dark:border-red-700',
  },
};

function formatCommaInt(val: number): string {
  if (!Number.isFinite(val)) return '0';
  return Math.round(val).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function parseCommaIntInput(raw: string): number {
  const cleaned = raw.replace(/[^\d-]/g, '');
  if (!cleaned || cleaned === '-') return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) ? Math.round(n) : 0;
}

function formatTargetDisplay(val: number, unit: KpiTargetUnit, rawDisplay: string): string {
  if (unit === 'Text') return rawDisplay || '-';
  if (!Number.isFinite(val) || val === 0) return rawDisplay && rawDisplay !== '0' ? rawDisplay : '-';
  if (unit === '%') return `${val.toLocaleString('en-US', { maximumFractionDigits: 2 })}%`;
  return formatCommaInt(val);
}

function formatAchievementDisplay(val: number | null | undefined, unit: KpiTargetUnit): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  if (unit === '%') return `${val.toLocaleString('en-US', { maximumFractionDigits: 2 })}%`;
  if (unit === 'Text') return String(val);
  return formatCommaInt(val);
}

const APPROVAL_BADGE_META: Record<
  KpiApprovalStatus,
  { label: string; className: string }
> = {
  draft: {
    label: 'Draft Rencana',
    className:
      'bg-[#FAF5E4] text-[#5C4E0E] border-[#DDD5B8] dark:bg-slate-800 dark:text-slate-200 dark:border-slate-700',
  },
  pending_approval: {
    label: 'Menunggu Approval',
    className:
      'bg-amber-50 text-amber-800 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800',
  },
  approved: {
    label: 'Disetujui & Terkunci',
    className:
      'bg-emerald-50 text-emerald-800 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800',
  },
  revision: {
    label: 'Dikembalikan (Revisi)',
    className:
      'bg-rose-50 text-rose-800 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-800',
  },
};

type AdminActionModalMode = 'revision' | 'unlock_plan' | 'unlock_month';

export const KpiView: React.FC = () => {
  const { currentUser, appUsers, dateBounds, getRoleLabel, pushToast } = useRetailStore();

  const isSuperAdmin = currentUser?.role === 'super_admin';
  const canUnlockKpiPeriod = canUserUnlockKpiPeriod(
    currentUser?.permissions,
    currentUser?.role
  );
  // Manager & Admin accounts (super_admin, area_manager, or role/jabatan/username Manager/Admin) can access all employees' KPI
  const canViewAllEmployees = useMemo(() => {
    if (!currentUser) return false;
    if (currentUser.role === 'super_admin' || currentUser.role === 'area_manager') return true;
    const roleLabel = getRoleLabel(currentUser.role);
    const haystack = `${currentUser.role} ${roleLabel} ${currentUser.jobTitle || ''} ${currentUser.username}`;
    return /\b(admin|super_admin|manager|manajer)\b/i.test(haystack);
  }, [currentUser, getRoleLabel]);
  const canEdit = canUserEditData(currentUser?.permissions);
  const canExport = currentUser?.permissions.canExport ?? false;

  const initialPeriod = resolveActiveYearMonth(dateBounds.endISO);
  const [selectedYear, setSelectedYear] = useState<number>(initialPeriod.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialPeriod.month);
  const [periodMode, setPeriodMode] = useState<'month' | 'multi' | 'year'>('month');
  const [selectedMonths, setSelectedMonths] = useState<number[]>([initialPeriod.month]);
  const [periodMenuOpen, setPeriodMenuOpen] = useState(false);
  const periodMenuRef = useRef<HTMLDivElement | null>(null);
  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const periodLabel = formatKpiPeriodLabel(periodKey);
  const periodOptions = useMemo<ExcelFilterOption[]>(
    () => KPI_MONTH_NAMES_ID.map((name, idx) => ({ value: String(idx + 1), label: name })),
    []
  );
  const selectedPeriodValues =
    periodMode === 'year' ? periodOptions.map((option) => option.value) : selectedMonths.map(String);

  const handleApplyPeriodFilter = (nextValues: string[], isAll: boolean) => {
    const months = Array.from(
      new Set(nextValues.map(Number).filter((month) => Number.isInteger(month) && month >= 1 && month <= 12))
    ).sort((a, b) => a - b);
    if (isAll || months.length === 12) {
      setPeriodMode('year');
      setSelectedMonths(Array.from({ length: 12 }, (_, idx) => idx + 1));
    } else if (months.length === 1) {
      setPeriodMode('month');
      setSelectedMonth(months[0]);
      setSelectedMonths(months);
    } else if (months.length > 1) {
      setPeriodMode('multi');
      setSelectedMonths(months);
    } else {
      setPeriodMode('month');
      setSelectedMonths([selectedMonth]);
    }
    setPeriodMenuOpen(false);
  };

  // Centralized KPI Store (localStorage + IndexedDB + PostgreSQL /api/reports/config/kpi_module_v1)
  const [kpiStore, setKpiStore] = useState<KpiStoreData>(() => readKpiStore());
  const [isDirty, setIsDirty] = useState(false);
  const importInputRef = useRef<HTMLInputElement | null>(null);
  const [customColWidths, setCustomColWidths] = useState<
    Partial<Record<KpiResizableColKey, number>>
  >(() => readSavedKpiColWidths());

  // Admin Modal for Revision Note / Unlock Reason
  const [adminModal, setAdminModal] = useState<{
    mode: AdminActionModalMode;
    reason: string;
  } | null>(null);

  useEffect(() => {
    let active = true;
    void loadKpiStoreAsync().then((loaded) => {
      if (active) setKpiStore(loaded);
    });
    const onUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<KpiStoreData>)?.detail;
      if (active) {
        setKpiStore(detail && detail.sheets ? detail : readKpiStore());
      }
    };
    window.addEventListener(KPI_UPDATED_EVENT, onUpdated);
    return () => {
      active = false;
      window.removeEventListener(KPI_UPDATED_EVENT, onUpdated);
    };
  }, []);

  // Build employee list strictly governed by account role:
  // - Non-Manager/Admin: ONLY their own account (cannot see or switch to any other employee)
  // - Manager & Admin (incl. Super Admin): all registered accounts + any existing employee sheets
  const ownEmployeeKey = normalizeEmployeeKey(currentUser?.username || currentUser?.id || 'user');
  const employeeOptions = useMemo(() => {
    if (!currentUser) return [];
    if (!canViewAllEmployees) {
      return [
        {
          key: ownEmployeeKey,
          fullName: currentUser.fullName || currentUser.username,
          username: currentUser.username,
          roleLabel: getRoleLabel(currentUser.role),
          jobTitle: currentUser.jobTitle || '',
        },
      ];
    }

    const byKey = new Map<
      string,
      {
        key: string;
        fullName: string;
        username: string;
        roleLabel: string;
        jobTitle: string;
      }
    >();

    // Ensure current Super Admin is always included
    byKey.set(ownEmployeeKey, {
      key: ownEmployeeKey,
      fullName: currentUser.fullName || currentUser.username,
      username: currentUser.username,
      roleLabel: getRoleLabel(currentUser.role),
      jobTitle: currentUser.jobTitle || '',
    });

    // Include all appUsers from store
    for (let i = 0; i < appUsers.length; i++) {
      const u = appUsers[i];
      if (!u.isActive) continue;
      const k = normalizeEmployeeKey(u.username || u.id);
      if (!k) continue;
      byKey.set(k, {
        key: k,
        fullName: u.fullName || u.username,
        username: u.username,
        roleLabel: getRoleLabel(u.role),
        jobTitle: u.jobTitle || '',
      });
    }

    // Include any historical KPI sheet owners not in appUsers
    Object.values(kpiStore.sheets).forEach((sh) => {
      const k = normalizeEmployeeKey(sh.employeeKey);
      if (k && !byKey.has(k)) {
        byKey.set(k, {
          key: k,
          fullName: sh.employeeName || sh.employeeKey,
          username: sh.employeeKey,
          roleLabel: sh.employeeRole || 'Karyawan',
          jobTitle: sh.employeeJobTitle || '',
        });
      }
    });

    return Array.from(byKey.values()).sort((a, b) =>
      a.fullName.localeCompare(b.fullName, 'id-ID')
    );
  }, [currentUser, canViewAllEmployees, ownEmployeeKey, appUsers, kpiStore.sheets, getRoleLabel]);

  const [selectedEmployeeKey, setSelectedEmployeeKey] = useState<string>(ownEmployeeKey);

  // Enforce strict account isolation if user changes or non-Manager/Admin tries any other key
  const effectiveEmployeeKey = canViewAllEmployees
    ? employeeOptions.some((e) => e.key === selectedEmployeeKey)
      ? selectedEmployeeKey
      : ownEmployeeKey
    : ownEmployeeKey;

  const activeEmployeeMeta = useMemo(
    () =>
      employeeOptions.find((e) => e.key === effectiveEmployeeKey) ?? {
        key: ownEmployeeKey,
        fullName: currentUser?.fullName || currentUser?.username || 'Karyawan',
        username: currentUser?.username || ownEmployeeKey,
        roleLabel: currentUser ? getRoleLabel(currentUser.role) : '',
        jobTitle: currentUser?.jobTitle || '',
      },
    [employeeOptions, effectiveEmployeeKey, ownEmployeeKey, currentUser, getRoleLabel]
  );

  const sheetKey = makeKpiSheetKey(effectiveEmployeeKey, selectedYear);

  // Active employee KPI sheet for the selected year
  const activeSheet = useMemo<KpiEmployeeSheet>(() => {
    const existing = kpiStore.sheets[sheetKey];
    if (existing) return existing;
    return createEmptyKpiSheet({
      employeeKey: activeEmployeeMeta.key,
      employeeName: activeEmployeeMeta.fullName,
      employeeRole: activeEmployeeMeta.roleLabel,
      employeeJobTitle: activeEmployeeMeta.jobTitle,
      year: selectedYear,
    });
  }, [kpiStore.sheets, sheetKey, activeEmployeeMeta, selectedYear]);

  const activeMonthlyRecord = activeSheet.monthly[periodKey];
  const todayISO = getTodayISO();

  // Monthly input lock evaluation (memoized)
  const monthlyLockInfo = useMemo(
    () =>
      getMonthlyInputLockInfo(
        periodKey,
        activeMonthlyRecord,
        kpiStore.graceDaysAfterMonthEnd,
        todayISO
      ),
    [periodKey, activeMonthlyRecord, kpiStore.graceDaysAfterMonthEnd, todayISO]
  );

  // Plan editability:
  // - Locked when approvalStatus === 'approved' or 'pending_approval' (for non-Super Admin)
  // - Unlocked when approvalStatus === 'draft' or 'revision'
  const isPlanLocked =
    activeSheet.approvalStatus === 'approved' || activeSheet.approvalStatus === 'pending_approval';
  const canEditPlan = canEdit && !isPlanLocked;

  // Monthly achievement editability:
  // - Allowed when period is open OR unlocked by Super Admin, AND user has edit access
  // - Requires at least 1 KPI row in the plan
  const canEditMonthly = canEdit && monthlyLockInfo.canEditMonthly && activeSheet.items.length > 0;

  // Excel import is ONLY active when the selected period is open (or unlocked by Super Admin)
  const canImportKpi = canEdit && monthlyLockInfo.canEditMonthly;

  // Memoized row computations: A x C (STRICTLY READ-ONLY), Acv%, total bobot, total A x C, avg Acv%
  const computedSummary = useMemo(() => {
    let totalBobotPct = 0;
    let totalAxC = 0;
    let acvSum = 0;
    let acvCount = 0;
    let scoredCount = 0;

    const rows = activeSheet.items.map((item, index) => {
      const entry: KpiMonthlyRowEntry = activeMonthlyRecord?.entries?.[item.id] ?? {
        tolokUkurScore: null,
        totalPencapaian: null,
        kendala: '',
        solusi: '',
      };
      const bobot = Number.isFinite(item.bobotPct) ? Math.max(0, item.bobotPct) : 0;
      const axc = computeKpiAxC(bobot, entry.tolokUkurScore);
      const acvPct = computeKpiAcvPct(entry.totalPencapaian, item.targetValue);

      totalBobotPct += bobot;
      totalAxC += axc;
      if (entry.tolokUkurScore !== null && entry.tolokUkurScore > 0) {
        scoredCount += 1;
      }
      if (acvPct !== null) {
        acvSum += acvPct;
        acvCount += 1;
      }

      return {
        index,
        item,
        entry,
        axc,
        acvPct,
      };
    });

    const avgAcvPct = acvCount > 0 ? acvSum / acvCount : null;
    const category = getKpiScoreCategory(totalAxC);

    // Compute vertical merged rowSpan blocks for consecutive rows sharing the same Group KPI
    const groupSpanByRowIdx: Array<{ group: KpiMeasurementGroup; rowSpan: number } | null> =
      new Array(rows.length).fill(null);
    let gStart = 0;
    while (gStart < rows.length) {
      const grp = normalizeKpiMeasurementGroup(rows[gStart].item.measurementGroup);
      let gEnd = gStart + 1;
      while (
        gEnd < rows.length &&
        normalizeKpiMeasurementGroup(rows[gEnd].item.measurementGroup) === grp
      ) {
        gEnd++;
      }
      groupSpanByRowIdx[gStart] = { group: grp, rowSpan: gEnd - gStart };
      gStart = gEnd;
    }

    return {
      rows,
      groupSpanByRowIdx,
      totalBobotPct: Math.round(totalBobotPct * 100) / 100,
      totalAxC: Math.round(totalAxC * 1000) / 1000,
      avgAcvPct,
      scoredCount,
      category,
      isWeightExceeded: totalBobotPct > KPI_MAX_WEIGHT_PCT + 0.001,
      isRowLimitReached: activeSheet.items.length >= KPI_MAX_ROWS,
    };
  }, [activeSheet.items, activeMonthlyRecord]);

  const scopeMonths = useMemo(
    () =>
      periodMode === 'year'
        ? Array.from({ length: 12 }, (_, idx) => idx + 1)
        : periodMode === 'multi'
          ? [...selectedMonths].sort((a, b) => a - b)
          : [selectedMonth],
    [periodMode, selectedMonths, selectedMonth]
  );

  const multiPeriodSummary = useMemo(
    () =>
      activeSheet.items.map((item) => ({
        item,
        periods: scopeMonths.map((month) => {
          const key = `${selectedYear}-${String(month).padStart(2, '0')}`;
          const entry = activeSheet.monthly[key]?.entries?.[item.id];
          return {
            month,
            acvPct: computeKpiAcvPct(entry?.totalPencapaian ?? null, item.targetValue),
          };
        }),
      })),
    [activeSheet.items, activeSheet.monthly, scopeMonths, selectedYear]
  );

  // Auto-calculated column widths based on character lengths (with manual drag-resize override)
  const autoColWidths = useMemo<Record<KpiResizableColKey, number>>(() => {
    let maxDesc = 0;
    let maxSumber = 0;
    let maxFormula = 0;
    let maxKendala = 0;
    let maxSolusi = 0;

    for (let i = 0; i < computedSummary.rows.length; i++) {
      const { item, entry } = computedSummary.rows[i];
      if ((item.deskripsi || '').length > maxDesc) maxDesc = item.deskripsi.length;
      if ((item.sumberData || '').length > maxSumber) maxSumber = item.sumberData.length;
      if ((item.formula || '').length > maxFormula) maxFormula = item.formula.length;
      if ((entry.kendala || '').length > maxKendala) maxKendala = entry.kendala.length;
      if ((entry.solusi || '').length > maxSolusi) maxSolusi = entry.solusi.length;
    }

    return {
      deskripsi: Math.min(420, Math.max(200, Math.round(maxDesc * 3.2 + 56))),
      sumberData: Math.min(340, Math.max(165, Math.round(maxSumber * 4.4 + 48))),
      formula: Math.min(420, Math.max(200, Math.round(maxFormula * 3.6 + 56))),
      kendala: Math.min(340, Math.max(175, Math.round(maxKendala * 4.0 + 48))),
      solusi: Math.min(340, Math.max(175, Math.round(maxSolusi * 4.0 + 48))),
    };
  }, [computedSummary.rows]);

  const effectiveColWidths: Record<KpiResizableColKey, number> = {
    deskripsi: customColWidths.deskripsi ?? autoColWidths.deskripsi,
    sumberData: customColWidths.sumberData ?? autoColWidths.sumberData,
    formula: customColWidths.formula ?? autoColWidths.formula,
    kendala: customColWidths.kendala ?? autoColWidths.kendala,
    solusi: customColWidths.solusi ?? autoColWidths.solusi,
  };

  const startColumnResize = (colKey: KpiResizableColKey, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startWidth = effectiveColWidths[colKey];
    let latestWidth = startWidth;

    const onMouseMove = (ev: MouseEvent) => {
      const delta = ev.clientX - startX;
      latestWidth = Math.min(640, Math.max(120, Math.round(startWidth + delta)));
      setCustomColWidths((prev) => ({ ...prev, [colKey]: latestWidth }));
    };

    const onMouseUp = () => {
      document.removeEventListener('mousemove', onMouseMove);
      document.removeEventListener('mouseup', onMouseUp);
      document.body.style.cursor = '';
      setCustomColWidths((prev) => {
        const next = { ...prev, [colKey]: latestWidth };
        try {
          localStorage.setItem(LS_KPI_COL_WIDTHS_KEY, JSON.stringify(next));
        } catch {
          // ignore storage quota
        }
        return next;
      });
    };

    document.body.style.cursor = 'col-resize';
    document.addEventListener('mousemove', onMouseMove);
    document.addEventListener('mouseup', onMouseUp);
  };

  const resetColumnWidth = (colKey: KpiResizableColKey) => {
    setCustomColWidths((prev) => {
      const next = { ...prev };
      delete next[colKey];
      try {
        localStorage.setItem(LS_KPI_COL_WIDTHS_KEY, JSON.stringify(next));
      } catch {
        // ignore storage quota
      }
      return next;
    });
  };

  // Helper to update the active sheet in state (optionally persisting immediately)
  const mutateActiveSheet = (
    updater: (prev: KpiEmployeeSheet) => KpiEmployeeSheet,
    persistNow = false
  ) => {
    setKpiStore((prevStore) => {
      const baseSheet =
        prevStore.sheets[sheetKey] ??
        createEmptyKpiSheet({
          employeeKey: activeEmployeeMeta.key,
          employeeName: activeEmployeeMeta.fullName,
          employeeRole: activeEmployeeMeta.roleLabel,
          employeeJobTitle: activeEmployeeMeta.jobTitle,
          year: selectedYear,
        });
      const updatedSheet: KpiEmployeeSheet = {
        ...updater(baseSheet),
        employeeKey: activeEmployeeMeta.key,
        employeeName: activeEmployeeMeta.fullName,
        employeeRole: activeEmployeeMeta.roleLabel,
        employeeJobTitle: activeEmployeeMeta.jobTitle,
        year: selectedYear,
        updatedAtISO: new Date().toISOString(),
      };
      const nextStore: KpiStoreData = {
        ...prevStore,
        sheets: {
          ...prevStore.sheets,
          [sheetKey]: updatedSheet,
        },
        updatedAtISO: new Date().toISOString(),
      };
      if (persistNow) {
        writeKpiStore(nextStore);
      }
      return nextStore;
    });
    setIsDirty(!persistNow);
  };

  // Plan row actions
  const handleAddRow = () => {
    if (!canEditPlan) return;
    if (activeSheet.items.length >= KPI_MAX_ROWS) {
      pushToast(`Maksimal KPI adalah ${KPI_MAX_ROWS} program kerja.`, 'warning');
      return;
    }
    const newItem = createEmptyKpiItem(activeSheet.items.length + 1);
    mutateActiveSheet((prev) => ({
      ...prev,
      items: [...prev.items, newItem],
    }));
  };

  const handleUpdatePlanItem = (
    itemId: string,
    patch: Partial<KpiPlanItem>
  ) => {
    if (!canEditPlan) return;
    if (patch.bobotPct !== undefined) {
      const sanitizedBobot = Number.isFinite(patch.bobotPct)
        ? Math.max(0, Math.min(KPI_MAX_WEIGHT_PCT, patch.bobotPct))
        : 0;
      const otherWeight = activeSheet.items.reduce(
        (s, it) => (it.id === itemId ? s : s + (Number(it.bobotPct) || 0)),
        0
      );
      if (otherWeight + sanitizedBobot > KPI_MAX_WEIGHT_PCT + 0.001) {
        pushToast(
          `Total Bobot (A) tidak boleh melebihi ${KPI_MAX_WEIGHT_PCT}% (sisa bobot tersedia: ${(
            KPI_MAX_WEIGHT_PCT - otherWeight
          ).toFixed(1)}%).`,
          'warning'
        );
        return;
      }
      patch = { ...patch, bobotPct: sanitizedBobot };
    }
    mutateActiveSheet((prev) => ({
      ...prev,
      items: prev.items.map((it) => (it.id === itemId ? { ...it, ...patch } : it)),
    }));
  };

  const handleUpdateScale = (
    itemId: string,
    key: keyof KpiPlanItem['tolokUkur'],
    val: string
  ) => {
    if (!canEditPlan) return;
    mutateActiveSheet((prev) => ({
      ...prev,
      items: prev.items.map((it) =>
        it.id === itemId
          ? { ...it, tolokUkur: { ...it.tolokUkur, [key]: val } }
          : it
      ),
    }));
  };

  const handleDeleteRow = (itemId: string) => {
    if (!canEditPlan) return;
    mutateActiveSheet((prev) => ({
      ...prev,
      items: prev.items.filter((it) => it.id !== itemId),
    }));
  };

  // Monthly Pencapaian row actions (A x C is strictly read-only and never accepted as input)
  const handleUpdateMonthlyEntry = (
    itemId: string,
    patch: Partial<KpiMonthlyRowEntry>
  ) => {
    if (!canEditMonthly) return;
    mutateActiveSheet((prev) => {
      const existingMonth: KpiMonthlyPeriodRecord = prev.monthly[periodKey] ?? {
        periodKey,
        entries: {},
      };
      const existingRow: KpiMonthlyRowEntry = existingMonth.entries[itemId] ?? {
        tolokUkurScore: null,
        totalPencapaian: null,
        kendala: '',
        solusi: '',
      };
      return {
        ...prev,
        monthly: {
          ...prev.monthly,
          [periodKey]: {
            ...existingMonth,
            entries: {
              ...existingMonth.entries,
              [itemId]: {
                ...existingRow,
                ...patch,
              },
            },
            updatedAtISO: new Date().toISOString(),
            updatedBy: currentUser?.fullName || currentUser?.username,
          },
        },
      };
    });
  };

  // Save current sheet
  const handleSave = () => {
    if (computedSummary.isWeightExceeded) {
      pushToast(`Total Bobot (A) melebihi ${KPI_MAX_WEIGHT_PCT}%. Mohon sesuaikan sebelum menyimpan.`, 'warning');
      return;
    }
    writeKpiStore(kpiStore);
    setIsDirty(false);
    pushToast(`Data KPI ${activeEmployeeMeta.fullName} (${periodLabel}) berhasil disimpan.`, 'success');
  };

  // Submit Plan for Super Admin Approval
  const handleSubmitForApproval = () => {
    if (!canEditPlan) return;
    if (activeSheet.items.length === 0) {
      pushToast('Tambahkan minimal 1 Program Kerja sebelum mengajukan approval.', 'warning');
      return;
    }
    if (computedSummary.isWeightExceeded) {
      pushToast(`Total Bobot (A) tidak boleh melebihi ${KPI_MAX_WEIGHT_PCT}%.`, 'warning');
      return;
    }
    const emptyProgram = activeSheet.items.some((it) => !it.programKerja.trim());
    if (emptyProgram) {
      pushToast('Mohon lengkapi nama Program Kerja pada semua baris sebelum mengajukan approval.', 'warning');
      return;
    }
    mutateActiveSheet(
      (prev) => ({
        ...prev,
        approvalStatus: 'pending_approval',
        submittedAtISO: new Date().toISOString(),
        submittedBy: currentUser?.fullName || currentUser?.username,
        revisionNote: undefined,
      }),
      true
    );
    pushToast('Rencana KPI berhasil diajukan dan menunggu approval Super Admin.', 'success');
  };

  // Super Admin Approve Plan -> locks Plan & BOBOT (A)
  const handleApprovePlan = () => {
    if (!isSuperAdmin) return;
    if (activeSheet.items.length === 0) {
      pushToast('Belum ada baris Program Kerja untuk disetujui.', 'warning');
      return;
    }
    if (computedSummary.isWeightExceeded) {
      pushToast(`Total Bobot (A) melebihi ${KPI_MAX_WEIGHT_PCT}%.`, 'warning');
      return;
    }
    mutateActiveSheet(
      (prev) => ({
        ...prev,
        approvalStatus: 'approved',
        approvedAtISO: new Date().toISOString(),
        approvedBy: currentUser?.fullName || currentUser?.username,
        revisionNote: undefined,
        planUnlockedBy: undefined,
        planUnlockedAtISO: undefined,
        planUnlockReason: undefined,
      }),
      true
    );
    pushToast(
      `Rencana KPI ${activeEmployeeMeta.fullName} (${selectedYear}) disetujui & otomatis dikunci.`,
      'success'
    );
  };

  // Super Admin Modal confirmation (Return Revision / Unlock Plan / Unlock Month)
  const handleConfirmAdminModal = () => {
    if (!adminModal) return;
    if (adminModal.mode === 'unlock_month') {
      if (!canUnlockKpiPeriod) return;
    } else if (!isSuperAdmin) {
      return;
    }
    const reason = adminModal.reason.trim();
    if (!reason) {
      pushToast('Mohon isi catatan / alasan terlebih dahulu.', 'warning');
      return;
    }
    const actor = currentUser?.fullName || currentUser?.username || 'Super Admin';

    if (adminModal.mode === 'revision') {
      mutateActiveSheet(
        (prev) => ({
          ...prev,
          approvalStatus: 'revision',
          revisionNote: reason,
        }),
        true
      );
      pushToast(`Rencana KPI dikembalikan untuk revisi.`, 'info');
    } else if (adminModal.mode === 'unlock_plan') {
      mutateActiveSheet(
        (prev) => ({
          ...prev,
          approvalStatus: 'revision',
          planUnlockedBy: actor,
          planUnlockedAtISO: new Date().toISOString(),
          planUnlockReason: reason,
          revisionNote: reason,
        }),
        true
      );
      pushToast('Kunci Rencana KPI berhasil dibuka oleh Super Admin.', 'success');
    } else if (adminModal.mode === 'unlock_month') {
      mutateActiveSheet(
        (prev) => {
          const existingMonth: KpiMonthlyPeriodRecord = prev.monthly[periodKey] ?? {
            periodKey,
            entries: {},
          };
          return {
            ...prev,
            monthly: {
              ...prev.monthly,
              [periodKey]: {
                ...existingMonth,
                manualUnlockedBy: actor,
                manualUnlockedAtISO: new Date().toISOString(),
                manualUnlockReason: reason,
              },
            },
          };
        },
        true
      );
      pushToast(`Periode pengisian ${periodLabel} berhasil dibuka oleh Super Admin.`, 'success');
    }
    setAdminModal(null);
  };

  // Super Admin Re-lock a manually unlocked month
  const handleRelockMonth = () => {
    if (!canUnlockKpiPeriod) return;
    mutateActiveSheet(
      (prev) => {
        const existingMonth = prev.monthly[periodKey];
        if (!existingMonth) return prev;
        return {
          ...prev,
          monthly: {
            ...prev.monthly,
            [periodKey]: {
              ...existingMonth,
              manualUnlockedBy: undefined,
              manualUnlockedAtISO: undefined,
              manualUnlockReason: undefined,
            },
          },
        };
      },
      true
    );
    pushToast(`Periode pengisian ${periodLabel} dikunci kembali.`, 'info');
  };

  // Download Template Excel KPI sesuai format tabel pengisian
  const handleDownloadKpiTemplate = () => {
    const baseRows =
      computedSummary.rows.length > 0
        ? computedSummary.rows.map(({ index, item, entry }) => ({
            No: index + 1,
            'Program Kerja': item.programKerja,
            Target: item.targetUnit === 'Text' ? item.targetDisplay : item.targetValue,
            Satuan: item.targetUnit,
            'Tolok Ukur (5)': item.tolokUkur.s5,
            'Tolok Ukur (4)': item.tolokUkur.s4,
            'Tolok Ukur (3)': item.tolokUkur.s3,
            'Tolok Ukur (2)': item.tolokUkur.s2,
            'Tolok Ukur (1)': item.tolokUkur.s1,
            'Deskripsi / Batasan KPI': item.deskripsi,
            'Sumber Data Telusur': item.sumberData,
            'Formula Penghitungan Pencapaian': item.formula,
            'BOBOT (A) %': item.bobotPct,
            'Tolok Ukur (C)': entry.tolokUkurScore ?? '',
            'Total Pencapaian': entry.totalPencapaian ?? '',
            Kendala: entry.kendala,
            Solusi: entry.solusi,
          }))
        : [
            {
              No: 1,
              'Program Kerja': 'Pencapaian Target Net Sales',
              Target: 100,
              Satuan: '%',
              'Tolok Ukur (5)': '> 105%',
              'Tolok Ukur (4)': '> 100% - 105%',
              'Tolok Ukur (3)': '100%',
              'Tolok Ukur (2)': '90% - < 100%',
              'Tolok Ukur (1)': '< 90%',
              'Deskripsi / Batasan KPI': 'Pencapaian penjualan bersih bulanan sesuai target',
              'Sumber Data Telusur': 'Report Sales Perform',
              'Formula Penghitungan Pencapaian': '(Actual NS / Target NS) x 100%',
              'BOBOT (A) %': 25,
              'Tolok Ukur (C)': 4,
              'Total Pencapaian': 102,
              Kendala: '',
              Solusi: '',
            },
            {
              No: 2,
              'Program Kerja': 'Pencapaian Target Gross Margin (GM%)',
              Target: 30,
              Satuan: '%',
              'Tolok Ukur (5)': '> 105%',
              'Tolok Ukur (4)': '> 100% - 105%',
              'Tolok Ukur (3)': '100%',
              'Tolok Ukur (2)': '90% - < 100%',
              'Tolok Ukur (1)': '< 90%',
              'Deskripsi / Batasan KPI': 'Menjaga margin kotor sesuai budget GM%',
              'Sumber Data Telusur': 'Report GM%',
              'Formula Penghitungan Pencapaian': '(Total GP / Total DPP) x 100%',
              'BOBOT (A) %': 20,
              'Tolok Ukur (C)': 3,
              'Total Pencapaian': 30,
              Kendala: '',
              Solusi: '',
            },
          ];

    void exportWorkbookXLSX(`Template_Import_KPI_${periodKey}.xlsx`, [
      { name: 'Template KPI', rows: baseRows },
    ]);
    pushToast('Template Excel KPI berhasil diunduh.', 'success');
  };

  // Import Excel KPI (Mendukung Form KPI Resmi 5-baris merged & Template Flat; hanya aktif saat periode terbuka)
  const handleImportKpiExcel = async (file: File) => {
    if (!canImportKpi) {
      pushToast('Periode pengisian terkunci. Import Excel hanya aktif saat periode terbuka.', 'warning');
      return;
    }
    try {
      const parsed = await parseKpiExcelFile(file);
      if (!parsed.rows || parsed.rows.length === 0) {
        pushToast(
          'Tidak ditemukan baris KPI yang valid (kolom "Program Kerja" tidak terbaca). Pastikan format sesuai Form KPI atau Template.',
          'warning'
        );
        return;
      }

      const actor = currentUser?.fullName || currentUser?.username || 'User';
      const formatLabel =
        parsed.format === 'company_form' ? 'Form KPI' : 'Template KPI';

      if (canEditPlan) {
        const limitedRows = parsed.rows.slice(0, KPI_MAX_ROWS);
        const importedItems: KpiPlanItem[] = [];
        const importedEntries: Record<string, KpiMonthlyRowEntry> = {};

        limitedRows.forEach((row) => {
          importedItems.push(row.item);
          if (row.hasMonthlyData) {
            importedEntries[row.item.id] = row.monthlyEntry;
          }
        });

        const totalWeight = importedItems.reduce((s, it) => s + it.bobotPct, 0);
        if (totalWeight > KPI_MAX_WEIGHT_PCT + 0.001) {
          pushToast(
            `Import dibatalkan: Total Bobot (A) di file sebesar ${totalWeight.toFixed(1)}% melebihi batas maksimal ${KPI_MAX_WEIGHT_PCT}%.`,
            'warning'
          );
          return;
        }

        mutateActiveSheet(
          (prev) => {
            const existingMonth: KpiMonthlyPeriodRecord = prev.monthly[periodKey] ?? {
              periodKey,
              entries: {},
            };
            return {
              ...prev,
              items: importedItems,
              monthly: {
                ...prev.monthly,
                [periodKey]: {
                  ...existingMonth,
                  entries: {
                    ...existingMonth.entries,
                    ...importedEntries,
                  },
                  updatedAtISO: new Date().toISOString(),
                  updatedBy: actor,
                },
              },
            };
          },
          true
        );

        const truncatedNote =
          parsed.rows.length > KPI_MAX_ROWS
            ? ` (dibatasi ${KPI_MAX_ROWS} baris maks dari ${parsed.rows.length} baris)`
            : '';
        pushToast(
          `Berhasil import ${importedItems.length} program kerja (${formatLabel} — sheet "${parsed.sheetName}")${truncatedNote} untuk ${periodLabel}.`,
          'success'
        );
      } else {
        // Rencana KPI sudah disetujui & terkunci -> hanya update pencapaian bulan berjalan (tidak mengubah Rencana / BOBOT A)
        if (activeSheet.items.length === 0) {
          pushToast('Rencana KPI belum memiliki program kerja.', 'warning');
          return;
        }

        let matchedCount = 0;
        const patchEntries: Record<string, KpiMonthlyRowEntry> = {};

        parsed.rows.forEach((row, idx) => {
          const progLower = row.item.programKerja.trim().toLowerCase();
          let targetItem = activeSheet.items.find(
            (it) => it.programKerja.trim().toLowerCase() === progLower
          );
          if (!targetItem && row.no !== null && row.no >= 1 && row.no <= activeSheet.items.length) {
            targetItem = activeSheet.items[Math.round(row.no) - 1];
          }
          if (!targetItem && idx < activeSheet.items.length) {
            targetItem = activeSheet.items[idx];
          }
          if (!targetItem) return;

          const prevEntry: KpiMonthlyRowEntry = activeMonthlyRecord?.entries?.[targetItem.id] ?? {
            tolokUkurScore: null,
            totalPencapaian: null,
            kendala: '',
            solusi: '',
          };

          patchEntries[targetItem.id] = {
            tolokUkurScore:
              row.monthlyEntry.tolokUkurScore !== null
                ? row.monthlyEntry.tolokUkurScore
                : prevEntry.tolokUkurScore,
            totalPencapaian:
              row.monthlyEntry.totalPencapaian !== null
                ? row.monthlyEntry.totalPencapaian
                : prevEntry.totalPencapaian,
            kendala: row.monthlyEntry.kendala || prevEntry.kendala,
            solusi: row.monthlyEntry.solusi || prevEntry.solusi,
          };
          matchedCount += 1;
        });

        if (matchedCount === 0) {
          pushToast(
            'Tidak ada baris Excel yang cocok dengan Program Kerja pada Rencana KPI yang terkunci.',
            'warning'
          );
          return;
        }

        mutateActiveSheet(
          (prev) => {
            const existingMonth: KpiMonthlyPeriodRecord = prev.monthly[periodKey] ?? {
              periodKey,
              entries: {},
            };
            return {
              ...prev,
              monthly: {
                ...prev.monthly,
                [periodKey]: {
                  ...existingMonth,
                  entries: {
                    ...existingMonth.entries,
                    ...patchEntries,
                  },
                  updatedAtISO: new Date().toISOString(),
                  updatedBy: actor,
                },
              },
            };
          },
          true
        );

        pushToast(
          `Rencana KPI terkunci — berhasil import pencapaian ${periodLabel} untuk ${matchedCount} program kerja (Bobot A tetap terkunci).`,
          'success'
        );
      }
    } catch (err) {
      pushToast(
        `Gagal membaca file Excel: ${err instanceof Error ? err.message : 'Format tidak valid'}`,
        'warning'
      );
    }
  };

  // Export Excel (.xlsx) — format Form KPI resmi (sama persis file upload), 1 file = 1 sheet per user
  const handleExportExcel = async () => {
    const entries: KpiExportUserSheetInput[] = [];
    const seenKeys = new Set<string>();

    if (canViewAllEmployees) {
      // Include every user with KPI rows in selectedYear (1 sheet per user)
      for (let i = 0; i < employeeOptions.length; i++) {
        const emp = employeeOptions[i];
        const k = makeKpiSheetKey(emp.key, selectedYear);
        const sh = kpiStore.sheets[k];
        if (sh && sh.items.length > 0) {
          seenKeys.add(emp.key);
          entries.push({
            sheet: sh,
            employeeName: emp.fullName,
            employeeUsername: emp.username,
            employeeJobTitle: emp.jobTitle,
            employeeRoleLabel: emp.roleLabel,
          });
        }
      }
      // Always include the currently active employee's sheet if not already added
      if (!seenKeys.has(activeEmployeeMeta.key)) {
        entries.unshift({
          sheet: activeSheet,
          employeeName: activeEmployeeMeta.fullName,
          employeeUsername: activeEmployeeMeta.username,
          employeeJobTitle: activeEmployeeMeta.jobTitle,
          employeeRoleLabel: activeEmployeeMeta.roleLabel,
        });
      }
    } else {
      // Non-Manager/Admin: strictly export own KPI sheet only
      entries.push({
        sheet: activeSheet,
        employeeName: activeEmployeeMeta.fullName,
        employeeUsername: activeEmployeeMeta.username,
        employeeJobTitle: activeEmployeeMeta.jobTitle,
        employeeRoleLabel: activeEmployeeMeta.roleLabel,
      });
    }

    const fileName =
      entries.length > 1
        ? `KPI_Form_${periodKey}_${entries.length}_User.xlsx`
        : `KPI_${activeEmployeeMeta.username}_${periodKey}.xlsx`;

    const sheetCount = await exportKpiWorkbookMultiUser({
      entries,
      periodKey,
      fileName,
    });
    pushToast(
      `Berhasil export ${sheetCount} sheet KPI (${periodLabel}) dalam 1 file Excel format Form KPI.`,
      'success'
    );
  };

  const approvalBadge = APPROVAL_BADGE_META[activeSheet.approvalStatus];

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Top Header & Controls Card (Minimalist Single-Row Header) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-3.5 py-2.5 shadow-xs">
        <div className="flex flex-wrap xl:flex-nowrap items-center justify-between gap-2">
          {/* Left: Icon + Title + Compact Status Badges + Period + Employee */}
          <div className="flex flex-wrap items-center gap-2 min-w-0">
            <div className="w-8 h-8 rounded-xl bg-[#DDD5B8]/70 dark:bg-slate-800 border border-[#C9BE98]/70 dark:border-slate-700 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602] shrink-0">
              <Award className="w-4 h-4" />
            </div>
            <h1 className="font-display text-base sm:text-lg font-bold text-[#5C4E0E] dark:text-white tracking-tight whitespace-nowrap">
              KPI
            </h1>
            <span
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full border text-[10px] font-semibold whitespace-nowrap ${approvalBadge.className}`}
            >
              {activeSheet.approvalStatus === 'approved' ? (
                <Lock className="w-2.5 h-2.5" />
              ) : activeSheet.approvalStatus === 'pending_approval' ? (
                <Clock className="w-2.5 h-2.5" />
              ) : null}
              {approvalBadge.label}
            </span>
            <span
              title={`Periode penginputan: ${monthlyLockInfo.periodStartISO} s/d ${monthlyLockInfo.deadlineISO}${
                monthlyLockInfo.reason ? ` · Alasan buka kunci: ${monthlyLockInfo.reason}` : ''
              }`}
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full border text-[10px] font-semibold whitespace-nowrap ${
                monthlyLockInfo.state === 'open'
                  ? 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800'
                  : monthlyLockInfo.state === 'unlocked_by_admin'
                    ? 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/50 dark:text-indigo-300 dark:border-indigo-800'
                    : 'bg-slate-100 text-slate-600 border-slate-300 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700'
              }`}
            >
              {monthlyLockInfo.canEditMonthly ? (
                <Unlock className="w-2.5 h-2.5" />
              ) : (
                <Lock className="w-2.5 h-2.5" />
              )}
              {monthlyLockInfo.label}
            </span>

            {/* Period Selector (Month, Multiple Months, or Full Year) */}
            <div className="relative" ref={periodMenuRef}>
              <div className="inline-flex items-center gap-1 px-2 py-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
                <button
                  type="button"
                  onClick={() => setPeriodMenuOpen((open) => !open)}
                  className="text-[11px] font-bold text-[#5C4E0E] dark:text-white"
                  aria-expanded={periodMenuOpen}
                >
                  {periodMode === 'year'
                    ? `1 Tahun ${selectedYear}`
                    : periodMode === 'multi'
                      ? `${selectedMonths.length} Bulan ${selectedYear}`
                      : `${KPI_MONTH_NAMES_ID[selectedMonth - 1]} ${selectedYear}`}
                </button>
                <select
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(Number(e.target.value))}
                  aria-label="Pilih Tahun KPI"
                  className="bg-transparent text-[11px] font-bold text-[#5C4E0E] dark:text-white border-l border-[#DDD5B8] dark:border-slate-700 pl-1.5 focus:outline-none cursor-pointer"
                >
                  {AVAILABLE_YEARS.map((yr) => (
                    <option key={yr} value={yr}>{yr}</option>
                  ))}
                </select>
              </div>
              {periodMenuOpen && (
                <ExcelFilterPopover
                  options={periodOptions}
                  selectedValues={selectedPeriodValues}
                  emptyMeansAll={false}
                  ignoreOutsideRef={periodMenuRef}
                  onApply={handleApplyPeriodFilter}
                  onCancel={() => setPeriodMenuOpen(false)}
                  searchPlaceholder="Cari nama bulan..."
                  selectAllLabel="(Pilih Semua)"
                  widthClass="w-[280px]"
                />
              )}
            </div>

            {/* Employee Selector */}
            {canViewAllEmployees ? (
              <div className="inline-flex items-center gap-1 px-2 py-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                <UserCheck className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
                <select
                  value={effectiveEmployeeKey}
                  onChange={(e) => {
                    setSelectedEmployeeKey(e.target.value);
                    setIsDirty(false);
                  }}
                  aria-label="Pilih Nama Karyawan"
                  className="bg-transparent text-[11px] font-bold text-[#5C4E0E] dark:text-white focus:outline-none cursor-pointer max-w-[180px]"
                >
                  {employeeOptions.map((emp) => (
                    <option
                      key={emp.key}
                      value={emp.key}
                      className="bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                    >
                      {emp.fullName} (@{emp.username})
                    </option>
                  ))}
                </select>
              </div>
            ) : (
              <div
                title="Akses terkunci ke akun Anda sendiri (non-Super Admin)"
                className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl bg-[#FAF5E4] dark:bg-slate-900 border border-[#DDD5B8] dark:border-slate-700 text-[11px] font-bold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap"
              >
                <UserCheck className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
                <span>
                  {activeEmployeeMeta.fullName} (@{activeEmployeeMeta.username})
                </span>
                <Lock className="w-3 h-3 text-[#7A6A22]/70 dark:text-slate-400 shrink-0" />
              </div>
            )}

            {isDirty && (
              <span className="text-[10px] font-semibold text-amber-700 dark:text-amber-400 whitespace-nowrap">
                • Belum disimpan
              </span>
            )}
          </div>

          {/* Right: Compact Action Buttons */}
          <div className="flex flex-wrap xl:flex-nowrap items-center gap-1.5 shrink-0">
            {canEditPlan && (
              <button
                type="button"
                onClick={handleSubmitForApproval}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-indigo-600 dark:hover:bg-indigo-500 text-[#5C4E0E] dark:text-white border border-[#C9BE98] dark:border-indigo-500 text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
              >
                <Send className="w-3 h-3" />
                <span>Ajukan Approval</span>
              </button>
            )}

            {isSuperAdmin &&
              (activeSheet.approvalStatus === 'pending_approval' ||
                (activeSheet.approvalStatus === 'draft' && activeSheet.items.length > 0)) && (
                <>
                  <button
                    type="button"
                    onClick={handleApprovePlan}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
                  >
                    <ShieldCheck className="w-3 h-3" />
                    <span>Approve &amp; Kunci</span>
                  </button>
                  {activeSheet.approvalStatus === 'pending_approval' && (
                    <button
                      type="button"
                      onClick={() => setAdminModal({ mode: 'revision', reason: '' })}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-rose-300 dark:border-rose-800 bg-rose-50 hover:bg-rose-100 dark:bg-rose-950/40 dark:hover:bg-rose-950/70 text-rose-700 dark:text-rose-300 text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
                    >
                      <RotateCcw className="w-3 h-3" />
                      <span>Revisi</span>
                    </button>
                  )}
                </>
              )}

            {isSuperAdmin && activeSheet.approvalStatus === 'approved' && (
              <button
                type="button"
                onClick={() => setAdminModal({ mode: 'unlock_plan', reason: '' })}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-amber-300 dark:border-amber-700 bg-amber-50 hover:bg-amber-100 dark:bg-amber-950/40 text-amber-800 dark:text-amber-300 text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
              >
                <Unlock className="w-3 h-3" />
                <span>Buka Kunci</span>
              </button>
            )}

            {canUnlockKpiPeriod && !monthlyLockInfo.canEditMonthly && (
              <button
                type="button"
                onClick={() => setAdminModal({ mode: 'unlock_month', reason: '' })}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-indigo-300 dark:border-indigo-700 bg-indigo-50 hover:bg-indigo-100 dark:bg-indigo-950/40 text-indigo-800 dark:text-indigo-300 text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
              >
                <Unlock className="w-3 h-3" />
                <span>Buka {periodLabel}</span>
              </button>
            )}
            {canUnlockKpiPeriod && monthlyLockInfo.state === 'unlocked_by_admin' && (
              <button
                type="button"
                onClick={handleRelockMonth}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 text-slate-700 dark:text-slate-200 text-[11px] font-bold whitespace-nowrap transition-colors cursor-pointer"
              >
                <Lock className="w-3 h-3" />
                <span>Kunci {periodLabel}</span>
              </button>
            )}

            {canExport && (
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap transition-colors cursor-pointer"
              >
                <Download className="w-3 h-3" />
                <span>Export</span>
              </button>
            )}
            {canEdit && (canEditPlan || canEditMonthly) && (
              <button
                type="button"
                onClick={handleSave}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold whitespace-nowrap shadow-2xs transition-colors cursor-pointer"
              >
                <Save className="w-3 h-3" />
                <span>Simpan</span>
              </button>
            )}
          </div>
        </div>
      </div>

      {/* 4 KPI Summary Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
            Program Kerja
          </div>
          <div className="mt-1 flex items-baseline gap-1.5">
            <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
              {activeSheet.items.length}
            </span>
            <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
              / {KPI_MAX_ROWS} maks
            </span>
          </div>
        </div>

        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
            Total Bobot (A)
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span
              className={`text-2xl font-bold font-mono-num ${
                computedSummary.isWeightExceeded
                  ? 'text-rose-600 dark:text-rose-400'
                  : Math.abs(computedSummary.totalBobotPct - KPI_MAX_WEIGHT_PCT) < 0.01
                    ? 'text-emerald-700 dark:text-emerald-400'
                    : 'text-[#5C4E0E] dark:text-white'
              }`}
            >
              {computedSummary.totalBobotPct.toLocaleString('id-ID', {
                maximumFractionDigits: 2,
              })}
              %
            </span>
            <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
              / {KPI_MAX_WEIGHT_PCT}%
            </span>
          </div>
        </div>

        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
            Total Nilai (Σ A × C)
          </div>
          <div className="mt-1 flex items-center gap-2">
            <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
              {computedSummary.totalAxC.toFixed(2)}
            </span>
            <span
              className={`px-2 py-0.5 rounded-full border text-[10px] font-bold ${computedSummary.category.badgeClass}`}
            >
              {computedSummary.category.label}
            </span>
          </div>
        </div>

        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
            Rata-rata Acv% ({periodLabel})
          </div>
          <div className="mt-1 flex items-baseline gap-1.5">
            <span
              className={`text-2xl font-bold font-mono-num ${
                computedSummary.avgAcvPct === null
                  ? 'text-slate-400'
                  : computedSummary.avgAcvPct >= 100
                    ? 'text-emerald-700 dark:text-emerald-400'
                    : computedSummary.avgAcvPct >= 90
                      ? 'text-amber-700 dark:text-amber-400'
                      : 'text-rose-600 dark:text-rose-400'
              }`}
            >
              {computedSummary.avgAcvPct !== null ? `${computedSummary.avgAcvPct.toFixed(1)}%` : '-'}
            </span>
            <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
              ({computedSummary.scoredCount}/{activeSheet.items.length} dinilai)
            </span>
          </div>
        </div>
      </div>

      {periodMode !== 'month' && (
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs overflow-x-auto">
          <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white mb-3">
            Ringkasan KPI {periodMode === 'year' ? `1 Tahun ${selectedYear}` : `${scopeMonths.length} Bulan ${selectedYear}`}
          </h2>
          <table className="w-full min-w-[520px] text-[11px] border-collapse">
            <thead>
              <tr className="bg-[#FAF5E4] dark:bg-slate-800/70 text-[#5C4E0E] dark:text-slate-200">
                <th className="text-left px-3 py-2 border border-[#E8E2CC] dark:border-slate-700">Program KPI</th>
                {scopeMonths.map((month) => (
                  <th key={month} className="text-center px-2 py-2 border border-[#E8E2CC] dark:border-slate-700">
                    {KPI_MONTH_NAMES_ID[month - 1].slice(0, 3)}
                  </th>
                ))}
                <th className="text-center px-2 py-2 border border-[#E8E2CC] dark:border-slate-700">Rata-rata</th>
              </tr>
            </thead>
            <tbody>
              {multiPeriodSummary.map(({ item, periods }) => {
                const values = periods.map((period) => period.acvPct).filter((value): value is number => value !== null);
                const average = values.length > 0 ? values.reduce((sum, value) => sum + value, 0) / values.length : null;
                return (
                  <tr key={item.id} className="text-slate-700 dark:text-slate-300">
                    <td className="px-3 py-2 border border-[#E8E2CC] dark:border-slate-700">{item.deskripsi}</td>
                    {periods.map((period) => (
                      <td key={period.month} className="text-center px-2 py-2 border border-[#E8E2CC] dark:border-slate-700 font-mono-num">
                        {period.acvPct === null ? '-' : `${period.acvPct.toFixed(1)}%`}
                      </td>
                    ))}
                    <td className="text-center px-2 py-2 border border-[#E8E2CC] dark:border-slate-700 font-bold font-mono-num">
                      {average === null ? '-' : `${average.toFixed(1)}%`}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* Main KPI Table Card */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Rencana Kinerja &amp; Pencapaian {periodLabel}
            </h2>
            <span className="px-2 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-300">
              {activeSheet.items.length} / {KPI_MAX_ROWS} Program
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Hidden file input for KPI Excel Import */}
            <input
              ref={importInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                e.target.value = '';
                if (file) {
                  void handleImportKpiExcel(file);
                }
              }}
            />

            {/* Template Excel button */}
            <button
              type="button"
              onClick={handleDownloadKpiTemplate}
              title="Unduh template format Excel untuk import KPI"
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Template</span>
            </button>

            {/* Period-Gated Import Excel button (ONLY active when selected period is open) */}
            <button
              type="button"
              disabled={!canImportKpi}
              onClick={() => {
                if (!canImportKpi) return;
                importInputRef.current?.click();
              }}
              title={
                !canEdit
                  ? 'Akses hanya lihat (tidak dapat import)'
                  : !monthlyLockInfo.canEditMonthly
                    ? `Periode ${periodLabel} terkunci — Import Excel hanya aktif saat periode terbuka`
                    : canEditPlan
                      ? `Import Rencana & Pencapaian KPI (${periodLabel}) dari Excel`
                      : `Import Pencapaian KPI ${periodLabel} (Rencana & Bobot A tetap terkunci)`
              }
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border text-xs font-bold transition-colors ${
                canImportKpi
                  ? 'border-[#C9BE98] dark:border-amber-600/70 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-amber-950/40 dark:hover:bg-amber-900/50 text-[#5C4E0E] dark:text-amber-300 cursor-pointer'
                  : 'border-slate-200 dark:border-slate-800 bg-slate-100 dark:bg-slate-900/60 text-slate-400 dark:text-slate-500 cursor-not-allowed opacity-70'
              }`}
            >
              {canImportKpi ? (
                <Upload className="w-3.5 h-3.5" />
              ) : (
                <Lock className="w-3.5 h-3.5" />
              )}
              <span>Import Excel</span>
            </button>

            {canEditPlan && (
              <button
                type="button"
                onClick={handleAddRow}
                disabled={computedSummary.isRowLimitReached}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 disabled:opacity-45 disabled:cursor-not-allowed text-white dark:text-slate-950 text-xs font-bold transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah Baris</span>
              </button>
            )}
          </div>
        </div>

        <div className="overflow-auto min-h-[calc(100vh-145px)] max-h-[calc(100vh-115px)] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-max min-w-full text-[11px] border-separate border-spacing-0">
            <thead className="sticky top-0 z-30">
              {/* Top Group Header Row — Frozen top & left up to Target */}
              <tr>
                <th
                  rowSpan={2}
                  title="Group KPI (Corporate / Functional / Individual Measurement)"
                  className="sticky left-0 z-40 w-[34px] min-w-[34px] max-w-[34px] bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold text-center py-2 px-1 border-b border-r border-[#C9BE98] dark:border-slate-700"
                >
                  <span className="inline-block [writing-mode:vertical-rl] rotate-180 text-[10px] tracking-wide uppercase">
                    Group
                  </span>
                </th>
                <th
                  colSpan={3}
                  className="sticky left-[34px] z-30 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold text-center py-2 px-3 border-b border-r border-[#C9BE98] dark:border-slate-700 tracking-wide uppercase shadow-[3px_0_6px_-2px_rgba(0,0,0,0.14)]"
                >
                  <div className="inline-flex items-center gap-1.5">
                    <span>RENCANA KINERJA</span>
                    {isPlanLocked && <Lock className="w-3 h-3 opacity-80" />}
                  </div>
                </th>
                <th
                  colSpan={5}
                  className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold text-center py-2 px-3 border-b border-r border-[#C9BE98] dark:border-slate-700 tracking-wide uppercase"
                >
                  <div className="inline-flex items-center gap-1.5">
                    <span>DETAIL &amp; BOBOT RENCANA</span>
                    {isPlanLocked && <Lock className="w-3 h-3 opacity-80" />}
                  </div>
                </th>
                <th
                  colSpan={6}
                  className="bg-[#E8E2CC] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-200 font-bold text-center py-2 px-3 border-b border-r border-[#C9BE98] dark:border-slate-700 tracking-wide uppercase"
                >
                  <div className="inline-flex items-center gap-1.5">
                    <span>PENCAPAIAN {periodLabel}</span>
                    {!monthlyLockInfo.canEditMonthly && <Lock className="w-3 h-3 opacity-80" />}
                  </div>
                </th>
                {canEditPlan && (
                  <th
                    rowSpan={2}
                    className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold text-center py-2 px-2 border-b border-[#C9BE98] dark:border-slate-700 w-[44px]"
                  >
                    Aksi
                  </th>
                )}
              </tr>

              {/* Column Header Row — Freeze Panes up to Target */}
              <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-bold">
                {/* Frozen Group 1 Columns: No, Program Kerja, Target */}
                <th className="sticky left-[34px] z-30 w-[42px] min-w-[42px] max-w-[42px] bg-[#FAF5E4] dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-center">
                  No
                </th>
                <th className="sticky left-[76px] z-30 w-[210px] min-w-[210px] max-w-[210px] bg-[#FAF5E4] dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left">
                  Program Kerja
                </th>
                <th className="sticky left-[286px] z-30 w-[155px] min-w-[155px] max-w-[155px] bg-[#FAF5E4] dark:bg-slate-900 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-left shadow-[3px_0_6px_-2px_rgba(0,0,0,0.14)]">
                  Target
                </th>
                <th className="w-[175px] min-w-[175px] max-w-[175px] bg-[#FAF5E4] dark:bg-slate-900 border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left">
                  Tolok Ukur (B)
                </th>
                <th
                  style={{
                    width: effectiveColWidths.deskripsi,
                    minWidth: effectiveColWidths.deskripsi,
                    maxWidth: effectiveColWidths.deskripsi,
                  }}
                  className="relative border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left select-none"
                >
                  <span>Deskripsi / Batasan KPI</span>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Geser untuk atur lebar kolom · Double-klik untuk reset otomatis"
                    onMouseDown={(e) => startColumnResize('deskripsi', e)}
                    onDoubleClick={() => resetColumnWidth('deskripsi')}
                    className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#7A6A22]/50 dark:hover:bg-[#F9A602]/60 transition-colors"
                  />
                </th>
                <th
                  style={{
                    width: effectiveColWidths.sumberData,
                    minWidth: effectiveColWidths.sumberData,
                    maxWidth: effectiveColWidths.sumberData,
                  }}
                  className="relative border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left select-none"
                >
                  <span>Sumber Data Telusur</span>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Geser untuk atur lebar kolom · Double-klik untuk reset otomatis"
                    onMouseDown={(e) => startColumnResize('sumberData', e)}
                    onDoubleClick={() => resetColumnWidth('sumberData')}
                    className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#7A6A22]/50 dark:hover:bg-[#F9A602]/60 transition-colors"
                  />
                </th>
                <th
                  style={{
                    width: effectiveColWidths.formula,
                    minWidth: effectiveColWidths.formula,
                    maxWidth: effectiveColWidths.formula,
                  }}
                  className="relative border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left select-none"
                >
                  <span>Formula Penghitungan Pencapaian</span>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Geser untuk atur lebar kolom · Double-klik untuk reset otomatis"
                    onMouseDown={(e) => startColumnResize('formula', e)}
                    onDoubleClick={() => resetColumnWidth('formula')}
                    className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#7A6A22]/50 dark:hover:bg-[#F9A602]/60 transition-colors"
                  />
                </th>
                <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right min-w-[82px]">
                  BOBOT (A)
                </th>

                {/* Group 2: PENCAPAIAN BULANAN */}
                <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-center min-w-[80px] bg-[#FDF9EC] dark:bg-indigo-950/30">
                  Tolok Ukur
                </th>
                <th
                  title="Otomatis: Bobot (A)% × Skor Tolok Ukur (C) — tidak dapat diinput manual"
                  className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right min-w-[76px] bg-[#FAF5E4] dark:bg-slate-800/80"
                >
                  A X C
                </th>
                <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right min-w-[130px] bg-[#FDF9EC] dark:bg-indigo-950/30">
                  Total Pencapaian
                </th>
                <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right min-w-[78px] bg-[#FAF5E4] dark:bg-slate-800/80">
                  Acv%
                </th>
                <th
                  style={{
                    width: effectiveColWidths.kendala,
                    minWidth: effectiveColWidths.kendala,
                    maxWidth: effectiveColWidths.kendala,
                  }}
                  className="relative border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left bg-[#FDF9EC] dark:bg-indigo-950/30 select-none"
                >
                  <span>Kendala</span>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Geser untuk atur lebar kolom · Double-klik untuk reset otomatis"
                    onMouseDown={(e) => startColumnResize('kendala', e)}
                    onDoubleClick={() => resetColumnWidth('kendala')}
                    className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#7A6A22]/50 dark:hover:bg-[#F9A602]/60 transition-colors"
                  />
                </th>
                <th
                  style={{
                    width: effectiveColWidths.solusi,
                    minWidth: effectiveColWidths.solusi,
                    maxWidth: effectiveColWidths.solusi,
                  }}
                  className="relative border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left bg-[#FDF9EC] dark:bg-indigo-950/30 select-none"
                >
                  <span>Solusi</span>
                  <div
                    role="separator"
                    aria-orientation="vertical"
                    title="Geser untuk atur lebar kolom · Double-klik untuk reset otomatis"
                    onMouseDown={(e) => startColumnResize('solusi', e)}
                    onDoubleClick={() => resetColumnWidth('solusi')}
                    className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#7A6A22]/50 dark:hover:bg-[#F9A602]/60 transition-colors"
                  />
                </th>
              </tr>
            </thead>

            <tbody>
              {computedSummary.rows.map(({ index, item, entry, axc, acvPct }) => {
                const groupSpan = computedSummary.groupSpanByRowIdx[index];
                const currentGroup = normalizeKpiMeasurementGroup(item.measurementGroup);
                const bandStyle = groupSpan ? GROUP_BAND_STYLE[groupSpan.group] : null;
                return (
                <tr
                  key={item.id}
                  className="group align-top hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 transition-colors"
                >
                  {/* 0. Group KPI Vertical Merged Band (Freeze Pane Col 1) */}
                  {groupSpan && bandStyle && (
                    <td
                      rowSpan={groupSpan.rowSpan}
                      title={groupSpan.group}
                      className={`sticky left-0 z-20 w-[34px] min-w-[34px] max-w-[34px] border-b border-r px-0.5 py-2 text-center align-middle select-none ${bandStyle.bgClass} ${bandStyle.textClass} ${bandStyle.borderClass}`}
                    >
                      <div className="flex items-center justify-center h-full">
                        <span className="[writing-mode:vertical-rl] rotate-180 font-bold text-[11px] tracking-wide whitespace-nowrap">
                          {groupSpan.group}
                        </span>
                      </div>
                    </td>
                  )}

                  {/* 1. No (Frozen) */}
                  <td className="sticky left-[34px] z-10 w-[42px] min-w-[42px] max-w-[42px] bg-white group-hover:bg-[#FDF9EC] dark:bg-[#151C2C] dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-center font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
                    {index + 1}
                  </td>

                  {/* 2. Program Kerja (Frozen) */}
                  <td className="sticky left-[76px] z-10 w-[210px] min-w-[210px] max-w-[210px] bg-white group-hover:bg-[#FDF9EC] dark:bg-[#151C2C] dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5">
                    {canEditPlan ? (
                      <div className="space-y-1">
                        <select
                          value={currentGroup}
                          onChange={(e) =>
                            handleUpdatePlanItem(item.id, {
                              measurementGroup: e.target.value as KpiMeasurementGroup,
                            })
                          }
                          aria-label={`Group KPI baris ${index + 1}`}
                          className="w-full px-1.5 py-0.5 rounded border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-200 focus:outline-none cursor-pointer"
                        >
                          {KPI_MEASUREMENT_GROUPS.map((g) => (
                            <option key={g} value={g}>
                              {g}
                            </option>
                          ))}
                        </select>
                        <textarea
                          rows={2}
                          value={item.programKerja}
                          onChange={(e) =>
                            handleUpdatePlanItem(item.id, { programKerja: e.target.value })
                          }
                          placeholder="Nama program kerja..."
                          className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 text-[11px] font-semibold resize-y focus:outline-none focus:border-[#7A6A22] dark:focus:border-[#F9A602]"
                        />
                      </div>
                    ) : (
                      <div className="px-1 py-0.5 font-semibold text-[#5C4E0E] dark:text-slate-100 whitespace-pre-wrap">
                        {item.programKerja || '-'}
                      </div>
                    )}
                  </td>

                  {/* 3. Target (Last Frozen Column) */}
                  <td className="sticky left-[286px] z-10 w-[155px] min-w-[155px] max-w-[155px] bg-white group-hover:bg-[#FDF9EC] dark:bg-[#151C2C] dark:group-hover:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 p-1.5 shadow-[3px_0_6px_-2px_rgba(0,0,0,0.14)]">
                    {canEditPlan ? (
                      <div className="space-y-1">
                        <div className="flex items-center gap-1">
                          {item.targetUnit === '%' ? (
                            <input
                              type="number"
                              step="any"
                              value={item.targetValue || ''}
                              onChange={(e) => {
                                const v = Number(e.target.value);
                                const safeV = Number.isFinite(v) ? v : 0;
                                handleUpdatePlanItem(item.id, {
                                  targetValue: safeV,
                                  targetDisplay: formatTargetDisplay(safeV, item.targetUnit, ''),
                                });
                              }}
                              placeholder="Nilai %"
                              className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 text-[11px] focus:outline-none focus:border-[#7A6A22]"
                            />
                          ) : (
                            <input
                              type="text"
                              inputMode="numeric"
                              value={item.targetValue ? formatCommaInt(item.targetValue) : ''}
                              onChange={(e) => {
                                const safeV = parseCommaIntInput(e.target.value);
                                handleUpdatePlanItem(item.id, {
                                  targetValue: safeV,
                                  targetDisplay: formatTargetDisplay(safeV, item.targetUnit, ''),
                                });
                              }}
                              placeholder="0"
                              className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 text-[11px] focus:outline-none focus:border-[#7A6A22]"
                            />
                          )}
                          <select
                            value={item.targetUnit}
                            onChange={(e) => {
                              const nextUnit = e.target.value as KpiTargetUnit;
                              const nextVal =
                                nextUnit === '%' ? item.targetValue : Math.round(item.targetValue);
                              handleUpdatePlanItem(item.id, {
                                targetUnit: nextUnit,
                                targetValue: nextVal,
                                targetDisplay: formatTargetDisplay(
                                  nextVal,
                                  nextUnit,
                                  item.targetDisplay
                                ),
                              });
                            }}
                            className="px-1.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-200"
                          >
                            {TARGET_UNITS.map((u) => (
                              <option key={u} value={u}>
                                {u}
                              </option>
                            ))}
                          </select>
                        </div>
                        {item.targetUnit === 'Text' && (
                          <input
                            type="text"
                            value={item.targetDisplay}
                            onChange={(e) =>
                              handleUpdatePlanItem(item.id, { targetDisplay: e.target.value })
                            }
                            placeholder="Label target..."
                            className="w-full px-2 py-0.5 rounded border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[10px]"
                          />
                        )}
                      </div>
                    ) : (
                      <div className="px-1 py-0.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-slate-100 whitespace-nowrap">
                        {formatTargetDisplay(item.targetValue, item.targetUnit, item.targetDisplay)}
                      </div>
                    )}
                  </td>

                  {/* 4. Tolok Ukur (B) — 5..1 scale */}
                  <td className="w-[175px] min-w-[175px] max-w-[175px] bg-white group-hover:bg-[#FDF9EC] dark:bg-[#151C2C] dark:group-hover:bg-slate-800 border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5">
                    <div className="space-y-0.5">
                      {(
                        [
                          { k: 's5', num: 5 },
                          { k: 's4', num: 4 },
                          { k: 's3', num: 3 },
                          { k: 's2', num: 2 },
                          { k: 's1', num: 1 },
                        ] as const
                      ).map(({ k, num }) => (
                        <div key={k} className="flex items-center gap-1.5 text-[10px]">
                          <span className="inline-flex items-center justify-center w-4 h-4 rounded bg-[#DDD5B8]/80 dark:bg-slate-800 font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                            {num}
                          </span>
                          {canEditPlan ? (
                            <input
                              type="text"
                              value={item.tolokUkur[k]}
                              onChange={(e) => handleUpdateScale(item.id, k, e.target.value)}
                              className="w-full px-1.5 py-0.5 rounded border border-[#E8E2CC]/80 dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[10px] focus:outline-none focus:border-[#7A6A22]"
                            />
                          ) : (
                            <span className="text-[#5C4E0E] dark:text-slate-300 truncate">
                              {item.tolokUkur[k] || '-'}
                            </span>
                          )}
                        </div>
                      ))}
                    </div>
                  </td>

                  {/* 5. Deskripsi / Batasan KPI (Wrap Text + Auto/Resizable Width) */}
                  <td
                    style={{
                      width: effectiveColWidths.deskripsi,
                      minWidth: effectiveColWidths.deskripsi,
                      maxWidth: effectiveColWidths.deskripsi,
                    }}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 align-top whitespace-pre-wrap break-words"
                  >
                    {canEditPlan ? (
                      <textarea
                        rows={estimateWrappedRows(item.deskripsi, effectiveColWidths.deskripsi, 3)}
                        value={item.deskripsi}
                        onChange={(e) =>
                          handleUpdatePlanItem(item.id, { deskripsi: e.target.value })
                        }
                        placeholder="Deskripsi / batasan KPI..."
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words resize-y focus:outline-none focus:border-[#7A6A22]"
                      />
                    ) : (
                      <div className="px-1 py-0.5 text-[#5C4E0E] dark:text-slate-300 leading-relaxed whitespace-pre-wrap break-words">
                        {item.deskripsi || '-'}
                      </div>
                    )}
                  </td>

                  {/* 6. Sumber Data Telusur (Wrap Text + Auto/Resizable Width) */}
                  <td
                    style={{
                      width: effectiveColWidths.sumberData,
                      minWidth: effectiveColWidths.sumberData,
                      maxWidth: effectiveColWidths.sumberData,
                    }}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 align-top whitespace-pre-wrap break-words"
                  >
                    {canEditPlan ? (
                      <textarea
                        rows={estimateWrappedRows(item.sumberData, effectiveColWidths.sumberData, 3)}
                        value={item.sumberData}
                        onChange={(e) =>
                          handleUpdatePlanItem(item.id, { sumberData: e.target.value })
                        }
                        placeholder="Sumber data..."
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words resize-y focus:outline-none focus:border-[#7A6A22]"
                      />
                    ) : (
                      <div className="px-1 py-0.5 text-[#5C4E0E] dark:text-slate-300 leading-relaxed whitespace-pre-wrap break-words">
                        {item.sumberData || '-'}
                      </div>
                    )}
                  </td>

                  {/* 7. Formula Penghitungan Pencapaian (Wrap Text + Auto/Resizable Width) */}
                  <td
                    style={{
                      width: effectiveColWidths.formula,
                      minWidth: effectiveColWidths.formula,
                      maxWidth: effectiveColWidths.formula,
                    }}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 align-top whitespace-pre-wrap break-words"
                  >
                    {canEditPlan ? (
                      <textarea
                        rows={estimateWrappedRows(item.formula, effectiveColWidths.formula, 3)}
                        value={item.formula}
                        onChange={(e) =>
                          handleUpdatePlanItem(item.id, { formula: e.target.value })
                        }
                        placeholder="Formula pencapaian..."
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words resize-y focus:outline-none focus:border-[#7A6A22]"
                      />
                    ) : (
                      <div className="px-1 py-0.5 text-[#5C4E0E] dark:text-slate-300 leading-relaxed whitespace-pre-wrap break-words">
                        {item.formula || '-'}
                      </div>
                    )}
                  </td>

                  {/* 8. BOBOT (A) — Input once at Plan stage, strictly locked after Super Admin approval */}
                  <td className="border-b border-r border-[#C9BE98] dark:border-slate-700 p-1.5 text-right font-mono-num">
                    {canEditPlan ? (
                      <div className="inline-flex items-center gap-0.5">
                        <input
                          type="number"
                          step={0.5}
                          min={0}
                          max={100}
                          value={item.bobotPct || ''}
                          onChange={(e) =>
                            handleUpdatePlanItem(item.id, {
                              bobotPct: Number(e.target.value),
                            })
                          }
                          className="w-14 px-1.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white text-[11px] focus:outline-none focus:border-[#7A6A22]"
                        />
                        <span className="font-bold text-[#7A6A22] dark:text-slate-400">%</span>
                      </div>
                    ) : (
                      <div
                        title="Bobot (A) dikunci setelah Rencana KPI disetujui Super Admin"
                        className="px-1 py-1 font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap"
                      >
                        {item.bobotPct.toLocaleString('id-ID', { maximumFractionDigits: 2 })}%
                      </div>
                    )}
                  </td>

                  {/* 9. Tolok Ukur (C: 1..5) */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 text-center bg-[#FDF9EC]/35 dark:bg-indigo-950/10">
                    {canEditMonthly ? (
                      <select
                        value={entry.tolokUkurScore ?? ''}
                        onChange={(e) => {
                          const v = e.target.value ? Number(e.target.value) : null;
                          handleUpdateMonthlyEntry(item.id, { tolokUkurScore: v });
                        }}
                        aria-label={`Skor Tolok Ukur baris ${index + 1}`}
                        className="w-full px-1.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-center font-mono-num font-bold text-[#5C4E0E] dark:text-white text-xs focus:outline-none focus:border-[#7A6A22] cursor-pointer"
                      >
                        <option value="">-</option>
                        {[5, 4, 3, 2, 1].map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <span className="inline-flex items-center justify-center min-w-[26px] h-6 px-1.5 rounded-lg bg-[#FAF5E4] dark:bg-slate-800 font-mono-num font-bold text-[#5C4E0E] dark:text-slate-100">
                        {entry.tolokUkurScore ?? '-'}
                      </span>
                    )}
                  </td>

                  {/* 10. A X C — STRICTLY AUTO-CALCULATED & READ-ONLY */}
                  <td
                    title={`Otomatis (Read-Only): ${item.bobotPct}% × ${entry.tolokUkurScore ?? 0} = ${axc.toFixed(3)}`}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold bg-[#FAF5E4]/60 dark:bg-slate-800/50 text-[#5C4E0E] dark:text-amber-300 select-none"
                  >
                    {entry.tolokUkurScore ? axc.toFixed(2) : '-'}
                  </td>

                  {/* 11. Total Pencapaian (auto comma without decimals for non-%) */}
                  <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 text-right bg-[#FDF9EC]/35 dark:bg-indigo-950/10">
                    {canEditMonthly ? (
                      item.targetUnit === '%' ? (
                        <input
                          type="number"
                          step="any"
                          value={entry.totalPencapaian ?? ''}
                          onChange={(e) => {
                            const raw = e.target.value;
                            handleUpdateMonthlyEntry(item.id, {
                              totalPencapaian: raw === '' ? null : Number(raw),
                            });
                          }}
                          placeholder="0"
                          className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-white text-[11px] focus:outline-none focus:border-[#7A6A22]"
                        />
                      ) : (
                        <input
                          type="text"
                          inputMode="numeric"
                          value={
                            entry.totalPencapaian !== null && entry.totalPencapaian !== undefined
                              ? formatCommaInt(entry.totalPencapaian)
                              : ''
                          }
                          onChange={(e) => {
                            const raw = e.target.value.trim();
                            handleUpdateMonthlyEntry(item.id, {
                              totalPencapaian: raw === '' ? null : parseCommaIntInput(raw),
                            });
                          }}
                          placeholder="0"
                          className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-right font-mono-num font-semibold text-[#5C4E0E] dark:text-white text-[11px] focus:outline-none focus:border-[#7A6A22]"
                        />
                      )
                    ) : (
                      <div className="px-1 py-1 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
                        {formatAchievementDisplay(entry.totalPencapaian, item.targetUnit)}
                      </div>
                    )}
                  </td>

                  {/* 12. Acv% — AUTO-CALCULATED */}
                  <td
                    className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold bg-[#FAF5E4]/40 dark:bg-slate-800/40 whitespace-nowrap ${
                      acvPct === null
                        ? 'text-slate-400'
                        : acvPct >= 100
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : acvPct >= 90
                            ? 'text-amber-700 dark:text-amber-400'
                            : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {acvPct !== null ? `${acvPct.toFixed(1)}%` : '-'}
                  </td>

                  {/* 13. Kendala (Wrap Text + Auto/Resizable Width) */}
                  <td
                    style={{
                      width: effectiveColWidths.kendala,
                      minWidth: effectiveColWidths.kendala,
                      maxWidth: effectiveColWidths.kendala,
                    }}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 bg-[#FDF9EC]/35 dark:bg-indigo-950/10 align-top whitespace-pre-wrap break-words"
                  >
                    {canEditMonthly ? (
                      <textarea
                        rows={estimateWrappedRows(entry.kendala, effectiveColWidths.kendala, 2)}
                        value={entry.kendala}
                        onChange={(e) =>
                          handleUpdateMonthlyEntry(item.id, { kendala: e.target.value })
                        }
                        placeholder="Kendala bulan ini..."
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words resize-y focus:outline-none focus:border-[#7A6A22]"
                      />
                    ) : (
                      <div className="px-1 py-0.5 text-[#5C4E0E] dark:text-slate-300 leading-relaxed whitespace-pre-wrap break-words">
                        {entry.kendala || '-'}
                      </div>
                    )}
                  </td>

                  {/* 14. Solusi (Wrap Text + Auto/Resizable Width) */}
                  <td
                    style={{
                      width: effectiveColWidths.solusi,
                      minWidth: effectiveColWidths.solusi,
                      maxWidth: effectiveColWidths.solusi,
                    }}
                    className="border-b border-r border-[#E8E2CC] dark:border-slate-800 p-1.5 bg-[#FDF9EC]/35 dark:bg-indigo-950/10 align-top whitespace-pre-wrap break-words"
                  >
                    {canEditMonthly ? (
                      <textarea
                        rows={estimateWrappedRows(entry.solusi, effectiveColWidths.solusi, 2)}
                        value={entry.solusi}
                        onChange={(e) =>
                          handleUpdateMonthlyEntry(item.id, { solusi: e.target.value })
                        }
                        placeholder="Rencana solusi..."
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words resize-y focus:outline-none focus:border-[#7A6A22]"
                      />
                    ) : (
                      <div className="px-1 py-0.5 text-[#5C4E0E] dark:text-slate-300 leading-relaxed whitespace-pre-wrap break-words">
                        {entry.solusi || '-'}
                      </div>
                    )}
                  </td>

                  {/* Delete Action (only when Plan unlocked) */}
                  {canEditPlan && (
                    <td className="border-b border-[#E8E2CC] dark:border-slate-800 p-1.5 text-center">
                      <button
                        type="button"
                        onClick={() => handleDeleteRow(item.id)}
                        title="Hapus baris KPI"
                        className="p-1.5 rounded-lg text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  )}
                </tr>
                );
              })}

              {computedSummary.rows.length === 0 && (
                <tr>
                  <td
                    colSpan={canEditPlan ? 16 : 15}
                    className="px-4 py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                  >
                    Belum ada Program Kerja KPI untuk{' '}
                    <strong className="text-[#5C4E0E] dark:text-white">
                      {activeEmployeeMeta.fullName}
                    </strong>{' '}
                    tahun {selectedYear}.
                    {canEditPlan && ' Klik "+ Tambah Baris" untuk mulai menyusun Rencana KPI.'}
                  </td>
                </tr>
              )}
            </tbody>

            {/* Footer Total Row */}
            {computedSummary.rows.length > 0 && (
              <tfoot>
                <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 font-bold text-[#5C4E0E] dark:text-white">
                  <td
                    colSpan={4}
                    className="sticky left-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right uppercase tracking-wide shadow-[3px_0_6px_-2px_rgba(0,0,0,0.14)]"
                  >
                    TOTAL
                  </td>
                  <td
                    colSpan={4}
                    className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5"
                  />
                  <td
                    className={`border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num whitespace-nowrap ${
                      computedSummary.isWeightExceeded
                        ? 'text-rose-600 dark:text-rose-400'
                        : 'text-[#5C4E0E] dark:text-white'
                    }`}
                  >
                    {computedSummary.totalBobotPct.toLocaleString('id-ID', {
                      maximumFractionDigits: 2,
                    })}
                    %
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-center font-mono-num">
                    -
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num text-[#5C4E0E] dark:text-amber-300">
                    {computedSummary.totalAxC.toFixed(2)}
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                    -
                  </td>
                  <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                    {computedSummary.avgAcvPct !== null
                      ? `${computedSummary.avgAcvPct.toFixed(1)}%`
                      : '-'}
                  </td>
                  <td
                    colSpan={canEditPlan ? 3 : 2}
                    className="border-t border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-left"
                  >
                    <span
                      className={`inline-flex items-center px-2 py-0.5 rounded-full border text-[10px] font-bold ${computedSummary.category.badgeClass}`}
                    >
                      Kategori: {computedSummary.category.label}
                    </span>
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* Bottom Notes & Approval / Signature Block */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
        {/* Catatan Ketentuan KPI */}
        <div className="lg:col-span-5 bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-2">
          <div className="text-xs font-bold uppercase tracking-wide text-[#5C4E0E] dark:text-white">
            Catatan KPI
          </div>
          <ul className="space-y-1 text-xs text-[#5C4E0E] dark:text-slate-300 list-disc pl-4">
            <li>Maksimal KPI adalah 12 program kerja</li>
            <li>Maksimal bobot KPI adalah 100%</li>
            <li>
              Bobot (A) diisi satu kali pada tahap Rencana KPI dan terkunci setelah disetujui Super
              Admin
            </li>
            <li>
              Kolom A × C terhitung otomatis (Read-Only); periode pencapaian bulanan terkunci
              otomatis setelah batas waktu ({monthlyLockInfo.deadlineISO})
            </li>
          </ul>
          {activeSheet.revisionNote && (
            <div className="mt-2 p-2.5 rounded-xl bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-800 text-xs text-amber-900 dark:text-amber-200 flex items-start gap-2">
              <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
              <div>
                <div className="font-bold">Catatan Revisi / Buka Kunci Rencana:</div>
                <div>{activeSheet.revisionNote}</div>
              </div>
            </div>
          )}
          {monthlyLockInfo.reason && (
            <div className="mt-2 p-2.5 rounded-xl bg-indigo-50 dark:bg-indigo-950/40 border border-indigo-200 dark:border-indigo-800 text-xs text-indigo-900 dark:text-indigo-200 flex items-start gap-2">
              <Unlock className="w-4 h-4 shrink-0 mt-0.5" />
              <div>
                <div className="font-bold">
                  Buka Kunci {periodLabel} ({activeMonthlyRecord?.manualUnlockedBy}):
                </div>
                <div>{monthlyLockInfo.reason}</div>
              </div>
            </div>
          )}
        </div>

        {/* Blok Tanda Tangan / Approval (Perencanaan, Penilaian/Approval, Tanggal) */}
        <div className="lg:col-span-7 bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 h-full">
            {/* Perencanaan */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 flex flex-col justify-between gap-2">
              <div className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Perencanaan
              </div>
              <div className="space-y-0.5">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  {activeEmployeeMeta.fullName}
                </div>
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  {activeEmployeeMeta.jobTitle || activeEmployeeMeta.roleLabel}
                </div>
              </div>
              <div className="pt-2 border-t border-[#E8E2CC] dark:border-slate-800 text-[11px] font-mono-num text-[#5C4E0E] dark:text-slate-300">
                Tgl : {formatShortDateTime(activeSheet.submittedAtISO || activeSheet.updatedAtISO)}
              </div>
            </div>

            {/* Penilaian / Approval */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 flex flex-col justify-between gap-2">
              <div className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Penilaian / Approval
              </div>
              <div className="space-y-1">
                <div className="inline-flex items-center gap-1 text-xs font-bold text-[#5C4E0E] dark:text-white">
                  {activeSheet.approvalStatus === 'approved' && (
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
                  )}
                  <span>{activeSheet.approvedBy || 'Super Admin'}</span>
                </div>
                <div>
                  <span
                    className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-bold ${approvalBadge.className}`}
                  >
                    {approvalBadge.label}
                  </span>
                </div>
              </div>
              <div className="pt-2 border-t border-[#E8E2CC] dark:border-slate-800 text-[11px] font-mono-num text-[#5C4E0E] dark:text-slate-300">
                Tgl : {formatShortDateTime(activeSheet.approvedAtISO)}
              </div>
            </div>

            {/* Tanggal & Status Periode Bulanan */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 flex flex-col justify-between gap-2">
              <div className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Periode {periodLabel}
              </div>
              <div className="space-y-0.5 text-xs">
                <div className="font-bold text-[#5C4E0E] dark:text-white">
                  {monthlyLockInfo.label}
                </div>
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                  Batas: {monthlyLockInfo.deadlineISO}
                </div>
              </div>
              <div className="pt-2 border-t border-[#E8E2CC] dark:border-slate-800 text-[11px] font-mono-num text-[#5C4E0E] dark:text-slate-300">
                Tgl : {formatShortDateTime(activeMonthlyRecord?.updatedAtISO)}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Super Admin Modal: Revision Note / Unlock Reason */}
      {adminModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-md p-5 space-y-4 shadow-xl">
            <div className="flex items-center justify-between gap-2">
              <h3 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                {adminModal.mode === 'revision'
                  ? 'Kembalikan Rencana KPI untuk Revisi'
                  : adminModal.mode === 'unlock_plan'
                    ? 'Buka Kunci Rencana KPI'
                    : `Buka Kunci Periode ${periodLabel}`}
              </h3>
              <button
                type="button"
                onClick={() => setAdminModal(null)}
                className="p-1 rounded-lg hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
              >
                <X className="w-4 h-4 text-[#7A6A22] dark:text-slate-400" />
              </button>
            </div>

            <div>
              <label className="block text-xs font-bold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                Alasan / Catatan Super Admin
              </label>
              <textarea
                rows={3}
                value={adminModal.reason}
                onChange={(e) => setAdminModal({ ...adminModal, reason: e.target.value })}
                placeholder="Tuliskan alasan buka kunci atau catatan revisi..."
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white focus:outline-none focus:border-[#7A6A22]"
              />
            </div>

            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setAdminModal(null)}
                className="px-3.5 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleConfirmAdminModal}
                className="px-4 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold cursor-pointer"
              >
                Konfirmasi
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
