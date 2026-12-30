import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertCircle,
  CalendarRange,
  Check,
  CheckCircle2,
  Clock,
  Download,
  Edit3,
  ExternalLink,
  FileBarChart2,
  FileText,
  Filter,
  Image as ImageIcon,
  Palette,
  Play,
  Plus,
  RotateCcw,
  Search,
  Send,
  ShieldCheck,
  Trash2,
  Upload,
  Wrench,
  X,
  XCircle,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  DESIGN_MANAGEMENT_UPDATED_EVENT,
  DesignApprovalStatus,
  DesignManagementStoreData,
  DesignRequestRecord,
  DesignRequestStatus,
  DesignUrgency,
  addDaysToISO,
  calcDesignSlaMetrics,
  hydrateDesignManagementFromApi,
  isDesignSpvApprover,
  readDesignManagementStore,
  writeDesignManagementStore,
} from '../../utils/designManagementStorage';
import { getTodayISO } from '../../utils/currentDate';
import { formatDateID } from '../../utils/formatters';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { ExcelColumnFilter, type ExcelFilterOption } from '../common/ExcelFilterPopover';
import { ExcelHeaderFilter, type ExcelSortState } from '../common/ExcelHeaderFilter';

export type DesignViewMode = 'proposal' | 'schedule' | 'report';

interface DesignManagementViewProps {
  mode: DesignViewMode;
}

const URGENCY_OPTIONS: DesignUrgency[] = [
  'Very Urgent (1-2 Hari)',
  'Urgent (Max 3 Hari)',
  'Not Urgent (>3 Hari)',
];

const STATUS_OPTIONS: DesignRequestStatus[] = ['Pending', 'Progress', 'Done'];
const APPROVAL_OPTIONS: DesignApprovalStatus[] = [
  'Waiting SPV Approval',
  'Approved',
  'Rejected',
];

function getApprovalBadgeClass(approval?: DesignApprovalStatus): string {
  if (approval === 'Approved') {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (approval === 'Rejected') {
    return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800';
  }
  return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800';
}

function getApprovalLabel(approval?: DesignApprovalStatus): string {
  if (approval === 'Approved') return 'Approved SPV';
  if (approval === 'Rejected') return 'Ditolak SPV';
  return 'Menunggu Approval SPV';
}

const JOB_PRESETS = [
  '[LAWANG AGUNG] Desain Uk FEED 3:4',
  '[LAWANG AGUNG] Desain Uk STORY 9:16',
  '[MULTAZAM] Desain Uk FEED 3:4',
  '[MULTAZAM] Desain Uk STORY 9:16',
  'Banner Horizontal',
  'Banner Vertical',
  'Poster A2',
  'Brosur DL',
  'POP / Price Tag',
];

const URGENCY_RANK: Record<DesignUrgency, number> = {
  'Very Urgent (1-2 Hari)': 0,
  'Urgent (Max 3 Hari)': 1,
  'Not Urgent (>3 Hari)': 2,
};

const MAX_RAW_JPEG_BYTES = 5 * 1024 * 1024; // 5 MB raw limit
const MAX_COMPRESSED_JPEG_BYTES = 160 * 1024; // ~160 KB stored limit

async function compressJpegFileToDataUrl(file: File): Promise<string> {
  const isJpeg =
    file.type === 'image/jpeg' || /\.(jpe?g)$/i.test(file.name);
  if (!isJpeg) {
    throw new Error('Format file harus JPEG (.jpg / .jpeg).');
  }
  if (file.size > MAX_RAW_JPEG_BYTES) {
    throw new Error('Ukuran file mentah maksimal 5 MB.');
  }

  const objectUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Gagal membaca gambar JPEG.'));
      el.src = objectUrl;
    });

    const maxDim = 960;
    let width = img.naturalWidth || img.width;
    let height = img.naturalHeight || img.height;
    if (width > maxDim || height > maxDim) {
      if (width >= height) {
        height = Math.round((height * maxDim) / width);
        width = maxDim;
      } else {
        width = Math.round((width * maxDim) / height);
        height = maxDim;
      }
    }

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, width);
    canvas.height = Math.max(1, height);
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas tidak tersedia.');
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

    for (const quality of [0.72, 0.55, 0.4]) {
      const dataUrl = canvas.toDataURL('image/jpeg', quality);
      const approxBytes = Math.ceil((dataUrl.length - 'data:image/jpeg;base64,'.length) * 0.75);
      if (approxBytes <= MAX_COMPRESSED_JPEG_BYTES) {
        return dataUrl;
      }
    }
    throw new Error('Ukuran gambar setelah kompresi masih melebihi batas 160 KB.');
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

function parseFlexibleDateISO(raw: unknown): string {
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 25000) {
    const epoch = Date.UTC(1899, 11, 30) + Math.round(raw) * 86_400_000;
    return new Date(epoch).toISOString().slice(0, 10);
  }
  const s = String(raw ?? '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const months: Record<string, string> = {
    jan: '01', januari: '01', january: '01',
    feb: '02', februari: '02', february: '02',
    mar: '03', maret: '03', march: '03',
    apr: '04', april: '04',
    mei: '05', may: '05',
    jun: '06', juni: '06', june: '06',
    jul: '07', juli: '07', july: '07',
    agu: '08', agustus: '08', aug: '08', august: '08',
    sep: '09', september: '09', sept: '09',
    okt: '10', oktober: '10', oct: '10', october: '10',
    nov: '11', november: '11',
    des: '12', desember: '12', dec: '12', december: '12',
  };
  const m = s.match(/^(\d{1,2})\s+([A-Za-z]+)(?:\s+(\d{4}))?$/);
  if (m) {
    const day = m[1].padStart(2, '0');
    const mon = months[m[2].toLowerCase()];
    const yr = m[3] || getTodayISO().slice(0, 4);
    if (mon) return `${yr}-${mon}-${day}`;
  }
  return '';
}

function getStatusBadgeClass(status: DesignRequestStatus): string {
  if (status === 'Done') {
    return 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800';
  }
  if (status === 'Progress') {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800';
  }
  return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800';
}

function getUrgencyBadgeClass(urgency: DesignUrgency): string {
  if (urgency === 'Very Urgent (1-2 Hari)') {
    return 'bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/50 dark:text-rose-300 dark:border-rose-800';
  }
  if (urgency === 'Urgent (Max 3 Hari)') {
    return 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800';
  }
  return 'bg-sky-50 text-sky-700 border-sky-200 dark:bg-sky-950/50 dark:text-sky-300 dark:border-sky-800';
}

export const DesignManagementView: React.FC<DesignManagementViewProps> = ({ mode }) => {
  const { currentUser, pushToast } = useRetailStore();
  const [store, setStore] = useState<DesignManagementStoreData>(() => readDesignManagementStore());

  const canEdit = Boolean(
    currentUser?.permissions.accessMode !== 'view_only' &&
      (currentUser?.permissions.canEditMaster ||
        currentUser?.permissions.canImport ||
        currentUser?.permissions.canManageUsers ||
        Object.values(currentUser?.permissions.menuActions ?? {}).some((a) => a?.edit))
  );
  const canApproveSpv = useMemo(() => isDesignSpvApprover(currentUser), [currentUser]);

  // Proposal form state (matches April & Nov-Des 2026 Google Sheet)
  const todayISO = useMemo(() => getTodayISO(), []);
  const loggedInUserName = useMemo(
    () => (currentUser?.fullName || currentUser?.username || '').trim(),
    [currentUser]
  );
  const [editingId, setEditingId] = useState<string | null>(null);
  const [requestDateISO, setRequestDateISO] = useState<string>(todayISO);
  const [urgency, setUrgency] = useState<DesignUrgency>('Urgent (Max 3 Hari)');
  const [job, setJob] = useState<string>('');
  const [assignee, setAssignee] = useState<string>(loggedInUserName);
  const [brief, setBrief] = useState<string>('');
  const [deadlineISO, setDeadlineISO] = useState<string>(() => addDaysToISO(todayISO, 3));
  const [assetLink, setAssetLink] = useState<string>('');
  const [pic, setPic] = useState<string>('');
  const [targetAccISO, setTargetAccISO] = useState<string>(() => addDaysToISO(todayISO, 3));

  // Filter & table state
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [statusFilter, setStatusFilter] = useState<string[]>([]);
  const [urgencyFilter, setUrgencyFilter] = useState<string[]>([]);
  const [picFilter, setPicFilter] = useState<string[]>([]);
  const [assigneeFilter, setAssigneeFilter] = useState<string[]>([]);
  const [approvalFilter, setApprovalFilter] = useState<string[]>([]);
  const [monthFilter, setMonthFilter] = useState<string[]>([]);
  const [excelSort, setExcelSort] = useState<ExcelSortState>(null);
  const [colFilters, setColFilters] = useState<Record<string, string[]>>({});
  const [colWidths, setColWidths] = useState<Record<string, number>>(() => {
    try {
      const raw = localStorage.getItem('mdmkt_design_col_widths_v1');
      return raw ? (JSON.parse(raw) as Record<string, number>) : {};
    } catch {
      return {};
    }
  });
  const fileInputRef = useRef<HTMLInputElement>(null);

  const startResizeCol = (colKey: string, e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    const th = e.currentTarget.parentElement;
    const startX = e.clientX;
    const startWidth = colWidths[colKey] ?? (th ? th.getBoundingClientRect().width : 120);

    const onMouseMove = (ev: MouseEvent) => {
      const nextWidth = Math.max(60, Math.min(900, Math.round(startWidth + (ev.clientX - startX))));
      setColWidths((prev) => {
        const updated = { ...prev, [colKey]: nextWidth };
        try {
          localStorage.setItem('mdmkt_design_col_widths_v1', JSON.stringify(updated));
        } catch {
          // Ignore storage quota errors
        }
        return updated;
      });
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
      document.body.style.cursor = '';
      document.body.style.userSelect = '';
    };

    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const renderResizeHandle = (colKey: string) => (
    <div
      role="separator"
      aria-orientation="vertical"
      title="Geser untuk ubah lebar kolom"
      onMouseDown={(e) => startResizeCol(colKey, e)}
      onClick={(e) => e.stopPropagation()}
      className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#F9A602]/80 active:bg-[#F9A602] transition-colors z-10"
    />
  );

  const getColStyle = (colKey: string, defaultMinPx?: number): React.CSSProperties => {
    const w = colWidths[colKey];
    if (w) return { width: `${w}px`, minWidth: `${w}px`, maxWidth: `${w}px` };
    if (defaultMinPx) return { minWidth: `${defaultMinPx}px` };
    return {};
  };

  // Designer Work Update Modal (for Design Schedule actions)
  const [workModalRec, setWorkModalRec] = useState<DesignRequestRecord | null>(null);
  const [workPic, setWorkPic] = useState('');
  const [workStatus, setWorkStatus] = useState<DesignRequestStatus>('Progress');
  const [workFinalLink, setWorkFinalLink] = useState('');
  const [workActualAcc, setWorkActualAcc] = useState('');
  const [workNote, setWorkNote] = useState('');
  const [workReleaseJpegDataUrl, setWorkReleaseJpegDataUrl] = useState('');
  const [workReleaseJpegName, setWorkReleaseJpegName] = useState('');
  const [previewJpeg, setPreviewJpeg] = useState<{ url: string; title: string } | null>(null);

  // SPV Rejection Modal
  const [rejectTargetRec, setRejectTargetRec] = useState<DesignRequestRecord | null>(null);
  const [rejectReason, setRejectReason] = useState('');

  useEffect(() => {
    if (!editingId && loggedInUserName) {
      setAssignee(loggedInUserName);
    }
  }, [loggedInUserName, editingId]);

  useEffect(() => {
    void hydrateDesignManagementFromApi().then((data) => setStore(data));
    const onUpdated = () => setStore(readDesignManagementStore());
    window.addEventListener(DESIGN_MANAGEMENT_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(DESIGN_MANAGEMENT_UPDATED_EVENT, onUpdated);
  }, []);

  const persistRequests = (nextRequests: DesignRequestRecord[]) => {
    const nextStore: DesignManagementStoreData = { requests: nextRequests };
    setStore(nextStore);
    writeDesignManagementStore(nextStore, true);
  };

  const resetForm = () => {
    setEditingId(null);
    setRequestDateISO(todayISO);
    setUrgency('Urgent (Max 3 Hari)');
    setJob('');
    setAssignee(loggedInUserName);
    setBrief('');
    const defDeadline = addDaysToISO(todayISO, 3);
    setDeadlineISO(defDeadline);
    setTargetAccISO(defDeadline);
    setAssetLink('');
    setPic('');
  };

  const handleRequestDateChange = (val: string) => {
    setRequestDateISO(val);
    if (!editingId && val) {
      const days =
        urgency === 'Very Urgent (1-2 Hari)' ? 2 : urgency === 'Urgent (Max 3 Hari)' ? 3 : 5;
      const nextDeadline = addDaysToISO(val, days);
      setDeadlineISO(nextDeadline);
      setTargetAccISO(nextDeadline);
    }
  };

  const handleUrgencyChange = (val: DesignUrgency) => {
    setUrgency(val);
    if (!editingId && requestDateISO) {
      const days = val === 'Very Urgent (1-2 Hari)' ? 2 : val === 'Urgent (Max 3 Hari)' ? 3 : 5;
      const nextDeadline = addDaysToISO(requestDateISO, days);
      setDeadlineISO(nextDeadline);
      setTargetAccISO(nextDeadline);
    }
  };

  const handleSubmitProposal = (e: React.FormEvent) => {
    e.preventDefault();
    if (!canEdit) {
      pushToast('Akun Anda hanya memiliki akses lihat (View Only).', 'warning');
      return;
    }
    const resolvedAssignee = editingId
      ? assignee.trim() || loggedInUserName
      : loggedInUserName || assignee.trim();
    if (!job.trim() || !brief.trim() || !resolvedAssignee) {
      pushToast('Mohon lengkapi Job, Asignee, dan Brief desain.', 'warning');
      return;
    }
    const nowISO = new Date().toISOString();
    if (editingId) {
      const updated = store.requests.map((r) =>
        r.id === editingId
          ? {
              ...r,
              requestDateISO: requestDateISO || todayISO,
              urgency,
              job: job.trim(),
              assignee: resolvedAssignee,
              brief: brief.trim(),
              deadlineISO: deadlineISO || addDaysToISO(requestDateISO || todayISO, 3),
              assetLink: assetLink.trim(),
              pic: pic.trim(),
              targetAccISO: targetAccISO || deadlineISO || addDaysToISO(requestDateISO || todayISO, 3),
              updatedAtISO: nowISO,
            }
          : r
      );
      persistRequests(updated);
      pushToast('Pengajuan desain berhasil diperbarui.', 'success');
      resetForm();
      return;
    }

    const maxNo = store.requests.reduce((m, r) => Math.max(m, r.no || 0), 0);
    const newRec: DesignRequestRecord = {
      id: `dsn-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      no: maxNo + 1,
      requestDateISO: requestDateISO || todayISO,
      urgency,
      job: job.trim(),
      assignee: resolvedAssignee,
      brief: brief.trim(),
      deadlineISO: deadlineISO || addDaysToISO(requestDateISO || todayISO, 3),
      assetLink: assetLink.trim(),
      finalProductLink: '',
      pic: pic.trim(),
      status: 'Pending',
      approvalStatus: 'Waiting SPV Approval',
      targetAccISO: targetAccISO || deadlineISO || addDaysToISO(requestDateISO || todayISO, 3),
      actualAccISO: '',
      createdAtISO: nowISO,
      updatedAtISO: nowISO,
    };
    persistRequests([newRec, ...store.requests]);
    pushToast(
      'Proposal pengajuan desain tersimpan & otomatis diteruskan untuk approval SPV Marketing.',
      'success'
    );
    resetForm();
  };

  const handleEditProposal = (rec: DesignRequestRecord) => {
    setEditingId(rec.id);
    setRequestDateISO(rec.requestDateISO);
    setUrgency(rec.urgency);
    setJob(rec.job);
    setAssignee(rec.assignee);
    setBrief(rec.brief);
    setDeadlineISO(rec.deadlineISO);
    setAssetLink(rec.assetLink);
    setPic(rec.pic);
    setTargetAccISO(rec.targetAccISO || rec.deadlineISO);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDeleteProposal = (id: string) => {
    if (!canEdit) return;
    persistRequests(store.requests.filter((r) => r.id !== id));
    pushToast('Data request desain dihapus.', 'info');
  };

  const handleInlineUpdate = (
    id: string,
    patch: Partial<
      Pick<
        DesignRequestRecord,
        | 'pic'
        | 'status'
        | 'finalProductLink'
        | 'releaseJpegDataUrl'
        | 'releaseJpegName'
        | 'actualAccISO'
        | 'targetAccISO'
        | 'designerNote'
      >
    >
  ) => {
    if (!canEdit) {
      pushToast('Akun Anda hanya memiliki akses lihat (View Only).', 'warning');
      return;
    }
    const nowISO = new Date().toISOString();
    const updated = store.requests.map((r) => {
      if (r.id !== id) return r;
      const next: DesignRequestRecord = { ...r, ...patch, updatedAtISO: nowISO };
      if (patch.status === 'Done' && !next.actualAccISO) {
        next.actualAccISO = getTodayISO();
      }
      if (patch.status && patch.status !== 'Done' && patch.actualAccISO === undefined) {
        next.actualAccISO = '';
      }
      return next;
    });
    persistRequests(updated);
  };

  const handleSpvApprove = (rec: DesignRequestRecord) => {
    if (!canApproveSpv) {
      pushToast('Hanya SPV Marketing / Manager yang dapat melakukan approval.', 'warning');
      return;
    }
    const nowISO = new Date().toISOString();
    const approverName = currentUser?.fullName || currentUser?.username || 'SPV Marketing';
    const updated = store.requests.map((r) =>
      r.id === rec.id
        ? {
            ...r,
            approvalStatus: 'Approved' as const,
            spvApprovedBy: approverName,
            spvApprovedAtISO: nowISO,
            spvRejectionReason: undefined,
            updatedAtISO: nowISO,
          }
        : r
    );
    persistRequests(updated);
    pushToast(
      `Pengajuan "${rec.job}" di-approve SPV dan otomatis masuk ke daftar Design Schedule.`,
      'success'
    );
  };

  const handleSpvRejectSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!rejectTargetRec || !canApproveSpv) return;
    const nowISO = new Date().toISOString();
    const approverName = currentUser?.fullName || currentUser?.username || 'SPV Marketing';
    const updated = store.requests.map((r) =>
      r.id === rejectTargetRec.id
        ? {
            ...r,
            approvalStatus: 'Rejected' as const,
            spvApprovedBy: approverName,
            spvApprovedAtISO: nowISO,
            spvRejectionReason: rejectReason.trim() || 'Ditolak oleh SPV Marketing',
            updatedAtISO: nowISO,
          }
        : r
    );
    persistRequests(updated);
    pushToast(`Pengajuan "${rejectTargetRec.job}" ditolak SPV.`, 'info');
    setRejectTargetRec(null);
    setRejectReason('');
  };

  const openDesignerWorkModal = (
    rec: DesignRequestRecord,
    presetStatus?: DesignRequestStatus
  ) => {
    const nextSt = presetStatus ?? rec.status;
    setWorkModalRec(rec);
    setWorkPic(rec.pic || '');
    setWorkStatus(nextSt);
    setWorkFinalLink(rec.finalProductLink || '');
    setWorkActualAcc(
      nextSt === 'Done' ? rec.actualAccISO || getTodayISO() : rec.actualAccISO || ''
    );
    setWorkNote(rec.designerNote || '');
    setWorkReleaseJpegDataUrl(rec.releaseJpegDataUrl || '');
    setWorkReleaseJpegName(rec.releaseJpegName || '');
  };

  const handleUploadReleaseJpegInModal = async (file?: File | null) => {
    if (!file) return;
    try {
      const dataUrl = await compressJpegFileToDataUrl(file);
      setWorkReleaseJpegDataUrl(dataUrl);
      setWorkReleaseJpegName(file.name);
      pushToast(`Preview JPEG "${file.name}" siap disimpan.`, 'success');
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal memproses JPEG.', 'warning');
    }
  };

  const handleSaveDesignerWork = (e: React.FormEvent) => {
    e.preventDefault();
    if (!workModalRec) return;
    handleInlineUpdate(workModalRec.id, {
      pic: workPic.trim(),
      status: workStatus,
      finalProductLink: workFinalLink.trim(),
      releaseJpegDataUrl: workReleaseJpegDataUrl || undefined,
      releaseJpegName: workReleaseJpegName || undefined,
      actualAccISO: workStatus === 'Done' ? workActualAcc || getTodayISO() : '',
      designerNote: workNote.trim(),
    });
    pushToast(`Status pengerjaan "${workModalRec.job}" diperbarui ke ${workStatus}.`, 'success');
    setWorkModalRec(null);
  };

  // Import from Excel matching April / Nov-Des sheet layout
  const handleImportSheet = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      let headerIdx = -1;
      for (let i = 0; i < Math.min(rows.length, 10); i++) {
        const line = rows[i].map((c) => String(c).trim().toLowerCase());
        if (line.includes('job') && (line.includes('brief') || line.includes('asignee') || line.includes('date'))) {
          headerIdx = i;
          break;
        }
      }
      if (headerIdx === -1) {
        pushToast('Header kolom tidak dikenali (pastikan ada kolom Date, Job, Asignee, Brief).', 'warning');
        return;
      }
      const headers = rows[headerIdx].map((h) => String(h).trim().toLowerCase());
      const col = (names: string[]) => headers.findIndex((h) => names.some((n) => h === n || h.includes(n)));

      const iNo = col(['no']);
      const iDate = col(['date', 'tanggal']);
      const iUrg = col(['urgensi', 'urgency']);
      const iJob = col(['job']);
      const iAsg = col(['asignee', 'assignee']);
      const iBrief = col(['brief']);
      const iDead = col(['deadline']);
      const iAsset = col(['asset link', 'asset']);
      const iFinal = col(['final product', 'final']);
      const iPic = col(['pic']);
      const iStatus = col(['status']);
      const iTargetAcc = col(['target acc']);
      const iActualAcc = col(['actual acc']);

      const nowISO = new Date().toISOString();
      let maxNo = store.requests.reduce((m, r) => Math.max(m, r.no || 0), 0);
      const imported: DesignRequestRecord[] = [];
      let lastDateISO = todayISO;

      for (let r = headerIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        const jobVal = iJob >= 0 ? String(row[iJob] ?? '').trim() : '';
        const briefVal = iBrief >= 0 ? String(row[iBrief] ?? '').trim() : '';
        if (!jobVal && !briefVal) continue;
        // Skip instruction sub-header row
        if (jobVal.toLowerCase().includes('jenis (brosur') || briefVal.toLowerCase().includes('tuliskan isi')) {
          continue;
        }

        const parsedDate = iDate >= 0 ? parseFlexibleDateISO(row[iDate]) : '';
        if (parsedDate) lastDateISO = parsedDate;
        const reqDate = parsedDate || lastDateISO;

        const rawUrg = iUrg >= 0 ? String(row[iUrg] ?? '').trim().toLowerCase() : '';
        const urgVal: DesignUrgency = rawUrg.includes('very')
          ? 'Very Urgent (1-2 Hari)'
          : rawUrg.includes('not')
            ? 'Not Urgent (>3 Hari)'
            : 'Urgent (Max 3 Hari)';

        const rawSt = iStatus >= 0 ? String(row[iStatus] ?? '').trim().toLowerCase() : '';
        const statusVal: DesignRequestStatus =
          rawSt === 'done' ? 'Done' : rawSt === 'progress' ? 'Progress' : 'Pending';

        const parsedDead = iDead >= 0 ? parseFlexibleDateISO(row[iDead]) : '';
        const parsedTgt = iTargetAcc >= 0 ? parseFlexibleDateISO(row[iTargetAcc]) : '';
        const parsedAct = iActualAcc >= 0 ? parseFlexibleDateISO(row[iActualAcc]) : '';
        const fallbackDeadline = parsedDead || parsedTgt || addDaysToISO(reqDate, 3);

        maxNo += 1;
        const rawNo = iNo >= 0 ? Number(row[iNo]) : NaN;
        imported.push({
          id: `dsn-${Date.now()}-${r}-${Math.random().toString(36).slice(2, 6)}`,
          no: Number.isFinite(rawNo) && rawNo > 0 ? rawNo : maxNo,
          requestDateISO: reqDate,
          urgency: urgVal,
          job: jobVal || '-',
          assignee: (iAsg >= 0 ? String(row[iAsg] ?? '').trim() : '') || '-',
          brief: briefVal || '-',
          deadlineISO: fallbackDeadline,
          assetLink: iAsset >= 0 ? String(row[iAsset] ?? '').trim() : '',
          finalProductLink: iFinal >= 0 ? String(row[iFinal] ?? '').trim() : '',
          pic: iPic >= 0 ? String(row[iPic] ?? '').trim() : '',
          status: statusVal,
          approvalStatus:
            statusVal === 'Done' || statusVal === 'Progress'
              ? ('Approved' as const)
              : ('Waiting SPV Approval' as const),
          targetAccISO: parsedTgt || fallbackDeadline,
          actualAccISO: parsedAct,
          createdAtISO: nowISO,
          updatedAtISO: nowISO,
        });
      }

      if (imported.length === 0) {
        pushToast('Tidak ada baris data valid ditemukan pada file Excel.', 'warning');
        return;
      }
      persistRequests([...imported, ...store.requests]);
      pushToast(`Berhasil mengimpor ${imported.length} request desain.`, 'success');
    } catch (err) {
      pushToast(err instanceof Error ? err.message : 'Gagal membaca file Excel.', 'warning');
    }
  };

  // Dynamic filter options
  const filterOptions = useMemo(() => {
    const picSet = new Set<string>();
    const asgSet = new Set<string>();
    const monthSet = new Set<string>();
    for (const r of store.requests) {
      if (r.pic) picSet.add(r.pic);
      if (r.assignee) asgSet.add(r.assignee);
      if (r.requestDateISO) monthSet.add(r.requestDateISO.slice(0, 7));
    }
    const toOpts = (arr: string[]): ExcelFilterOption[] =>
      arr.sort((a, b) => a.localeCompare(b, 'id')).map((v) => ({ value: v, label: v }));
    return {
      status: STATUS_OPTIONS.map((v) => ({ value: v, label: v })),
      approval: APPROVAL_OPTIONS.map((v) => ({ value: v, label: getApprovalLabel(v) })),
      urgency: URGENCY_OPTIONS.map((v) => ({ value: v, label: v })),
      pic: [{ value: '(Belum Ditentukan)', label: '(Belum Ditentukan)' }, ...toOpts([...picSet])],
      assignee: toOpts([...asgSet]),
      month: toOpts([...monthSet]).reverse(),
    };
  }, [store.requests]);

  // Filtered + sorted rows
  const filteredRequests = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const list = store.requests.filter((r) => {
      const effApproval: DesignApprovalStatus = r.approvalStatus ?? 'Waiting SPV Approval';
      if ((mode === 'schedule' || mode === 'report') && effApproval !== 'Approved') {
        return false;
      }
      if (approvalFilter.length > 0 && !approvalFilter.includes(effApproval)) return false;
      if (statusFilter.length > 0 && !statusFilter.includes(r.status)) return false;
      if (urgencyFilter.length > 0 && !urgencyFilter.includes(r.urgency)) return false;
      if (picFilter.length > 0) {
        const picVal = r.pic || '(Belum Ditentukan)';
        if (!picFilter.includes(picVal)) return false;
      }
      if (assigneeFilter.length > 0 && !assigneeFilter.includes(r.assignee)) return false;
      if (monthFilter.length > 0 && !monthFilter.includes(r.requestDateISO.slice(0, 7))) return false;

      for (const [colKey, vals] of Object.entries(colFilters)) {
        if (!vals || vals.length === 0) continue;
        const sla = calcDesignSlaMetrics(r);
        let cell = '';
        if (colKey === 'date') cell = r.requestDateISO;
        else if (colKey === 'job') cell = r.job;
        else if (colKey === 'assignee') cell = r.assignee;
        else if (colKey === 'urgency') cell = r.urgency;
        else if (colKey === 'deadline') cell = r.deadlineISO;
        else if (colKey === 'pic') cell = r.pic || '-';
        else if (colKey === 'status') cell = r.status;
        else if (colKey === 'timeliness') cell = sla.timeliness;
        if (!vals.includes(cell)) return false;
      }

      if (q) {
        const hit =
          r.job.toLowerCase().includes(q) ||
          r.brief.toLowerCase().includes(q) ||
          r.assignee.toLowerCase().includes(q) ||
          r.pic.toLowerCase().includes(q) ||
          String(r.no).includes(q);
        if (!hit) return false;
      }
      return true;
    });

    if (excelSort) {
      return [...list].sort((a, b) => {
        const dir = excelSort.dir === 'asc' ? 1 : -1;
        if (excelSort.col === 'no') return (a.no - b.no) * dir;
        if (excelSort.col === 'date') return a.requestDateISO.localeCompare(b.requestDateISO) * dir;
        if (excelSort.col === 'deadline') return a.deadlineISO.localeCompare(b.deadlineISO) * dir;
        if (excelSort.col === 'job') return a.job.localeCompare(b.job, 'id') * dir;
        if (excelSort.col === 'assignee') return a.assignee.localeCompare(b.assignee, 'id') * dir;
        if (excelSort.col === 'pic') return (a.pic || '').localeCompare(b.pic || '', 'id') * dir;
        if (excelSort.col === 'status') return a.status.localeCompare(b.status, 'id') * dir;
        if (excelSort.col === 'urgency') return (URGENCY_RANK[a.urgency] - URGENCY_RANK[b.urgency]) * dir;
        return 0;
      });
    }

    if (mode === 'schedule') {
      // Schedule: unfinished first, sorted by urgency then earliest deadline
      return [...list].sort((a, b) => {
        const aDone = a.status === 'Done' ? 1 : 0;
        const bDone = b.status === 'Done' ? 1 : 0;
        if (aDone !== bDone) return aDone - bDone;
        const urgDiff = URGENCY_RANK[a.urgency] - URGENCY_RANK[b.urgency];
        if (urgDiff !== 0) return urgDiff;
        return (a.deadlineISO || '9999-12-31').localeCompare(b.deadlineISO || '9999-12-31');
      });
    }

    return [...list].sort((a, b) => b.no - a.no);
  }, [
    store.requests,
    approvalFilter,
    statusFilter,
    urgencyFilter,
    picFilter,
    assigneeFilter,
    monthFilter,
    colFilters,
    searchQuery,
    excelSort,
    mode,
  ]);

  const waitingSpvCount = useMemo(
    () =>
      store.requests.filter(
        (r) => (r.approvalStatus ?? 'Waiting SPV Approval') === 'Waiting SPV Approval'
      ).length,
    [store.requests]
  );

  // Report KPI & PIC breakdown
  const reportSummary = useMemo(() => {
    const targetCount = filteredRequests.length;
    let doneCount = 0;
    let progressCount = 0;
    let pendingCount = 0;
    let onTimeCount = 0;
    let lateCount = 0;
    let totalDurationDays = 0;
    let durationSamples = 0;

    const byPic = new Map<
      string,
      {
        pic: string;
        target: number;
        done: number;
        open: number;
        onTime: number;
        late: number;
        sumDays: number;
        dayCount: number;
      }
    >();

    for (const r of filteredRequests) {
      const sla = calcDesignSlaMetrics(r);
      if (r.status === 'Done') doneCount++;
      else if (r.status === 'Progress') progressCount++;
      else pendingCount++;

      if (sla.timeliness === 'Tepat Waktu') onTimeCount++;
      else if (sla.timeliness === 'Terlambat') lateCount++;

      if (sla.durationDays !== null && sla.durationDays >= 0) {
        totalDurationDays += sla.durationDays;
        durationSamples++;
      }

      const picName = r.pic || '(Belum Ditentukan)';
      let entry = byPic.get(picName);
      if (!entry) {
        entry = {
          pic: picName,
          target: 0,
          done: 0,
          open: 0,
          onTime: 0,
          late: 0,
          sumDays: 0,
          dayCount: 0,
        };
        byPic.set(picName, entry);
      }
      entry.target++;
      if (r.status === 'Done') entry.done++;
      else entry.open++;
      if (sla.timeliness === 'Tepat Waktu') entry.onTime++;
      else if (sla.timeliness === 'Terlambat') entry.late++;
      if (sla.durationDays !== null && sla.durationDays >= 0) {
        entry.sumDays += sla.durationDays;
        entry.dayCount++;
      }
    }

    const completionPct = targetCount > 0 ? (doneCount / targetCount) * 100 : 0;
    const onTimePct = doneCount > 0 ? (onTimeCount / doneCount) * 100 : 0;
    const avgDurationDays = durationSamples > 0 ? totalDurationDays / durationSamples : 0;

    return {
      targetCount,
      doneCount,
      progressCount,
      pendingCount,
      onTimeCount,
      lateCount,
      completionPct,
      onTimePct,
      avgDurationDays,
      picRows: Array.from(byPic.values()).sort((a, b) => b.target - a.target),
    };
  }, [filteredRequests]);

  const handleExportExcel = () => {
    const rows = filteredRequests.map((r) => {
      const sla = calcDesignSlaMetrics(r);
      return {
        NO: r.no,
        Date: r.requestDateISO,
        Urgensi: r.urgency,
        Job: r.job,
        Asignee: r.assignee,
        Brief: r.brief,
        Deadline: r.deadlineISO,
        'Asset Link': r.assetLink,
        'Final Product Link': r.finalProductLink,
        PIC: r.pic,
        Status: r.status,
        'Target ACC': r.targetAccISO || r.deadlineISO,
        'Actual ACC': r.actualAccISO,
        'Durasi (Hari)': sla.durationDays ?? '',
        'Ketepatan Waktu': sla.timeliness,
      };
    });
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Design Marketing');
    XLSX.writeFile(wb, `Design_Marketing_${mode}_${getTodayISO()}.xlsx`);
  };

  const hasAnyFilter =
    approvalFilter.length > 0 ||
    statusFilter.length > 0 ||
    urgencyFilter.length > 0 ||
    picFilter.length > 0 ||
    assigneeFilter.length > 0 ||
    monthFilter.length > 0 ||
    Object.keys(colFilters).length > 0 ||
    searchQuery.trim() !== '';

  const resetAllFilters = () => {
    setApprovalFilter([]);
    setStatusFilter([]);
    setUrgencyFilter([]);
    setPicFilter([]);
    setAssigneeFilter([]);
    setMonthFilter([]);
    setColFilters({});
    setSearchQuery('');
  };

  const pageTitle =
    mode === 'proposal'
      ? 'Design Proposal'
      : mode === 'schedule'
        ? 'Design Schedule'
        : 'Design Report';

  const PageIcon = mode === 'proposal' ? FileText : mode === 'schedule' ? CalendarRange : FileBarChart2;

  const setColFilter = (colKey: string, vals: string[], isAll: boolean) => {
    setColFilters((prev) => {
      const next = { ...prev };
      if (isAll || vals.length === 0) delete next[colKey];
      else next[colKey] = vals;
      return next;
    });
  };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Minimalist Clean Header (Icon + Title + Badge only) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-5 py-3.5 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-[#FAF5E4] dark:bg-[#F9A602]/15 text-[#7A6A22] dark:text-[#F9A602] flex items-center justify-center shrink-0">
            <PageIcon className="w-4 h-4" />
          </div>
          <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">{pageTitle}</h2>
          <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-[#FAF5E4] dark:bg-slate-800 text-[#7A6A22] dark:text-amber-300 border border-[#E8E2CC] dark:border-slate-700">
            {filteredRequests.length} Request
          </span>
          {mode === 'proposal' && waitingSpvCount > 0 && (
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 dark:bg-amber-950/50 text-amber-700 dark:text-amber-300 border border-amber-200 dark:border-amber-800">
              <ShieldCheck className="w-3 h-3" />
              {waitingSpvCount} Menunggu Approval SPV
            </span>
          )}
        </div>

        <div className="flex items-center gap-2">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={(e) => void handleImportSheet(e)}
            className="hidden"
          />
          {canEdit && mode === 'proposal' && (
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Import Excel</span>
            </button>
          )}
          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>
          <TableRefreshButton size="xs" />
        </div>
      </div>

      {/* MODE 1: PROPOSAL FORM (Matches April & Nov-Des Sheet Columns) */}
      {mode === 'proposal' && (
        <form
          onSubmit={handleSubmitProposal}
          className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 shadow-xs space-y-4"
        >
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Palette className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                {editingId ? 'Edit Pengajuan Design' : 'Form Pengajuan Design'}
              </h3>
            </div>
            {editingId && (
              <button
                type="button"
                onClick={resetForm}
                className="inline-flex items-center gap-1 text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
                <span>Batal Edit</span>
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Tanggal Request (Date)
              </label>
              <input
                type="date"
                value={requestDateISO}
                disabled={!canEdit}
                onChange={(e) => handleRequestDateChange(e.target.value)}
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Urgensi
              </label>
              <select
                value={urgency}
                disabled={!canEdit}
                onChange={(e) => handleUrgencyChange(e.target.value as DesignUrgency)}
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              >
                {URGENCY_OPTIONS.map((u) => (
                  <option key={u} value={u}>
                    {u}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Asignee (Otomatis User Login)
              </label>
              <input
                type="text"
                value={assignee}
                readOnly
                placeholder="User login aktif"
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-slate-100/80 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-semibold cursor-not-allowed"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Deadline (Min. H+3 dari Request)
              </label>
              <input
                type="date"
                value={deadlineISO}
                disabled={!canEdit}
                onChange={(e) => {
                  setDeadlineISO(e.target.value);
                  if (!targetAccISO) setTargetAccISO(e.target.value);
                }}
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="md:col-span-2">
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Job (Jenis: Brosur / Banner / Feed / Story / POP)
              </label>
              <input
                type="text"
                list="design-job-presets"
                value={job}
                disabled={!canEdit}
                onChange={(e) => setJob(e.target.value)}
                placeholder='Contoh: [LAWANG AGUNG] Desain Uk FEED 3:4 "Promo..."'
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
              <datalist id="design-job-presets">
                {JOB_PRESETS.map((j) => (
                  <option key={j} value={j} />
                ))}
              </datalist>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                PIC Designer (Input Manual, Opsional)
              </label>
              <input
                type="text"
                value={pic}
                disabled={!canEdit}
                onChange={(e) => setPic(e.target.value)}
                placeholder="Ketik nama PIC..."
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Target ACC
              </label>
              <input
                type="date"
                value={targetAccISO}
                disabled={!canEdit}
                onChange={(e) => setTargetAccISO(e.target.value)}
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="md:col-span-3">
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Brief (Tuliskan isi dari design yang diminta)
              </label>
              <textarea
                rows={3}
                value={brief}
                disabled={!canEdit}
                onChange={(e) => setBrief(e.target.value)}
                placeholder="Tuliskan isi teks, ukuran, tema, produk, harga, dan catatan desain..."
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="flex flex-col justify-between gap-2">
              <div>
                <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                  Asset Link (Foto / Gambar / Referensi)
                </label>
                <input
                  type="text"
                  value={assetLink}
                  disabled={!canEdit}
                  onChange={(e) => setAssetLink(e.target.value)}
                  placeholder="https://drive.google.com/..."
                  className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
                />
              </div>

              <button
                type="submit"
                disabled={!canEdit}
                className="inline-flex items-center justify-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-[#e59800] text-slate-950 text-xs font-bold shadow-xs transition-colors disabled:opacity-50 cursor-pointer"
              >
                {editingId ? <Send className="w-3.5 h-3.5" /> : <Plus className="w-3.5 h-3.5" />}
                <span>{editingId ? 'Simpan Perubahan' : 'Ajukan Request Design'}</span>
              </button>
            </div>
          </div>
        </form>
      )}

      {/* MODE 3: REPORT KPI CARDS & PIC SUMMARY */}
      {mode === 'report' && (
        <>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                Target Design
              </div>
              <div className="mt-1 text-2xl font-extrabold font-mono-num text-[#5C4E0E] dark:text-white">
                {reportSummary.targetCount}
              </div>
              <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">
                {reportSummary.pendingCount} Pending · {reportSummary.progressCount} Progress
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                Aktual Design (Done)
              </div>
              <div className="mt-1 text-2xl font-extrabold font-mono-num text-emerald-600 dark:text-emerald-400">
                {reportSummary.doneCount}
              </div>
              <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">
                Penyelesaian: {reportSummary.completionPct.toFixed(1)}%
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                Ketepatan Waktu (SLA)
              </div>
              <div className="mt-1 text-2xl font-extrabold font-mono-num text-sky-600 dark:text-sky-400">
                {reportSummary.onTimePct.toFixed(1)}%
              </div>
              <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">
                {reportSummary.onTimeCount} Tepat Waktu · {reportSummary.lateCount} Terlambat
              </div>
            </div>

            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                Rata-rata Durasi Kerja
              </div>
              <div className="mt-1 text-2xl font-extrabold font-mono-num text-[#5C4E0E] dark:text-[#FACC15]">
                {reportSummary.avgDurationDays.toFixed(1)} Hari
              </div>
              <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">
                Selisih Actual ACC vs Request
              </div>
            </div>
          </div>

          {/* Per-PIC Performance Table */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
            <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
              <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                Pencapaian Tim Design per PIC
              </h3>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                  <tr>
                    <th className="px-3 py-2.5">PIC Designer</th>
                    <th className="px-3 py-2.5 text-right">Target Design</th>
                    <th className="px-3 py-2.5 text-right">Aktual (Done)</th>
                    <th className="px-3 py-2.5 text-right">Belum Selesai</th>
                    <th className="px-3 py-2.5 text-right">Tepat Waktu</th>
                    <th className="px-3 py-2.5 text-right">Terlambat</th>
                    <th className="px-3 py-2.5 text-right">% Ketepatan Waktu</th>
                    <th className="px-3 py-2.5 text-right">Rata-rata Durasi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {reportSummary.picRows.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="px-4 py-6 text-center text-slate-400">
                        Belum ada data request design.
                      </td>
                    </tr>
                  ) : (
                    reportSummary.picRows.map((p) => {
                      const slaPct = p.done > 0 ? (p.onTime / p.done) * 100 : 0;
                      const avgD = p.dayCount > 0 ? p.sumDays / p.dayCount : 0;
                      return (
                        <tr key={p.pic} className="hover:bg-[#FAF5E4]/50 dark:hover:bg-slate-800/40">
                          <td className="px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white">
                            {p.pic}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num">{p.target}</td>
                          <td className="px-3 py-2 text-right font-mono-num font-bold text-emerald-600 dark:text-emerald-400">
                            {p.done}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num text-amber-600 dark:text-amber-400">
                            {p.open}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num text-emerald-600 dark:text-emerald-400">
                            {p.onTime}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num text-rose-600 dark:text-rose-400">
                            {p.late}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num font-bold">
                            {slaPct.toFixed(1)}%
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num">
                            {avgD.toFixed(1)} hari
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}

      {/* Standardized Excel-Style Filter Bar + Table */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
        {/* Filter Strip */}
        <div className="px-4 py-2.5 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 bg-[#FDF9EC]/60 dark:bg-slate-950/50">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-600 dark:text-slate-300 mr-1">
              <Filter className="w-3 h-3 text-[#5E5CE6]" />
              Filter:
            </span>

            {[
              {
                key: 'month' as const,
                label: 'Bulan',
                selected: monthFilter,
                opts: filterOptions.month,
                onApply: (vals: string[], isAll: boolean) => setMonthFilter(isAll ? [] : vals),
              },
              ...(mode === 'proposal'
                ? [
                    {
                      key: 'approval' as const,
                      label: 'Approval SPV',
                      selected: approvalFilter,
                      opts: filterOptions.approval,
                      onApply: (vals: string[], isAll: boolean) =>
                        setApprovalFilter(isAll ? [] : vals),
                    },
                  ]
                : []),
              {
                key: 'status' as const,
                label: 'Status',
                selected: statusFilter,
                opts: filterOptions.status,
                onApply: (vals: string[], isAll: boolean) => setStatusFilter(isAll ? [] : vals),
              },
              {
                key: 'urgency' as const,
                label: 'Urgensi',
                selected: urgencyFilter,
                opts: filterOptions.urgency,
                onApply: (vals: string[], isAll: boolean) => setUrgencyFilter(isAll ? [] : vals),
              },
              {
                key: 'pic' as const,
                label: 'PIC',
                selected: picFilter,
                opts: filterOptions.pic,
                onApply: (vals: string[], isAll: boolean) => setPicFilter(isAll ? [] : vals),
              },
              {
                key: 'assignee' as const,
                label: 'Asignee',
                selected: assigneeFilter,
                opts: filterOptions.assignee,
                onApply: (vals: string[], isAll: boolean) => setAssigneeFilter(isAll ? [] : vals),
              },
            ].map((f) => (
              <ExcelColumnFilter
                key={f.key}
                label={f.label}
                options={f.opts}
                selectedValues={f.selected}
                emptyMeansAll
                onApply={f.onApply}
              />
            ))}

            {hasAnyFilter && (
              <button
                type="button"
                onClick={resetAllFilters}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                Reset Filter
              </button>
            )}
          </div>

          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari job, brief, PIC, asignee..."
              className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#5E5CE6]/30"
            />
          </div>
        </div>

        {/* Main Data Table */}
        <div className="overflow-x-auto max-h-[65vh]">
          <table className="w-max min-w-full text-[11px] text-left border-separate border-spacing-0 table-fixed">
            <thead className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
              <tr>
                <th
                  style={getColStyle('no', 58)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="NO"
                    colKey="no"
                    isNumeric
                    getOptions={() => []}
                    selectedValues={[]}
                    onApplyFilter={() => {}}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('no')}
                </th>
                <th
                  style={getColStyle('date', 110)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="Date"
                    colKey="date"
                    getOptions={() =>
                      Array.from(new Set(store.requests.map((r) => r.requestDateISO)))
                        .sort()
                        .map((v) => ({ value: v, label: formatDateID(v) }))
                    }
                    selectedValues={colFilters.date ?? []}
                    onApplyFilter={(v, all) => setColFilter('date', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('date')}
                </th>
                <th
                  style={getColStyle('urgency', 145)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="Urgensi"
                    colKey="urgency"
                    getOptions={() => filterOptions.urgency}
                    selectedValues={colFilters.urgency ?? []}
                    onApplyFilter={(v, all) => setColFilter('urgency', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('urgency')}
                </th>
                <th
                  style={getColStyle('job', 210)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700"
                >
                  <ExcelHeaderFilter
                    label="Job"
                    colKey="job"
                    getOptions={() =>
                      Array.from(new Set(store.requests.map((r) => r.job)))
                        .sort()
                        .map((v) => ({ value: v, label: v }))
                    }
                    selectedValues={colFilters.job ?? []}
                    onApplyFilter={(v, all) => setColFilter('job', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('job')}
                </th>
                <th
                  style={getColStyle('assignee', 110)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="Asignee"
                    colKey="assignee"
                    getOptions={() => filterOptions.assignee}
                    selectedValues={colFilters.assignee ?? []}
                    onApplyFilter={(v, all) => setColFilter('assignee', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('assignee')}
                </th>
                {mode !== 'report' && (
                  <th
                    style={getColStyle('brief', 260)}
                    className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700"
                  >
                    <span>Brief</span>
                    {renderResizeHandle('brief')}
                  </th>
                )}
                <th
                  style={getColStyle('deadline', 145)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="Deadline / Target ACC"
                    colKey="deadline"
                    getOptions={() => []}
                    selectedValues={[]}
                    onApplyFilter={() => {}}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('deadline')}
                </th>
                {mode !== 'report' && (
                  <th
                    style={getColStyle('assetLink', 95)}
                    className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                  >
                    <span>Asset Link</span>
                    {renderResizeHandle('assetLink')}
                  </th>
                )}
                <th
                  style={getColStyle('finalProductLink', 170)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <span>Link Google Drive (Hasil Jadi)</span>
                  {renderResizeHandle('finalProductLink')}
                </th>
                <th
                  style={getColStyle('releaseJpeg', 150)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <span>Release JPEG (Max 160KB)</span>
                  {renderResizeHandle('releaseJpeg')}
                </th>
                <th
                  style={getColStyle('pic', 110)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="PIC"
                    colKey="pic"
                    getOptions={() => filterOptions.pic}
                    selectedValues={colFilters.pic ?? []}
                    onApplyFilter={(v, all) => setColFilter('pic', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('pic')}
                </th>
                <th
                  style={getColStyle('status', 105)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <ExcelHeaderFilter
                    label="Status"
                    colKey="status"
                    getOptions={() => filterOptions.status}
                    selectedValues={colFilters.status ?? []}
                    onApplyFilter={(v, all) => setColFilter('status', v, all)}
                    sortState={excelSort}
                    onSortChange={setExcelSort}
                  />
                  {renderResizeHandle('status')}
                </th>
                {mode === 'proposal' && (
                  <th
                    style={getColStyle('approval', 150)}
                    className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                  >
                    <span>Approval SPV</span>
                    {renderResizeHandle('approval')}
                  </th>
                )}
                <th
                  style={getColStyle('actualAcc', 115)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <span>Actual ACC</span>
                  {renderResizeHandle('actualAcc')}
                </th>
                <th
                  style={getColStyle('timeliness', 145)}
                  className="relative px-2.5 py-2.5 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap"
                >
                  <span>Ketepatan Waktu</span>
                  {renderResizeHandle('timeliness')}
                </th>
                {(mode === 'proposal' || mode === 'schedule') && (
                  <th
                    style={getColStyle('actions', 155)}
                    className="relative px-2.5 py-2.5 border-b border-[#C9BE98] dark:border-slate-700 text-center whitespace-nowrap"
                  >
                    <span>Aksi</span>
                    {renderResizeHandle('actions')}
                  </th>
                )}
              </tr>
            </thead>
            <tbody>
              {filteredRequests.length === 0 ? (
                <tr>
                  <td
                    colSpan={mode === 'proposal' ? 16 : mode === 'schedule' ? 15 : 12}
                    className="py-10 px-4 text-center text-slate-400"
                  >
                    {mode === 'schedule'
                      ? 'Belum ada tugas desain yang disetujui SPV Marketing.'
                      : 'Belum ada data pengajuan design. Silakan isi form pengajuan atau import dari Excel.'}
                  </td>
                </tr>
              ) : (
                filteredRequests.map((r) => {
                  const sla = calcDesignSlaMetrics(r);
                  const isOverdue =
                    r.status !== 'Done' && r.deadlineISO && r.deadlineISO < todayISO;
                  return (
                    <tr
                      key={r.id}
                      className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 font-mono-num font-bold">
                        {r.no}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {formatDateID(r.requestDateISO)}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        <span
                          className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-semibold ${getUrgencyBadgeClass(
                            r.urgency
                          )}`}
                        >
                          {r.urgency}
                        </span>
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 font-semibold text-[#5C4E0E] dark:text-white">
                        {r.job}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {r.assignee}
                      </td>
                      {mode !== 'report' && (
                        <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-pre-line max-w-[320px]">
                          {r.brief}
                        </td>
                      )}
                      <td
                        className={`px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap ${
                          isOverdue ? 'text-rose-600 dark:text-rose-400 font-bold' : ''
                        }`}
                      >
                        <div className="flex items-center gap-1">
                          {isOverdue && <AlertCircle className="w-3 h-3 shrink-0" />}
                          <span>{formatDateID(r.targetAccISO || r.deadlineISO)}</span>
                        </div>
                      </td>
                      {mode !== 'report' && (
                        <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                          {r.assetLink ? (
                            <a
                              href={r.assetLink}
                              target="_blank"
                              rel="noreferrer"
                              className="inline-flex items-center gap-1 text-sky-600 dark:text-sky-400 hover:underline"
                            >
                              <ExternalLink className="w-3 h-3" />
                              <span>Asset</span>
                            </a>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                      )}
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {r.finalProductLink ? (
                          <a
                            href={r.finalProductLink}
                            target="_blank"
                            rel="noreferrer"
                            className="inline-flex items-center gap-1 text-emerald-600 dark:text-emerald-400 hover:underline"
                          >
                            <ExternalLink className="w-3 h-3" />
                            <span>Google Drive</span>
                          </a>
                        ) : (
                          <span className="text-slate-400">-</span>
                        )}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {r.releaseJpegDataUrl ? (
                          <button
                            type="button"
                            onClick={() =>
                              setPreviewJpeg({
                                url: r.releaseJpegDataUrl!,
                                title: `#${r.no} — ${r.job}`,
                              })
                            }
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-lg bg-sky-50 dark:bg-sky-950/50 border border-sky-200 dark:border-sky-800 text-sky-700 dark:text-sky-300 text-[10px] font-semibold hover:bg-sky-100 cursor-pointer"
                          >
                            <ImageIcon className="w-3 h-3" />
                            <span>Lihat JPEG</span>
                          </button>
                        ) : (
                          <span className="text-slate-400">-</span>
                        )}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        <span>{r.pic || '-'}</span>
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        <span
                          className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-semibold ${getStatusBadgeClass(
                            r.status
                          )}`}
                        >
                          {r.status}
                        </span>
                      </td>
                      {mode === 'proposal' && (
                        <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                          <div className="space-y-0.5">
                            <span
                              className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-semibold ${getApprovalBadgeClass(
                                r.approvalStatus
                              )}`}
                            >
                              {getApprovalLabel(r.approvalStatus)}
                            </span>
                            {r.spvApprovedBy && (
                              <div className="text-[10px] text-slate-500 dark:text-slate-400">
                                {r.spvApprovedBy}
                              </div>
                            )}
                            {r.spvRejectionReason && (
                              <div className="text-[10px] text-rose-500 max-w-[160px] truncate" title={r.spvRejectionReason}>
                                {r.spvRejectionReason}
                              </div>
                            )}
                          </div>
                        </td>
                      )}
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {r.actualAccISO ? (
                          formatDateID(r.actualAccISO)
                        ) : (
                          <span className="text-slate-400">-</span>
                        )}
                      </td>
                      <td className="px-2.5 py-2 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {sla.timeliness === 'Tepat Waktu' ? (
                          <span className="inline-flex items-center gap-1 text-emerald-600 dark:text-emerald-400 font-semibold">
                            <CheckCircle2 className="w-3 h-3" />
                            <span>
                              Tepat Waktu
                              {sla.durationDays !== null ? ` (${sla.durationDays}h)` : ''}
                            </span>
                          </span>
                        ) : sla.timeliness === 'Terlambat' ? (
                          <span className="inline-flex items-center gap-1 text-rose-600 dark:text-rose-400 font-semibold">
                            <Clock className="w-3 h-3" />
                            <span>
                              Terlambat (+{sla.varianceDays ?? 0}h)
                            </span>
                          </span>
                        ) : (
                          <span className="text-slate-500 dark:text-slate-400">{sla.timeliness}</span>
                        )}
                      </td>
                      {mode === 'proposal' && (
                        <td className="px-2.5 py-2 border-b border-[#EFE9D4] dark:border-slate-800 text-center whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            {canApproveSpv &&
                              (r.approvalStatus ?? 'Waiting SPV Approval') ===
                                'Waiting SPV Approval' && (
                                <>
                                  <button
                                    type="button"
                                    onClick={() => handleSpvApprove(r)}
                                    title="Approve SPV Marketing (Masuk ke Schedule)"
                                    className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[10px] font-bold cursor-pointer"
                                  >
                                    <Check className="w-3 h-3" />
                                    <span>Approve</span>
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setRejectTargetRec(r);
                                      setRejectReason('');
                                    }}
                                    title="Tolak Pengajuan"
                                    className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-bold cursor-pointer"
                                  >
                                    <XCircle className="w-3 h-3" />
                                    <span>Tolak</span>
                                  </button>
                                </>
                              )}
                            {canEdit && (
                              <>
                                <button
                                  type="button"
                                  onClick={() => handleEditProposal(r)}
                                  title="Edit"
                                  className="p-1 rounded-lg hover:bg-amber-50 dark:hover:bg-slate-800 text-[#7A6A22] dark:text-amber-300 cursor-pointer"
                                >
                                  <Edit3 className="w-3.5 h-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleDeleteProposal(r.id)}
                                  title="Hapus"
                                  className="p-1 rounded-lg hover:bg-rose-50 dark:hover:bg-rose-950/50 text-rose-600 dark:text-rose-400 cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </>
                            )}
                          </div>
                        </td>
                      )}
                      {mode === 'schedule' && (
                        <td className="px-2.5 py-2 border-b border-[#EFE9D4] dark:border-slate-800 text-center whitespace-nowrap">
                          {canEdit ? (
                            <div className="inline-flex items-center gap-1">
                              {r.status === 'Pending' && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    handleInlineUpdate(r.id, {
                                      status: 'Progress',
                                    })
                                  }
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-amber-500 hover:bg-amber-600 text-slate-950 text-[10px] font-bold cursor-pointer"
                                >
                                  <Play className="w-3 h-3" />
                                  <span>Kerjakan</span>
                                </button>
                              )}
                              {r.status === 'Progress' && (
                                <button
                                  type="button"
                                  onClick={() => openDesignerWorkModal(r, 'Done')}
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[10px] font-bold cursor-pointer"
                                >
                                  <CheckCircle2 className="w-3 h-3" />
                                  <span>Selesai</span>
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() => openDesignerWorkModal(r)}
                                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-[10px] font-semibold cursor-pointer"
                              >
                                <Wrench className="w-3 h-3" />
                                <span>Update</span>
                              </button>
                            </div>
                          ) : (
                            <span className="text-slate-400">-</span>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Designer Work Progress Modal */}
      {workModalRec && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4">
          <form
            onSubmit={handleSaveDesignerWork}
            className="w-full max-w-md bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 shadow-xl space-y-3"
          >
            <div className="flex items-center justify-between">
              <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                Update Pengerjaan Tim Design
              </h3>
              <button
                type="button"
                onClick={() => setWorkModalRec(null)}
                className="p-1 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="px-3 py-2 rounded-xl bg-[#FDF9EC] dark:bg-slate-950 border border-[#E8E2CC] dark:border-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">
              #{workModalRec.no} — {workModalRec.job}
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                  PIC Designer (Input Manual)
                </label>
                <input
                  type="text"
                  value={workPic}
                  onChange={(e) => setWorkPic(e.target.value)}
                  placeholder="Ketik nama PIC..."
                  className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                  Status Pengerjaan
                </label>
                <select
                  value={workStatus}
                  onChange={(e) => {
                    const st = e.target.value as DesignRequestStatus;
                    setWorkStatus(st);
                    if (st === 'Done' && !workActualAcc) setWorkActualAcc(getTodayISO());
                  }}
                  className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white"
                >
                  {STATUS_OPTIONS.map((st) => (
                    <option key={st} value={st}>
                      {st}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Link Google Drive (Materi Hasil Jadi)
              </label>
              <input
                type="text"
                value={workFinalLink}
                onChange={(e) => setWorkFinalLink(e.target.value)}
                placeholder="https://drive.google.com/..."
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Upload Release File JPEG (Otomatis Kompres ≤ 160 KB)
              </label>
              <div className="flex items-center gap-2">
                <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold cursor-pointer">
                  <Upload className="w-3.5 h-3.5" />
                  <span>{workReleaseJpegDataUrl ? 'Ganti JPEG' : 'Pilih File JPEG'}</span>
                  <input
                    type="file"
                    accept="image/jpeg,.jpg,.jpeg"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      e.target.value = '';
                      void handleUploadReleaseJpegInModal(f);
                    }}
                  />
                </label>
                {workReleaseJpegDataUrl && (
                  <>
                    <button
                      type="button"
                      onClick={() =>
                        setPreviewJpeg({
                          url: workReleaseJpegDataUrl,
                          title: workReleaseJpegName || workModalRec.job,
                        })
                      }
                      className="text-xs font-semibold text-sky-600 dark:text-sky-400 hover:underline cursor-pointer"
                    >
                      Preview ({workReleaseJpegName || 'release.jpg'})
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setWorkReleaseJpegDataUrl('');
                        setWorkReleaseJpegName('');
                      }}
                      className="text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
                    >
                      Hapus
                    </button>
                  </>
                )}
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Tanggal Actual ACC
              </label>
              <input
                type="date"
                value={workActualAcc}
                disabled={workStatus !== 'Done'}
                onChange={(e) => setWorkActualAcc(e.target.value)}
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white disabled:opacity-50"
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Catatan Tim Design (Opsional)
              </label>
              <textarea
                rows={2}
                value={workNote}
                onChange={(e) => setWorkNote(e.target.value)}
                placeholder="Catatan revisi atau link tambahan..."
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white"
              />
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setWorkModalRec(null)}
                className="px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-[#e59800] text-slate-950 text-xs font-bold cursor-pointer"
              >
                Simpan Update
              </button>
            </div>
          </form>
        </div>
      )}

      {/* SPV Rejection Reason Modal */}
      {rejectTargetRec && (
        <div className="fixed inset-0 z-50 bg-black/50 backdrop-blur-xs flex items-center justify-center p-4">
          <form
            onSubmit={handleSpvRejectSubmit}
            className="w-full max-w-md bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 shadow-xl space-y-3"
          >
            <div className="flex items-center justify-between">
              <h3 className="text-sm font-bold text-rose-600 dark:text-rose-400">
                Tolak Pengajuan Design
              </h3>
              <button
                type="button"
                onClick={() => setRejectTargetRec(null)}
                className="p-1 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">
              #{rejectTargetRec.no} — {rejectTargetRec.job}
            </div>
            <div>
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                Alasan Penolakan (SPV Marketing)
              </label>
              <textarea
                rows={3}
                value={rejectReason}
                onChange={(e) => setRejectReason(e.target.value)}
                placeholder="Tuliskan alasan atau catatan revisi pengajuan..."
                className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-950 text-[#5C4E0E] dark:text-white"
              />
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setRejectTargetRec(null)}
                className="px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 cursor-pointer"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold cursor-pointer"
              >
                Konfirmasi Tolak
              </button>
            </div>
          </form>
        </div>
      )}
      {/* JPEG Release Lightbox Modal */}
      {previewJpeg && (
        <div
          onClick={() => setPreviewJpeg(null)}
          className="fixed inset-0 z-50 bg-black/70 backdrop-blur-xs flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="max-w-3xl w-full bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3 shadow-2xl"
          >
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
                {previewJpeg.title}
              </h3>
              <button
                type="button"
                onClick={() => setPreviewJpeg(null)}
                className="p-1 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="flex justify-center bg-slate-100 dark:bg-slate-950 rounded-xl p-2 max-h-[75vh] overflow-auto">
              <img
                src={previewJpeg.url}
                alt={previewJpeg.title}
                className="max-h-[70vh] w-auto rounded-lg object-contain"
              />
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
