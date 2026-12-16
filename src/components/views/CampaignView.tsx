import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Activity,
  Award,
  BarChart3,
  CalendarDays,
  CheckCircle2,
  ClipboardCheck,
  Download,
  Edit3,
  Eye,
  FileBarChart2,
  FileSpreadsheet,
  FileText,
  Layers,
  MapPin,
  Plus,
  RotateCcw,
  Search,
  Send,
  ShieldCheck,
  Sparkles,
  Target,
  Trash2,
  TrendingUp,
  X,
  XCircle,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  CAMPAIGN_UPDATED_EVENT,
  CampaignApprovalStatus,
  CampaignExecutionStatus,
  CampaignOutcome,
  CampaignRecord,
  CampaignScale,
  CampaignStoreData,
  hydrateCampaignFromApi,
  readCampaignStore,
  writeCampaignStore,
} from '../../utils/campaignStorage';
import { exportToCSV, formatDateID } from '../../utils/formatters';
import { getTodayISO } from '../../utils/currentDate';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import { TableRefreshButton } from '../common/TableRefreshButton';

export type CampaignViewMode = 'submission' | 'monitoring' | 'report';

interface CampaignViewProps {
  mode: CampaignViewMode;
}

const CAMPAIGN_CATEGORIES = [
  'Door-to-Door Travel Umroh',
  'Kampanye Nasional & Multi-Cabang',
  'Loyalty & Membership',
  'Bundling & Voucher Toko',
  'Komunitas & Event',
  'Digital & Omnichannel',
];

const OUTCOME_OPTIONS: Exclude<CampaignOutcome, ''>[] = [
  'Sangat Efektif',
  'Efektif',
  'Cukup',
  'Perlu Perbaikan',
];

const MONTH_OPTIONS = [
  { value: '01', label: 'Januari' },
  { value: '02', label: 'Februari' },
  { value: '03', label: 'Maret' },
  { value: '04', label: 'April' },
  { value: '05', label: 'Mei' },
  { value: '06', label: 'Juni' },
  { value: '07', label: 'Juli' },
  { value: '08', label: 'Agustus' },
  { value: '09', label: 'September' },
  { value: '10', label: 'Oktober' },
  { value: '11', label: 'November' },
  { value: '12', label: 'Desember' },
];

function formatCommaInt(value: number): string {
  const rounded = Math.round(Number(value) || 0);
  return rounded.toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function formatWholeIDR(value: number): string {
  const rounded = Math.round(Number(value) || 0);
  if (rounded < 0) return `-Rp ${Math.abs(rounded).toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
  return `Rp ${rounded.toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
}

function formatInputCommaInt(raw: string): string {
  const digits = String(raw || '').replace(/[^\d]/g, '');
  if (!digits) return '';
  return Number(digits).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function parseNumericInput(raw: string): number {
  const cleaned = String(raw || '').replace(/[^\d]/g, '');
  return cleaned ? Number(cleaned) || 0 : 0;
}

function formatPeriodRange(startISO: string, endISO: string): string {
  if (!startISO && !endISO) return '-';
  if (!endISO || startISO === endISO) return formatDateID(startISO);
  return `${formatDateID(startISO)} – ${formatDateID(endISO)}`;
}

function getScaleMeta(scale: CampaignScale) {
  return scale === 'large'
    ? {
        label: 'Kampanye Besar',
        badgeClass:
          'bg-indigo-100 text-indigo-900 border-indigo-300 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-700/70',
      }
    : {
        label: 'Kampanye Kecil / Taktikal',
        badgeClass:
          'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70',
      };
}

function getApprovalMeta(status: CampaignApprovalStatus) {
  switch (status) {
    case 'approved':
      return {
        label: 'OK / Disetujui',
        badgeClass:
          'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700/70',
      };
    case 'revision':
      return {
        label: 'Revisi',
        badgeClass:
          'bg-orange-100 text-orange-900 border-orange-300 dark:bg-orange-950/60 dark:text-orange-300 dark:border-orange-700/70',
      };
    case 'rejected':
      return {
        label: 'NOK / Ditolak',
        badgeClass:
          'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700/70',
      };
    default:
      return {
        label: 'Menunggu Approval',
        badgeClass:
          'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70',
      };
  }
}

function getExecutionMeta(status: CampaignExecutionStatus) {
  switch (status) {
    case 'completed':
      return {
        label: 'Selesai',
        badgeClass:
          'bg-sky-100 text-sky-900 border-sky-300 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-700/70',
      };
    case 'active':
      return {
        label: 'Berjalan',
        badgeClass:
          'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700/70',
      };
    default:
      return {
        label: 'Terjadwal',
        badgeClass:
          'bg-[#FDF9EC] text-[#5C4E0E] border-[#DDD5B8] dark:bg-slate-800 dark:text-slate-200 dark:border-slate-700',
      };
  }
}

export const CampaignView: React.FC<CampaignViewProps> = ({ mode }) => {
  const { currentUser, selectNavNode, pushToast } = useRetailStore();
  const todayISO = useMemo(() => getTodayISO(), []);
  const userName = currentUser?.fullName || currentUser?.username || 'Admin Marketing';

  const [store, setStore] = useState<CampaignStoreData>(() => readCampaignStore());

  // Shared filters
  const [searchQuery, setSearchQuery] = useState('');
  const [scaleFilter, setScaleFilter] = useState<'all' | CampaignScale>('all');
  const [approvalFilter, setApprovalFilter] = useState<'all' | CampaignApprovalStatus>('all');
  const [execFilter, setExecFilter] = useState<'all' | CampaignExecutionStatus>('all');
  const [picFilter, setPicFilter] = useState<string>('all');
  const [reportMonth, setReportMonth] = useState<string>('all');
  const [reportYear, setReportYear] = useState<string>('all');

  // Create / Edit Submission Modal
  const [formOpen, setFormOpen] = useState(false);
  const [editingCampaign, setEditingCampaign] = useState<CampaignRecord | null>(null);
  const [fScale, setFScale] = useState<CampaignScale>('small');
  const [fName, setFName] = useState('');
  const [fCategory, setFCategory] = useState(CAMPAIGN_CATEGORIES[0]);
  const [fStartDate, setFStartDate] = useState(todayISO);
  const [fEndDate, setFEndDate] = useState(todayISO);
  const [fLocation, setFLocation] = useState('');
  const [fPicName, setFPicName] = useState('');
  const [fBudget, setFBudget] = useState('');
  const [fTargetVisits, setFTargetVisits] = useState('');
  const [fTargetVouchers, setFTargetVouchers] = useState('');
  const [fTargetSales, setFTargetSales] = useState('');
  const [fTargetSummary, setFTargetSummary] = useState('');
  const [fSchemeMechanism, setFSchemeMechanism] = useState('');
  const [fNotes, setFNotes] = useState('');
  const [formError, setFormError] = useState('');

  // Approval / Detail Modal (Submission)
  const [reviewCampaign, setReviewCampaign] = useState<CampaignRecord | null>(null);
  const [reviewerNote, setReviewerNote] = useState('');
  const [reviewError, setReviewError] = useState('');

  // Update Realization Modal (Monitoring)
  const [realizationCampaign, setRealizationCampaign] = useState<CampaignRecord | null>(null);
  const [rProgressPct, setRProgressPct] = useState('0');
  const [rExecStatus, setRExecStatus] = useState<CampaignExecutionStatus>('active');
  const [rActualCost, setRActualCost] = useState('');
  const [rActualVisits, setRActualVisits] = useState('');
  const [rActualDeals, setRActualDeals] = useState('');
  const [rActualVouchersDist, setRActualVouchersDist] = useState('');
  const [rActualVouchersRedeem, setRActualVouchersRedeem] = useState('');
  const [rActualSales, setRActualSales] = useState('');
  const [rCommissionFee, setRCommissionFee] = useState('');
  const [rFieldNotes, setRFieldNotes] = useState('');
  const [rNextFollowUp, setRNextFollowUp] = useState('');

  // Evaluation Modal (Report)
  const [evalCampaign, setEvalCampaign] = useState<CampaignRecord | null>(null);
  const [eOutcome, setEOutcome] = useState<CampaignOutcome>('Efektif');
  const [eSummary, setESummary] = useState('');
  const [eLessons, setELessons] = useState('');

  useEffect(() => {
    setStore(readCampaignStore());
    void hydrateCampaignFromApi().then((loaded) => setStore(loaded));
    const onUpdated = () => setStore(readCampaignStore());
    window.addEventListener(CAMPAIGN_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(CAMPAIGN_UPDATED_EVENT, onUpdated);
  }, []);

  const picOptions = useMemo(() => {
    const set = new Set<string>();
    for (const c of store.campaigns) {
      if (c.picName?.trim()) set.add(c.picName.trim());
    }
    return Array.from(set).sort();
  }, [store.campaigns]);

  const reportYearOptions = useMemo(() => {
    const set = new Set<string>([todayISO.slice(0, 4)]);
    for (const c of store.campaigns) {
      if (c.startDateISO?.length >= 4) set.add(c.startDateISO.slice(0, 4));
      if (c.endDateISO?.length >= 4) set.add(c.endDateISO.slice(0, 4));
    }
    return Array.from(set).sort((a, b) => b.localeCompare(a));
  }, [store.campaigns, todayISO]);

  // Submission Stats & Filtered Rows
  const submissionStats = useMemo(() => {
    let pending = 0;
    let approved = 0;
    let revOrNok = 0;
    for (const c of store.campaigns) {
      if (c.approvalStatus === 'pending') pending += 1;
      else if (c.approvalStatus === 'approved') approved += 1;
      else revOrNok += 1;
    }
    return {
      total: store.campaigns.length,
      pending,
      approved,
      revOrNok,
    };
  }, [store.campaigns]);

  const filteredSubmissions = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.campaigns
      .filter((c) => {
        if (scaleFilter !== 'all' && c.scale !== scaleFilter) return false;
        if (approvalFilter !== 'all' && c.approvalStatus !== approvalFilter) return false;
        if (q) {
          const hit =
            c.name.toLowerCase().includes(q) ||
            c.code.toLowerCase().includes(q) ||
            c.category.toLowerCase().includes(q) ||
            c.location.toLowerCase().includes(q) ||
            c.picName.toLowerCase().includes(q) ||
            c.schemeMechanism.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      })
      .sort((a, b) => b.updatedAtISO.localeCompare(a.updatedAtISO));
  }, [store.campaigns, searchQuery, scaleFilter, approvalFilter]);

  // Monitoring Stats & Filtered Rows (Approved only)
  const monitoringRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.campaigns
      .filter((c) => c.approvalStatus === 'approved')
      .filter((c) => {
        if (scaleFilter !== 'all' && c.scale !== scaleFilter) return false;
        if (execFilter !== 'all' && c.executionStatus !== execFilter) return false;
        if (picFilter !== 'all' && c.picName !== picFilter) return false;
        if (q) {
          const hit =
            c.name.toLowerCase().includes(q) ||
            c.code.toLowerCase().includes(q) ||
            c.location.toLowerCase().includes(q) ||
            c.picName.toLowerCase().includes(q) ||
            c.fieldNotes.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      })
      .sort((a, b) => {
        if (a.executionStatus === 'active' && b.executionStatus !== 'active') return -1;
        if (b.executionStatus === 'active' && a.executionStatus !== 'active') return 1;
        return b.startDateISO.localeCompare(a.startDateISO);
      });
  }, [store.campaigns, searchQuery, scaleFilter, execFilter, picFilter]);

  const monitoringStats = useMemo(() => {
    let activeCount = 0;
    let progressSum = 0;
    let totalVisits = 0;
    let totalDeals = 0;
    let totalVouchersDist = 0;
    let totalVouchersRedeem = 0;
    let totalCommission = 0;

    for (const c of monitoringRows) {
      if (c.executionStatus === 'active') activeCount += 1;
      progressSum += c.progressPct || 0;
      totalVisits += c.actualVisits || 0;
      totalDeals += c.actualDeals || 0;
      totalVouchersDist += c.actualVouchersDistributed || 0;
      totalVouchersRedeem += c.actualVouchersRedeemed || 0;
      totalCommission += c.commissionFeeTotal || 0;
    }

    const avgProgress = monitoringRows.length > 0 ? Math.round(progressSum / monitoringRows.length) : 0;
    return {
      total: monitoringRows.length,
      activeCount,
      avgProgress,
      totalVisits,
      totalDeals,
      totalVouchersDist,
      totalVouchersRedeem,
      totalCommission,
    };
  }, [monitoringRows]);

  // Report Rows & Scale Comparison (Approved campaigns filtered by period/scale/search)
  const reportRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.campaigns
      .filter((c) => c.approvalStatus === 'approved')
      .filter((c) => {
        if (scaleFilter !== 'all' && c.scale !== scaleFilter) return false;
        const startYM = (c.startDateISO || '').slice(0, 7);
        const endYM = (c.endDateISO || c.startDateISO || '').slice(0, 7);
        if (reportYear !== 'all' && reportMonth !== 'all') {
          const targetYM = `${reportYear}-${reportMonth}`;
          if (startYM > targetYM || endYM < targetYM) return false;
        } else if (reportYear !== 'all') {
          const startY = startYM.slice(0, 4);
          const endY = endYM.slice(0, 4);
          if (startY > reportYear || endY < reportYear) return false;
        } else if (reportMonth !== 'all') {
          const startM = startYM.slice(5, 7);
          const endM = endYM.slice(5, 7);
          if (startM !== reportMonth && endM !== reportMonth) return false;
        }
        if (q) {
          const hit =
            c.name.toLowerCase().includes(q) ||
            c.code.toLowerCase().includes(q) ||
            c.location.toLowerCase().includes(q) ||
            c.picName.toLowerCase().includes(q) ||
            c.evaluationSummary.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      })
      .sort((a, b) => b.endDateISO.localeCompare(a.endDateISO));
  }, [store.campaigns, searchQuery, scaleFilter, reportYear, reportMonth]);

  const reportAnalytics = useMemo(() => {
    let totalBudget = 0;
    let totalActualCost = 0;
    let totalTargetSales = 0;
    let totalActualSales = 0;
    let completedCount = 0;

    const buildBucket = () => ({
      count: 0,
      completed: 0,
      budget: 0,
      actualCost: 0,
      targetSales: 0,
      actualSales: 0,
      progressSum: 0,
      vouchersRedeemed: 0,
      commissionFee: 0,
    });

    const large = buildBucket();
    const small = buildBucket();

    for (const c of reportRows) {
      totalBudget += c.budget || 0;
      totalActualCost += c.actualCost || 0;
      totalTargetSales += c.targetSales || 0;
      totalActualSales += c.actualSales || 0;
      if (c.executionStatus === 'completed') completedCount += 1;

      const b = c.scale === 'large' ? large : small;
      b.count += 1;
      if (c.executionStatus === 'completed') b.completed += 1;
      b.budget += c.budget || 0;
      b.actualCost += c.actualCost || 0;
      b.targetSales += c.targetSales || 0;
      b.actualSales += c.actualSales || 0;
      b.progressSum += c.progressPct || 0;
      b.vouchersRedeemed += c.actualVouchersRedeemed || 0;
      b.commissionFee += c.commissionFeeTotal || 0;
    }

    const salesAchPct = totalTargetSales > 0 ? Math.round((totalActualSales / totalTargetSales) * 100) : 0;
    const completionRatePct = reportRows.length > 0 ? Math.round((completedCount / reportRows.length) * 100) : 0;

    return {
      totalCount: reportRows.length,
      completedCount,
      completionRatePct,
      totalBudget,
      totalActualCost,
      totalTargetSales,
      totalActualSales,
      salesAchPct,
      large,
      small,
    };
  }, [reportRows]);

  // ==================== HANDLERS: SUBMISSION ====================

  const openCreateModal = (preset?: 'travel-umroh') => {
    setEditingCampaign(null);
    setFormError('');
    setFStartDate(todayISO);
    setFEndDate(todayISO);
    setFPicName(userName);

    if (preset === 'travel-umroh') {
      setFScale('small');
      setFName('Approach Door-to-Door Travel Umroh — Voucher & Commission Fee');
      setFCategory('Door-to-Door Travel Umroh');
      setFLocation('Surabaya & Sekitarnya');
      setFBudget('10,000,000');
      setFTargetVisits('20');
      setFTargetVouchers('500');
      setFTargetSales('150,000,000');
      setFTargetSummary('20 travel dikunjungi, 8 MoU deal, 500 voucher jamaah');
      setFSchemeMechanism(
        'Voucher belanja Lawang Agung Rp 50,000/jamaah (min. belanja Rp 300,000) + Commission Fee 5% untuk biro travel'
      );
      setFNotes('Bawa katalog oleh-oleh haji/umroh & sample produk saat door-to-door.');
    } else {
      setFScale('small');
      setFName('');
      setFCategory(CAMPAIGN_CATEGORIES[0]);
      setFLocation('');
      setFBudget('');
      setFTargetVisits('');
      setFTargetVouchers('');
      setFTargetSales('');
      setFTargetSummary('');
      setFSchemeMechanism('');
      setFNotes('');
    }
    setFormOpen(true);
  };

  const openEditModal = (cmp: CampaignRecord) => {
    setEditingCampaign(cmp);
    setFormError('');
    setFScale(cmp.scale);
    setFName(cmp.name);
    setFCategory(cmp.category);
    setFStartDate(cmp.startDateISO);
    setFEndDate(cmp.endDateISO);
    setFLocation(cmp.location);
    setFPicName(cmp.picName);
    setFBudget(cmp.budget ? formatCommaInt(cmp.budget) : '');
    setFTargetVisits(cmp.targetVisits ? formatCommaInt(cmp.targetVisits) : '');
    setFTargetVouchers(cmp.targetVouchers ? formatCommaInt(cmp.targetVouchers) : '');
    setFTargetSales(cmp.targetSales ? formatCommaInt(cmp.targetSales) : '');
    setFTargetSummary(cmp.targetSummary);
    setFSchemeMechanism(cmp.schemeMechanism);
    setFNotes(cmp.notes);
    setFormOpen(true);
  };

  const handleSaveSubmission = async (e: React.FormEvent) => {
    e.preventDefault();
    setFormError('');

    if (!fName.trim() || !fLocation.trim() || !fPicName.trim()) {
      setFormError('Nama Campaign, Lokasi / Area Target, dan PIC wajib diisi.');
      return;
    }

    const budgetNum = parseNumericInput(fBudget);
    if (budgetNum <= 0) {
      setFormError('Anggaran / Budget harus lebih besar dari 0.');
      return;
    }

    const nowISO = new Date().toISOString();
    const cur = readCampaignStore();
    const startISO = fStartDate || todayISO;
    const endISO = fEndDate && fEndDate >= startISO ? fEndDate : startISO;

    let nextCampaigns: CampaignRecord[];
    if (editingCampaign) {
      const updated: CampaignRecord = {
        ...editingCampaign,
        scale: fScale,
        name: fName.trim(),
        category: fCategory,
        startDateISO: startISO,
        endDateISO: endISO,
        location: fLocation.trim(),
        picName: fPicName.trim(),
        budget: budgetNum,
        targetVisits: parseNumericInput(fTargetVisits),
        targetVouchers: parseNumericInput(fTargetVouchers),
        targetSales: parseNumericInput(fTargetSales),
        targetSummary: fTargetSummary.trim(),
        schemeMechanism: fSchemeMechanism.trim(),
        notes: fNotes.trim(),
        approvalStatus: 'pending',
        reviewerNote: undefined,
        updatedAtISO: nowISO,
        history: [
          ...editingCampaign.history,
          {
            id: `h-${Date.now()}`,
            action: 'resubmitted',
            byName: userName,
            note: 'Pengajuan diperbarui dan diajukan ulang untuk approval.',
            atISO: nowISO,
          },
        ],
      };
      nextCampaigns = cur.campaigns.map((c) => (c.id === updated.id ? updated : c));
    } else {
      const nextNum = cur.campaigns.length + 1;
      const code = `CMP-${startISO.slice(0, 4)}-${String(nextNum).padStart(3, '0')}`;
      const created: CampaignRecord = {
        id: `cmp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        code,
        scale: fScale,
        name: fName.trim(),
        category: fCategory,
        startDateISO: startISO,
        endDateISO: endISO,
        location: fLocation.trim(),
        picName: fPicName.trim(),
        budget: budgetNum,
        targetSummary: fTargetSummary.trim() || '-',
        targetVisits: parseNumericInput(fTargetVisits),
        targetVouchers: parseNumericInput(fTargetVouchers),
        targetSales: parseNumericInput(fTargetSales),
        schemeMechanism: fSchemeMechanism.trim() || '-',
        notes: fNotes.trim(),
        approvalStatus: 'pending',
        submittedBy: userName,
        submittedAtISO: nowISO,
        executionStatus: 'scheduled',
        progressPct: 0,
        actualCost: 0,
        actualVisits: 0,
        actualDeals: 0,
        actualVouchersDistributed: 0,
        actualVouchersRedeemed: 0,
        actualSales: 0,
        commissionFeeTotal: 0,
        fieldNotes: '',
        finalOutcome: '',
        evaluationSummary: '',
        lessonsLearned: '',
        updatedAtISO: nowISO,
        history: [
          {
            id: `h-${Date.now()}`,
            action: 'submitted',
            byName: userName,
            note: 'Campaign diajukan.',
            atISO: nowISO,
          },
        ],
      };
      nextCampaigns = [created, ...cur.campaigns];
    }

    await writeCampaignStore({ ...cur, campaigns: nextCampaigns });
    setStore(readCampaignStore());
    setFormOpen(false);
    pushToast(
      editingCampaign
        ? 'Pengajuan campaign berhasil diperbarui & diajukan ulang.'
        : 'Pengajuan campaign baru tersimpan (Menunggu Approval).',
      'success'
    );
  };

  const handleApprovalDecision = async (decision: 'approved' | 'revision' | 'rejected') => {
    if (!reviewCampaign) return;
    setReviewError('');
    const note = reviewerNote.trim();
    if ((decision === 'revision' || decision === 'rejected') && !note) {
      setReviewError(
        decision === 'revision'
          ? 'Mohon isi catatan revisi agar pengaju tahu bagian yang harus diperbaiki.'
          : 'Mohon isi alasan penolakan (NOK).'
      );
      return;
    }

    const nowISO = new Date().toISOString();
    const cur = readCampaignStore();
    const nextCampaigns = cur.campaigns.map((c) => {
      if (c.id !== reviewCampaign.id) return c;
      return {
        ...c,
        approvalStatus: decision,
        reviewerNote: note || (decision === 'approved' ? 'Disetujui (OK)' : ''),
        reviewedBy: userName,
        reviewedAtISO: nowISO,
        executionStatus:
          decision === 'approved' && c.executionStatus === 'scheduled' && todayISO >= c.startDateISO
            ? ('active' as CampaignExecutionStatus)
            : c.executionStatus,
        updatedAtISO: nowISO,
        history: [
          ...c.history,
          {
            id: `h-${Date.now()}`,
            action: decision,
            byName: userName,
            note: note || (decision === 'approved' ? 'Disetujui masuk ke Monitoring.' : ''),
            atISO: nowISO,
          },
        ],
      };
    });

    await writeCampaignStore({ ...cur, campaigns: nextCampaigns });
    setStore(readCampaignStore());
    setReviewCampaign(null);
    setReviewerNote('');
    pushToast(
      decision === 'approved'
        ? `Campaign "${reviewCampaign.name}" di-OK & otomatis aktif di Monitoring.`
        : decision === 'revision'
          ? `Campaign "${reviewCampaign.name}" dikembalikan untuk Revisi.`
          : `Campaign "${reviewCampaign.name}" ditolak (NOK).`,
      decision === 'approved' ? 'success' : 'info'
    );
  };

  const handleDeleteCampaign = async (cmp: CampaignRecord) => {
    const cur = readCampaignStore();
    await writeCampaignStore({
      ...cur,
      campaigns: cur.campaigns.filter((c) => c.id !== cmp.id),
    });
    setStore(readCampaignStore());
    pushToast(`Campaign "${cmp.name}" dihapus.`, 'info');
  };

  // ==================== HANDLERS: MONITORING ====================

  const openRealizationModal = (cmp: CampaignRecord) => {
    setRealizationCampaign(cmp);
    setRProgressPct(String(cmp.progressPct ?? 0));
    setRExecStatus(cmp.executionStatus);
    setRActualCost(cmp.actualCost ? formatCommaInt(cmp.actualCost) : '');
    setRActualVisits(cmp.actualVisits ? formatCommaInt(cmp.actualVisits) : '');
    setRActualDeals(cmp.actualDeals ? formatCommaInt(cmp.actualDeals) : '');
    setRActualVouchersDist(
      cmp.actualVouchersDistributed ? formatCommaInt(cmp.actualVouchersDistributed) : ''
    );
    setRActualVouchersRedeem(
      cmp.actualVouchersRedeemed ? formatCommaInt(cmp.actualVouchersRedeemed) : ''
    );
    setRActualSales(cmp.actualSales ? formatCommaInt(cmp.actualSales) : '');
    setRCommissionFee(cmp.commissionFeeTotal ? formatCommaInt(cmp.commissionFeeTotal) : '');
    setRFieldNotes(cmp.fieldNotes || '');
    setRNextFollowUp(cmp.nextFollowUpISO || '');
  };

  const handleSaveRealization = async (e: React.FormEvent, markCompleted?: boolean) => {
    e.preventDefault();
    if (!realizationCampaign) return;

    const nowISO = new Date().toISOString();
    const cur = readCampaignStore();
    const finalStatus: CampaignExecutionStatus = markCompleted ? 'completed' : rExecStatus;
    const rawPct = Math.min(100, Math.max(0, Math.round(Number(rProgressPct) || 0)));
    const finalPct = finalStatus === 'completed' ? 100 : rawPct;

    const nextCampaigns = cur.campaigns.map((c) => {
      if (c.id !== realizationCampaign.id) return c;
      return {
        ...c,
        executionStatus: finalStatus,
        progressPct: finalPct,
        actualCost: parseNumericInput(rActualCost),
        actualVisits: parseNumericInput(rActualVisits),
        actualDeals: parseNumericInput(rActualDeals),
        actualVouchersDistributed: parseNumericInput(rActualVouchersDist),
        actualVouchersRedeemed: parseNumericInput(rActualVouchersRedeem),
        actualSales: parseNumericInput(rActualSales),
        commissionFeeTotal: parseNumericInput(rCommissionFee),
        fieldNotes: rFieldNotes.trim(),
        nextFollowUpISO: rNextFollowUp || undefined,
        updatedAtISO: nowISO,
        history: [
          ...c.history,
          {
            id: `h-${Date.now()}`,
            action: 'updated' as const,
            byName: userName,
            note: `Update realisasi: progres ${finalPct}% (${getExecutionMeta(finalStatus).label}).`,
            atISO: nowISO,
          },
        ],
      };
    });

    await writeCampaignStore({ ...cur, campaigns: nextCampaigns });
    setStore(readCampaignStore());
    setRealizationCampaign(null);
    pushToast(
      finalStatus === 'completed'
        ? `Realisasi "${realizationCampaign.name}" selesai & siap dievaluasi di Report.`
        : `Progres realisasi "${realizationCampaign.name}" diperbarui (${finalPct}%).`,
      'success'
    );
  };

  // ==================== HANDLERS: REPORT & EXPORT ====================

  const openEvaluationModal = (cmp: CampaignRecord) => {
    setEvalCampaign(cmp);
    setEOutcome(cmp.finalOutcome || 'Efektif');
    setESummary(cmp.evaluationSummary || '');
    setELessons(cmp.lessonsLearned || '');
  };

  const handleSaveEvaluation = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!evalCampaign) return;
    const nowISO = new Date().toISOString();
    const cur = readCampaignStore();

    const nextCampaigns = cur.campaigns.map((c) => {
      if (c.id !== evalCampaign.id) return c;
      return {
        ...c,
        finalOutcome: eOutcome,
        evaluationSummary: eSummary.trim(),
        lessonsLearned: eLessons.trim(),
        evaluatedAtISO: nowISO,
        updatedAtISO: nowISO,
        history: [
          ...c.history,
          {
            id: `h-${Date.now()}`,
            action: 'evaluated' as const,
            byName: userName,
            note: `Evaluasi hasil disimpan (${eOutcome || 'Selesai'}).`,
            atISO: nowISO,
          },
        ],
      };
    });

    await writeCampaignStore({ ...cur, campaigns: nextCampaigns });
    setStore(readCampaignStore());
    setEvalCampaign(null);
    pushToast(`Evaluasi campaign "${evalCampaign.name}" berhasil disimpan.`, 'success');
  };

  const buildExportRows = () =>
    reportRows.map((c, idx) => {
      const achSalesPct = c.targetSales > 0 ? Math.round((c.actualSales / c.targetSales) * 100) : 0;
      const roiPct =
        c.actualCost > 0 ? Math.round(((c.actualSales - c.actualCost) / c.actualCost) * 100) : 0;
      return {
        No: idx + 1,
        Kode: c.code,
        'Nama Campaign': c.name,
        Skala: getScaleMeta(c.scale).label,
        Kategori: c.category,
        Periode: formatPeriodRange(c.startDateISO, c.endDateISO),
        Lokasi: c.location,
        PIC: c.picName,
        'Status Eksekusi': getExecutionMeta(c.executionStatus).label,
        'Progres %': c.progressPct,
        'Budget (Rp)': c.budget,
        'Realisasi Biaya (Rp)': c.actualCost,
        'Target Sales (Rp)': c.targetSales,
        'Realisasi Sales (Rp)': c.actualSales,
        'Ach Sales %': achSalesPct,
        'ROI %': roiPct,
        'Kunjungan / Approach': c.actualVisits,
        'Deal Kerjasama': c.actualDeals,
        'Voucher Dibagikan': c.actualVouchersDistributed,
        'Voucher Terpakai': c.actualVouchersRedeemed,
        'Commission Fee (Rp)': c.commissionFeeTotal,
        'Hasil Akhir': c.finalOutcome || '-',
        'Ringkasan Evaluasi': c.evaluationSummary || '-',
        'Pembelajaran': c.lessonsLearned || '-',
      };
    });

  const handleExportExcel = () => {
    const rows = buildExportRows();
    if (rows.length === 0) {
      pushToast('Tidak ada data campaign untuk diekspor.', 'info');
      return;
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Campaign Report');
    XLSX.writeFile(wb, `Campaign_Report_${todayISO}.xlsx`);
    pushToast('Report Campaign berhasil diekspor ke Excel (.xlsx).', 'success');
  };

  const handleExportCsv = () => {
    const rows = buildExportRows();
    if (rows.length === 0) {
      pushToast('Tidak ada data campaign untuk diekspor.', 'info');
      return;
    }
    const headers = Object.keys(rows[0]);
    const matrix = rows.map((r) => headers.map((h) => r[h as keyof typeof r] ?? ''));
    exportToCSV(`Campaign_Report_${todayISO}.csv`, headers, matrix);
    pushToast('Report Campaign berhasil diekspor ke CSV.', 'success');
  };

  const headerConfig =
    mode === 'submission'
      ? {
          icon: <FileText className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
          title: 'Campaign · Submission',
          badge: `${submissionStats.total} Pengajuan`,
        }
      : mode === 'monitoring'
        ? {
            icon: <ShieldCheck className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
            title: 'Campaign · Monitoring',
            badge: `${monitoringStats.activeCount} Berjalan · ${monitoringStats.total} Total`,
          }
        : {
            icon: <FileBarChart2 className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
            title: 'Campaign · Report',
            badge: `${reportAnalytics.totalCount} Campaign`,
          };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Header (Icon + Main Title + Badge — No Subtitles) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 sm:px-5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
            {headerConfig.icon}
          </div>
          <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight truncate">
            {headerConfig.title}
          </h1>
          <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-indigo-950/60 dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/50 whitespace-nowrap">
            {headerConfig.badge}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Quick Submenu Switcher */}
          <div className="inline-flex items-center p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 gap-1">
            {(
              [
                { id: 'crm-campaign-pengajuan', key: 'submission', label: 'Submission' },
                { id: 'crm-campaign-monitoring', key: 'monitoring', label: 'Monitoring' },
                { id: 'crm-campaign-report', key: 'report', label: 'Report' },
              ] as const
            ).map((tab) => {
              const active = mode === tab.key;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => selectNavNode('marketing', tab.id)}
                  className={`px-3 py-1 rounded-lg text-xs font-bold transition-colors whitespace-nowrap ${
                    active
                      ? 'bg-[#5C4E0E] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                      : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/50 dark:hover:bg-slate-800'
                  }`}
                >
                  {tab.label}
                </button>
              );
            })}
          </div>

          <TableRefreshButton size="sm" />

          {mode === 'submission' && (
            <button
              type="button"
              onClick={() => openCreateModal()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors shadow-xs"
            >
              <Plus className="w-4 h-4" />
              <span>Ajukan Campaign</span>
            </button>
          )}
          {mode === 'report' && (
            <>
              <button
                type="button"
                onClick={handleExportCsv}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-xs font-bold transition-colors"
              >
                <Download className="w-3.5 h-3.5" />
                <span>CSV</span>
              </button>
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors shadow-xs"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Export Excel</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* ==================== MODE 1: SUBMISSION ==================== */}
      {mode === 'submission' && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                label: 'Total Pengajuan',
                val: formatCommaInt(submissionStats.total),
                icon: <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Menunggu Approval',
                val: formatCommaInt(submissionStats.pending),
                icon: <ClipboardCheck className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
              },
              {
                label: 'OK / Disetujui',
                val: formatCommaInt(submissionStats.approved),
                icon: <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Revisi / NOK',
                val: formatCommaInt(submissionStats.revOrNok),
                icon: <RotateCcw className="w-4 h-4 text-rose-600 dark:text-rose-400" />,
              },
            ].map((card) => (
              <div
                key={card.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex items-center justify-between gap-3"
              >
                <div className="min-w-0">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                    {card.label}
                  </div>
                  <div className="text-lg font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5">
                    {card.val}
                  </div>
                </div>
                <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                  {card.icon}
                </div>
              </div>
            ))}
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-2 flex-1 min-w-0">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Cari nama campaign, lokasi, PIC..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500"
                />
              </div>

              <select
                value={scaleFilter}
                onChange={(e) => setScaleFilter(e.target.value as 'all' | CampaignScale)}
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua Skala</option>
                <option value="large">Kampanye Besar</option>
                <option value="small">Kampanye Kecil / Taktikal</option>
              </select>

              <select
                value={approvalFilter}
                onChange={(e) =>
                  setApprovalFilter(e.target.value as 'all' | CampaignApprovalStatus)
                }
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua Status Approval</option>
                <option value="pending">Menunggu Approval</option>
                <option value="approved">OK / Disetujui</option>
                <option value="revision">Revisi</option>
                <option value="rejected">NOK / Ditolak</option>
              </select>
            </div>

            <button
              type="button"
              onClick={() => openCreateModal('travel-umroh')}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#DDD5B8] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-amber-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-xs font-bold transition-colors"
            >
              <Sparkles className="w-3.5 h-3.5" />
              <span>Preset: Travel Umroh</span>
            </button>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Campaign &amp; Kategori</th>
                    <th className="py-3 px-3">Skala</th>
                    <th className="py-3 px-3">Periode &amp; Area</th>
                    <th className="py-3 px-3 text-right">Anggaran</th>
                    <th className="py-3 px-3">Target KPI &amp; Mekanisme</th>
                    <th className="py-3 px-3">PIC</th>
                    <th className="py-3 px-3 text-center">Status Approval</th>
                    <th className="py-3 px-3.5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {filteredSubmissions.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="py-10 text-center text-slate-400 dark:text-slate-500">
                        Belum ada pengajuan campaign. Klik &ldquo;+ Ajukan Campaign&rdquo;.
                      </td>
                    </tr>
                  ) : (
                    filteredSubmissions.map((cmp) => {
                      const scaleMeta = getScaleMeta(cmp.scale);
                      const apprMeta = getApprovalMeta(cmp.approvalStatus);
                      return (
                        <tr
                          key={cmp.id}
                          className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3.5 min-w-[220px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {cmp.name}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {cmp.code} · {cmp.category}
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${scaleMeta.badgeClass}`}
                            >
                              {scaleMeta.label}
                            </span>
                          </td>
                          <td className="py-3 px-3 min-w-[180px] text-slate-700 dark:text-slate-200">
                            <div className="font-medium">
                              {formatPeriodRange(cmp.startDateISO, cmp.endDateISO)}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 flex items-center gap-1 mt-0.5">
                              <MapPin className="w-3 h-3 shrink-0" />
                              <span className="truncate max-w-[190px]">{cmp.location}</span>
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatWholeIDR(cmp.budget)}
                          </td>
                          <td className="py-3 px-3 min-w-[230px] max-w-[280px]">
                            <div className="text-slate-800 dark:text-slate-100 font-medium line-clamp-2">
                              {cmp.targetSummary}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 line-clamp-2 mt-0.5">
                              {cmp.schemeMechanism}
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap font-semibold text-[#5C4E0E] dark:text-white">
                            {cmp.picName}
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${apprMeta.badgeClass}`}
                            >
                              {apprMeta.label}
                            </span>
                            {cmp.reviewerNote && (
                              <div
                                title={cmp.reviewerNote}
                                className="text-[10px] text-slate-500 dark:text-slate-400 max-w-[160px] truncate mt-1 mx-auto"
                              >
                                {cmp.reviewerNote}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-3.5 text-center whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => {
                                  setReviewCampaign(cmp);
                                  setReviewerNote(cmp.reviewerNote || '');
                                  setReviewError('');
                                }}
                                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border transition-colors ${
                                  cmp.approvalStatus === 'pending'
                                    ? 'bg-amber-600 hover:bg-amber-700 text-white border-amber-600'
                                    : 'bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 border-[#E8E2CC] dark:border-slate-700 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700'
                                }`}
                              >
                                {cmp.approvalStatus === 'pending' ? (
                                  <>
                                    <ClipboardCheck className="w-3.5 h-3.5" />
                                    <span>Approval</span>
                                  </>
                                ) : (
                                  <>
                                    <Eye className="w-3.5 h-3.5" />
                                    <span>Detail</span>
                                  </>
                                )}
                              </button>
                              {cmp.approvalStatus === 'revision' && (
                                <button
                                  type="button"
                                  onClick={() => openEditModal(cmp)}
                                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-[11px] font-semibold bg-orange-600 hover:bg-orange-700 text-white"
                                >
                                  <Edit3 className="w-3.5 h-3.5" />
                                  <span>Edit</span>
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() => void handleDeleteCampaign(cmp)}
                                title="Hapus pengajuan"
                                className="p-1.5 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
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

      {/* ==================== MODE 2: MONITORING ==================== */}
      {mode === 'monitoring' && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                label: 'Campaign Aktif / Total OK',
                val: `${formatCommaInt(monitoringStats.activeCount)} / ${formatCommaInt(monitoringStats.total)}`,
                icon: <Activity className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Rata-rata Progres',
                val: `${monitoringStats.avgProgress}%`,
                icon: <TrendingUp className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Approach / Deal Travel',
                val: `${formatCommaInt(monitoringStats.totalVisits)} / ${formatCommaInt(monitoringStats.totalDeals)} Deal`,
                icon: <Target className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
              },
              {
                label: 'Voucher Redeem · Comm. Fee',
                val: `${formatCommaInt(monitoringStats.totalVouchersRedeem)} · ${formatWholeIDR(monitoringStats.totalCommission)}`,
                icon: <Award className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
              },
            ].map((card) => (
              <div
                key={card.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex items-center justify-between gap-3"
              >
                <div className="min-w-0">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                    {card.label}
                  </div>
                  <div className="text-base sm:text-lg font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5 truncate">
                    {card.val}
                  </div>
                </div>
                <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                  {card.icon}
                </div>
              </div>
            ))}
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-2 flex-1 min-w-0">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Cari campaign, area, catatan..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500"
                />
              </div>

              <select
                value={scaleFilter}
                onChange={(e) => setScaleFilter(e.target.value as 'all' | CampaignScale)}
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua Skala</option>
                <option value="large">Kampanye Besar</option>
                <option value="small">Kampanye Kecil / Taktikal</option>
              </select>

              <select
                value={execFilter}
                onChange={(e) =>
                  setExecFilter(e.target.value as 'all' | CampaignExecutionStatus)
                }
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua Status</option>
                <option value="scheduled">Terjadwal</option>
                <option value="active">Berjalan</option>
                <option value="completed">Selesai</option>
              </select>

              <select
                value={picFilter}
                onChange={(e) => setPicFilter(e.target.value)}
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua PIC</option>
                {picOptions.map((pic) => (
                  <option key={pic} value={pic}>
                    {pic}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Campaign &amp; Skala</th>
                    <th className="py-3 px-3">PIC &amp; Periode</th>
                    <th className="py-3 px-3 min-w-[150px]">Progres (%)</th>
                    <th className="py-3 px-3">Realisasi vs Target</th>
                    <th className="py-3 px-3">Skema Lapangan (Travel / Voucher / Fee)</th>
                    <th className="py-3 px-3">Catatan Lapangan</th>
                    <th className="py-3 px-3 text-center">Status</th>
                    <th className="py-3 px-3.5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {monitoringRows.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="py-10 text-center text-slate-400 dark:text-slate-500">
                        Belum ada campaign berstatus OK untuk dimonitoring.
                      </td>
                    </tr>
                  ) : (
                    monitoringRows.map((cmp) => {
                      const scaleMeta = getScaleMeta(cmp.scale);
                      const execMeta = getExecutionMeta(cmp.executionStatus);
                      const pct = Math.min(100, Math.max(0, cmp.progressPct || 0));
                      return (
                        <tr
                          key={cmp.id}
                          className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3.5 min-w-[210px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {cmp.name}
                            </div>
                            <div className="flex flex-wrap items-center gap-1.5 mt-1">
                              <span
                                className={`inline-flex items-center px-2 py-0.2 rounded-full text-[10px] font-bold border ${scaleMeta.badgeClass}`}
                              >
                                {scaleMeta.label}
                              </span>
                              <span className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                                {cmp.code}
                              </span>
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <div className="font-semibold text-[#5C4E0E] dark:text-white">
                              {cmp.picName}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              {formatPeriodRange(cmp.startDateISO, cmp.endDateISO)}
                            </div>
                          </td>
                          <td className="py-3 px-3 min-w-[150px]">
                            <div className="flex items-center justify-between text-[11px] font-mono-num font-bold mb-1">
                              <span className="text-[#5C4E0E] dark:text-white">{pct}%</span>
                              <span className="text-[#7A6A22] dark:text-slate-400">
                                {formatWholeIDR(cmp.actualCost)} / {formatWholeIDR(cmp.budget)}
                              </span>
                            </div>
                            <div className="w-full h-2 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden">
                              <div
                                className={`h-full rounded-full transition-all ${
                                  pct >= 100
                                    ? 'bg-sky-500'
                                    : pct >= 60
                                      ? 'bg-emerald-500'
                                      : 'bg-[#5C4E0E] dark:bg-[#F9A602]'
                                }`}
                                style={{ width: `${pct}%` }}
                              />
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap font-mono-num">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              Sales: {formatWholeIDR(cmp.actualSales)}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              Target: {formatWholeIDR(cmp.targetSales)}
                            </div>
                          </td>
                          <td className="py-3 px-3 min-w-[200px] font-mono-num text-[11px]">
                            {(cmp.targetVisits > 0 || cmp.actualVisits > 0) && (
                              <div className="text-slate-700 dark:text-slate-200">
                                Travel: <span className="font-bold">{formatCommaInt(cmp.actualVisits)}</span>
                                {cmp.targetVisits > 0 ? `/${formatCommaInt(cmp.targetVisits)}` : ''} · Deal:{' '}
                                <span className="font-bold text-emerald-700 dark:text-emerald-400">
                                  {formatCommaInt(cmp.actualDeals)}
                                </span>
                              </div>
                            )}
                            <div className="text-slate-700 dark:text-slate-200">
                              Voucher: <span className="font-bold">{formatCommaInt(cmp.actualVouchersRedeemed)}</span>
                              /{formatCommaInt(cmp.actualVouchersDistributed)}
                              {cmp.commissionFeeTotal > 0 && (
                                <span className="ml-1.5 text-amber-700 dark:text-amber-300 font-bold">
                                  · Fee {formatWholeIDR(cmp.commissionFeeTotal)}
                                </span>
                              )}
                            </div>
                          </td>
                          <td className="py-3 px-3 min-w-[180px] max-w-[240px] text-slate-600 dark:text-slate-300">
                            <div className="line-clamp-2">{cmp.fieldNotes || '-'}</div>
                            {cmp.nextFollowUpISO && (
                              <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-amber-300 mt-0.5">
                                Next FU: {formatDateID(cmp.nextFollowUpISO)}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${execMeta.badgeClass}`}
                            >
                              {execMeta.label}
                            </span>
                          </td>
                          <td className="py-3 px-3.5 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openRealizationModal(cmp)}
                              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold transition-colors"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                              <span>Update Realisasi</span>
                            </button>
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

      {/* ==================== MODE 3: REPORT ==================== */}
      {mode === 'report' && (
        <>
          {/* Top 4 KPI Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                label: 'Total Campaign',
                val: `${formatCommaInt(reportAnalytics.totalCount)} (${formatCommaInt(reportAnalytics.completedCount)} Selesai)`,
                icon: <Layers className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Budget vs Realisasi Biaya',
                val: `${formatWholeIDR(reportAnalytics.totalActualCost)} / ${formatWholeIDR(reportAnalytics.totalBudget)}`,
                icon: <BarChart3 className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
              },
              {
                label: 'Capaian Sales vs Target',
                val: `${formatWholeIDR(reportAnalytics.totalActualSales)} (${reportAnalytics.salesAchPct}%)`,
                icon: <TrendingUp className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Tingkat Penyelesaian',
                val: `${reportAnalytics.completionRatePct}%`,
                icon: <CheckCircle2 className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
              },
            ].map((card) => (
              <div
                key={card.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex items-center justify-between gap-3"
              >
                <div className="min-w-0">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                    {card.label}
                  </div>
                  <div className="text-sm sm:text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5 truncate">
                    {card.val}
                  </div>
                </div>
                <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                  {card.icon}
                </div>
              </div>
            ))}
          </div>

          {/* Scale Comparison: Kampanye Besar vs Kampanye Kecil / Taktikal */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {(
              [
                {
                  title: 'Kampanye Besar',
                  data: reportAnalytics.large,
                  badgeCls:
                    'bg-indigo-100 text-indigo-900 border-indigo-300 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-700/70',
                },
                {
                  title: 'Kampanye Kecil / Taktikal',
                  data: reportAnalytics.small,
                  badgeCls:
                    'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70',
                },
              ] as const
            ).map((grp) => {
              const ach =
                grp.data.targetSales > 0
                  ? Math.round((grp.data.actualSales / grp.data.targetSales) * 100)
                  : 0;
              const roi =
                grp.data.actualCost > 0
                  ? Math.round(((grp.data.actualSales - grp.data.actualCost) / grp.data.actualCost) * 100)
                  : 0;
              const avgProg =
                grp.data.count > 0 ? Math.round(grp.data.progressSum / grp.data.count) : 0;
              return (
                <div
                  key={grp.title}
                  className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-2.5"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span
                      className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-bold border ${grp.badgeCls}`}
                    >
                      {grp.title}
                    </span>
                    <span className="text-xs font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
                      {formatCommaInt(grp.data.count)} Campaign · Avg Progres {avgProg}%
                    </span>
                  </div>
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                    <div className="rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 p-2.5">
                      <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-semibold">
                        Realisasi Biaya
                      </div>
                      <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                        {formatWholeIDR(grp.data.actualCost)}
                      </div>
                    </div>
                    <div className="rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 p-2.5">
                      <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-semibold">
                        Realisasi Sales
                      </div>
                      <div className="font-mono-num font-bold text-emerald-700 dark:text-emerald-400 mt-0.5">
                        {formatWholeIDR(grp.data.actualSales)}
                      </div>
                    </div>
                    <div className="rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 p-2.5">
                      <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-semibold">
                        Ach Sales %
                      </div>
                      <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                        {ach}%
                      </div>
                    </div>
                    <div className="rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 p-2.5">
                      <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 font-semibold">
                        ROI / Voucher
                      </div>
                      <div className="font-mono-num font-bold text-sky-700 dark:text-sky-300 mt-0.5">
                        {roi}% · {formatCommaInt(grp.data.vouchersRedeemed)} vcr
                      </div>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Report Filters */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-2 flex-1 min-w-0">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Cari nama campaign, lokasi, PIC..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500"
                />
              </div>

              <select
                value={scaleFilter}
                onChange={(e) => setScaleFilter(e.target.value as 'all' | CampaignScale)}
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium"
              >
                <option value="all">Semua Skala</option>
                <option value="large">Kampanye Besar</option>
                <option value="small">Kampanye Kecil / Taktikal</option>
              </select>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602]">
                <CalendarDays className="w-3.5 h-3.5" />
                <span>Periode</span>
              </div>
              <select
                value={reportMonth}
                onChange={(e) => setReportMonth(e.target.value)}
                aria-label="Filter Bulan Report Campaign"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Semua Bulan</option>
                {MONTH_OPTIONS.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
              <select
                value={reportYear}
                onChange={(e) => setReportYear(e.target.value)}
                aria-label="Filter Tahun Report Campaign"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold"
              >
                <option value="all">Semua Tahun</option>
                {reportYearOptions.map((yr) => (
                  <option key={yr} value={yr}>
                    {yr}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Report Table */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Campaign &amp; Skala</th>
                    <th className="py-3 px-3">Periode &amp; PIC</th>
                    <th className="py-3 px-3 text-right">Budget vs Biaya</th>
                    <th className="py-3 px-3 text-right">Sales &amp; Ach%</th>
                    <th className="py-3 px-3 text-right">ROI%</th>
                    <th className="py-3 px-3">Evaluasi &amp; Hasil Akhir</th>
                    <th className="py-3 px-3.5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {reportRows.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="py-10 text-center text-slate-400 dark:text-slate-500">
                        Tidak ada data report campaign untuk filter ini.
                      </td>
                    </tr>
                  ) : (
                    reportRows.map((cmp) => {
                      const scaleMeta = getScaleMeta(cmp.scale);
                      const execMeta = getExecutionMeta(cmp.executionStatus);
                      const achPct =
                        cmp.targetSales > 0
                          ? Math.round((cmp.actualSales / cmp.targetSales) * 100)
                          : 0;
                      const roiPct =
                        cmp.actualCost > 0
                          ? Math.round(((cmp.actualSales - cmp.actualCost) / cmp.actualCost) * 100)
                          : 0;
                      return (
                        <tr
                          key={cmp.id}
                          className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3.5 min-w-[210px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {cmp.name}
                            </div>
                            <div className="flex flex-wrap items-center gap-1.5 mt-1">
                              <span
                                className={`inline-flex items-center px-2 py-0.2 rounded-full text-[10px] font-bold border ${scaleMeta.badgeClass}`}
                              >
                                {scaleMeta.label}
                              </span>
                              <span
                                className={`inline-flex items-center px-2 py-0.2 rounded-full text-[10px] font-bold border ${execMeta.badgeClass}`}
                              >
                                {execMeta.label} ({cmp.progressPct}%)
                              </span>
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <div className="font-semibold text-[#5C4E0E] dark:text-white">
                              {cmp.picName}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              {formatPeriodRange(cmp.startDateISO, cmp.endDateISO)}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num whitespace-nowrap">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {formatWholeIDR(cmp.actualCost)}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              Budget: {formatWholeIDR(cmp.budget)}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num whitespace-nowrap">
                            <div className="font-bold text-emerald-700 dark:text-emerald-400">
                              {formatWholeIDR(cmp.actualSales)} ({achPct}%)
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              Target: {formatWholeIDR(cmp.targetSales)}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num font-bold whitespace-nowrap">
                            <span
                              className={
                                roiPct >= 100
                                  ? 'text-emerald-700 dark:text-emerald-400'
                                  : roiPct > 0
                                    ? 'text-sky-700 dark:text-sky-300'
                                    : 'text-rose-600 dark:text-rose-400'
                              }
                            >
                              {roiPct}%
                            </span>
                          </td>
                          <td className="py-3 px-3 min-w-[220px] max-w-[280px]">
                            <div className="flex items-center gap-1.5 mb-0.5">
                              <span className="px-2 py-0.2 rounded-full text-[10px] font-bold bg-[#FDF9EC] dark:bg-slate-800 border border-[#DDD5B8] dark:border-slate-700 text-[#5C4E0E] dark:text-amber-300">
                                {cmp.finalOutcome || 'Belum Dievaluasi'}
                              </span>
                            </div>
                            <div className="text-[11px] text-slate-600 dark:text-slate-300 line-clamp-2">
                              {cmp.evaluationSummary || cmp.fieldNotes || '-'}
                            </div>
                          </td>
                          <td className="py-3 px-3.5 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openEvaluationModal(cmp)}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[11px] font-bold"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                              <span>Evaluasi</span>
                            </button>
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

      {/* ==================== MODAL: AJUKAN / EDIT CAMPAIGN ==================== */}
      {formOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-2xl max-h-[90vh] overflow-y-auto shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 sticky top-0 bg-white dark:bg-[#151C2C] z-10">
              <div className="flex items-center gap-2.5">
                <Sparkles className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  {editingCampaign ? 'Edit & Ajukan Ulang Campaign' : 'Ajukan Campaign Baru'}
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setFormOpen(false)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={(e) => void handleSaveSubmission(e)} className="p-5 space-y-3.5 text-xs">
              {formError && (
                <div className="p-2.5 rounded-xl bg-rose-50 dark:bg-rose-950/50 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300 font-semibold">
                  {formError}
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Skala Campaign *
                  </label>
                  <select
                    value={fScale}
                    onChange={(e) => setFScale(e.target.value as CampaignScale)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-semibold"
                  >
                    <option value="small">Kampanye Kecil / Taktikal</option>
                    <option value="large">Kampanye Besar</option>
                  </select>
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Kategori / Kanal *
                  </label>
                  <select
                    value={fCategory}
                    onChange={(e) => setFCategory(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {CAMPAIGN_CATEGORIES.map((cat) => (
                      <option key={cat} value={cat}>
                        {cat}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Nama Campaign *
                </label>
                <input
                  type="text"
                  value={fName}
                  onChange={(e) => setFName(e.target.value)}
                  placeholder="Contoh: Approach Door-to-Door Travel Umroh — Voucher & Fee"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Periode (Awal – Akhir) *
                  </label>
                  <SingleCalendarRangePicker
                    mode="range"
                    locale="id"
                    startDate={fStartDate}
                    endDate={fEndDate}
                    onChangeRange={(s, e) => {
                      setFStartDate(s);
                      setFEndDate(e);
                    }}
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Lokasi / Area Target *
                  </label>
                  <input
                    type="text"
                    value={fLocation}
                    onChange={(e) => setFLocation(e.target.value)}
                    placeholder="Contoh: Surabaya Selatan & Sidoarjo"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    PIC / Pengaju *
                  </label>
                  <input
                    type="text"
                    value={fPicName}
                    onChange={(e) => setFPicName(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Anggaran / Budget (Rp) *
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={fBudget}
                    onChange={(e) => setFBudget(formatInputCommaInt(e.target.value))}
                    placeholder="10,000,000"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num font-bold"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Target Kunjungan / Mitra
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={fTargetVisits}
                    onChange={(e) => setFTargetVisits(formatInputCommaInt(e.target.value))}
                    placeholder="20"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Target Voucher
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={fTargetVouchers}
                    onChange={(e) => setFTargetVouchers(formatInputCommaInt(e.target.value))}
                    placeholder="500"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Target Sales (Rp)
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={fTargetSales}
                    onChange={(e) => setFTargetSales(formatInputCommaInt(e.target.value))}
                    placeholder="150,000,000"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Ringkasan Target KPI / Output
                </label>
                <input
                  type="text"
                  value={fTargetSummary}
                  onChange={(e) => setFTargetSummary(e.target.value)}
                  placeholder="Contoh: 20 travel umroh dikunjungi, 8 MoU deal, 500 voucher jamaah"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Mekanisme Skema (Voucher Belanja &amp; Commission Fee)
                </label>
                <textarea
                  rows={2}
                  value={fSchemeMechanism}
                  onChange={(e) => setFSchemeMechanism(e.target.value)}
                  placeholder="Contoh: Voucher belanja Rp 50,000/jamaah + Commission Fee 5% untuk pihak travel"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Tambahan
                </label>
                <textarea
                  rows={2}
                  value={fNotes}
                  onChange={(e) => setFNotes(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setFormOpen(false)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 font-bold"
                >
                  <Send className="w-3.5 h-3.5" />
                  <span>{editingCampaign ? 'Ajukan Ulang' : 'Simpan & Ajukan'}</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== MODAL: APPROVAL / DETAIL ==================== */}
      {reviewCampaign && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-xl max-h-[90vh] overflow-y-auto shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 sticky top-0 bg-white dark:bg-[#151C2C]">
              <div className="flex items-center gap-2">
                <ClipboardCheck className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  Detail &amp; Approval Campaign
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setReviewCampaign(null)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-3.5 text-xs">
              <div className="p-3.5 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 space-y-1.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-bold text-sm text-[#5C4E0E] dark:text-white">
                    {reviewCampaign.name}
                  </span>
                  <span
                    className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${getScaleMeta(reviewCampaign.scale).badgeClass}`}
                  >
                    {getScaleMeta(reviewCampaign.scale).label}
                  </span>
                </div>
                <div className="text-[#7A6A22] dark:text-slate-400">
                  {reviewCampaign.code} · {reviewCampaign.category} · PIC: {reviewCampaign.picName}
                </div>
                <div className="text-slate-700 dark:text-slate-200">
                  Periode: {formatPeriodRange(reviewCampaign.startDateISO, reviewCampaign.endDateISO)} ·{' '}
                  {reviewCampaign.location}
                </div>
                <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300">
                  Anggaran: {formatWholeIDR(reviewCampaign.budget)} · Target Sales:{' '}
                  {formatWholeIDR(reviewCampaign.targetSales)}
                </div>
              </div>

              <div className="space-y-1.5">
                <div className="font-bold text-[#5C4E0E] dark:text-slate-200">Target KPI:</div>
                <div className="text-slate-700 dark:text-slate-300">{reviewCampaign.targetSummary}</div>
                <div className="font-bold text-[#5C4E0E] dark:text-slate-200 pt-1">
                  Mekanisme Skema:
                </div>
                <div className="text-slate-700 dark:text-slate-300">
                  {reviewCampaign.schemeMechanism}
                </div>
              </div>

              {reviewError && (
                <div className="p-2.5 rounded-xl bg-rose-50 dark:bg-rose-950/50 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300 font-semibold">
                  {reviewError}
                </div>
              )}

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Reviewer (Wajib untuk Revisi / NOK)
                </label>
                <textarea
                  rows={2}
                  value={reviewerNote}
                  onChange={(e) => setReviewerNote(e.target.value)}
                  placeholder="Tulis catatan persetujuan, poin revisi, atau alasan penolakan..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div className="flex flex-wrap justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => void handleApprovalDecision('rejected')}
                  className="inline-flex items-center gap-1 px-3.5 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white font-bold"
                >
                  <XCircle className="w-3.5 h-3.5" />
                  <span>NOK</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleApprovalDecision('revision')}
                  className="inline-flex items-center gap-1 px-3.5 py-2 rounded-xl bg-orange-600 hover:bg-orange-700 text-white font-bold"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Revisi</span>
                </button>
                <button
                  type="button"
                  onClick={() => void handleApprovalDecision('approved')}
                  className="inline-flex items-center gap-1 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold"
                >
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  <span>OK (Setujui)</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL: UPDATE REALISASI (MONITORING) ==================== */}
      {realizationCampaign && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-xl max-h-[90vh] overflow-y-auto shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 sticky top-0 bg-white dark:bg-[#151C2C]">
              <div className="flex items-center gap-2">
                <Activity className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  Update Realisasi Campaign
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setRealizationCampaign(null)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form
              onSubmit={(e) => void handleSaveRealization(e, false)}
              className="p-5 space-y-3.5 text-xs"
            >
              <div className="p-3 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 font-bold text-[#5C4E0E] dark:text-white">
                {realizationCampaign.name}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Progres (%)
                  </label>
                  <input
                    type="number"
                    min={0}
                    max={100}
                    value={rProgressPct}
                    onChange={(e) => setRProgressPct(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num font-bold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Status Pelaksanaan
                  </label>
                  <select
                    value={rExecStatus}
                    onChange={(e) => setRExecStatus(e.target.value as CampaignExecutionStatus)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-semibold"
                  >
                    <option value="scheduled">Terjadwal</option>
                    <option value="active">Berjalan</option>
                    <option value="completed">Selesai (Dorong ke Report)</option>
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi Biaya (Rp)
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualCost}
                    onChange={(e) => setRActualCost(formatInputCommaInt(e.target.value))}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi Sales (Rp)
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualSales}
                    onChange={(e) => setRActualSales(formatInputCommaInt(e.target.value))}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num font-bold"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Travel Di-Approach
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualVisits}
                    onChange={(e) => setRActualVisits(formatInputCommaInt(e.target.value))}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Deal Kerjasama
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualDeals}
                    onChange={(e) => setRActualDeals(formatInputCommaInt(e.target.value))}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Voucher Dibagi
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualVouchersDist}
                    onChange={(e) => setRActualVouchersDist(formatInputCommaInt(e.target.value))}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Voucher Redeem
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rActualVouchersRedeem}
                    onChange={(e) => setRActualVouchersRedeem(formatInputCommaInt(e.target.value))}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Commission Fee Berjalan (Rp)
                  </label>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={rCommissionFee}
                    onChange={(e) => setRCommissionFee(formatInputCommaInt(e.target.value))}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Next Follow-Up
                  </label>
                  <input
                    type="date"
                    value={rNextFollowUp}
                    onChange={(e) => setRNextFollowUp(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Kendala &amp; Tindak Lanjut Lapangan
                </label>
                <textarea
                  rows={2}
                  value={rFieldNotes}
                  onChange={(e) => setRFieldNotes(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div className="flex flex-wrap justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setRealizationCampaign(null)}
                  className="px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 font-bold"
                >
                  Simpan Progres
                </button>
                {realizationCampaign.executionStatus !== 'completed' && (
                  <button
                    type="button"
                    onClick={(e) => void handleSaveRealization(e, true)}
                    className="inline-flex items-center gap-1 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold"
                  >
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>Selesai &amp; Masuk Report</span>
                  </button>
                )}
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== MODAL: EVALUASI HASIL (REPORT) ==================== */}
      {evalCampaign && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-lg shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800">
              <div className="flex items-center gap-2">
                <Award className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                  Evaluasi Hasil Campaign
                </h2>
              </div>
              <button
                type="button"
                onClick={() => setEvalCampaign(null)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={(e) => void handleSaveEvaluation(e)} className="p-5 space-y-3.5 text-xs">
              <div className="p-3 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 font-bold text-[#5C4E0E] dark:text-white">
                {evalCampaign.name}
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Status Efektivitas / Hasil Akhir
                </label>
                <select
                  value={eOutcome}
                  onChange={(e) => setEOutcome(e.target.value as CampaignOutcome)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-semibold"
                >
                  {OUTCOME_OPTIONS.map((opt) => (
                    <option key={opt} value={opt}>
                      {opt}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Ringkasan Evaluasi &amp; ROI
                </label>
                <textarea
                  rows={3}
                  value={eSummary}
                  onChange={(e) => setESummary(e.target.value)}
                  placeholder="Ringkas pencapaian sales, rasio redeem voucher, dan efektivitas biaya..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Pembelajaran (Lessons Learned)
                </label>
                <textarea
                  rows={2}
                  value={eLessons}
                  onChange={(e) => setELessons(e.target.value)}
                  placeholder="Apa yang perlu dipertahankan atau diperbaiki pada campaign berikutnya?"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setEvalCampaign(null)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 font-bold"
                >
                  Simpan Evaluasi
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
