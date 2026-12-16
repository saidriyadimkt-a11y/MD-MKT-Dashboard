import React, { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertCircle,
  Bell,
  CalendarCheck2,
  CalendarDays,
  CalendarRange,
  CheckCircle2,
  ClipboardCheck,
  Clock,
  Download,
  Edit3,
  Eye,
  FileBarChart2,
  FileText,
  MapPin,
  Plus,
  RotateCcw,
  Search,
  Send,
  Trash2,
  TrendingUp,
  UserCheck,
  Users,
  X,
  XCircle,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  EVENT_MANAGEMENT_UPDATED_EVENT,
  EventCostItem,
  EventManagementStoreData,
  EventProposalRecord,
  EventProposalStatus,
  EventSalesAchievement,
  calcEventAutoSpd,
  calcEventDurationDays,
  generateProposalCode,
  getUnreadEventNotificationsForUser,
  hydrateEventManagementFromApi,
  isEventManagerUser,
  markEventNotificationsRead,
  readEventManagementStore,
  resolveActualGmPctForMonth,
  writeEventManagementStore,
} from '../../utils/eventManagementStorage';
import { formatDateID } from '../../utils/formatters';
import { getTodayISO } from '../../utils/currentDate';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';

export type EventViewMode = 'proposal' | 'schedule' | 'report';

interface EventManagementViewProps {
  mode: EventViewMode;
}

const EVENT_TYPES = [
  'Bazaar / Pameran',
  'Event Promo Toko',
  'Community & Kajian',
  'Roadshow / Pop-Up Booth',
  'Festival & Sponsorship',
  'Lainnya',
];

const SCHEDULE_MONTH_OPTIONS = [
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

function parseNumericInput(raw: string): number {
  const cleaned = String(raw || '')
    .replace(/[^\d.,-]/g, '')
    .trim();
  if (!cleaned) return 0;
  // Comma-grouped integer (e.g. "75,000,000")
  if (/^-?\d{1,3}(,\d{3})+$/.test(cleaned)) {
    return Number(cleaned.replace(/,/g, '')) || 0;
  }
  // Dot-grouped integer (e.g. "75.000.000")
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    return Number(cleaned.replace(/\./g, '').replace(',', '.')) || 0;
  }
  if (/^-?\d+,\d+$/.test(cleaned)) {
    return Number(cleaned.replace(',', '.')) || 0;
  }
  return Number(cleaned.replace(/,/g, '')) || 0;
}

function formatCommaInt(val: number): string {
  return Math.round(Number(val) || 0).toLocaleString('en-US', {
    maximumFractionDigits: 0,
  });
}

function formatInputCommaInt(raw: string): string {
  const digits = String(raw || '').replace(/[^\d]/g, '');
  if (!digits) return '';
  return Number(digits).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function formatWholeIDR(val: number): string {
  const rounded = Math.round(Number(val) || 0);
  if (rounded < 0) return `-Rp ${formatCommaInt(Math.abs(rounded))}`;
  return `Rp ${formatCommaInt(rounded)}`;
}

function getProfitStatusMeta(profit: number): { label: 'Untung' | 'Rugi' | 'Draw'; badgeClass: string } {
  const rounded = Math.round(profit);
  if (rounded > 0) {
    return {
      label: 'Untung',
      badgeClass:
        'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700',
    };
  }
  if (rounded < 0) {
    return {
      label: 'Rugi',
      badgeClass:
        'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700',
    };
  }
  return {
    label: 'Draw',
    badgeClass:
      'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700',
  };
}

function resolvePicList(prop: { picMembers?: string[]; picName?: string }): string[] {
  if (Array.isArray(prop.picMembers) && prop.picMembers.length > 0) {
    return prop.picMembers.map((x) => x.trim()).filter(Boolean);
  }
  return String(prop.picName || '')
    .split(/[\n,;]+/)
    .map((x) => x.replace(/^\d+\.\s*/, '').trim())
    .filter(Boolean);
}

function formatPeriodRange(startISO: string, endISO: string): string {
  if (!startISO && !endISO) return '-';
  if (startISO === endISO || !endISO) return formatDateID(startISO);
  return `${formatDateID(startISO)} – ${formatDateID(endISO)}`;
}

function getStatusMeta(status: EventProposalStatus): {
  label: string;
  badgeClass: string;
} {
  switch (status) {
    case 'pending_manager':
      return {
        label: 'Menunggu Approval Manager',
        badgeClass:
          'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70',
      };
    case 'approved':
      return {
        label: 'Disetujui (OK)',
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
        label: 'Ditolak (NOK)',
        badgeClass:
          'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700/70',
      };
    case 'completed':
      return {
        label: 'Selesai & Dilaporkan',
        badgeClass:
          'bg-sky-100 text-sky-900 border-sky-300 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-700/70',
      };
  }
}

export const EventManagementView: React.FC<EventManagementViewProps> = ({ mode }) => {
  const {
    currentUser,
    dailyPerfRecords,
    transactions,
    selectNavNode,
    pushToast,
  } = useRetailStore();

  const isManager = useMemo(() => isEventManagerUser(currentUser), [currentUser]);
  const todayISO = useMemo(() => getTodayISO(), []);

  const [store, setStore] = useState<EventManagementStoreData>(() => readEventManagementStore());
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'all' | EventProposalStatus>('all');
  const [scheduleMonth, setScheduleMonth] = useState<string>(() => todayISO.slice(5, 7));
  const [scheduleYear, setScheduleYear] = useState<string>(() => todayISO.slice(0, 4));
  const [reportMonth, setReportMonth] = useState<string>('all');
  const [reportYear, setReportYear] = useState<string>('all');

  // Proposal Create / Edit Modal
  const [formOpen, setFormOpen] = useState(false);
  const [editingProposal, setEditingProposal] = useState<EventProposalRecord | null>(null);
  const [fEventName, setFEventName] = useState('');
  const [fEventType, setFEventType] = useState(EVENT_TYPES[0]);
  const [fLocation, setFLocation] = useState('');
  const [fStartDate, setFStartDate] = useState(todayISO);
  const [fEndDate, setFEndDate] = useState(todayISO);
  const [fPicMembers, setFPicMembers] = useState<Array<{ id: string; name: string }>>([
    { id: 'pic-1', name: '' },
  ]);
  const [fTargetAudience, setFTargetAudience] = useState('');
  const [fTargetNs, setFTargetNs] = useState('');
  const [fTargetStd, setFTargetStd] = useState('');
  const [fTargetApc, setFTargetApc] = useState('');
  const [fCostItems, setFCostItems] = useState<Array<{ id: string; itemName: string; amountRaw: string }>>([
    { id: 'cost-1', itemName: 'Sewa Booth / Tempat', amountRaw: '' },
    { id: 'cost-2', itemName: 'Operasional & Perlengkapan', amountRaw: '' },
  ]);
  const [fNotes, setFNotes] = useState('');
  const [formError, setFormError] = useState('');

  // Manager Review / Detail Modal
  const [reviewProposal, setReviewProposal] = useState<EventProposalRecord | null>(null);
  const [decisionNote, setDecisionNote] = useState('');
  const [decisionError, setDecisionError] = useState('');

  // Sales Achievement Input Modal (in Event Schedule)
  const [salesModalProposal, setSalesModalProposal] = useState<EventProposalRecord | null>(null);
  const [sActualNs, setSActualNs] = useState('');
  const [sActualStd, setSActualStd] = useState('');
  const [sActualApc, setSActualApc] = useState('');
  const [sActualGmPct, setSActualGmPct] = useState('');
  const [sActualAudience, setSActualAudience] = useState('');
  const [sActualCost, setSActualCost] = useState('');
  const [sNotes, setSNotes] = useState('');
  const [salesError, setSalesError] = useState('');

  // Report Detail Modal
  const [reportDetailProposal, setReportDetailProposal] = useState<EventProposalRecord | null>(null);

  useEffect(() => {
    setStore(readEventManagementStore());
    void hydrateEventManagementFromApi().then((loaded) => setStore(loaded));
    const onUpdated = () => setStore(readEventManagementStore());
    window.addEventListener(EVENT_MANAGEMENT_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(EVENT_MANAGEMENT_UPDATED_EVENT, onUpdated);
  }, []);

  const unreadNotifications = useMemo(
    () => getUnreadEventNotificationsForUser(store, currentUser),
    [store, currentUser]
  );

  // Auto-calculated fields in Proposal Form
  const formDurationDays = useMemo(
    () => calcEventDurationDays(fStartDate, fEndDate),
    [fStartDate, fEndDate]
  );

  const formAutoSpd = useMemo(
    () =>
      calcEventAutoSpd(
        parseNumericInput(fTargetStd),
        parseNumericInput(fTargetApc),
        formDurationDays
      ),
    [fTargetStd, fTargetApc, formDurationDays]
  );

  const submissionMonthKey = useMemo(() => {
    const refDate = editingProposal?.submissionDateISO || todayISO;
    return refDate.slice(0, 7);
  }, [editingProposal, todayISO]);

  const autoGmLookup = useMemo(
    () => resolveActualGmPctForMonth(submissionMonthKey, dailyPerfRecords, transactions, 30),
    [submissionMonthKey, dailyPerfRecords, transactions]
  );

  // Live financial preview in Proposal Form: Target NS, GP (%GM), Biaya, Profit
  const formFinancialPreview = useMemo(() => {
    const targetNs = Math.max(0, Math.round(parseNumericInput(fTargetNs)));
    const gmPct = autoGmLookup.gmPct;
    const gp = Math.round(targetNs * (gmPct / 100));
    const totalCost = fCostItems.reduce(
      (sum, item) => sum + Math.max(0, Math.round(parseNumericInput(item.amountRaw))),
      0
    );
    const profit = gp - totalCost;
    return { targetNs, gmPct, gp, totalCost, profit };
  }, [fTargetNs, autoGmLookup.gmPct, fCostItems]);

  // Auto-calculated SPD in Sales Achievement Modal
  const salesAutoSpd = useMemo(() => {
    if (!salesModalProposal) return 0;
    const ns = parseNumericInput(sActualNs);
    const std = parseNumericInput(sActualStd);
    const apc = parseNumericInput(sActualApc);
    const days = Math.max(1, salesModalProposal.durationDays || 1);
    if (ns > 0) return Math.round(ns / days);
    return calcEventAutoSpd(std, apc, days);
  }, [salesModalProposal, sActualNs, sActualStd, sActualApc]);

  // Proposal List & KPIs
  const proposalStats = useMemo(() => {
    let pending = 0;
    let approved = 0;
    let revisionOrNok = 0;
    let completed = 0;
    for (const p of store.proposals) {
      if (p.status === 'pending_manager') pending++;
      else if (p.status === 'approved') approved++;
      else if (p.status === 'completed') completed++;
      else revisionOrNok++;
    }
    return {
      total: store.proposals.length,
      pending,
      approved,
      revisionOrNok,
      completed,
    };
  }, [store.proposals]);

  const filteredProposals = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.proposals
      .filter((p) => {
        if (statusFilter !== 'all' && p.status !== statusFilter) return false;
        if (!q) return true;
        return (
          p.eventName.toLowerCase().includes(q) ||
          p.proposalCode.toLowerCase().includes(q) ||
          p.location.toLowerCase().includes(q) ||
          p.picName.toLowerCase().includes(q) ||
          p.targetAudience.toLowerCase().includes(q)
        );
      })
      .sort((a, b) => b.updatedAtISO.localeCompare(a.updatedAtISO));
  }, [store.proposals, searchQuery, statusFilter]);

  // Schedule Year Options & Filtered List (Approved + Completed)
  const scheduleYearOptions = useMemo(() => {
    const years = new Set<string>([todayISO.slice(0, 4)]);
    for (const p of store.proposals) {
      if (p.status === 'approved' || p.status === 'completed') {
        if (p.startDateISO?.length >= 4) years.add(p.startDateISO.slice(0, 4));
        if (p.endDateISO?.length >= 4) years.add(p.endDateISO.slice(0, 4));
      }
    }
    return Array.from(years).sort((a, b) => b.localeCompare(a));
  }, [store.proposals, todayISO]);

  const scheduleEvents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.proposals
      .filter((p) => p.status === 'approved' || p.status === 'completed')
      .filter((p) => {
        const startYM = (p.startDateISO || '').slice(0, 7);
        const endYM = (p.endDateISO || p.startDateISO || '').slice(0, 7);
        if (scheduleYear !== 'all' && scheduleMonth !== 'all') {
          const targetYM = `${scheduleYear}-${scheduleMonth}`;
          if (startYM > targetYM || endYM < targetYM) return false;
        } else if (scheduleYear !== 'all') {
          const startY = startYM.slice(0, 4);
          const endY = endYM.slice(0, 4);
          if (startY > scheduleYear || endY < scheduleYear) return false;
        } else if (scheduleMonth !== 'all') {
          const startM = startYM.slice(5, 7);
          const endM = endYM.slice(5, 7);
          if (startM !== scheduleMonth && endM !== scheduleMonth) return false;
        }
        if (!q) return true;
        return (
          p.eventName.toLowerCase().includes(q) ||
          p.location.toLowerCase().includes(q) ||
          p.picName.toLowerCase().includes(q) ||
          p.proposalCode.toLowerCase().includes(q)
        );
      })
      .sort((a, b) => a.startDateISO.localeCompare(b.startDateISO));
  }, [store.proposals, searchQuery, scheduleYear, scheduleMonth]);

  const scheduleStats = useMemo(() => {
    let upcoming = 0;
    let ran = 0;
    for (const ev of scheduleEvents) {
      if (ev.status !== 'completed' && todayISO < ev.startDateISO) {
        upcoming += 1;
      } else {
        ran += 1;
      }
    }
    return {
      total: scheduleEvents.length,
      upcoming,
      ran,
    };
  }, [scheduleEvents, todayISO]);

  // Report List (Completed with Sales Achievement)
  const reportYearOptions = useMemo(() => {
    const set = new Set<string>([todayISO.slice(0, 4)]);
    for (const p of store.proposals) {
      if (p.status === 'completed' && p.salesAchievement) {
        if (p.startDateISO?.length >= 4) set.add(p.startDateISO.slice(0, 4));
        if (p.endDateISO?.length >= 4) set.add(p.endDateISO.slice(0, 4));
      }
    }
    return Array.from(set).sort((a, b) => b.localeCompare(a));
  }, [store.proposals, todayISO]);

  const reportEvents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.proposals
      .filter((p) => p.status === 'completed' && Boolean(p.salesAchievement))
      .filter((p) => {
        const startYM = (p.startDateISO || '').slice(0, 7);
        const endYM = (p.endDateISO || p.startDateISO || '').slice(0, 7);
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
        if (!q) return true;
        return (
          p.eventName.toLowerCase().includes(q) ||
          p.location.toLowerCase().includes(q) ||
          p.picName.toLowerCase().includes(q) ||
          p.proposalCode.toLowerCase().includes(q)
        );
      })
      .sort((a, b) => b.endDateISO.localeCompare(a.endDateISO));
  }, [store.proposals, searchQuery, reportYear, reportMonth]);

  const reportSummary = useMemo(() => {
    let totalTargetNs = 0;
    let totalActualNs = 0;
    let totalActualStd = 0;
    let weightedGmNum = 0;
    for (const p of reportEvents) {
      const ach = p.salesAchievement!;
      totalTargetNs += p.targetNs;
      totalActualNs += ach.actualNs;
      totalActualStd += ach.actualStd;
      weightedGmNum += ach.actualNs * ach.actualGmPct;
    }
    const achPct = totalTargetNs > 0 ? (totalActualNs / totalTargetNs) * 100 : 0;
    const avgGmPct = totalActualNs > 0 ? weightedGmNum / totalActualNs : 0;
    return {
      count: reportEvents.length,
      totalTargetNs,
      totalActualNs,
      totalActualStd,
      achPct,
      avgGmPct,
    };
  }, [reportEvents]);

  // ==================== HANDLERS ====================

  const openCreateModal = () => {
    setEditingProposal(null);
    setFEventName('');
    setFEventType(EVENT_TYPES[0]);
    setFLocation('');
    setFStartDate(todayISO);
    setFEndDate(todayISO);
    setFPicMembers([
      { id: `pic-${Date.now()}-1`, name: currentUser?.fullName || currentUser?.username || '' },
    ]);
    setFTargetAudience('');
    setFTargetNs('');
    setFTargetStd('');
    setFTargetApc('');
    setFCostItems([
      { id: `cost-${Date.now()}-1`, itemName: 'Sewa Booth / Tempat', amountRaw: '' },
      { id: `cost-${Date.now()}-2`, itemName: 'Operasional & Perlengkapan', amountRaw: '' },
    ]);
    setFNotes('');
    setFormError('');
    setFormOpen(true);
  };

  const openEditProposalModal = (prop: EventProposalRecord) => {
    setEditingProposal(prop);
    setFEventName(prop.eventName);
    setFEventType(prop.eventType || EVENT_TYPES[0]);
    setFLocation(prop.location);
    setFStartDate(prop.startDateISO);
    setFEndDate(prop.endDateISO);
    const pics = resolvePicList(prop);
    setFPicMembers(
      pics.length > 0
        ? pics.map((name, i) => ({ id: `pic-${Date.now()}-${i + 1}`, name }))
        : [{ id: `pic-${Date.now()}-1`, name: '' }]
    );
    setFTargetAudience(prop.targetAudience);
    setFTargetNs(formatCommaInt(prop.targetNs));
    setFTargetStd(formatCommaInt(prop.targetStd));
    setFTargetApc(formatCommaInt(prop.targetApc));
    setFCostItems(
      prop.estimatedCostItems && prop.estimatedCostItems.length > 0
        ? prop.estimatedCostItems.map((c) => ({
            id: c.id,
            itemName: c.itemName,
            amountRaw: c.amount > 0 ? formatCommaInt(c.amount) : '',
          }))
        : [{ id: `cost-${Date.now()}-1`, itemName: 'Sewa Booth / Tempat', amountRaw: '' }]
    );
    setFNotes(prop.notes || '');
    setFormError('');
    setFormOpen(true);
  };

  const handleSubmitProposal = async (e: React.FormEvent) => {
    e.preventDefault();
    setFormError('');

    const eventName = fEventName.trim();
    const location = fLocation.trim();
    const cleanedPics = fPicMembers.map((p) => p.name.trim()).filter(Boolean);
    const picName = cleanedPics.join(', ');
    const targetAudience = fTargetAudience.trim();
    const targetNs = parseNumericInput(fTargetNs);
    const targetStd = parseNumericInput(fTargetStd);
    const targetApc = parseNumericInput(fTargetApc);

    if (!eventName || !location || cleanedPics.length === 0) {
      setFormError('Nama Acara, Lokasi / Tempat, dan minimal 1 PIC Tim wajib diisi.');
      return;
    }
    if (!fStartDate || !fEndDate || fEndDate < fStartDate) {
      setFormError('Periode tanggal selesai tidak boleh lebih awal dari tanggal mulai.');
      return;
    }
    if (!targetAudience) {
      setFormError('Field Target Audience wajib diisi.');
      return;
    }
    if (targetNs <= 0 || targetStd <= 0 || targetApc <= 0) {
      setFormError('Target NS, STD, dan APC wajib diisi dengan nilai lebih dari 0.');
      return;
    }

    const nowISO = new Date().toISOString();
    const durationDays = calcEventDurationDays(fStartDate, fEndDate);
    const targetSpd = calcEventAutoSpd(targetStd, targetApc, durationDays);
    const targetGmPct = autoGmLookup.gmPct;
    const cleanedCostItems: EventCostItem[] = fCostItems
      .map((c) => ({
        id: c.id,
        itemName: c.itemName.trim(),
        amount: Math.max(0, Math.round(parseNumericInput(c.amountRaw))),
      }))
      .filter((c) => c.itemName.length > 0 && c.amount > 0);
    const estimatedTotalCost = cleanedCostItems.reduce((s, c) => s + c.amount, 0);
    const estimatedGp = Math.round(Math.round(targetNs) * (targetGmPct / 100));
    const estimatedProfit = estimatedGp - estimatedTotalCost;
    const submitterId = currentUser?.id || 'admin-local';
    const submitterUsername = currentUser?.username || 'admin';
    const submitterName = currentUser?.fullName || currentUser?.username || 'Admin';
    const submitterRole = currentUser?.role || 'admin';

    const currentStore = readEventManagementStore();
    let nextProposals: EventProposalRecord[];
    let targetProposalId: string;
    let notifTitle: string;
    let notifMessage: string;

    if (editingProposal) {
      targetProposalId = editingProposal.id;
      const updated: EventProposalRecord = {
        ...editingProposal,
        eventName,
        eventType: fEventType,
        location,
        startDateISO: fStartDate,
        endDateISO: fEndDate,
        durationDays,
        picName,
        picMembers: cleanedPics,
        targetAudience,
        targetNs: Math.round(targetNs),
        targetStd: Math.round(targetStd),
        targetApc: Math.round(targetApc),
        targetSpd,
        targetGmPct,
        estimatedCostItems: cleanedCostItems,
        estimatedTotalCost,
        estimatedGp,
        estimatedProfit,
        notes: fNotes.trim() || undefined,
        status: 'pending_manager',
        updatedAtISO: nowISO,
        history: [
          ...editingProposal.history,
          {
            id: `hist-${Date.now()}`,
            action: 'resubmitted',
            byUserId: submitterId,
            byUserName: submitterName,
            byRole: submitterRole,
            note: 'Proposal direvisi dan diajukan ulang untuk approval Manager.',
            atISO: nowISO,
          },
        ],
      };
      nextProposals = currentStore.proposals.map((p) => (p.id === updated.id ? updated : p));
      notifTitle = 'Revisi Proposal Event Siap Approval';
      notifMessage = `${submitterName} mengajukan ulang revisi proposal "${eventName}" (${formatPeriodRange(fStartDate, fEndDate)}).`;
    } else {
      targetProposalId = `evt-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      const proposalCode = generateProposalCode(todayISO, currentStore.proposals);
      const created: EventProposalRecord = {
        id: targetProposalId,
        proposalCode,
        eventName,
        eventType: fEventType,
        location,
        startDateISO: fStartDate,
        endDateISO: fEndDate,
        durationDays,
        picName,
        picMembers: cleanedPics,
        targetAudience,
        targetNs: Math.round(targetNs),
        targetStd: Math.round(targetStd),
        targetApc: Math.round(targetApc),
        targetSpd,
        targetGmPct,
        submissionDateISO: todayISO,
        submissionMonthKey: todayISO.slice(0, 7),
        notes: fNotes.trim() || undefined,
        status: 'pending_manager',
        submittedByUserId: submitterId,
        submittedByUsername: submitterUsername,
        submittedByName: submitterName,
        history: [
          {
            id: `hist-${Date.now()}`,
            action: 'submitted',
            byUserId: submitterId,
            byUserName: submitterName,
            byRole: submitterRole,
            note: 'Proposal acara diajukan ke Manager.',
            atISO: nowISO,
          },
        ],
        createdAtISO: nowISO,
        updatedAtISO: nowISO,
      };
      nextProposals = [created, ...currentStore.proposals];
      notifTitle = 'Proposal Event Menunggu Approval';
      notifMessage = `${submitterName} mengajukan proposal "${eventName}" (Target NS ${formatWholeIDR(targetNs)}).`;
    }

    const nextNotifications = [
      {
        id: `notif-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        proposalId: targetProposalId,
        eventName,
        type: 'approval_needed' as const,
        targetScope: 'manager' as const,
        title: notifTitle,
        message: notifMessage,
        createdAtISO: nowISO,
        readByUserIds: [],
      },
      ...currentStore.notifications,
    ];

    await writeEventManagementStore({
      ...currentStore,
      proposals: nextProposals,
      notifications: nextNotifications,
    });
    setStore(readEventManagementStore());
    setFormOpen(false);
    pushToast(
      editingProposal
        ? `Revisi proposal "${eventName}" berhasil diajukan ulang ke Manager.`
        : `Proposal "${eventName}" berhasil diajukan & notifikasi terkirim ke Manager.`,
      'success'
    );
  };

  const handleManagerDecision = async (decision: 'approved' | 'rejected' | 'revision') => {
    if (!reviewProposal || !isManager) return;
    setDecisionError('');
    const trimmedNote = decisionNote.trim();
    if ((decision === 'rejected' || decision === 'revision') && !trimmedNote) {
      setDecisionError(
        decision === 'rejected'
          ? 'Harap isi alasan penolakan (NOK).'
          : 'Harap isi catatan revisi untuk admin.'
      );
      return;
    }

    const nowISO = new Date().toISOString();
    const mgrId = currentUser?.id || 'manager';
    const mgrName = currentUser?.fullName || currentUser?.username || 'Manager';
    const mgrRole = currentUser?.role || 'area_manager';
    const currentStore = readEventManagementStore();

    const updatedProposal: EventProposalRecord = {
      ...reviewProposal,
      status: decision,
      managerDecisionNote: trimmedNote || undefined,
      decidedByUserId: mgrId,
      decidedByName: mgrName,
      decidedAtISO: nowISO,
      updatedAtISO: nowISO,
      history: [
        ...reviewProposal.history,
        {
          id: `hist-${Date.now()}`,
          action: decision,
          byUserId: mgrId,
          byUserName: mgrName,
          byRole: mgrRole,
          note:
            trimmedNote ||
            (decision === 'approved' ? 'Disetujui (OK) oleh Manager.' : undefined),
          atISO: nowISO,
        },
      ],
    };

    const nextProposals = currentStore.proposals.map((p) =>
      p.id === updatedProposal.id ? updatedProposal : p
    );

    const adminNotifTitle =
      decision === 'approved'
        ? 'Proposal Event Disetujui (OK)'
        : decision === 'revision'
          ? 'Proposal Event Perlu Revisi'
          : 'Proposal Event Ditolak (NOK)';

    const adminNotifMessage =
      decision === 'approved'
        ? `Proposal "${reviewProposal.eventName}" disetujui oleh ${mgrName} dan otomatis masuk ke Event Schedule.`
        : decision === 'revision'
          ? `Proposal "${reviewProposal.eventName}" dikembalikan untuk revisi oleh ${mgrName}: ${trimmedNote}`
          : `Proposal "${reviewProposal.eventName}" ditolak (NOK) oleh ${mgrName}: ${trimmedNote}`;

    // Mark prior manager approval_needed notifications for this proposal as read
    const cleanedNotifications = currentStore.notifications.map((n) => {
      if (n.proposalId === reviewProposal.id && n.targetScope === 'manager') {
        const set = new Set(n.readByUserIds);
        set.add(mgrId);
        return { ...n, readByUserIds: Array.from(set) };
      }
      return n;
    });

    const nextNotifications = [
      {
        id: `notif-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        proposalId: reviewProposal.id,
        eventName: reviewProposal.eventName,
        type: decision,
        targetScope: 'user' as const,
        targetUserId: reviewProposal.submittedByUserId,
        targetUsername: reviewProposal.submittedByUsername,
        title: adminNotifTitle,
        message: adminNotifMessage,
        createdAtISO: nowISO,
        readByUserIds: [],
      },
      ...cleanedNotifications,
    ];

    await writeEventManagementStore({
      ...currentStore,
      proposals: nextProposals,
      notifications: nextNotifications,
    });
    setStore(readEventManagementStore());
    setReviewProposal(null);
    setDecisionNote('');
    pushToast(
      decision === 'approved'
        ? `Proposal "${reviewProposal.eventName}" di-OK & otomatis masuk ke Event Schedule.`
        : decision === 'revision'
          ? `Proposal "${reviewProposal.eventName}" dikembalikan ke admin untuk revisi.`
          : `Proposal "${reviewProposal.eventName}" ditandai NOK (Ditolak).`,
      decision === 'approved' ? 'success' : 'info'
    );
  };

  const handleDeleteProposal = async (prop: EventProposalRecord) => {
    const currentStore = readEventManagementStore();
    const nextProposals = currentStore.proposals.filter((p) => p.id !== prop.id);
    const nextNotifications = currentStore.notifications.filter((n) => n.proposalId !== prop.id);
    await writeEventManagementStore({
      ...currentStore,
      proposals: nextProposals,
      notifications: nextNotifications,
    });
    setStore(readEventManagementStore());
    pushToast(`Proposal "${prop.eventName}" telah dihapus.`, 'info');
  };

  const openSalesModal = (prop: EventProposalRecord) => {
    setSalesModalProposal(prop);
    const existing = prop.salesAchievement;
    setSActualNs(existing ? formatCommaInt(existing.actualNs) : '');
    setSActualStd(existing ? formatCommaInt(existing.actualStd) : '');
    setSActualApc(existing ? formatCommaInt(existing.actualApc) : '');
    setSActualGmPct(existing ? String(existing.actualGmPct) : String(prop.targetGmPct));
    setSActualAudience(existing?.actualAudience ? formatCommaInt(existing.actualAudience) : '');
    setSActualCost(existing?.actualCost ? formatCommaInt(existing.actualCost) : '');
    setSNotes(existing?.notes || '');
    setSalesError('');
  };

  const handleSaveSalesAchievement = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!salesModalProposal) return;
    setSalesError('');

    const actualNs = parseNumericInput(sActualNs);
    const actualStd = parseNumericInput(sActualStd);
    const actualApcInput = parseNumericInput(sActualApc);
    const actualGmPct = parseNumericInput(sActualGmPct);
    const actualAudience = parseNumericInput(sActualAudience);
    const actualCost = parseNumericInput(sActualCost);

    if (actualNs <= 0 && actualStd <= 0) {
      setSalesError('Realisasi NS atau STD wajib diisi.');
      return;
    }

    const effectiveApc =
      actualApcInput > 0
        ? Math.round(actualApcInput)
        : actualStd > 0 && actualNs > 0
          ? Math.round(actualNs / actualStd)
          : 0;
    const effectiveNs =
      actualNs > 0 ? Math.round(actualNs) : Math.round(actualStd * effectiveApc);
    const effectiveSpd = Math.round(
      effectiveNs / Math.max(1, salesModalProposal.durationDays || 1)
    );

    const nowISO = new Date().toISOString();
    const recId = currentUser?.id || 'admin';
    const recName = currentUser?.fullName || currentUser?.username || 'Admin';
    const recRole = currentUser?.role || 'admin';

    const achievement: EventSalesAchievement = {
      actualNs: effectiveNs,
      actualStd: Math.round(actualStd),
      actualApc: effectiveApc,
      actualSpd: effectiveSpd,
      actualGmPct: Number((actualGmPct || salesModalProposal.targetGmPct).toFixed(2)),
      ...(actualAudience > 0 ? { actualAudience: Math.round(actualAudience) } : {}),
      ...(actualCost > 0 ? { actualCost: Math.round(actualCost) } : {}),
      ...(sNotes.trim() ? { notes: sNotes.trim() } : {}),
      recordedByUserId: recId,
      recordedByName: recName,
      recordedAtISO: nowISO,
    };

    const currentStore = readEventManagementStore();
    const updated: EventProposalRecord = {
      ...salesModalProposal,
      status: 'completed',
      salesAchievement: achievement,
      updatedAtISO: nowISO,
      history: [
        ...salesModalProposal.history,
        {
          id: `hist-${Date.now()}`,
          action: 'sales_recorded',
          byUserId: recId,
          byUserName: recName,
          byRole: recRole,
          note: `Pencapaian sales diinput: Realisasi NS ${formatWholeIDR(effectiveNs)} (STD ${Math.round(actualStd)}, APC ${formatWholeIDR(effectiveApc)}, GM% ${achievement.actualGmPct.toFixed(2)}%).`,
          atISO: nowISO,
        },
      ],
    };

    const nextProposals = currentStore.proposals.map((p) =>
      p.id === updated.id ? updated : p
    );

    await writeEventManagementStore({
      ...currentStore,
      proposals: nextProposals,
    });
    setStore(readEventManagementStore());
    setSalesModalProposal(null);
    pushToast(
      `Pencapaian sales "${salesModalProposal.eventName}" tersimpan & otomatis masuk ke Event > Report.`,
      'success'
    );
  };

  const handleExportReportExcel = () => {
    if (reportEvents.length === 0) {
      pushToast('Belum ada data laporan acara untuk diekspor.', 'info');
      return;
    }
    const rows = reportEvents.map((p, idx) => {
      const a = p.salesAchievement!;
      const achPct = p.targetNs > 0 ? (a.actualNs / p.targetNs) * 100 : 0;
      return {
        No: idx + 1,
        'Kode Proposal': p.proposalCode,
        Periode: formatPeriodRange(p.startDateISO, p.endDateISO),
        'Durasi (Hari)': p.durationDays,
        'Nama Acara': p.eventName,
        'Jenis Acara': p.eventType,
        'Lokasi / Tempat': p.location,
        'Target Audience': p.targetAudience,
        'Target NS (Rp)': Math.round(p.targetNs),
        'Realisasi NS (Rp)': Math.round(a.actualNs),
        'Ach %': Number(achPct.toFixed(2)),
        'Target STD': Math.round(p.targetStd),
        'Realisasi STD': Math.round(a.actualStd),
        'Target APC (Rp)': Math.round(p.targetApc),
        'Realisasi APC (Rp)': Math.round(a.actualApc),
        'Target SPD (Rp)': Math.round(p.targetSpd),
        'Realisasi SPD (Rp)': Math.round(a.actualSpd),
        'Target GM%': p.targetGmPct,
        'Realisasi GM%': a.actualGmPct,
        PIC: p.picName,
        'Catatan Hasil': a.notes || '',
      };
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Event Report');
    XLSX.writeFile(wb, `Event_Report_${todayISO}.xlsx`);
    pushToast('Laporan Event berhasil diekspor ke Excel (.xlsx).', 'success');
  };

  const headerConfig =
    mode === 'proposal'
      ? {
          icon: <FileText className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
          title: 'Proposal Event',
          badge: `${proposalStats.total} Proposal`,
        }
      : mode === 'schedule'
        ? {
            icon: <CalendarRange className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
            title: 'Event Schedule',
            badge: `${scheduleEvents.length} Acara`,
          }
        : {
            icon: <FileBarChart2 className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />,
            title: 'Event Report',
            badge: `${reportEvents.length} Terlaksana`,
          };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Header (Icon + Main Title + Badge Only — No Subtitles) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3.5 sm:px-5 flex flex-wrap items-center justify-between gap-3">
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
          {mode === 'proposal' && isManager && proposalStats.pending > 0 && (
            <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-bold bg-amber-100 text-amber-900 dark:bg-amber-950/70 dark:text-amber-300 border border-amber-300 dark:border-amber-700 whitespace-nowrap">
              <Bell className="w-3 h-3" />
              <span>{proposalStats.pending} Menunggu Approval</span>
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <TableRefreshButton size="sm" />
          {mode === 'proposal' && (
            <button
              type="button"
              onClick={openCreateModal}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors shadow-xs"
            >
              <Plus className="w-4 h-4" />
              <span>Ajukan Proposal Acara</span>
            </button>
          )}
          {mode === 'report' && (
            <button
              type="button"
              onClick={handleExportReportExcel}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors shadow-xs"
            >
              <Download className="w-4 h-4" />
              <span>Export Excel (.xlsx)</span>
            </button>
          )}
        </div>
      </div>

      {/* Inline Notification Banner for Manager (Pending Approvals) & Admin (OK / Revisi / NOK) */}
      {unreadNotifications.length > 0 && (
        <div className="bg-[#FDF9EC] dark:bg-indigo-950/30 rounded-2xl border border-[#DDD5B8] dark:border-indigo-800/50 p-3.5 space-y-2">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-[#5C4E0E] dark:text-indigo-200">
              <Bell className="w-4 h-4 text-amber-600 dark:text-[#F9A602]" />
              <span>Notifikasi Event ({unreadNotifications.length})</span>
            </div>
            {currentUser && (
              <button
                type="button"
                onClick={() =>
                  void markEventNotificationsRead(
                    unreadNotifications.map((n) => n.id),
                    currentUser.id
                  )
                }
                className="text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300 hover:underline"
              >
                Tandai Semua Dibaca
              </button>
            )}
          </div>
          <div className="space-y-1.5">
            {unreadNotifications.slice(0, 4).map((n) => {
              const targetProp = store.proposals.find((p) => p.id === n.proposalId);
              return (
                <div
                  key={n.id}
                  className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800 text-xs"
                >
                  <div className="min-w-0 flex-1">
                    <span className="font-bold text-[#5C4E0E] dark:text-white">{n.title}: </span>
                    <span className="text-slate-600 dark:text-slate-300">{n.message}</span>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    {n.type === 'approval_needed' && targetProp && isManager && (
                      <button
                        type="button"
                        onClick={() => {
                          setReviewProposal(targetProp);
                          setDecisionNote('');
                          setDecisionError('');
                        }}
                        className="px-2.5 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-[11px] font-semibold"
                      >
                        Review &amp; Approval
                      </button>
                    )}
                    {n.type === 'approved' && (
                      <button
                        type="button"
                        onClick={() => {
                          if (currentUser) void markEventNotificationsRead([n.id], currentUser.id);
                          selectNavNode('marketing', 'crm-event-jadwal');
                        }}
                        className="px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold"
                      >
                        Lihat di Event Schedule
                      </button>
                    )}
                    {n.type === 'revision' && targetProp && (
                      <button
                        type="button"
                        onClick={() => {
                          if (currentUser) void markEventNotificationsRead([n.id], currentUser.id);
                          openEditProposalModal(targetProp);
                        }}
                        className="px-2.5 py-1 rounded-lg bg-orange-600 hover:bg-orange-700 text-white text-[11px] font-semibold"
                      >
                        Perbaiki &amp; Ajukan Ulang
                      </button>
                    )}
                    {currentUser && (
                      <button
                        type="button"
                        onClick={() => void markEventNotificationsRead([n.id], currentUser.id)}
                        className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
                        title="Tutup notifikasi"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ==================== MODE 1: EVENT > PROPOSAL ==================== */}
      {mode === 'proposal' && (
        <>
          {/* KPI Summary Cards */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                label: 'Total Proposal',
                val: proposalStats.total,
                icon: <FileText className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Menunggu Approval',
                val: proposalStats.pending,
                icon: <Clock className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
              },
              {
                label: 'Disetujui (OK)',
                val: proposalStats.approved + proposalStats.completed,
                icon: <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Revisi / NOK',
                val: proposalStats.revisionOrNok,
                icon: <AlertCircle className="w-4 h-4 text-rose-600 dark:text-rose-400" />,
              },
            ].map((card) => (
              <div
                key={card.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between gap-3"
              >
                <div>
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                    {card.label}
                  </div>
                  <div className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5">
                    {card.val}
                  </div>
                </div>
                <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                  {card.icon}
                </div>
              </div>
            ))}
          </div>

          {/* Search & Status Filter Bar */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="relative flex-1 min-w-[220px] max-w-md">
              <Search className="w-4 h-4 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama acara, kode, lokasi, PIC, atau target audience..."
                className="w-full pl-9 pr-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { id: 'all', label: 'Semua' },
                  { id: 'pending_manager', label: 'Menunggu Approval' },
                  { id: 'approved', label: 'OK' },
                  { id: 'revision', label: 'Revisi' },
                  { id: 'rejected', label: 'NOK' },
                  { id: 'completed', label: 'Selesai' },
                ] as const
              ).map((tab) => {
                const active = statusFilter === tab.id;
                return (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setStatusFilter(tab.id)}
                    className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition-colors ${
                      active
                        ? 'bg-[#5C4E0E] text-white border-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 dark:border-[#F9A602]'
                        : 'bg-[#FDF9EC] text-[#5C4E0E] border-[#E8E2CC] dark:bg-slate-900 dark:text-slate-300 dark:border-slate-700 hover:bg-[#DDD5B8]/50 dark:hover:bg-slate-800'
                    }`}
                  >
                    {tab.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Proposal Table */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Acara</th>
                    <th className="py-3 px-3">Lokasi / Tempat</th>
                    <th className="py-3 px-3">Periode</th>
                    <th className="py-3 px-3">Target Audience</th>
                    <th className="py-3 px-3 text-right">Target NS</th>
                    <th className="py-3 px-3 text-right">STD / APC / SPD</th>
                    <th className="py-3 px-3 text-right">GM%</th>
                    <th className="py-3 px-3 text-right">Est. Biaya &amp; Profit</th>
                    <th className="py-3 px-3">PIC</th>
                    <th className="py-3 px-3 text-center">Status</th>
                    <th className="py-3 px-3.5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {filteredProposals.length === 0 ? (
                    <tr>
                      <td
                        colSpan={11}
                        className="py-10 text-center text-slate-400 dark:text-slate-500"
                      >
                        Belum ada proposal acara. Klik &ldquo;+ Ajukan Proposal Acara&rdquo; untuk
                        membuat pengajuan baru.
                      </td>
                    </tr>
                  ) : (
                    filteredProposals.map((p) => {
                      const st = getStatusMeta(p.status);
                      return (
                        <tr
                          key={p.id}
                          className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3.5 min-w-[200px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {p.eventName}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {p.proposalCode} · {p.eventType}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-slate-700 dark:text-slate-200 min-w-[140px]">
                            <div className="flex items-center gap-1">
                              <MapPin className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
                              <span>{p.location}</span>
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            <div>{formatPeriodRange(p.startDateISO, p.endDateISO)}</div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {p.durationDays} hari
                            </div>
                          </td>
                          <td className="py-3 px-3 max-w-[200px]">
                            <div className="line-clamp-2 text-slate-700 dark:text-slate-300">
                              {p.targetAudience}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatWholeIDR(p.targetNs)}
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num whitespace-nowrap">
                            <div className="text-slate-700 dark:text-slate-200">
                              STD: {formatCommaInt(p.targetStd)} · APC: {formatWholeIDR(p.targetApc)}
                            </div>
                            <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-amber-300">
                              SPD: {formatWholeIDR(p.targetSpd)}/hari
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                            {p.targetGmPct.toFixed(2)}%
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num whitespace-nowrap">
                            {(() => {
                              const estCost = p.estimatedTotalCost ?? 0;
                              const estGp =
                                p.estimatedGp ?? Math.round(p.targetNs * (p.targetGmPct / 100));
                              const estProfit = p.estimatedProfit ?? estGp - estCost;
                              const statusMeta = getProfitStatusMeta(estProfit);
                              return (
                                <>
                                  <div className="text-slate-700 dark:text-slate-200">
                                    Biaya: {formatWholeIDR(estCost)}
                                  </div>
                                  <div className="flex items-center justify-end gap-1.5 mt-0.5">
                                    <span
                                      className={`text-[11px] font-bold ${
                                        estProfit > 0
                                          ? 'text-emerald-700 dark:text-emerald-400'
                                          : estProfit < 0
                                            ? 'text-rose-600 dark:text-rose-400'
                                            : 'text-amber-700 dark:text-amber-300'
                                      }`}
                                    >
                                      {formatWholeIDR(estProfit)}
                                    </span>
                                    <span
                                      className={`px-1.5 py-0.2 rounded-full text-[9px] font-bold border font-sans ${statusMeta.badgeClass}`}
                                    >
                                      {statusMeta.label}
                                    </span>
                                  </div>
                                </>
                              );
                            })()}
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            <div className="space-y-0.5">
                              {resolvePicList(p).map((member, idx) => (
                                <div key={`${p.id}-pic-${idx}`} className="font-semibold text-[11px]">
                                  <span className="font-mono-num text-[#7A6A22] dark:text-amber-300 mr-1">
                                    {idx + 1}.
                                  </span>
                                  <span>{member}</span>
                                </div>
                              ))}
                            </div>
                            <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 mt-0.5">
                              Input: {p.submittedByName}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-bold border ${st.badgeClass}`}
                            >
                              {st.label}
                            </span>
                            {p.managerDecisionNote && (
                              <div
                                title={p.managerDecisionNote}
                                className="text-[10px] text-slate-500 dark:text-slate-400 max-w-[160px] truncate mt-1 mx-auto"
                              >
                                {p.managerDecisionNote}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-3.5 text-center whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => {
                                  setReviewProposal(p);
                                  setDecisionNote('');
                                  setDecisionError('');
                                }}
                                className={`inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-[11px] font-semibold border transition-colors ${
                                  isManager && p.status === 'pending_manager'
                                    ? 'bg-amber-600 hover:bg-amber-700 text-white border-amber-600'
                                    : 'bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 border-[#E8E2CC] dark:border-slate-700 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700'
                                }`}
                              >
                                {isManager && p.status === 'pending_manager' ? (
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

                              {p.status === 'revision' && (
                                <button
                                  type="button"
                                  onClick={() => openEditProposalModal(p)}
                                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-[11px] font-semibold bg-orange-600 hover:bg-orange-700 text-white"
                                >
                                  <Edit3 className="w-3.5 h-3.5" />
                                  <span>Edit</span>
                                </button>
                              )}

                              {(isManager || p.status === 'rejected' || p.status === 'revision') && (
                                <button
                                  type="button"
                                  onClick={() => void handleDeleteProposal(p)}
                                  title="Hapus proposal"
                                  className="p-1.5 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50 border border-transparent hover:border-rose-200 dark:hover:border-rose-800"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              )}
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

      {/* ==================== MODE 2: EVENT > EVENT SCHEDULE ==================== */}
      {mode === 'schedule' && (
        <>
          {/* Integrated Report Summary + Period Selector (Bulan & Tahun) */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602]">
                <CalendarDays className="w-3.5 h-3.5" />
                <span>Periode</span>
              </div>
              <select
                value={scheduleMonth}
                onChange={(e) => setScheduleMonth(e.target.value)}
                aria-label="Pilih Bulan Event Schedule"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              >
                <option value="all">Semua Bulan</option>
                {SCHEDULE_MONTH_OPTIONS.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
              <select
                value={scheduleYear}
                onChange={(e) => setScheduleYear(e.target.value)}
                aria-label="Pilih Tahun Event Schedule"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              >
                <option value="all">Semua Tahun</option>
                {scheduleYearOptions.map((yr) => (
                  <option key={yr} value={yr}>
                    {yr}
                  </option>
                ))}
              </select>
            </div>

            <div className="grid grid-cols-3 gap-2.5 sm:gap-3 lg:min-w-[420px]">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-900/80 px-3 py-2 flex items-center justify-between gap-2">
                <span className="text-[11px] font-bold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                  Total Event
                </span>
                <span className="font-mono-num text-base font-extrabold text-[#5C4E0E] dark:text-white">
                  {formatCommaInt(scheduleStats.total)}
                </span>
              </div>
              <div className="rounded-xl border border-amber-200 dark:border-amber-800/60 bg-amber-50/70 dark:bg-amber-950/30 px-3 py-2 flex items-center justify-between gap-2">
                <span className="text-[11px] font-bold uppercase tracking-wide text-amber-800 dark:text-amber-300">
                  Akan Berjalan
                </span>
                <span className="font-mono-num text-base font-extrabold text-amber-700 dark:text-amber-300">
                  {formatCommaInt(scheduleStats.upcoming)}
                </span>
              </div>
              <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/60 bg-emerald-50/70 dark:bg-emerald-950/30 px-3 py-2 flex items-center justify-between gap-2">
                <span className="text-[11px] font-bold uppercase tracking-wide text-emerald-800 dark:text-emerald-300">
                  Sudah Berjalan
                </span>
                <span className="font-mono-num text-base font-extrabold text-emerald-700 dark:text-emerald-400">
                  {formatCommaInt(scheduleStats.ran)}
                </span>
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="relative flex-1 min-w-[220px] max-w-md">
              <Search className="w-4 h-4 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari jadwal acara, lokasi, atau PIC..."
                className="w-full pl-9 pr-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => selectNavNode('marketing', 'crm-event-proposal')}
                className="px-3 py-1.5 rounded-xl text-xs font-semibold border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800"
              >
                Ke Proposal
              </button>
              <button
                type="button"
                onClick={() => selectNavNode('marketing', 'crm-event-report')}
                className="px-3 py-1.5 rounded-xl text-xs font-semibold border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800"
              >
                Ke Event Report
              </button>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Nama Acara</th>
                    <th className="py-3 px-3">Periode</th>
                    <th className="py-3 px-3">Lokasi / Tempat</th>
                    <th className="py-3 px-3">Target Audience</th>
                    <th className="py-3 px-3 text-right">Target NS</th>
                    <th className="py-3 px-3 text-right">SPD / STD / APC / GM%</th>
                    <th className="py-3 px-3">PIC</th>
                    <th className="py-3 px-3 text-center">Status Acara</th>
                    <th className="py-3 px-3.5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {scheduleEvents.length === 0 ? (
                    <tr>
                      <td
                        colSpan={9}
                        className="py-10 text-center text-slate-400 dark:text-slate-500"
                      >
                        Belum ada acara yang disetujui (OK). Proposal yang disetujui Manager akan
                        otomatis muncul di sini.
                      </td>
                    </tr>
                  ) : (
                    scheduleEvents.map((ev) => {
                      const hasEnded = todayISO > ev.endDateISO;
                      const isOngoing =
                        todayISO >= ev.startDateISO && todayISO <= ev.endDateISO;
                      const isDone = ev.status === 'completed';

                      const scheduleBadge = isDone
                        ? {
                            label: 'Selesai (Masuk Report)',
                            cls: 'bg-sky-100 text-sky-900 border-sky-300 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-700',
                          }
                        : hasEnded
                          ? {
                              label: 'Selesai — Input Sales',
                              cls: 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700',
                            }
                          : isOngoing
                            ? {
                                label: 'Sedang Berlangsung',
                                cls: 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700',
                              }
                            : {
                                label: 'Terjadwal (OK)',
                                cls: 'bg-[#FDF9EC] text-[#5C4E0E] border-[#DDD5B8] dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-700',
                              };

                      return (
                        <tr
                          key={ev.id}
                          className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3.5 min-w-[190px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {ev.eventName}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {ev.proposalCode} · {ev.eventType}
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            <div>{formatPeriodRange(ev.startDateISO, ev.endDateISO)}</div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {ev.durationDays} hari
                            </div>
                          </td>
                          <td className="py-3 px-3 text-slate-700 dark:text-slate-200">
                            {ev.location}
                          </td>
                          <td className="py-3 px-3 max-w-[180px]">
                            <div className="line-clamp-2 text-slate-700 dark:text-slate-300">
                              {ev.targetAudience}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            {formatWholeIDR(ev.targetNs)}
                          </td>
                          <td className="py-3 px-3 text-right font-mono-num whitespace-nowrap">
                            <div className="text-slate-700 dark:text-slate-200">
                              SPD: {formatWholeIDR(ev.targetSpd)} · GM: {ev.targetGmPct.toFixed(2)}%
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                              STD: {formatCommaInt(ev.targetStd)} · APC: {formatWholeIDR(ev.targetApc)}
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            <div className="space-y-0.5">
                              {resolvePicList(ev).map((member, idx) => (
                                <div key={`${ev.id}-spic-${idx}`} className="font-semibold text-[11px]">
                                  <span className="font-mono-num text-[#7A6A22] dark:text-amber-300 mr-1">
                                    {idx + 1}.
                                  </span>
                                  <span>{member}</span>
                                </div>
                              ))}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <span
                              className={`inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-bold border ${scheduleBadge.cls}`}
                            >
                              {scheduleBadge.label}
                            </span>
                          </td>
                          <td className="py-3 px-3.5 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openSalesModal(ev)}
                              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-[11px] font-bold transition-colors ${
                                isDone
                                  ? 'bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700'
                                  : hasEnded
                                    ? 'bg-amber-600 hover:bg-amber-700 text-white shadow-xs'
                                    : 'bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950'
                              }`}
                            >
                              <TrendingUp className="w-3.5 h-3.5" />
                              <span>
                                {isDone ? 'Edit Pencapaian' : 'Input Pencapaian Sales'}
                              </span>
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

      {/* ==================== MODE 3: EVENT > REPORT ==================== */}
      {mode === 'report' && (
        <>
          {/* Report KPI Summary */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                label: 'Acara Terlaksana',
                val: `${reportSummary.count}`,
                icon: <CalendarCheck2 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Total Target NS',
                val: formatWholeIDR(reportSummary.totalTargetNs),
                icon: <CalendarDays className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />,
              },
              {
                label: 'Total Realisasi NS',
                val: formatWholeIDR(reportSummary.totalActualNs),
                icon: <TrendingUp className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Achievement & GM%',
                val: `${reportSummary.achPct.toFixed(1)}% · ${reportSummary.avgGmPct.toFixed(1)}%`,
                icon: <UserCheck className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
              },
            ].map((card) => (
              <div
                key={card.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between gap-3"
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

          {/* Filter Bar */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="relative flex-1 min-w-[220px] max-w-md">
              <Search className="w-4 h-4 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama acara, lokasi, atau PIC..."
                className="w-full pl-9 pr-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602]">
                <CalendarDays className="w-3.5 h-3.5" />
                <span>Periode</span>
              </div>
              <select
                value={reportMonth}
                onChange={(e) => setReportMonth(e.target.value)}
                aria-label="Pilih Bulan Event Report"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
              >
                <option value="all">Semua Bulan</option>
                {SCHEDULE_MONTH_OPTIONS.map((m) => (
                  <option key={m.value} value={m.value}>
                    {m.label}
                  </option>
                ))}
              </select>
              <select
                value={reportYear}
                onChange={(e) => setReportYear(e.target.value)}
                aria-label="Pilih Tahun Event Report"
                className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold focus:outline-none focus:ring-2 focus:ring-[#5C4E0E]/20 dark:focus:ring-[#F9A602]/40"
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

          {/* Report Table — 5 Mandatory Columns: Periode, Nama Acara, Lokasi / Tempat, Data Pencapaian Sales, PIC */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Periode</th>
                    <th className="py-3 px-3">Nama Acara</th>
                    <th className="py-3 px-3">Lokasi / Tempat</th>
                    <th className="py-3 px-3">Data Pencapaian Sales</th>
                    <th className="py-3 px-3.5">PIC</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {reportEvents.length === 0 ? (
                    <tr>
                      <td
                        colSpan={5}
                        className="py-10 text-center text-slate-400 dark:text-slate-500"
                      >
                        Belum ada laporan acara terlaksana. Input pencapaian sales di menu Event
                        Schedule lalu tekan &ldquo;Oke&rdquo;.
                      </td>
                    </tr>
                  ) : (
                    reportEvents.map((ev) => {
                      const a = ev.salesAchievement!;
                      const achPct = ev.targetNs > 0 ? (a.actualNs / ev.targetNs) * 100 : 0;
                      const achGood = achPct >= 100;
                      return (
                        <tr
                          key={ev.id}
                          onClick={() => setReportDetailProposal(ev)}
                          className="cursor-pointer hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/50 transition-colors"
                        >
                          <td className="py-3 px-3.5 whitespace-nowrap text-slate-700 dark:text-slate-200">
                            <div className="font-semibold">
                              {formatPeriodRange(ev.startDateISO, ev.endDateISO)}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {ev.durationDays} hari
                            </div>
                          </td>
                          <td className="py-3 px-3 min-w-[200px]">
                            <div className="font-bold text-[#5C4E0E] dark:text-white">
                              {ev.eventName}
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                              {ev.proposalCode} · {ev.eventType}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-slate-700 dark:text-slate-200 min-w-[150px]">
                            <div className="flex items-center gap-1">
                              <MapPin className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
                              <span>{ev.location}</span>
                            </div>
                          </td>
                          <td className="py-3 px-3 min-w-[340px]">
                            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 font-mono-num">
                              <span className="font-bold text-[#5C4E0E] dark:text-white">
                                Realisasi NS: {formatWholeIDR(a.actualNs)}
                              </span>
                              <span className="text-[#7A6A22] dark:text-slate-400">
                                (Target: {formatWholeIDR(ev.targetNs)})
                              </span>
                              <span
                                className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${
                                  achGood
                                    ? 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700'
                                    : 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700'
                                }`}
                              >
                                Ach {achPct.toFixed(1)}%
                              </span>
                            </div>
                            <div className="text-[11px] font-mono-num text-slate-600 dark:text-slate-300 mt-1 flex flex-wrap gap-x-3 gap-y-0.5">
                              <span>STD: {formatCommaInt(a.actualStd)}</span>
                              <span>APC: {formatWholeIDR(a.actualApc)}</span>
                              <span>SPD: {formatWholeIDR(a.actualSpd)}/hari</span>
                              <span className="font-semibold text-emerald-700 dark:text-emerald-400">
                                GM%: {a.actualGmPct.toFixed(2)}%
                              </span>
                            </div>
                          </td>
                          <td className="py-3 px-3.5 whitespace-nowrap">
                            <div className="space-y-0.5">
                              {resolvePicList(ev).map((member, idx) => (
                                <div key={`${ev.id}-rpic-${idx}`} className="font-semibold text-[11px] text-[#5C4E0E] dark:text-white">
                                  <span className="font-mono-num text-[#7A6A22] dark:text-amber-300 mr-1">
                                    {idx + 1}.
                                  </span>
                                  <span>{member}</span>
                                </div>
                              ))}
                            </div>
                            <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 mt-0.5">
                              Input: {a.recordedByName}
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

      {/* ==================== MODAL 1: FORM AJUKAN / EDIT PROPOSAL ==================== */}
      {formOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setFormOpen(false)}
        >
          <form
            onSubmit={handleSubmitProposal}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl max-h-[92vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2.5">
                <FileText className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  {editingProposal ? `Revisi Proposal (${editingProposal.proposalCode})` : 'Ajukan Proposal Acara'}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setFormOpen(false)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
              {formError && (
                <div className="p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300 flex items-center gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0" />
                  <span>{formError}</span>
                </div>
              )}

              {editingProposal?.managerDecisionNote && (
                <div className="p-3 rounded-xl bg-orange-50 dark:bg-orange-950/40 border border-orange-200 dark:border-orange-800 text-orange-900 dark:text-orange-200">
                  <div className="font-bold mb-0.5">Catatan Revisi Manager:</div>
                  <div>{editingProposal.managerDecisionNote}</div>
                </div>
              )}

              {/* Detail Acara */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Nama Acara <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fEventName}
                    onChange={(e) => setFEventName(e.target.value)}
                    placeholder="Contoh: Bazaar Ramadhan Surabaya 2026"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Jenis Acara
                  </label>
                  <select
                    value={fEventType}
                    onChange={(e) => setFEventType(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {EVENT_TYPES.map((t) => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="sm:col-span-2">
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Lokasi / Tempat <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fLocation}
                    onChange={(e) => setFLocation(e.target.value)}
                    placeholder="Contoh: Royal Plaza Surabaya / Outlet Gayungsari"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>

                {/* 1-Button Period Range Picker (Start - End) */}
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Periode Acara <span className="text-rose-500">*</span>{' '}
                    <span className="font-mono-num text-[11px] text-[#7A6A22] dark:text-amber-300">
                      ({formDurationDays} hari)
                    </span>
                  </label>
                  <SingleCalendarRangePicker
                    startDate={fStartDate}
                    endDate={fEndDate}
                    onChangeRange={(s, e) => {
                      setFStartDate(s);
                      setFEndDate(e);
                    }}
                    mode="range"
                    locale="id"
                    wrapperClassName="w-full"
                    buttonClassName="w-full justify-between px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white text-xs font-mono-num"
                  />
                </div>

                {/* Compact Target Peserta (replaces Tanggal Selesai slot) */}
                <div>
                  <label className="flex items-center gap-1 font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    <Users className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                    <span>
                      Target Peserta <span className="text-rose-500">*</span>
                    </span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fTargetAudience}
                    onChange={(e) => setFTargetAudience(e.target.value)}
                    placeholder="Mis. 3,000 peserta / jamaah"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
              </div>

              {/* Multi-Team Numbered PIC */}
              <div className="space-y-2 p-3 rounded-xl bg-[#FDF9EC]/60 dark:bg-slate-900/60 border border-[#E8E2CC] dark:border-slate-800">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold text-[#5C4E0E] dark:text-slate-100">
                    PIC Tim <span className="text-rose-500">*</span>
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setFPicMembers((prev) => [
                        ...prev,
                        { id: `pic-${Date.now()}-${prev.length + 1}`, name: '' },
                      ])
                    }
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold"
                  >
                    <Plus className="w-3 h-3" />
                    <span>Tambah Tim</span>
                  </button>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {fPicMembers.map((pic, idx) => (
                    <div key={pic.id} className="flex items-center gap-1.5">
                      <span className="w-6 h-8 rounded-lg bg-[#DDD5B8]/70 dark:bg-slate-800 text-[#5C4E0E] dark:text-amber-300 font-mono-num font-bold text-[11px] flex items-center justify-center shrink-0">
                        {idx + 1}.
                      </span>
                      <input
                        type="text"
                        required={idx === 0}
                        value={pic.name}
                        onChange={(e) =>
                          setFPicMembers((prev) =>
                            prev.map((x) => (x.id === pic.id ? { ...x, name: e.target.value } : x))
                          )
                        }
                        placeholder={`Nama PIC / Tim #${idx + 1}`}
                        className="flex-1 min-w-0 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                      />
                      {fPicMembers.length > 1 && (
                        <button
                          type="button"
                          onClick={() =>
                            setFPicMembers((prev) => prev.filter((x) => x.id !== pic.id))
                          }
                          title="Hapus PIC"
                          className="p-1.5 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50 shrink-0"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </div>
                  ))}
                </div>
              </div>

              {/* Field Wajib Finansial & Auto SPD / GM% */}
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Target NS (Rp) <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fTargetNs}
                    onChange={(e) => setFTargetNs(formatInputCommaInt(e.target.value))}
                    placeholder="Contoh: 75,000,000"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    STD (Target Struk) <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fTargetStd}
                    onChange={(e) => setFTargetStd(formatInputCommaInt(e.target.value))}
                    placeholder="Contoh: 500"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    APC (Rp / Struk) <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={fTargetApc}
                    onChange={(e) => setFTargetApc(formatInputCommaInt(e.target.value))}
                    placeholder="Contoh: 150,000"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>
              </div>

              {/* Auto-computed SPD & GM% */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="p-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-900/80 border border-[#DDD5B8] dark:border-slate-700">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                    SPD (Otomatis = STD × APC ÷ {formDurationDays} Hari)
                  </div>
                  <div className="text-base font-bold font-mono-num text-[#5C4E0E] dark:text-[#F9A602] mt-0.5">
                    {formatWholeIDR(formAutoSpd)} / hari
                  </div>
                </div>

                <div className="p-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-900/80 border border-[#DDD5B8] dark:border-slate-700">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                    GM% (Otomatis Aktual{' '}
                    {autoGmLookup.sourceMonthKey ? `Bulan ${autoGmLookup.sourceMonthKey}` : 'Default'})
                  </div>
                  <div className="text-base font-bold font-mono-num text-emerald-700 dark:text-emerald-400 mt-0.5">
                    {autoGmLookup.gmPct.toFixed(2)}%
                  </div>
                </div>
              </div>

              {/* Rincian Estimasi Biaya */}
              <div className="space-y-2 p-3.5 rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-900/60 border border-[#E8E2CC] dark:border-slate-800">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-bold text-[#5C4E0E] dark:text-slate-100">
                    Rincian Estimasi Biaya
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setFCostItems((prev) => [
                        ...prev,
                        { id: `cost-${Date.now()}-${prev.length + 1}`, itemName: '', amountRaw: '' },
                      ])
                    }
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold"
                  >
                    <Plus className="w-3 h-3" />
                    <span>Tambah Biaya</span>
                  </button>
                </div>

                <div className="space-y-2">
                  {fCostItems.map((item, idx) => (
                    <div key={item.id} className="grid grid-cols-12 gap-2 items-center">
                      <input
                        type="text"
                        value={item.itemName}
                        onChange={(e) =>
                          setFCostItems((prev) =>
                            prev.map((x) =>
                              x.id === item.id ? { ...x, itemName: e.target.value } : x
                            )
                          )
                        }
                        placeholder={`Item biaya #${idx + 1} (mis. Sewa Booth, Dekorasi, SPG...)`}
                        className="col-span-7 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                      />
                      <input
                        type="text"
                        value={item.amountRaw}
                        onChange={(e) =>
                          setFCostItems((prev) =>
                            prev.map((x) =>
                              x.id === item.id
                                ? { ...x, amountRaw: formatInputCommaInt(e.target.value) }
                                : x
                            )
                          )
                        }
                        placeholder="Nominal (Rp)"
                        className="col-span-4 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                      />
                      <div className="col-span-1 flex justify-end">
                        <button
                          type="button"
                          onClick={() =>
                            setFCostItems((prev) =>
                              prev.length > 1 ? prev.filter((x) => x.id !== item.id) : [{ ...prev[0], itemName: '', amountRaw: '' }]
                            )
                          }
                          title="Hapus baris biaya"
                          className="p-1.5 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Tambahan (Opsional)
                </label>
                <textarea
                  rows={2}
                  value={fNotes}
                  onChange={(e) => setFNotes(e.target.value)}
                  placeholder="Keterangan booth, promo khusus, atau dukungan operasional..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              {/* Preview Ringkasan Finansial Paling Bawah: Target NS, GP (%GM), Biaya, Profit + Untung/Rugi/Draw */}
              {(() => {
                const statusMeta = getProfitStatusMeta(formFinancialPreview.profit);
                return (
                  <div className="p-3.5 rounded-xl bg-[#DDD5B8]/45 dark:bg-slate-900 border border-[#C9C09D] dark:border-slate-700 space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300">
                        Preview Estimasi Acara
                      </span>
                      <span
                        className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${statusMeta.badgeClass}`}
                      >
                        Status: {statusMeta.label}
                      </span>
                    </div>
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                      <div className="p-2.5 rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                          Target NS
                        </div>
                        <div className="font-mono-num font-bold text-xs sm:text-sm text-[#5C4E0E] dark:text-white mt-0.5">
                          {formatWholeIDR(formFinancialPreview.targetNs)}
                        </div>
                      </div>
                      <div className="p-2.5 rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                            GP
                          </span>
                          <span className="text-[10px] font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                            {formFinancialPreview.gmPct.toFixed(2)}% GM
                          </span>
                        </div>
                        <div className="font-mono-num font-bold text-xs sm:text-sm text-emerald-700 dark:text-emerald-400 mt-0.5">
                          {formatWholeIDR(formFinancialPreview.gp)}
                        </div>
                      </div>
                      <div className="p-2.5 rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                          Biaya
                        </div>
                        <div className="font-mono-num font-bold text-xs sm:text-sm text-amber-700 dark:text-amber-300 mt-0.5">
                          {formatWholeIDR(formFinancialPreview.totalCost)}
                        </div>
                      </div>
                      <div className="p-2.5 rounded-xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                            Profit
                          </span>
                          <span
                            className={`px-1.5 py-0.2 rounded-full text-[9px] font-bold border ${statusMeta.badgeClass}`}
                          >
                            {statusMeta.label}
                          </span>
                        </div>
                        <div
                          className={`font-mono-num font-bold text-xs sm:text-sm mt-0.5 ${
                            formFinancialPreview.profit > 0
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : formFinancialPreview.profit < 0
                                ? 'text-rose-600 dark:text-rose-400'
                                : 'text-amber-700 dark:text-amber-300'
                          }`}
                        >
                          {formatWholeIDR(formFinancialPreview.profit)}
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })()}
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-end gap-2 bg-[#FDF9EC]/50 dark:bg-slate-900/50">
              <button
                type="button"
                onClick={() => setFormOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors"
              >
                <Send className="w-3.5 h-3.5" />
                <span>Simpan &amp; Ajukan ke Manager</span>
              </button>
            </div>
          </form>
        </div>
      )}

      {/* ==================== MODAL 2: REVIEW & APPROVAL MANAGER (OK / NOK / REVISI) ==================== */}
      {reviewProposal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setReviewProposal(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl max-h-[92vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2.5 min-w-0">
                <ClipboardCheck className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602] shrink-0" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white truncate">
                  {reviewProposal.eventName}
                </h3>
                <span
                  className={`px-2 py-0.5 rounded-full text-[10px] font-bold border shrink-0 ${getStatusMeta(reviewProposal.status).badgeClass}`}
                >
                  {getStatusMeta(reviewProposal.status).label}
                </span>
              </div>
              <button
                type="button"
                onClick={() => setReviewProposal(null)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 p-3.5 rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800">
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Kode &amp; Jenis:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white font-mono-num">
                    {reviewProposal.proposalCode} · {reviewProposal.eventType}
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Lokasi / Tempat:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {reviewProposal.location}
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Periode:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {formatPeriodRange(reviewProposal.startDateISO, reviewProposal.endDateISO)} (
                    {reviewProposal.durationDays} hari)
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">PIC / Diajukan Oleh:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {reviewProposal.picName} ({reviewProposal.submittedByName})
                  </div>
                </div>
                <div className="sm:col-span-2">
                  <span className="text-[#7A6A22] dark:text-slate-400">Target Audience:</span>
                  <div className="font-medium text-slate-800 dark:text-slate-200 mt-0.5">
                    {reviewProposal.targetAudience}
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
                {[
                  { label: 'Target NS', val: formatWholeIDR(reviewProposal.targetNs) },
                  { label: 'STD', val: formatCommaInt(reviewProposal.targetStd) },
                  { label: 'APC', val: formatWholeIDR(reviewProposal.targetApc) },
                  { label: 'SPD (Auto)', val: formatWholeIDR(reviewProposal.targetSpd) },
                  { label: 'GM% (Auto)', val: `${reviewProposal.targetGmPct.toFixed(2)}%` },
                ].map((m) => (
                  <div
                    key={m.label}
                    className="p-2.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 text-center"
                  >
                    <div className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                      {m.label}
                    </div>
                    <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                      {m.val}
                    </div>
                  </div>
                ))}
              </div>

              {reviewProposal.notes && (
                <div className="p-3 rounded-xl bg-slate-50 dark:bg-slate-900/60 border border-[#E8E2CC] dark:border-slate-800">
                  <div className="font-semibold text-[#7A6A22] dark:text-slate-400 mb-0.5">
                    Catatan Pengajuan:
                  </div>
                  <div className="text-slate-700 dark:text-slate-200">{reviewProposal.notes}</div>
                </div>
              )}

              {/* Rincian Estimasi Biaya & Profitabilitas untuk Review Manager */}
              {(() => {
                const costItems = reviewProposal.estimatedCostItems ?? [];
                const totalCost = reviewProposal.estimatedTotalCost ?? 0;
                const estGp =
                  reviewProposal.estimatedGp ??
                  Math.round(reviewProposal.targetNs * (reviewProposal.targetGmPct / 100));
                const estProfit = reviewProposal.estimatedProfit ?? estGp - totalCost;
                const statusMeta = getProfitStatusMeta(estProfit);
                return (
                  <div className="p-3.5 rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="font-bold text-[#5C4E0E] dark:text-slate-200">
                        Rincian Estimasi Biaya &amp; Profitabilitas
                      </span>
                      <span
                        className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${statusMeta.badgeClass}`}
                      >
                        Status: {statusMeta.label}
                      </span>
                    </div>
                    {costItems.length > 0 && (
                      <div className="divide-y divide-[#EFE9D4] dark:divide-slate-800 rounded-lg border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-[#151C2C]">
                        {costItems.map((c) => (
                          <div
                            key={c.id}
                            className="flex items-center justify-between px-3 py-1.5 text-xs"
                          >
                            <span className="text-slate-700 dark:text-slate-200">{c.itemName}</span>
                            <span className="font-mono-num font-semibold text-[#5C4E0E] dark:text-white">
                              {formatWholeIDR(c.amount)}
                            </span>
                          </div>
                        ))}
                      </div>
                    )}
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                      <div className="p-2 rounded-lg bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Target NS</div>
                        <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                          {formatWholeIDR(reviewProposal.targetNs)}
                        </div>
                      </div>
                      <div className="p-2 rounded-lg bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                          GP ({reviewProposal.targetGmPct.toFixed(2)}% GM)
                        </div>
                        <div className="font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                          {formatWholeIDR(estGp)}
                        </div>
                      </div>
                      <div className="p-2 rounded-lg bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Biaya</div>
                        <div className="font-mono-num font-bold text-amber-700 dark:text-amber-300">
                          {formatWholeIDR(totalCost)}
                        </div>
                      </div>
                      <div className="p-2 rounded-lg bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-800">
                        <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Profit</div>
                        <div
                          className={`font-mono-num font-bold ${
                            estProfit >= 0
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : 'text-rose-600 dark:text-rose-400'
                          }`}
                        >
                          {formatWholeIDR(estProfit)}
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })()}

              {/* Manager Decision Section */}
              {isManager && reviewProposal.status === 'pending_manager' && (
                <div className="p-4 rounded-xl bg-[#FDF9EC] dark:bg-indigo-950/30 border border-[#DDD5B8] dark:border-indigo-800/60 space-y-3">
                  <div className="font-bold text-[#5C4E0E] dark:text-indigo-200">
                    Keputusan Approval Manager
                  </div>
                  {decisionError && (
                    <div className="p-2.5 rounded-lg bg-rose-50 dark:bg-rose-950/50 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300">
                      {decisionError}
                    </div>
                  )}
                  <textarea
                    rows={2}
                    value={decisionNote}
                    onChange={(e) => setDecisionNote(e.target.value)}
                    placeholder="Catatan persetujuan (opsional untuk OK; wajib diisi untuk NOK / Revisi)..."
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => void handleManagerDecision('approved')}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-xs"
                    >
                      <CheckCircle2 className="w-4 h-4" />
                      <span>OK (Setujui)</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleManagerDecision('revision')}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 text-white text-xs font-bold shadow-xs"
                    >
                      <RotateCcw className="w-4 h-4" />
                      <span>Revisi</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleManagerDecision('rejected')}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold shadow-xs"
                    >
                      <XCircle className="w-4 h-4" />
                      <span>NOK (Tolak)</span>
                    </button>
                  </div>
                </div>
              )}

              {/* History Timeline */}
              {reviewProposal.history.length > 0 && (
                <div className="space-y-1.5">
                  <div className="font-bold text-[#5C4E0E] dark:text-slate-200">
                    Riwayat Proses &amp; Approval
                  </div>
                  <div className="space-y-1.5">
                    {reviewProposal.history.map((h) => (
                      <div
                        key={h.id}
                        className="px-3 py-2 rounded-xl bg-slate-50 dark:bg-slate-900/60 border border-[#EFE9D4] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2"
                      >
                        <div>
                          <span className="font-bold text-[#5C4E0E] dark:text-white">
                            {h.byUserName}
                          </span>
                          {h.note && (
                            <span className="text-slate-600 dark:text-slate-300"> — {h.note}</span>
                          )}
                        </div>
                        <span className="text-[10px] font-mono-num text-slate-400">
                          {new Date(h.atISO).toLocaleString('id-ID')}
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL 3: INPUT PENCAPAIAN SALES (TOMBOL OKE) ==================== */}
      {salesModalProposal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setSalesModalProposal(null)}
        >
          <form
            onSubmit={handleSaveSalesAchievement}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-xl max-h-[92vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2 min-w-0">
                <TrendingUp className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602] shrink-0" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white truncate">
                  Input Pencapaian Sales · {salesModalProposal.eventName}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setSalesModalProposal(null)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
              {salesError && (
                <div className="p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-800 text-rose-700 dark:text-rose-300">
                  {salesError}
                </div>
              )}

              {/* Target Reference */}
              <div className="p-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 grid grid-cols-2 sm:grid-cols-4 gap-2 font-mono-num">
                <div>
                  <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Target NS</div>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {formatWholeIDR(salesModalProposal.targetNs)}
                  </div>
                </div>
                <div>
                  <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Target STD</div>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {formatCommaInt(salesModalProposal.targetStd)}
                  </div>
                </div>
                <div>
                  <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Target APC</div>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {formatWholeIDR(salesModalProposal.targetApc)}
                  </div>
                </div>
                <div>
                  <div className="text-[10px] text-[#7A6A22] dark:text-slate-400">Target GM%</div>
                  <div className="font-bold text-emerald-700 dark:text-emerald-400">
                    {salesModalProposal.targetGmPct.toFixed(2)}%
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi NS (Rp) <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={sActualNs}
                    onChange={(e) => setSActualNs(formatInputCommaInt(e.target.value))}
                    placeholder="Contoh: 82,500,000"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi STD (Jumlah Struk) <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={sActualStd}
                    onChange={(e) => setSActualStd(formatInputCommaInt(e.target.value))}
                    placeholder="Contoh: 540"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi APC (Rp / Struk)
                  </label>
                  <input
                    type="text"
                    value={sActualApc}
                    onChange={(e) => setSActualApc(formatInputCommaInt(e.target.value))}
                    placeholder="Otomatis dari NS ÷ STD jika kosong"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi GM%
                  </label>
                  <input
                    type="text"
                    value={sActualGmPct}
                    onChange={(e) => setSActualGmPct(e.target.value)}
                    placeholder="Contoh: 32.5"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Realisasi Audience (Opsional)
                  </label>
                  <input
                    type="text"
                    value={sActualAudience}
                    onChange={(e) => setSActualAudience(formatInputCommaInt(e.target.value))}
                    placeholder="Jumlah pengunjung aktual"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>

                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Biaya Acara Aktual (Rp, Opsional)
                  </label>
                  <input
                    type="text"
                    value={sActualCost}
                    onChange={(e) => setSActualCost(formatInputCommaInt(e.target.value))}
                    placeholder="Total biaya operasional acara"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num text-right"
                  />
                </div>
              </div>

              <div className="p-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-900/80 border border-[#DDD5B8] dark:border-slate-700 flex items-center justify-between">
                <span className="font-semibold text-[#7A6A22] dark:text-slate-400">
                  Realisasi SPD Otomatis ({salesModalProposal.durationDays} hari):
                </span>
                <span className="font-mono-num font-bold text-sm text-[#5C4E0E] dark:text-[#F9A602]">
                  {formatWholeIDR(salesAutoSpd)} / hari
                </span>
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Hasil Acara
                </label>
                <textarea
                  rows={2}
                  value={sNotes}
                  onChange={(e) => setSNotes(e.target.value)}
                  placeholder="Evaluasi produk terlaris, traffic pengunjung, atau kendala lapangan..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-end gap-2 bg-[#FDF9EC]/50 dark:bg-slate-900/50">
              <button
                type="button"
                onClick={() => setSalesModalProposal(null)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 px-5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-xs"
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>Oke</span>
              </button>
            </div>
          </form>
        </div>
      )}

      {/* ==================== MODAL 4: DETAIL REPORT ACARA ==================== */}
      {reportDetailProposal && reportDetailProposal.salesAchievement && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setReportDetailProposal(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl max-h-[90vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2 min-w-0">
                <FileBarChart2 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602] shrink-0" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white truncate">
                  Laporan Acara · {reportDetailProposal.eventName}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setReportDetailProposal(null)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
              <div className="grid grid-cols-2 gap-3 p-3.5 rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800">
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Periode:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {formatPeriodRange(
                      reportDetailProposal.startDateISO,
                      reportDetailProposal.endDateISO
                    )}{' '}
                    ({reportDetailProposal.durationDays} hari)
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Lokasi / Tempat:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {reportDetailProposal.location}
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">PIC:</span>
                  <div className="font-bold text-[#5C4E0E] dark:text-white">
                    {reportDetailProposal.picName}
                  </div>
                </div>
                <div>
                  <span className="text-[#7A6A22] dark:text-slate-400">Target Audience:</span>
                  <div className="font-medium text-slate-800 dark:text-slate-200">
                    {reportDetailProposal.targetAudience}
                  </div>
                </div>
              </div>

              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/50 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                    <th className="py-2 px-3 text-left">Indikator</th>
                    <th className="py-2 px-3 text-right">Target</th>
                    <th className="py-2 px-3 text-right">Realisasi</th>
                    <th className="py-2 px-3 text-right">Ach %</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800 font-mono-num">
                  {[
                    {
                      label: 'Net Sales (NS)',
                      t: formatWholeIDR(reportDetailProposal.targetNs),
                      a: formatWholeIDR(reportDetailProposal.salesAchievement.actualNs),
                      ach:
                        reportDetailProposal.targetNs > 0
                          ? (reportDetailProposal.salesAchievement.actualNs /
                              reportDetailProposal.targetNs) *
                            100
                          : 0,
                    },
                    {
                      label: 'SPD (per Hari)',
                      t: formatWholeIDR(reportDetailProposal.targetSpd),
                      a: formatWholeIDR(reportDetailProposal.salesAchievement.actualSpd),
                      ach:
                        reportDetailProposal.targetSpd > 0
                          ? (reportDetailProposal.salesAchievement.actualSpd /
                              reportDetailProposal.targetSpd) *
                            100
                          : 0,
                    },
                    {
                      label: 'STD (Struk)',
                      t: formatCommaInt(reportDetailProposal.targetStd),
                      a: formatCommaInt(reportDetailProposal.salesAchievement.actualStd),
                      ach:
                        reportDetailProposal.targetStd > 0
                          ? (reportDetailProposal.salesAchievement.actualStd /
                              reportDetailProposal.targetStd) *
                            100
                          : 0,
                    },
                    {
                      label: 'APC (Rp / Struk)',
                      t: formatWholeIDR(reportDetailProposal.targetApc),
                      a: formatWholeIDR(reportDetailProposal.salesAchievement.actualApc),
                      ach:
                        reportDetailProposal.targetApc > 0
                          ? (reportDetailProposal.salesAchievement.actualApc /
                              reportDetailProposal.targetApc) *
                            100
                          : 0,
                    },
                    {
                      label: 'GM%',
                      t: `${reportDetailProposal.targetGmPct.toFixed(2)}%`,
                      a: `${reportDetailProposal.salesAchievement.actualGmPct.toFixed(2)}%`,
                      ach:
                        reportDetailProposal.targetGmPct > 0
                          ? (reportDetailProposal.salesAchievement.actualGmPct /
                              reportDetailProposal.targetGmPct) *
                            100
                          : 0,
                    },
                  ].map((r) => (
                    <tr key={r.label}>
                      <td className="py-2 px-3 font-sans font-semibold text-[#5C4E0E] dark:text-slate-200">
                        {r.label}
                      </td>
                      <td className="py-2 px-3 text-right text-slate-600 dark:text-slate-400">
                        {r.t}
                      </td>
                      <td className="py-2 px-3 text-right font-bold text-[#5C4E0E] dark:text-white">
                        {r.a}
                      </td>
                      <td
                        className={`py-2 px-3 text-right font-bold ${
                          r.ach >= 100
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : 'text-amber-700 dark:text-amber-400'
                        }`}
                      >
                        {r.ach.toFixed(1)}%
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>

              {reportDetailProposal.salesAchievement.notes && (
                <div className="p-3 rounded-xl bg-slate-50 dark:bg-slate-900/60 border border-[#E8E2CC] dark:border-slate-800">
                  <div className="font-semibold text-[#7A6A22] dark:text-slate-400 mb-0.5">
                    Catatan Hasil Acara:
                  </div>
                  <div className="text-slate-700 dark:text-slate-200">
                    {reportDetailProposal.salesAchievement.notes}
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
