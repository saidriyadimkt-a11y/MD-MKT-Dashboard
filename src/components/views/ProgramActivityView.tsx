import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Activity,
  Award,
  Calendar,
  CalendarCheck2,
  CheckCircle2,
  ClipboardList,
  Download,
  Edit3,
  FileBarChart2,
  FileSpreadsheet,
  MapPin,
  Phone,
  Plus,
  Search,
  Trash2,
  TrendingUp,
  Upload,
  Users,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  ActivityType,
  ApproachStatus,
  DEFAULT_PROGRAM_NAME,
  PROGRAM_ACTIVITY_UPDATED_EVENT,
  ProgramActivityActual,
  ProgramActivityPlan,
  ProgramActivityStoreData,
  TravelCategory,
  hydrateProgramActivityFromApi,
  readProgramActivityStore,
  writeProgramActivityStore,
} from '../../utils/programActivityStorage';
import { exportToCSV, formatDateID, formatNumber } from '../../utils/formatters';
import { getTodayISO } from '../../utils/currentDate';
import { TableRefreshButton } from '../common/TableRefreshButton';

type ActivityTab = 'rencana' | 'aktualisasi' | 'report';

const TRAVEL_CATEGORIES: TravelCategory[] = [
  'Umroh & Haji',
  'Wisata',
  'Komunitas/Lainnya',
];

const ACTIVITY_TYPES: ActivityType[] = [
  'Kunjungan Door-to-Door',
  'Presentasi Kerjasama',
  'Negosiasi Fee & Voucher',
  'Deal / Kesepakatan',
  'Follow-Up',
];

const APPROACH_STATUSES: ApproachStatus[] = [
  'Terjadwal',
  'Proses Follow-Up',
  'Negosiasi',
  'Deal Kerjasama',
  'Pending / Ditolak',
];

function getStatusBadgeClass(status: ApproachStatus): string {
  switch (status) {
    case 'Deal Kerjasama':
      return 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700/70';
    case 'Negosiasi':
      return 'bg-sky-100 text-sky-900 border-sky-300 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-700/70';
    case 'Proses Follow-Up':
      return 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70';
    case 'Pending / Ditolak':
      return 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700/70';
    default:
      return 'bg-[#FDF9EC] text-[#5C4E0E] border-[#DDD5B8] dark:bg-slate-800 dark:text-slate-200 dark:border-slate-700';
  }
}

function normalizeHeaderKey(key: string): string {
  return key
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function pickCellValue(row: Record<string, unknown>, aliases: string[]): unknown {
  const entries = Object.entries(row);
  for (const alias of aliases) {
    const normAlias = normalizeHeaderKey(alias);
    for (const [k, v] of entries) {
      if (normalizeHeaderKey(k) === normAlias && v !== undefined && v !== null && String(v).trim() !== '') {
        return v;
      }
    }
  }
  for (const alias of aliases) {
    const normAlias = normalizeHeaderKey(alias);
    for (const [k, v] of entries) {
      const normK = normalizeHeaderKey(k);
      if (normK.includes(normAlias) && v !== undefined && v !== null && String(v).trim() !== '') {
        return v;
      }
    }
  }
  return '';
}

function parseImportedDateISO(raw: unknown, fallbackISO: string): string {
  const pad2 = (n: number) => String(n).padStart(2, '0');
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${raw.getFullYear()}-${pad2(raw.getMonth() + 1)}-${pad2(raw.getDate())}`;
  }
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 20000 && raw < 80000) {
    const parsed = XLSX.SSF.parse_date_code(raw);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
    }
  }
  const str = String(raw ?? '').trim();
  if (!str) return fallbackISO;

  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return `${isoMatch[1]}-${pad2(Number(isoMatch[2]))}-${pad2(Number(isoMatch[3]))}`;
  }
  const dmyMatch = str.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    let y = Number(dmyMatch[3]);
    if (y < 100) y += 2000;
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }
  const parsedDate = new Date(str);
  if (!Number.isNaN(parsedDate.getTime())) {
    return `${parsedDate.getFullYear()}-${pad2(parsedDate.getMonth() + 1)}-${pad2(parsedDate.getDate())}`;
  }
  return fallbackISO;
}

function normalizeTravelCategory(raw: unknown): TravelCategory {
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return 'Umroh & Haji';
  if ((s.includes('wisata') || s.includes('tour')) && !s.includes('umroh') && !s.includes('haji')) {
    return 'Wisata';
  }
  if (s.includes('komunitas') || s.includes('lain') || s.includes('kbih') || s.includes('majelis')) {
    return 'Komunitas/Lainnya';
  }
  return 'Umroh & Haji';
}

export const ProgramActivityView: React.FC = () => {
  const { currentUser, pushToast } = useRetailStore();
  const todayISO = useMemo(() => getTodayISO(), []);

  const [activeTab, setActiveTab] = useState<ActivityTab>('rencana');
  const [store, setStore] = useState<ProgramActivityStoreData>(() => readProgramActivityStore());

  // Global Filters
  const [programFilter, setProgramFilter] = useState<string>('all');
  const [monthFilter, setMonthFilter] = useState<string>('all');
  const [picFilter, setPicFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');

  // Modal: Rencana
  const planImportInputRef = useRef<HTMLInputElement | null>(null);
  const [isImportingPlans, setIsImportingPlans] = useState(false);
  const [planModalOpen, setPlanModalOpen] = useState(false);
  const [editingPlan, setEditingPlan] = useState<ProgramActivityPlan | null>(null);
  const [pDate, setPDate] = useState(todayISO);
  const [pProgram, setPProgram] = useState(DEFAULT_PROGRAM_NAME);
  const [pTravelName, setPTravelName] = useState('');
  const [pCategory, setPCategory] = useState<TravelCategory>('Umroh & Haji');
  const [pLocation, setPLocation] = useState('');
  const [pTravelPic, setPTravelPic] = useState('');
  const [pEventPic, setPEventPic] = useState('');
  const [pOfferScheme, setPOfferScheme] = useState('');
  const [pNotes, setPNotes] = useState('');

  // Modal: Aktualisasi
  const [actualModalOpen, setActualModalOpen] = useState(false);
  const [editingActual, setEditingActual] = useState<ProgramActivityActual | null>(null);
  const [aPlanId, setAPlanId] = useState<string>('');
  const [aDate, setADate] = useState(todayISO);
  const [aProgram, setAProgram] = useState(DEFAULT_PROGRAM_NAME);
  const [aTravelName, setATravelName] = useState('');
  const [aCategory, setACategory] = useState<TravelCategory>('Umroh & Haji');
  const [aLocation, setALocation] = useState('');
  const [aTravelPic, setATravelPic] = useState('');
  const [aEventPic, setAEventPic] = useState('');
  const [aActivityType, setAActivityType] = useState<ActivityType>('Kunjungan Door-to-Door');
  const [aStatus, setAStatus] = useState<ApproachStatus>('Proses Follow-Up');
  const [aOfferScheme, setAOfferScheme] = useState('');
  const [aEstJamaah, setAEstJamaah] = useState('');
  const [aResultAndIssues, setAResultAndIssues] = useState('');
  const [aNextFollowUp, setANextFollowUp] = useState('');

  useEffect(() => {
    setStore(readProgramActivityStore());
    void hydrateProgramActivityFromApi().then((loaded) => setStore(loaded));
    const onUpdated = () => setStore(readProgramActivityStore());
    window.addEventListener(PROGRAM_ACTIVITY_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(PROGRAM_ACTIVITY_UPDATED_EVENT, onUpdated);
  }, []);

  // Global filter dropdown options
  const filterOptions = useMemo(() => {
    const programs = new Set<string>([DEFAULT_PROGRAM_NAME]);
    const months = new Set<string>();
    const pics = new Set<string>();

    for (const p of store.plans) {
      if (p.programName) programs.add(p.programName);
      if (p.planDateISO?.length >= 7) months.add(p.planDateISO.slice(0, 7));
      if (p.eventPic) pics.add(p.eventPic);
    }
    for (const a of store.actuals) {
      if (a.programName) programs.add(a.programName);
      if (a.actualDateISO?.length >= 7) months.add(a.actualDateISO.slice(0, 7));
      if (a.eventPic) pics.add(a.eventPic);
    }

    return {
      programs: Array.from(programs).sort(),
      months: Array.from(months).sort().reverse(),
      pics: Array.from(pics).sort(),
    };
  }, [store.plans, store.actuals]);

  // Filtered Rencana
  const filteredPlans = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.plans
      .filter((p) => {
        if (programFilter !== 'all' && p.programName !== programFilter) return false;
        if (monthFilter !== 'all' && !p.planDateISO.startsWith(monthFilter)) return false;
        if (picFilter !== 'all' && p.eventPic !== picFilter) return false;
        if (q) {
          const hit =
            p.travelName.toLowerCase().includes(q) ||
            p.location.toLowerCase().includes(q) ||
            p.travelPicContact.toLowerCase().includes(q) ||
            p.eventPic.toLowerCase().includes(q) ||
            p.offerScheme.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      })
      .sort((a, b) => b.planDateISO.localeCompare(a.planDateISO));
  }, [store.plans, programFilter, monthFilter, picFilter, searchQuery]);

  // Filtered Aktualisasi
  const filteredActuals = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return store.actuals
      .filter((a) => {
        if (programFilter !== 'all' && a.programName !== programFilter) return false;
        if (monthFilter !== 'all' && !a.actualDateISO.startsWith(monthFilter)) return false;
        if (picFilter !== 'all' && a.eventPic !== picFilter) return false;
        if (q) {
          const hit =
            a.travelName.toLowerCase().includes(q) ||
            a.location.toLowerCase().includes(q) ||
            a.travelPicContact.toLowerCase().includes(q) ||
            a.eventPic.toLowerCase().includes(q) ||
            a.offerScheme.toLowerCase().includes(q) ||
            a.resultAndIssues.toLowerCase().includes(q);
          if (!hit) return false;
        }
        return true;
      })
      .sort((a, b) => b.actualDateISO.localeCompare(a.actualDateISO));
  }, [store.actuals, programFilter, monthFilter, picFilter, searchQuery]);

  // Set of planIds that already have at least one Aktualisasi
  const realizedPlanIdSet = useMemo(() => {
    const set = new Set<string>();
    for (const a of store.actuals) {
      if (a.planId) set.add(a.planId);
    }
    return set;
  }, [store.actuals]);

  // Report KPIs & Summaries
  const reportAnalytics = useMemo(() => {
    const approachedTravels = new Set<string>();
    const dealTravels = new Set<string>();
    let dealCount = 0;
    let totalEstJamaah = 0;

    const byPic = new Map<
      string,
      { pic: string; plans: number; actuals: number; deals: number; estJamaah: number }
    >();
    const byStatus = new Map<ApproachStatus, number>();
    APPROACH_STATUSES.forEach((s) => byStatus.set(s, 0));

    for (const p of filteredPlans) {
      const picKey = p.eventPic || 'Belum Ditentukan';
      const entry = byPic.get(picKey) ?? {
        pic: picKey,
        plans: 0,
        actuals: 0,
        deals: 0,
        estJamaah: 0,
      };
      entry.plans += 1;
      byPic.set(picKey, entry);
    }

    for (const a of filteredActuals) {
      const normTravel = a.travelName.trim().toLowerCase();
      if (normTravel) approachedTravels.add(normTravel);
      byStatus.set(a.approachStatus, (byStatus.get(a.approachStatus) ?? 0) + 1);
      totalEstJamaah += Math.max(0, Number(a.estimatedJamaah) || 0);

      const picKey = a.eventPic || 'Belum Ditentukan';
      const entry = byPic.get(picKey) ?? {
        pic: picKey,
        plans: 0,
        actuals: 0,
        deals: 0,
        estJamaah: 0,
      };
      entry.actuals += 1;
      entry.estJamaah += Math.max(0, Number(a.estimatedJamaah) || 0);
      if (a.approachStatus === 'Deal Kerjasama') {
        dealCount += 1;
        if (normTravel) dealTravels.add(normTravel);
        entry.deals += 1;
      }
      byPic.set(picKey, entry);
    }

    const totalPlans = filteredPlans.length;
    const totalActuals = filteredActuals.length;
    const travelApproachedCount = approachedTravels.size;
    const conversionRatePct =
      travelApproachedCount > 0 ? (dealTravels.size / travelApproachedCount) * 100 : 0;

    const picSummary = Array.from(byPic.values()).sort((a, b) => b.deals - a.deals || b.actuals - a.actuals);
    const statusSummary = APPROACH_STATUSES.map((st) => ({
      status: st,
      count: byStatus.get(st) ?? 0,
    }));

    return {
      totalPlans,
      totalActuals,
      travelApproachedCount,
      dealCount,
      conversionRatePct,
      totalEstJamaah,
      picSummary,
      statusSummary,
    };
  }, [filteredPlans, filteredActuals]);

  // ==================== HANDLERS: RENCANA ====================

  const openAddPlanModal = () => {
    setEditingPlan(null);
    setPDate(todayISO);
    setPProgram(programFilter !== 'all' ? programFilter : DEFAULT_PROGRAM_NAME);
    setPTravelName('');
    setPCategory('Umroh & Haji');
    setPLocation('');
    setPTravelPic('');
    setPEventPic(currentUser?.fullName || currentUser?.username || '');
    setPOfferScheme('Voucher belanja Rp 50.000/jamaah + Commission Fee 5% untuk travel');
    setPNotes('');
    setPlanModalOpen(true);
  };

  const openEditPlanModal = (plan: ProgramActivityPlan) => {
    setEditingPlan(plan);
    setPDate(plan.planDateISO);
    setPProgram(plan.programName);
    setPTravelName(plan.travelName);
    setPCategory(plan.travelCategory);
    setPLocation(plan.location);
    setPTravelPic(plan.travelPicContact);
    setPEventPic(plan.eventPic);
    setPOfferScheme(plan.offerScheme);
    setPNotes(plan.planNotes);
    setPlanModalOpen(true);
  };

  const handleSavePlan = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pTravelName.trim() || !pLocation.trim() || !pEventPic.trim()) {
      pushToast('Nama Travel, Lokasi Kunjungan, dan PIC Tim Event wajib diisi.', 'warning');
      return;
    }

    const nowISO = new Date().toISOString();
    const cur = readProgramActivityStore();
    let nextPlans: ProgramActivityPlan[];

    if (editingPlan) {
      const updated: ProgramActivityPlan = {
        ...editingPlan,
        planDateISO: pDate || todayISO,
        programName: pProgram.trim() || DEFAULT_PROGRAM_NAME,
        travelName: pTravelName.trim(),
        travelCategory: pCategory,
        location: pLocation.trim(),
        travelPicContact: pTravelPic.trim(),
        eventPic: pEventPic.trim(),
        offerScheme: pOfferScheme.trim(),
        planNotes: pNotes.trim(),
        updatedAtISO: nowISO,
      };
      nextPlans = cur.plans.map((p) => (p.id === updated.id ? updated : p));
    } else {
      const created: ProgramActivityPlan = {
        id: `plan-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        planDateISO: pDate || todayISO,
        programName: pProgram.trim() || DEFAULT_PROGRAM_NAME,
        travelName: pTravelName.trim(),
        travelCategory: pCategory,
        location: pLocation.trim(),
        travelPicContact: pTravelPic.trim(),
        eventPic: pEventPic.trim(),
        offerScheme: pOfferScheme.trim(),
        planNotes: pNotes.trim(),
        createdAtISO: nowISO,
        updatedAtISO: nowISO,
      };
      nextPlans = [created, ...cur.plans];
    }

    await writeProgramActivityStore({ ...cur, plans: nextPlans });
    setStore(readProgramActivityStore());
    setPlanModalOpen(false);
    pushToast(
      editingPlan ? 'Rencana kunjungan berhasil diperbarui.' : 'Rencana kunjungan berhasil ditambahkan.',
      'success'
    );
  };

  const handleDeletePlan = async (plan: ProgramActivityPlan) => {
    const cur = readProgramActivityStore();
    await writeProgramActivityStore({
      ...cur,
      plans: cur.plans.filter((p) => p.id !== plan.id),
    });
    setStore(readProgramActivityStore());
    pushToast(`Rencana kunjungan "${plan.travelName}" dihapus.`, 'info');
  };

  const handleDownloadPlanTemplate = () => {
    const sampleRows = [
      {
        'Tanggal Rencana': todayISO,
        Program: programFilter !== 'all' ? programFilter : DEFAULT_PROGRAM_NAME,
        'Nama Travel': 'PT Al-Haramain Wisata Tour & Travel',
        'Kategori Travel': 'Umroh & Haji',
        'Lokasi / Alamat': 'Jl. Ahmad Yani No. 118, Surabaya',
        'PIC Travel & Kontak': 'Ust. Ahmad Fauzi (0812-3456-7781)',
        'PIC Tim Event': currentUser?.fullName || currentUser?.username || 'Rizky Pratama',
        'Skema Penawaran (Voucher & Fee)':
          'Voucher belanja Rp 50.000/jamaah + Commission Fee 5% untuk travel',
        'Catatan Rencana': 'Kunjungan langsung bawa katalog voucher & sample paket oleh-oleh.',
      },
      {
        'Tanggal Rencana': todayISO,
        Program: programFilter !== 'all' ? programFilter : DEFAULT_PROGRAM_NAME,
        'Nama Travel': 'Nusantara Religi & Halal Tour',
        'Kategori Travel': 'Wisata',
        'Lokasi / Alamat': 'Jl. Basuki Rahmat No. 89, Gresik',
        'PIC Travel & Kontak': 'Ibu Ratna Dewi (0821-4098-1122)',
        'PIC Tim Event': currentUser?.fullName || currentUser?.username || 'Dina Safitri',
        'Skema Penawaran (Voucher & Fee)':
          'Voucher belanja Rp 50.000/peserta + Commission Fee 5% per struk redeem',
        'Catatan Rencana': 'Penawaran stopover belanja rombongan wisata religi.',
      },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleRows);
    ws['!cols'] = [
      { wch: 16 },
      { wch: 44 },
      { wch: 32 },
      { wch: 18 },
      { wch: 34 },
      { wch: 30 },
      { wch: 20 },
      { wch: 48 },
      { wch: 40 },
    ];
    XLSX.utils.book_append_sheet(wb, ws, 'Template Rencana');
    XLSX.writeFile(wb, `Template_Import_Rencana_Program_Activity.xlsx`);
    pushToast('Template import Rencana berhasil diunduh.', 'success');
  };

  const handleImportPlansFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setIsImportingPlans(true);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
      const firstSheetName = wb.SheetNames[0];
      if (!firstSheetName) {
        pushToast('File tidak memiliki sheet yang dapat dibaca.', 'warning');
        return;
      }
      const ws = wb.Sheets[firstSheetName];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
      if (!rawRows.length) {
        pushToast('File kosong atau tidak memiliki baris data.', 'warning');
        return;
      }

      const nowISO = new Date().toISOString();
      const defaultProgram = programFilter !== 'all' ? programFilter : DEFAULT_PROGRAM_NAME;
      const defaultPic = currentUser?.fullName || currentUser?.username || 'Tim Event';

      const cur = readProgramActivityStore();
      const existingByKey = new Map<string, ProgramActivityPlan>();
      for (const p of cur.plans) {
        const key = `${p.planDateISO}::${p.travelName.trim().toLowerCase()}`;
        existingByKey.set(key, p);
      }

      const newPlans: ProgramActivityPlan[] = [];
      const updatedMap = new Map<string, ProgramActivityPlan>();
      let addedCount = 0;
      let updatedCount = 0;
      let skippedCount = 0;

      rawRows.forEach((row, idx) => {
        const travelName = String(
          pickCellValue(row, [
            'Nama Travel',
            'Travel',
            'Travel Name',
            'Nama Mitra',
            'Mitra',
            'Instansi',
            'Komunitas',
          ])
        ).trim();

        if (!travelName) {
          skippedCount += 1;
          return;
        }

        const planDateISO = parseImportedDateISO(
          pickCellValue(row, ['Tanggal Rencana', 'Tgl Rencana', 'Tanggal', 'Tgl', 'Date', 'Periode']),
          todayISO
        );
        const programName =
          String(pickCellValue(row, ['Program', 'Nama Program', 'Program Name'])).trim() ||
          defaultProgram;
        const travelCategory = normalizeTravelCategory(
          pickCellValue(row, ['Kategori Travel', 'Kategori', 'Category', 'Jenis Travel'])
        );
        const location =
          String(
            pickCellValue(row, [
              'Lokasi / Alamat',
              'Lokasi / Alamat Kunjungan',
              'Lokasi',
              'Alamat',
              'Location',
              'Tempat',
              'Kota',
            ])
          ).trim() || '-';
        const travelPicContact = String(
          pickCellValue(row, [
            'PIC Travel & Kontak',
            'PIC Travel',
            'Kontak Travel',
            'Kontak',
            'No HP',
            'Telepon',
            'Phone',
          ])
        ).trim();
        const eventPic =
          String(
            pickCellValue(row, ['PIC Tim Event', 'PIC Event', 'Tim Event', 'PIC', 'Staf', 'Sales'])
          ).trim() || defaultPic;
        const offerScheme = String(
          pickCellValue(row, [
            'Skema Penawaran (Voucher & Fee)',
            'Skema Penawaran',
            'Skema',
            'Voucher & Commission Fee',
            'Voucher & Fee',
            'Penawaran',
          ])
        ).trim();
        const planNotes = String(
          pickCellValue(row, ['Catatan Rencana', 'Catatan', 'Keterangan', 'Notes', 'Note'])
        ).trim();

        const dupKey = `${planDateISO}::${travelName.toLowerCase()}`;
        const existing = existingByKey.get(dupKey);

        if (existing) {
          updatedMap.set(existing.id, {
            ...existing,
            planDateISO,
            programName,
            travelName,
            travelCategory,
            location,
            travelPicContact: travelPicContact || existing.travelPicContact,
            eventPic,
            offerScheme: offerScheme || existing.offerScheme,
            planNotes: planNotes || existing.planNotes,
            updatedAtISO: nowISO,
          });
          updatedCount += 1;
        } else {
          const created: ProgramActivityPlan = {
            id: `plan-imp-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            planDateISO,
            programName,
            travelName,
            travelCategory,
            location,
            travelPicContact,
            eventPic,
            offerScheme,
            planNotes,
            createdAtISO: nowISO,
            updatedAtISO: nowISO,
          };
          newPlans.push(created);
          existingByKey.set(dupKey, created);
          addedCount += 1;
        }
      });

      if (addedCount === 0 && updatedCount === 0) {
        pushToast(
          'Tidak ada baris valid yang diimport. Pastikan kolom "Nama Travel" terisi.',
          'warning'
        );
        return;
      }

      const mergedPlans = [
        ...newPlans,
        ...cur.plans.map((p) => updatedMap.get(p.id) ?? p),
      ];

      await writeProgramActivityStore({ ...cur, plans: mergedPlans });
      setStore(readProgramActivityStore());

      const parts: string[] = [];
      if (addedCount > 0) parts.push(`${addedCount} rencana baru ditambahkan`);
      if (updatedCount > 0) parts.push(`${updatedCount} rencana diperbarui`);
      if (skippedCount > 0) parts.push(`${skippedCount} baris dilewati`);
      pushToast(`Import selesai: ${parts.join(', ')}.`, 'success');
    } catch (err) {
      console.error('[ProgramActivity] Gagal import rencana:', err);
      pushToast('Gagal membaca file import. Pastikan format Excel (.xlsx/.xls) atau CSV valid.', 'warning');
    } finally {
      setIsImportingPlans(false);
    }
  };

  // ==================== HANDLERS: AKTUALISASI ====================

  const applyPlanToActualForm = (planId: string) => {
    setAPlanId(planId);
    const found = store.plans.find((p) => p.id === planId);
    if (!found) return;
    setAProgram(found.programName);
    setATravelName(found.travelName);
    setACategory(found.travelCategory);
    setALocation(found.location);
    setATravelPic(found.travelPicContact);
    setAEventPic(found.eventPic);
    setAOfferScheme(found.offerScheme);
  };

  const openAddActualModal = (prefillPlan?: ProgramActivityPlan) => {
    setEditingActual(null);
    setADate(todayISO);
    setAActivityType('Kunjungan Door-to-Door');
    setAStatus('Proses Follow-Up');
    setAEstJamaah('');
    setAResultAndIssues('');
    setANextFollowUp('');

    if (prefillPlan) {
      setAPlanId(prefillPlan.id);
      setAProgram(prefillPlan.programName);
      setATravelName(prefillPlan.travelName);
      setACategory(prefillPlan.travelCategory);
      setALocation(prefillPlan.location);
      setATravelPic(prefillPlan.travelPicContact);
      setAEventPic(prefillPlan.eventPic);
      setAOfferScheme(prefillPlan.offerScheme);
    } else {
      setAPlanId('');
      setAProgram(programFilter !== 'all' ? programFilter : DEFAULT_PROGRAM_NAME);
      setATravelName('');
      setACategory('Umroh & Haji');
      setALocation('');
      setATravelPic('');
      setAEventPic(currentUser?.fullName || currentUser?.username || '');
      setAOfferScheme('Voucher belanja Rp 50.000/jamaah + Commission Fee 5% untuk travel');
    }
    setActualModalOpen(true);
  };

  const openEditActualModal = (act: ProgramActivityActual) => {
    setEditingActual(act);
    setAPlanId(act.planId || '');
    setADate(act.actualDateISO);
    setAProgram(act.programName);
    setATravelName(act.travelName);
    setACategory(act.travelCategory);
    setALocation(act.location);
    setATravelPic(act.travelPicContact);
    setAEventPic(act.eventPic);
    setAActivityType(act.activityType);
    setAStatus(act.approachStatus);
    setAOfferScheme(act.offerScheme);
    setAEstJamaah(act.estimatedJamaah ? String(act.estimatedJamaah) : '');
    setAResultAndIssues(act.resultAndIssues);
    setANextFollowUp(act.nextFollowUpISO || '');
    setActualModalOpen(true);
  };

  const handleSaveActual = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!aTravelName.trim() || !aEventPic.trim()) {
      pushToast('Nama Travel dan PIC Tim Event wajib diisi.', 'warning');
      return;
    }

    const nowISO = new Date().toISOString();
    const cur = readProgramActivityStore();
    const estNum = Math.max(0, Math.round(Number(String(aEstJamaah).replace(/[^\d]/g, '')) || 0));
    let nextActuals: ProgramActivityActual[];

    if (editingActual) {
      const updated: ProgramActivityActual = {
        ...editingActual,
        planId: aPlanId || undefined,
        actualDateISO: aDate || todayISO,
        programName: aProgram.trim() || DEFAULT_PROGRAM_NAME,
        travelName: aTravelName.trim(),
        travelCategory: aCategory,
        location: aLocation.trim(),
        travelPicContact: aTravelPic.trim(),
        eventPic: aEventPic.trim(),
        activityType: aActivityType,
        approachStatus: aStatus,
        offerScheme: aOfferScheme.trim(),
        estimatedJamaah: estNum,
        resultAndIssues: aResultAndIssues.trim(),
        nextFollowUpISO: aNextFollowUp || undefined,
        updatedAtISO: nowISO,
      };
      nextActuals = cur.actuals.map((a) => (a.id === updated.id ? updated : a));
    } else {
      const created: ProgramActivityActual = {
        id: `act-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        planId: aPlanId || undefined,
        actualDateISO: aDate || todayISO,
        programName: aProgram.trim() || DEFAULT_PROGRAM_NAME,
        travelName: aTravelName.trim(),
        travelCategory: aCategory,
        location: aLocation.trim(),
        travelPicContact: aTravelPic.trim(),
        eventPic: aEventPic.trim(),
        activityType: aActivityType,
        approachStatus: aStatus,
        offerScheme: aOfferScheme.trim(),
        estimatedJamaah: estNum,
        resultAndIssues: aResultAndIssues.trim(),
        nextFollowUpISO: aNextFollowUp || undefined,
        createdAtISO: nowISO,
        updatedAtISO: nowISO,
      };
      nextActuals = [created, ...cur.actuals];
    }

    await writeProgramActivityStore({ ...cur, actuals: nextActuals });
    setStore(readProgramActivityStore());
    setActualModalOpen(false);
    setActiveTab('aktualisasi');
    pushToast(
      editingActual
        ? 'Data aktualisasi berhasil diperbarui.'
        : 'Aktualisasi aktivitas berhasil disimpan & tersinkron ke Report.',
      'success'
    );
  };

  const handleDeleteActual = async (act: ProgramActivityActual) => {
    const cur = readProgramActivityStore();
    await writeProgramActivityStore({
      ...cur,
      actuals: cur.actuals.filter((a) => a.id !== act.id),
    });
    setStore(readProgramActivityStore());
    pushToast(`Aktualisasi "${act.travelName}" dihapus.`, 'info');
  };

  // ==================== EXPORT REPORT ====================

  const buildReportExportRows = () =>
    filteredActuals.map((a, idx) => ({
      No: idx + 1,
      'Periode / Tanggal': formatDateID(a.actualDateISO),
      Program: a.programName,
      'PIC Tim Event': a.eventPic,
      'Nama Travel': a.travelName,
      Kategori: a.travelCategory,
      'Lokasi / Tempat': a.location,
      'PIC Travel & Kontak': a.travelPicContact,
      'Jenis Aktivitas': a.activityType,
      'Skema Voucher & Commission Fee': a.offerScheme,
      'Estimasi Jamaah': a.estimatedJamaah,
      'Status Progres': a.approachStatus,
      'Ringkasan Hasil / Kendala': a.resultAndIssues,
      'Next Follow-Up': a.nextFollowUpISO ? formatDateID(a.nextFollowUpISO) : '-',
    }));

  const handleExportExcel = () => {
    const rows = buildReportExportRows();
    if (rows.length === 0) {
      pushToast('Tidak ada data report untuk diekspor.', 'info');
      return;
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Report Activity');
    XLSX.writeFile(wb, `Program_Activity_Report_${todayISO}.xlsx`);
    pushToast('Report Program Activity berhasil diekspor ke Excel (.xlsx).', 'success');
  };

  const handleExportCsv = () => {
    const rows = buildReportExportRows();
    if (rows.length === 0) {
      pushToast('Tidak ada data report untuk diekspor.', 'info');
      return;
    }
    const headers = Object.keys(rows[0]);
    const matrix = rows.map((r) => headers.map((h) => r[h as keyof typeof r] ?? ''));
    exportToCSV(`Program_Activity_Report_${todayISO}.csv`, headers, matrix);
    pushToast('Report Program Activity berhasil diekspor ke CSV.', 'success');
  };

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Header (Clean & Minimalist — Single Row) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-3.5 py-2.5 flex flex-nowrap items-center justify-between gap-2.5 overflow-x-auto">
        <div className="flex items-center gap-2.5 min-w-0 shrink-0">
          <div className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
            <Activity className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
          </div>
          <h1 className="font-display text-base sm:text-lg font-bold text-[#5C4E0E] dark:text-white tracking-tight whitespace-nowrap">
            Program Activity
          </h1>
          <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-indigo-950/60 dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/50 whitespace-nowrap">
            {store.plans.length} Rencana · {store.actuals.length} Aktualisasi
          </span>
        </div>

        <div className="flex flex-nowrap items-center gap-1.5 shrink-0">
          {/* 3 Main Submenu Tabs: Rencana | Aktualisasi | Report */}
          <div className="inline-flex items-center p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 gap-0.5">
            {(
              [
                {
                  id: 'rencana',
                  label: 'Rencana',
                  count: filteredPlans.length,
                  icon: <ClipboardList className="w-3.5 h-3.5" />,
                },
                {
                  id: 'aktualisasi',
                  label: 'Aktualisasi',
                  count: filteredActuals.length,
                  icon: <CalendarCheck2 className="w-3.5 h-3.5" />,
                },
                {
                  id: 'report',
                  label: 'Report',
                  count: reportAnalytics.dealCount,
                  icon: <FileBarChart2 className="w-3.5 h-3.5" />,
                },
              ] as const
            ).map((tab) => {
              const active = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveTab(tab.id)}
                  className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-bold transition-colors whitespace-nowrap ${
                    active
                      ? 'bg-[#5C4E0E] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                      : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/50 dark:hover:bg-slate-800'
                  }`}
                >
                  {tab.icon}
                  <span>{tab.label}</span>
                  <span className="font-mono-num text-[10px] opacity-80">({tab.count})</span>
                </button>
              );
            })}
          </div>

          <TableRefreshButton size="sm" />
        </div>
      </div>

      {/* Global Filter Bar (Minimalist Single Row — Stays 1 Line With Sidebar Open) */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-3 py-2 flex flex-nowrap items-center justify-between gap-2 overflow-x-auto">
        <div className="flex flex-nowrap items-center gap-1.5 flex-1 min-w-0">
          <div className="relative flex-1 min-w-[140px] max-w-[210px]">
            <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari travel, lokasi, PIC..."
              className="w-full pl-7 pr-2.5 py-1.5 text-[11px] rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500"
            />
          </div>

          <select
            value={programFilter}
            onChange={(e) => setProgramFilter(e.target.value)}
            aria-label="Filter Program"
            className="px-2 py-1.5 text-[11px] rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium max-w-[145px] truncate shrink-0"
          >
            <option value="all">Program: Semua</option>
            {filterOptions.programs.map((pr) => (
              <option key={pr} value={pr}>
                {pr}
              </option>
            ))}
          </select>

          <select
            value={monthFilter}
            onChange={(e) => setMonthFilter(e.target.value)}
            aria-label="Filter Periode"
            className="px-2 py-1.5 text-[11px] rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-medium shrink-0"
          >
            <option value="all">Periode: Semua</option>
            {filterOptions.months.map((m) => (
              <option key={m} value={m}>
                {m}
              </option>
            ))}
          </select>

          <select
            value={picFilter}
            onChange={(e) => setPicFilter(e.target.value)}
            aria-label="Filter PIC Tim Event"
            className="px-2 py-1.5 text-[11px] rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-medium max-w-[130px] truncate shrink-0"
          >
            <option value="all">PIC: Semua</option>
            {filterOptions.pics.map((pic) => (
              <option key={pic} value={pic}>
                {pic}
              </option>
            ))}
          </select>
        </div>

        {/* Context-aware Primary Action Buttons */}
        <div className="flex flex-nowrap items-center gap-1.5 shrink-0">
          {activeTab === 'rencana' && (
            <>
              <input
                ref={planImportInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={(e) => void handleImportPlansFile(e)}
                className="hidden"
              />
              <button
                type="button"
                onClick={handleDownloadPlanTemplate}
                title="Download template Excel import Rencana"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-[11px] font-bold transition-colors whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" />
                <span>Template</span>
              </button>
              <button
                type="button"
                disabled={isImportingPlans}
                onClick={() => planImportInputRef.current?.click()}
                title="Import Excel / CSV Rencana"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-[11px] font-bold transition-colors whitespace-nowrap disabled:opacity-50"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>{isImportingPlans ? 'Import...' : 'Import'}</span>
              </button>
              <button
                type="button"
                onClick={openAddPlanModal}
                title="Tambah Rencana"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold transition-colors whitespace-nowrap shadow-xs"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Rencana</span>
              </button>
            </>
          )}
          {activeTab === 'aktualisasi' && (
            <button
              type="button"
              onClick={() => openAddActualModal()}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold transition-colors whitespace-nowrap shadow-xs"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Aktualisasi</span>
            </button>
          )}
          {activeTab === 'report' && (
            <>
              <button
                type="button"
                onClick={handleExportCsv}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-[11px] font-bold transition-colors whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" />
                <span>CSV</span>
              </button>
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-[11px] font-bold transition-colors whitespace-nowrap shadow-xs"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>Excel</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* ==================== TAB 1: RENCANA ==================== */}
      {activeTab === 'rencana' && (
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                  <th className="py-3 px-3.5">Tanggal Rencana</th>
                  <th className="py-3 px-3">Nama Travel &amp; Program</th>
                  <th className="py-3 px-3">Lokasi / Alamat</th>
                  <th className="py-3 px-3">PIC Travel &amp; Kontak</th>
                  <th className="py-3 px-3">PIC Tim Event</th>
                  <th className="py-3 px-3">Skema Penawaran (Voucher &amp; Fee)</th>
                  <th className="py-3 px-3">Catatan Rencana</th>
                  <th className="py-3 px-3.5 text-center">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {filteredPlans.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-10 text-center text-slate-400 dark:text-slate-500">
                      Belum ada rencana kunjungan untuk filter ini. Klik &ldquo;+ Tambah Rencana&rdquo;.
                    </td>
                  </tr>
                ) : (
                  filteredPlans.map((plan) => {
                    const isRealized = realizedPlanIdSet.has(plan.id);
                    return (
                      <tr
                        key={plan.id}
                        className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                      >
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          <div className="font-mono-num font-bold text-[#5C4E0E] dark:text-white flex items-center gap-1.5">
                            <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602]" />
                            <span>{formatDateID(plan.planDateISO)}</span>
                          </div>
                          {isRealized && (
                            <span className="inline-flex items-center gap-1 mt-1 px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-100 text-emerald-900 dark:bg-emerald-950/60 dark:text-emerald-300">
                              <CheckCircle2 className="w-3 h-3" />
                              Sudah Terealisasi
                            </span>
                          )}
                        </td>
                        <td className="py-3 px-3 min-w-[200px]">
                          <div className="font-bold text-[#5C4E0E] dark:text-white">
                            {plan.travelName}
                          </div>
                          <div className="flex flex-wrap items-center gap-1.5 mt-0.5">
                            <span className="px-1.5 py-0.5 rounded bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-semibold text-[#7A6A22] dark:text-slate-300">
                              {plan.travelCategory}
                            </span>
                            <span className="text-[10px] text-slate-500 dark:text-slate-400 truncate max-w-[180px]">
                              {plan.programName}
                            </span>
                          </div>
                        </td>
                        <td className="py-3 px-3 min-w-[170px] text-slate-700 dark:text-slate-200">
                          <div className="flex items-start gap-1">
                            <MapPin className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0 mt-0.5" />
                            <span>{plan.location}</span>
                          </div>
                        </td>
                        <td className="py-3 px-3 min-w-[160px] text-slate-700 dark:text-slate-200">
                          <div className="flex items-start gap-1">
                            <Phone className="w-3 h-3 text-[#7A6A22] dark:text-slate-400 shrink-0 mt-0.5" />
                            <span>{plan.travelPicContact || '-'}</span>
                          </div>
                        </td>
                        <td className="py-3 px-3 whitespace-nowrap font-semibold text-[#5C4E0E] dark:text-white">
                          {plan.eventPic}
                        </td>
                        <td className="py-3 px-3 min-w-[220px] text-slate-700 dark:text-slate-200">
                          {plan.offerScheme}
                        </td>
                        <td className="py-3 px-3 min-w-[170px] text-slate-600 dark:text-slate-400">
                          {plan.planNotes || '-'}
                        </td>
                        <td className="py-3 px-3.5 text-center whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => openAddActualModal(plan)}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold"
                            >
                              <CalendarCheck2 className="w-3.5 h-3.5" />
                              <span>Catat Aktualisasi</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => openEditPlanModal(plan)}
                              title="Edit rencana"
                              className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleDeletePlan(plan)}
                              title="Hapus rencana"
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
      )}

      {/* ==================== TAB 2: AKTUALISASI ==================== */}
      {activeTab === 'aktualisasi' && (
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                  <th className="py-3 px-3.5">Tgl Realisasi</th>
                  <th className="py-3 px-3">Nama Travel &amp; Lokasi</th>
                  <th className="py-3 px-3">PIC Tim Event</th>
                  <th className="py-3 px-3">Jenis Aktivitas</th>
                  <th className="py-3 px-3 text-center">Status Approach</th>
                  <th className="py-3 px-3">Voucher &amp; Commission Fee</th>
                  <th className="py-3 px-3 text-right">Est. Jamaah</th>
                  <th className="py-3 px-3">Ringkasan Hasil &amp; Kendala</th>
                  <th className="py-3 px-3">Next Follow-Up</th>
                  <th className="py-3 px-3.5 text-center">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {filteredActuals.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="py-10 text-center text-slate-400 dark:text-slate-500">
                      Belum ada data aktualisasi untuk filter ini. Klik &ldquo;+ Input Aktualisasi&rdquo;.
                    </td>
                  </tr>
                ) : (
                  filteredActuals.map((act) => (
                    <tr
                      key={act.id}
                      className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="py-3 px-3.5 whitespace-nowrap font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                        {formatDateID(act.actualDateISO)}
                      </td>
                      <td className="py-3 px-3 min-w-[200px]">
                        <div className="font-bold text-[#5C4E0E] dark:text-white">
                          {act.travelName}
                        </div>
                        <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                          {act.travelCategory} · {act.location}
                        </div>
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap font-semibold text-[#5C4E0E] dark:text-white">
                        {act.eventPic}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-200">
                        {act.activityType}
                      </td>
                      <td className="py-3 px-3 text-center whitespace-nowrap">
                        <span
                          className={`inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-bold border ${getStatusBadgeClass(act.approachStatus)}`}
                        >
                          {act.approachStatus}
                        </span>
                      </td>
                      <td className="py-3 px-3 min-w-[210px] text-slate-700 dark:text-slate-200">
                        {act.offerScheme}
                      </td>
                      <td className="py-3 px-3 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                        {act.estimatedJamaah > 0 ? `${formatNumber(act.estimatedJamaah, 0)} org` : '-'}
                      </td>
                      <td className="py-3 px-3 min-w-[220px] text-slate-600 dark:text-slate-300">
                        {act.resultAndIssues || '-'}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap font-mono-num text-[#7A6A22] dark:text-amber-300">
                        {act.nextFollowUpISO ? formatDateID(act.nextFollowUpISO) : '-'}
                      </td>
                      <td className="py-3 px-3.5 text-center whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => openEditActualModal(act)}
                            title="Edit aktualisasi"
                            className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800"
                          >
                            <Edit3 className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => void handleDeleteActual(act)}
                            title="Hapus aktualisasi"
                            className="p-1.5 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* ==================== TAB 3: REPORT ==================== */}
      {activeTab === 'report' && (
        <div className="space-y-4">
          {/* 5 KPI Summary Cards */}
          <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3">
            {[
              {
                label: 'Total Rencana',
                val: `${reportAnalytics.totalPlans}`,
                icon: <ClipboardList className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
              },
              {
                label: 'Total Aktualisasi',
                val: `${reportAnalytics.totalActuals}`,
                icon: <CalendarCheck2 className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
              },
              {
                label: 'Travel Di-Approach',
                val: `${reportAnalytics.travelApproachedCount}`,
                icon: <Users className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />,
              },
              {
                label: 'Deal Kerjasama',
                val: `${reportAnalytics.dealCount}`,
                icon: <Award className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
              },
              {
                label: 'Conversion Rate %',
                val: `${reportAnalytics.conversionRatePct.toFixed(1)}%`,
                icon: <TrendingUp className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
              },
            ].map((c) => (
              <div
                key={c.label}
                className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between gap-2.5"
              >
                <div className="min-w-0">
                  <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                    {c.label}
                  </div>
                  <div className="text-xl font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5">
                    {c.val}
                  </div>
                </div>
                <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                  {c.icon}
                </div>
              </div>
            ))}
          </div>

          {/* Rekap per PIC & Rekap per Status */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <Users className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                  <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                    Rekap per PIC Tim Event
                  </h2>
                </div>
                <span className="text-[11px] font-mono-num font-semibold text-[#7A6A22] dark:text-slate-400">
                  Est. {formatNumber(reportAnalytics.totalEstJamaah, 0)} Jamaah
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#DDD5B8]/50 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                      <th className="py-2 px-3">PIC Tim Event</th>
                      <th className="py-2 px-2.5 text-right">Rencana</th>
                      <th className="py-2 px-2.5 text-right">Aktualisasi</th>
                      <th className="py-2 px-2.5 text-right">Deal</th>
                      <th className="py-2 px-3 text-right">Est. Jamaah</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800 font-mono-num">
                    {reportAnalytics.picSummary.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="py-4 text-center font-sans text-slate-400">
                          Belum ada data PIC.
                        </td>
                      </tr>
                    ) : (
                      reportAnalytics.picSummary.map((r) => (
                        <tr key={r.pic}>
                          <td className="py-2 px-3 font-sans font-semibold text-[#5C4E0E] dark:text-white">
                            {r.pic}
                          </td>
                          <td className="py-2 px-2.5 text-right text-slate-700 dark:text-slate-300">
                            {r.plans}
                          </td>
                          <td className="py-2 px-2.5 text-right text-slate-700 dark:text-slate-300">
                            {r.actuals}
                          </td>
                          <td className="py-2 px-2.5 text-right font-bold text-emerald-700 dark:text-emerald-400">
                            {r.deals}
                          </td>
                          <td className="py-2 px-3 text-right text-[#5C4E0E] dark:text-slate-200">
                            {formatNumber(r.estJamaah, 0)}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3">
              <div className="flex items-center gap-2">
                <FileBarChart2 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                  Rekap per Status Approach
                </h2>
              </div>
              <div className="space-y-2">
                {reportAnalytics.statusSummary.map((item) => {
                  const pct =
                    reportAnalytics.totalActuals > 0
                      ? (item.count / reportAnalytics.totalActuals) * 100
                      : 0;
                  return (
                    <div
                      key={item.status}
                      className="flex items-center justify-between gap-3 px-3 py-2 rounded-xl bg-[#FDF9EC]/60 dark:bg-slate-900/60 border border-[#EFE9D4] dark:border-slate-800 text-xs"
                    >
                      <span
                        className={`inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${getStatusBadgeClass(item.status)}`}
                      >
                        {item.status}
                      </span>
                      <div className="flex items-center gap-3 font-mono-num">
                        <span className="font-bold text-[#5C4E0E] dark:text-white">
                          {item.count}
                        </span>
                        <span className="text-[11px] text-[#7A6A22] dark:text-slate-400 w-12 text-right">
                          {pct.toFixed(0)}%
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Complete Report Table */}
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                    <th className="py-3 px-3.5">Periode / Tanggal</th>
                    <th className="py-3 px-3">PIC Tim Event</th>
                    <th className="py-3 px-3">Nama Travel</th>
                    <th className="py-3 px-3">Kategori</th>
                    <th className="py-3 px-3">Lokasi / Tempat</th>
                    <th className="py-3 px-3">Skema Voucher &amp; Commission Fee</th>
                    <th className="py-3 px-3 text-center">Status Progres</th>
                    <th className="py-3 px-3">Ringkasan Hasil / Kendala</th>
                    <th className="py-3 px-3.5">Next Follow-Up</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {filteredActuals.length === 0 ? (
                    <tr>
                      <td colSpan={9} className="py-10 text-center text-slate-400 dark:text-slate-500">
                        Belum ada data laporan aktivitas untuk filter ini.
                      </td>
                    </tr>
                  ) : (
                    filteredActuals.map((a) => (
                      <tr
                        key={a.id}
                        className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40 transition-colors"
                      >
                        <td className="py-3 px-3.5 whitespace-nowrap font-mono-num font-semibold text-[#5C4E0E] dark:text-white">
                          {formatDateID(a.actualDateISO)}
                        </td>
                        <td className="py-3 px-3 whitespace-nowrap font-semibold text-[#5C4E0E] dark:text-white">
                          {a.eventPic}
                        </td>
                        <td className="py-3 px-3 min-w-[180px] font-bold text-[#5C4E0E] dark:text-white">
                          {a.travelName}
                        </td>
                        <td className="py-3 px-3 whitespace-nowrap text-slate-700 dark:text-slate-300">
                          {a.travelCategory}
                        </td>
                        <td className="py-3 px-3 min-w-[170px] text-slate-700 dark:text-slate-300">
                          {a.location}
                        </td>
                        <td className="py-3 px-3 min-w-[210px] text-slate-700 dark:text-slate-200">
                          {a.offerScheme}
                        </td>
                        <td className="py-3 px-3 text-center whitespace-nowrap">
                          <span
                            className={`inline-flex items-center px-2.5 py-1 rounded-full text-[11px] font-bold border ${getStatusBadgeClass(a.approachStatus)}`}
                          >
                            {a.approachStatus}
                          </span>
                        </td>
                        <td className="py-3 px-3 min-w-[220px] text-slate-600 dark:text-slate-300">
                          {a.resultAndIssues || '-'}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap font-mono-num text-[#7A6A22] dark:text-amber-300">
                          {a.nextFollowUpISO ? formatDateID(a.nextFollowUpISO) : '-'}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL: TAMBAH / EDIT RENCANA ==================== */}
      {planModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setPlanModalOpen(false)}
        >
          <form
            onSubmit={handleSavePlan}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl max-h-[92vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2">
                <ClipboardList className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  {editingPlan ? 'Edit Rencana Kunjungan' : 'Tambah Rencana Kunjungan'}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setPlanModalOpen(false)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-3.5 text-xs">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Tanggal Rencana <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="date"
                    required
                    value={pDate}
                    onChange={(e) => setPDate(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Program
                  </label>
                  <input
                    type="text"
                    value={pProgram}
                    onChange={(e) => setPProgram(e.target.value)}
                    placeholder={DEFAULT_PROGRAM_NAME}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Nama Travel <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={pTravelName}
                    onChange={(e) => setPTravelName(e.target.value)}
                    placeholder="Contoh: PT Al-Haramain Tour & Travel"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Kategori Travel
                  </label>
                  <select
                    value={pCategory}
                    onChange={(e) => setPCategory(e.target.value as TravelCategory)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {TRAVEL_CATEGORIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="sm:col-span-2">
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Lokasi / Alamat Kunjungan <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={pLocation}
                    onChange={(e) => setPLocation(e.target.value)}
                    placeholder="Alamat lengkap kantor travel / lokasi kunjungan"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    PIC Travel &amp; Kontak
                  </label>
                  <input
                    type="text"
                    value={pTravelPic}
                    onChange={(e) => setPTravelPic(e.target.value)}
                    placeholder="Nama PIC travel & No. WA/HP"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    PIC Tim Event <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={pEventPic}
                    onChange={(e) => setPEventPic(e.target.value)}
                    placeholder="Nama tim event pelaksana"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Skema Penawaran (Voucher &amp; Commission Fee)
                </label>
                <textarea
                  rows={2}
                  value={pOfferScheme}
                  onChange={(e) => setPOfferScheme(e.target.value)}
                  placeholder="Contoh: Voucher belanja Lawang Agung Rp 50.000/jamaah + Commission Fee 5% untuk travel"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Catatan Rencana
                </label>
                <textarea
                  rows={2}
                  value={pNotes}
                  onChange={(e) => setPNotes(e.target.value)}
                  placeholder="Perlengkapan sample, jadwal pertemuan, atau catatan tambahan..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-end gap-2 bg-[#FDF9EC]/50 dark:bg-slate-900/50">
              <button
                type="button"
                onClick={() => setPlanModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold"
              >
                Simpan Rencana
              </button>
            </div>
          </form>
        </div>
      )}

      {/* ==================== MODAL: INPUT / EDIT AKTUALISASI ==================== */}
      {actualModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setActualModalOpen(false)}
        >
          <form
            onSubmit={handleSaveActual}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl max-h-[92vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/70">
              <div className="flex items-center gap-2">
                <CalendarCheck2 className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
                <h3 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  {editingActual ? 'Edit Aktualisasi Aktivitas' : 'Input Aktualisasi Aktivitas'}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setActualModalOpen(false)}
                className="p-1 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-3.5 text-xs">
              {!editingActual && store.plans.length > 0 && (
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Ambil dari Daftar Rencana (Opsional — Otomatis Isi Data Travel &amp; PIC)
                  </label>
                  <select
                    value={aPlanId}
                    onChange={(e) => applyPlanToActualForm(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#DDD5B8] dark:border-indigo-700/70 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-medium"
                  >
                    <option value="">-- Input Baru Tanpa Rencana --</option>
                    {store.plans.map((p) => (
                      <option key={p.id} value={p.id}>
                        {formatDateID(p.planDateISO)} · {p.travelName} ({p.eventPic})
                      </option>
                    ))}
                  </select>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Tanggal Realisasi <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="date"
                    required
                    value={aDate}
                    onChange={(e) => setADate(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    PIC Tim Event <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={aEventPic}
                    onChange={(e) => setAEventPic(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Nama Travel <span className="text-rose-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={aTravelName}
                    onChange={(e) => setATravelName(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Kategori Travel
                  </label>
                  <select
                    value={aCategory}
                    onChange={(e) => setACategory(e.target.value as TravelCategory)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {TRAVEL_CATEGORIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Jenis Aktivitas
                  </label>
                  <select
                    value={aActivityType}
                    onChange={(e) => setAActivityType(e.target.value as ActivityType)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {ACTIVITY_TYPES.map((t) => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Status / Hasil Approach
                  </label>
                  <select
                    value={aStatus}
                    onChange={(e) => setAStatus(e.target.value as ApproachStatus)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {APPROACH_STATUSES.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Lokasi / Tempat
                  </label>
                  <input
                    type="text"
                    value={aLocation}
                    onChange={(e) => setALocation(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Estimasi Jamaah / Potensi
                  </label>
                  <input
                    type="number"
                    min={0}
                    value={aEstJamaah}
                    onChange={(e) => setAEstJamaah(e.target.value)}
                    placeholder="Contoh: 150"
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    PIC Travel &amp; Kontak
                  </label>
                  <input
                    type="text"
                    value={aTravelPic}
                    onChange={(e) => setATravelPic(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Tanggal Next Follow-Up
                  </label>
                  <input
                    type="date"
                    value={aNextFollowUp}
                    onChange={(e) => setANextFollowUp(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white font-mono-num"
                  />
                </div>
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Detail Voucher &amp; Commission Fee
                </label>
                <textarea
                  rows={2}
                  value={aOfferScheme}
                  onChange={(e) => setAOfferScheme(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Ringkasan Hasil &amp; Kendala
                </label>
                <textarea
                  rows={3}
                  value={aResultAndIssues}
                  onChange={(e) => setAResultAndIssues(e.target.value)}
                  placeholder="Hasil diskusi dengan pihak travel, respon penawaran voucher/fee, serta kendala lapangan..."
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-end gap-2 bg-[#FDF9EC]/50 dark:bg-slate-900/50">
              <button
                type="button"
                onClick={() => setActualModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold"
              >
                Simpan Aktualisasi
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
