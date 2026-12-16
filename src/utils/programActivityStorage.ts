import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';

export type TravelCategory = 'Umroh & Haji' | 'Wisata' | 'Komunitas/Lainnya';

export type ActivityType =
  | 'Kunjungan Door-to-Door'
  | 'Presentasi Kerjasama'
  | 'Negosiasi Fee & Voucher'
  | 'Deal / Kesepakatan'
  | 'Follow-Up';

export type ApproachStatus =
  | 'Terjadwal'
  | 'Proses Follow-Up'
  | 'Negosiasi'
  | 'Deal Kerjasama'
  | 'Pending / Ditolak';

export interface ProgramActivityPlan {
  id: string;
  planDateISO: string;
  programName: string;
  travelName: string;
  travelCategory: TravelCategory;
  location: string;
  travelPicContact: string;
  eventPic: string;
  offerScheme: string;
  planNotes: string;
  createdAtISO: string;
  updatedAtISO: string;
}

export interface ProgramActivityActual {
  id: string;
  planId?: string;
  actualDateISO: string;
  programName: string;
  travelName: string;
  travelCategory: TravelCategory;
  location: string;
  travelPicContact: string;
  eventPic: string;
  activityType: ActivityType;
  approachStatus: ApproachStatus;
  offerScheme: string;
  estimatedJamaah: number;
  resultAndIssues: string;
  nextFollowUpISO?: string;
  createdAtISO: string;
  updatedAtISO: string;
}

export interface ProgramActivityStoreData {
  version: 1;
  seeded: boolean;
  plans: ProgramActivityPlan[];
  actuals: ProgramActivityActual[];
  updatedAtISO?: string;
}

export const DEFAULT_PROGRAM_NAME = 'Approach Travel Umroh - Voucher & Commission Fee';
export const LS_PROGRAM_ACTIVITY_KEY = 'mdmkt_program_activity_v1';
export const PROGRAM_ACTIVITY_API_KEY = 'program_activity_v1';
export const PROGRAM_ACTIVITY_UPDATED_EVENT = 'mdmkt:program-activity-updated';

let memoryStore: ProgramActivityStoreData | null = null;

function createSeedStore(): ProgramActivityStoreData {
  const now = new Date().toISOString();
  const plans: ProgramActivityPlan[] = [
    {
      id: 'plan-seed-1',
      planDateISO: '2026-12-08',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'PT Al-Haramain Wisata Tour & Travel',
      travelCategory: 'Umroh & Haji',
      location: 'Jl. Ahmad Yani No. 118, Gayungsari, Surabaya',
      travelPicContact: 'Ust. H. Ahmad Fauzi (0812-3456-7781)',
      eventPic: 'Rizky Pratama',
      offerScheme: 'Voucher belanja Rp 50.000/jamaah (min. belanja Rp 300.000) + Commission Fee 5% untuk travel',
      planNotes: 'Kunjungan langsung bawa sample paket oleh-oleh haji & katalog voucher Lawang Agung.',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'plan-seed-2',
      planDateISO: '2026-12-10',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Mina Wisata Islami Surabaya',
      travelCategory: 'Umroh & Haji',
      location: 'Ruko Jemursari Regency Blok B-12, Surabaya',
      travelPicContact: 'Ibu Hj. Nurul Hidayah (0813-5772-9910)',
      eventPic: 'Dina Safitri',
      offerScheme: 'Voucher belanja Rp 75.000/jamaah (min. belanja Rp 500.000) + Commission Fee 6% untuk travel',
      planNotes: 'Presentasi skema bundling oleh-oleh kurma & zam-zam sebelum keberangkatan kloter Januari.',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'plan-seed-3',
      planDateISO: '2026-12-14',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Safar Barokah Umroh & Haji',
      travelCategory: 'Umroh & Haji',
      location: 'Jl. Raya Waru No. 45, Sidoarjo',
      travelPicContact: 'Bpk. Hendra Wijaya (0856-4812-3309)',
      eventPic: 'Rizky Pratama',
      offerScheme: 'Voucher belanja Rp 50.000/jamaah + Commission Fee 5% + Free Goodie Bag Manasik',
      planNotes: 'Follow-up penawaran untuk 3 grup keberangkatan Januari–Februari 2027.',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'plan-seed-4',
      planDateISO: '2026-12-17',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Majelis Taklim & KBIH Al-Ikhlas',
      travelCategory: 'Komunitas/Lainnya',
      location: 'Jl. Dharmawangsa No. 64, Surabaya',
      travelPicContact: 'Ust. Sulaiman (0811-3209-4415)',
      eventPic: 'Fajar Nugroho',
      offerScheme: 'Voucher belanja Rp 40.000/jamaah + Commission Fee 4% untuk kas KBIH',
      planNotes: 'Pendekatan door-to-door menjelang jadwal manasik akhir pekan.',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'plan-seed-5',
      planDateISO: '2026-12-19',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Nusantara Religi & Halal Tour',
      travelCategory: 'Wisata',
      location: 'Jl. Basuki Rahmat No. 89, Gresik',
      travelPicContact: 'Ibu Ratna Dewi (0821-4098-1122)',
      eventPic: 'Dina Safitri',
      offerScheme: 'Voucher belanja Rp 50.000/peserta + Commission Fee 5% per struk redeem',
      planNotes: 'Penawaran paket wisata religi & ziarah wali dengan stopover belanja di Lawang Agung.',
      createdAtISO: now,
      updatedAtISO: now,
    },
  ];

  const actuals: ProgramActivityActual[] = [
    {
      id: 'act-seed-1',
      planId: 'plan-seed-1',
      actualDateISO: '2026-12-08',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'PT Al-Haramain Wisata Tour & Travel',
      travelCategory: 'Umroh & Haji',
      location: 'Jl. Ahmad Yani No. 118, Gayungsari, Surabaya',
      travelPicContact: 'Ust. H. Ahmad Fauzi (0812-3456-7781)',
      eventPic: 'Rizky Pratama',
      activityType: 'Deal / Kesepakatan',
      approachStatus: 'Deal Kerjasama',
      offerScheme: 'Voucher Rp 50.000/jamaah + Commission Fee 5% (MoU 6 bulan)',
      estimatedJamaah: 180,
      resultAndIssues: 'Disepakati kerjasama resmi untuk 4 kloter keberangkatan. Voucher dicetak 200 lembar & dikirim sebelum manasik.',
      nextFollowUpISO: '2026-12-22',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'act-seed-2',
      planId: 'plan-seed-2',
      actualDateISO: '2026-12-10',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Mina Wisata Islami Surabaya',
      travelCategory: 'Umroh & Haji',
      location: 'Ruko Jemursari Regency Blok B-12, Surabaya',
      travelPicContact: 'Ibu Hj. Nurul Hidayah (0813-5772-9910)',
      eventPic: 'Dina Safitri',
      activityType: 'Negosiasi Fee & Voucher',
      approachStatus: 'Negosiasi',
      offerScheme: 'Voucher Rp 75.000/jamaah + Commission Fee 6% (travel minta 7% untuk >150 jamaah)',
      estimatedJamaah: 220,
      resultAndIssues: 'Pihak travel antusias dengan produk oleh-oleh, sedang menunggu approval owner terkait skema tier fee 7%.',
      nextFollowUpISO: '2026-12-18',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'act-seed-3',
      planId: 'plan-seed-3',
      actualDateISO: '2026-12-14',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Safar Barokah Umroh & Haji',
      travelCategory: 'Umroh & Haji',
      location: 'Jl. Raya Waru No. 45, Sidoarjo',
      travelPicContact: 'Bpk. Hendra Wijaya (0856-4812-3309)',
      eventPic: 'Rizky Pratama',
      activityType: 'Kunjungan Door-to-Door',
      approachStatus: 'Proses Follow-Up',
      offerScheme: 'Voucher Rp 50.000/jamaah + Commission Fee 5%',
      estimatedJamaah: 120,
      resultAndIssues: 'Proposal sudah diterima staf operasional, manajer travel sedang dinas luar kota. Dijadwalkan presentasi ulang.',
      nextFollowUpISO: '2026-12-20',
      createdAtISO: now,
      updatedAtISO: now,
    },
    {
      id: 'act-seed-4',
      actualDateISO: '2026-12-12',
      programName: DEFAULT_PROGRAM_NAME,
      travelName: 'Qiblatain Tour Malang',
      travelCategory: 'Umroh & Haji',
      location: 'Jl. Soekarno Hatta No. 32, Malang',
      travelPicContact: 'Bpk. Yusuf Mansur (0812-5541-8890)',
      eventPic: 'Fajar Nugroho',
      activityType: 'Presentasi Kerjasama',
      approachStatus: 'Pending / Ditolak',
      offerScheme: 'Voucher Rp 50.000/jamaah + Commission Fee 5%',
      estimatedJamaah: 90,
      resultAndIssues: 'Saat ini masih terikat kontrak eksklusif dengan supplier oleh-oleh lain hingga Maret 2027. Bisa di-approach ulang Q2.',
      nextFollowUpISO: '2027-03-10',
      createdAtISO: now,
      updatedAtISO: now,
    },
  ];

  return {
    version: 1,
    seeded: true,
    plans,
    actuals,
    updatedAtISO: now,
  };
}

function dispatchUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(PROGRAM_ACTIVITY_UPDATED_EVENT));
  }
}

export function readProgramActivityStore(): ProgramActivityStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_PROGRAM_ACTIVITY_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<ProgramActivityStoreData>;
      if (parsed && typeof parsed === 'object' && Array.isArray(parsed.plans)) {
        memoryStore = {
          version: 1,
          seeded: Boolean(parsed.seeded),
          plans: parsed.plans,
          actuals: Array.isArray(parsed.actuals) ? parsed.actuals : [],
          updatedAtISO: parsed.updatedAtISO,
        };
        return memoryStore;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryStore = createSeedStore();
  try {
    localStorage.setItem(LS_PROGRAM_ACTIVITY_KEY, JSON.stringify(memoryStore));
  } catch {
    // Ignore quota
  }
  return memoryStore;
}

export async function writeProgramActivityStore(
  next: ProgramActivityStoreData
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: ProgramActivityStoreData = {
    version: 1,
    seeded: true,
    plans: Array.isArray(next.plans) ? next.plans : [],
    actuals: Array.isArray(next.actuals) ? next.actuals : [],
    updatedAtISO: new Date().toISOString(),
  };

  memoryStore = normalized;
  void idbSet(LS_PROGRAM_ACTIVITY_KEY, normalized);
  try {
    localStorage.setItem(LS_PROGRAM_ACTIVITY_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchUpdated();

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${PROGRAM_ACTIVITY_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[Program Activity] Gagal menyimpan ke PostgreSQL:', res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateProgramActivityFromApi(): Promise<ProgramActivityStoreData> {
  const idbData = await idbGet<ProgramActivityStoreData>(LS_PROGRAM_ACTIVITY_KEY);
  if (idbData && typeof idbData === 'object' && Array.isArray(idbData.plans)) {
    memoryStore = {
      version: 1,
      seeded: true,
      plans: idbData.plans,
      actuals: Array.isArray(idbData.actuals) ? idbData.actuals : [],
      updatedAtISO: idbData.updatedAtISO,
    };
    try {
      localStorage.setItem(LS_PROGRAM_ACTIVITY_KEY, JSON.stringify(memoryStore));
    } catch {
      // Ignore quota
    }
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: Partial<ProgramActivityStoreData> | null }>(
      `/api/reports/config/${PROGRAM_ACTIVITY_API_KEY}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object' && Array.isArray(res.data.data.plans)) {
      memoryStore = {
        version: 1,
        seeded: true,
        plans: res.data.data.plans,
        actuals: Array.isArray(res.data.data.actuals) ? res.data.data.actuals : [],
        updatedAtISO: res.data.data.updatedAtISO,
      };
      void idbSet(LS_PROGRAM_ACTIVITY_KEY, memoryStore);
      try {
        localStorage.setItem(LS_PROGRAM_ACTIVITY_KEY, JSON.stringify(memoryStore));
      } catch {
        // Ignore quota
      }
    }
  }

  const resolved = readProgramActivityStore();
  dispatchUpdated();
  return resolved;
}
