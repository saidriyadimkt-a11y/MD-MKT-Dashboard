import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';

export type CampaignScale = 'large' | 'small';

export type CampaignApprovalStatus = 'pending' | 'approved' | 'revision' | 'rejected';

export type CampaignExecutionStatus = 'scheduled' | 'active' | 'completed';

export type CampaignOutcome =
  | ''
  | 'Sangat Efektif'
  | 'Efektif'
  | 'Cukup'
  | 'Perlu Perbaikan';

export interface CampaignHistoryEntry {
  id: string;
  action: 'submitted' | 'resubmitted' | 'approved' | 'revision' | 'rejected' | 'updated' | 'evaluated';
  byName: string;
  note: string;
  atISO: string;
}

export interface CampaignRecord {
  id: string;
  code: string;
  scale: CampaignScale;
  name: string;
  category: string;
  startDateISO: string;
  endDateISO: string;
  location: string;
  picName: string;
  budget: number;
  targetSummary: string;
  targetVisits: number;
  targetVouchers: number;
  targetSales: number;
  schemeMechanism: string;
  notes: string;

  // Approval workflow
  approvalStatus: CampaignApprovalStatus;
  reviewerNote?: string;
  submittedBy: string;
  submittedAtISO: string;
  reviewedBy?: string;
  reviewedAtISO?: string;

  // Monitoring & realization
  executionStatus: CampaignExecutionStatus;
  progressPct: number;
  actualCost: number;
  actualVisits: number;
  actualDeals: number;
  actualVouchersDistributed: number;
  actualVouchersRedeemed: number;
  actualSales: number;
  commissionFeeTotal: number;
  fieldNotes: string;
  nextFollowUpISO?: string;

  // Report & evaluation
  finalOutcome: CampaignOutcome;
  evaluationSummary: string;
  lessonsLearned: string;
  evaluatedAtISO?: string;

  updatedAtISO: string;
  history: CampaignHistoryEntry[];
}

export interface CampaignStoreData {
  version: 1;
  seeded: boolean;
  campaigns: CampaignRecord[];
  updatedAtISO?: string;
}

export const LS_CAMPAIGN_KEY = 'mdmkt_campaign_v1';
export const CAMPAIGN_API_KEY = 'campaign_v1';
export const CAMPAIGN_UPDATED_EVENT = 'mdmkt:campaign-updated';

let memoryStore: CampaignStoreData | null = null;

function createSeedStore(): CampaignStoreData {
  const now = new Date().toISOString();
  const campaigns: CampaignRecord[] = [
    {
      id: 'cmp-seed-1',
      code: 'CMP-2026-001',
      scale: 'large',
      name: 'Festival Kurma & Oleh-Oleh Ramadhan 2026',
      category: 'Kampanye Nasional & Multi-Cabang',
      startDateISO: '2026-12-01',
      endDateISO: '2026-12-31',
      location: 'Seluruh Cabang (Surabaya, Sidoarjo, Malang, Gresik)',
      picName: 'Said Riyadi',
      budget: 85000000,
      targetSummary: '2.500 transaksi bundling kurma, 1.500 voucher terpakai, omzet Rp 650.000.000',
      targetVisits: 0,
      targetVouchers: 2000,
      targetSales: 650000000,
      schemeMechanism:
        'Diskon bertingkat paket oleh-oleh + Voucher Cashback Rp 50.000 min. belanja Rp 350.000 + Loyalty Point 2x',
      notes: 'Kampanye utama akhir tahun dengan dukungan materi POSM, Meta Ads, dan promo member.',
      approvalStatus: 'approved',
      reviewerNote: 'Disetujui. Pastikan stok kurma premium di seluruh outlet aman.',
      submittedBy: 'Said Riyadi',
      submittedAtISO: '2026-11-25T08:30:00.000Z',
      reviewedBy: 'Manager MD & MKT',
      reviewedAtISO: '2026-11-26T09:15:00.000Z',
      executionStatus: 'active',
      progressPct: 68,
      actualCost: 54000000,
      actualVisits: 0,
      actualDeals: 0,
      actualVouchersDistributed: 1650,
      actualVouchersRedeemed: 1120,
      actualSales: 462000000,
      commissionFeeTotal: 0,
      fieldNotes: 'Redeem voucher paling tinggi di Gayungsari & Sidoarjo; perlu dorong stok Ajwa 500gr.',
      nextFollowUpISO: '2026-12-20',
      finalOutcome: '',
      evaluationSummary: '',
      lessonsLearned: '',
      updatedAtISO: now,
      history: [
        {
          id: 'h-1',
          action: 'submitted',
          byName: 'Said Riyadi',
          note: 'Pengajuan kampanye skala besar akhir tahun.',
          atISO: '2026-11-25T08:30:00.000Z',
        },
        {
          id: 'h-2',
          action: 'approved',
          byName: 'Manager MD & MKT',
          note: 'OK — disetujui masuk Monitoring.',
          atISO: '2026-11-26T09:15:00.000Z',
        },
      ],
    },
    {
      id: 'cmp-seed-2',
      code: 'CMP-2026-002',
      scale: 'small',
      name: 'Approach Door-to-Door Travel Umroh Surabaya — Voucher & Fee 5%',
      category: 'Door-to-Door Travel Umroh',
      startDateISO: '2026-12-03',
      endDateISO: '2026-12-28',
      location: 'Surabaya Selatan & Pusat (Gayungsari, Jemursari, Dharmawangsa)',
      picName: 'Rizky Pratama',
      budget: 12500000,
      targetSummary: 'Kunjungi 20 travel umroh, 8 MoU deal, 500 voucher jamaah, sales Rp 150.000.000',
      targetVisits: 20,
      targetVouchers: 500,
      targetSales: 150000000,
      schemeMechanism:
        'Voucher belanja Lawang Agung Rp 50.000/jamaah (min. belanja Rp 300.000) + Commission Fee 5% untuk biro travel dari total transaksi redeem',
      notes: 'Tim sales lapangan membawa katalog paket manasik, sample kurma, dan draft MoU ringkas.',
      approvalStatus: 'approved',
      reviewerNote: 'OK — fokus pada travel dengan kloter keberangkatan Jan–Feb.',
      submittedBy: 'Rizky Pratama',
      submittedAtISO: '2026-12-01T07:00:00.000Z',
      reviewedBy: 'Manager MD & MKT',
      reviewedAtISO: '2026-12-02T10:00:00.000Z',
      executionStatus: 'active',
      progressPct: 75,
      actualCost: 8200000,
      actualVisits: 16,
      actualDeals: 6,
      actualVouchersDistributed: 420,
      actualVouchersRedeemed: 285,
      actualSales: 118500000,
      commissionFeeTotal: 5925000,
      fieldNotes: '6 biro travel sudah tanda tangan kerjasama; 2 biro masih negosiasi tier fee 6%.',
      nextFollowUpISO: '2026-12-18',
      finalOutcome: '',
      evaluationSummary: '',
      lessonsLearned: '',
      updatedAtISO: now,
      history: [
        {
          id: 'h-3',
          action: 'submitted',
          byName: 'Rizky Pratama',
          note: 'Pengajuan program taktikal door-to-door travel umroh.',
          atISO: '2026-12-01T07:00:00.000Z',
        },
        {
          id: 'h-4',
          action: 'approved',
          byName: 'Manager MD & MKT',
          note: 'OK — disetujui.',
          atISO: '2026-12-02T10:00:00.000Z',
        },
      ],
    },
    {
      id: 'cmp-seed-3',
      code: 'CMP-2026-003',
      scale: 'small',
      name: 'Taktikal KBIH & Travel Umroh Sidoarjo–Gresik Batch 1',
      category: 'Door-to-Door Travel Umroh',
      startDateISO: '2026-11-01',
      endDateISO: '2026-11-30',
      location: 'Sidoarjo & Gresik',
      picName: 'Dina Safitri',
      budget: 9000000,
      targetSummary: '15 kunjungan travel/KBIH, 5 deal kerjasama, sales Rp 110.000.000',
      targetVisits: 15,
      targetVouchers: 350,
      targetSales: 110000000,
      schemeMechanism:
        'Voucher belanja Rp 50.000/jamaah + Commission Fee 5% per struk tervalidasi kode travel',
      notes: 'Program selesai periode November dan sudah direkap hasilnya.',
      approvalStatus: 'approved',
      reviewerNote: 'OK — lanjutkan evaluasi akhir bulan.',
      submittedBy: 'Dina Safitri',
      submittedAtISO: '2026-10-28T06:00:00.000Z',
      reviewedBy: 'Manager MD & MKT',
      reviewedAtISO: '2026-10-29T09:00:00.000Z',
      executionStatus: 'completed',
      progressPct: 100,
      actualCost: 7850000,
      actualVisits: 15,
      actualDeals: 6,
      actualVouchersDistributed: 360,
      actualVouchersRedeemed: 310,
      actualSales: 134000000,
      commissionFeeTotal: 6700000,
      fieldNotes: 'Seluruh 6 mitra aktif mengirim jamaah belanja sebelum keberangkatan.',
      finalOutcome: 'Sangat Efektif',
      evaluationSummary:
        'Target sales terlampaui 121.8% dengan rasio redeem voucher 86.1%. Skema fee 5% sangat menarik bagi travel.',
      lessonsLearned:
        'Penyerahan voucher paling efektif dilakukan saat acara manasik jamaah, bukan dititipkan di meja resepsionis.',
      evaluatedAtISO: '2026-12-02T11:00:00.000Z',
      updatedAtISO: now,
      history: [],
    },
    {
      id: 'cmp-seed-4',
      code: 'CMP-2026-004',
      scale: 'large',
      name: 'Member Loyalty Gold Upgrade & Cashback Week',
      category: 'Loyalty & Membership',
      startDateISO: '2026-11-10',
      endDateISO: '2026-11-24',
      location: 'Seluruh Cabang & Online',
      picName: 'Said Riyadi',
      budget: 45000000,
      targetSummary: '1.200 member aktif upgrade tier, sales Rp 320.000.000',
      targetVisits: 0,
      targetVouchers: 1200,
      targetSales: 320000000,
      schemeMechanism: 'Voucher Repeat Order Rp 35.000 untuk member Gold & Platinum via WhatsApp Blast',
      notes: 'Campaign retensi member Q4.',
      approvalStatus: 'approved',
      submittedBy: 'Said Riyadi',
      submittedAtISO: '2026-11-05T08:00:00.000Z',
      reviewedBy: 'Manager MD & MKT',
      reviewedAtISO: '2026-11-06T08:30:00.000Z',
      executionStatus: 'completed',
      progressPct: 100,
      actualCost: 39500000,
      actualVisits: 0,
      actualDeals: 0,
      actualVouchersDistributed: 1180,
      actualVouchersRedeemed: 840,
      actualSales: 348000000,
      commissionFeeTotal: 0,
      fieldNotes: 'Respon WA blast tinggi di segmen pembeli rutin madu & habbatussauda.',
      finalOutcome: 'Efektif',
      evaluationSummary: 'Omzet tercapai 108.8% dari target dengan biaya lebih hemat 12.2% dari budget.',
      lessonsLearned: 'Segmentasi pesan berdasarkan riwayat kategori produk meningkatkan redeem rate.',
      evaluatedAtISO: '2026-11-28T10:00:00.000Z',
      updatedAtISO: now,
      history: [],
    },
    {
      id: 'cmp-seed-5',
      code: 'CMP-2026-005',
      scale: 'small',
      name: 'Door-to-Door Travel Umroh Malang Raya — Paket Manasik',
      category: 'Door-to-Door Travel Umroh',
      startDateISO: '2026-12-20',
      endDateISO: '2027-01-15',
      location: 'Malang Kota & Batu',
      picName: 'Fajar Nugroho',
      budget: 10000000,
      targetSummary: '12 travel umroh dikunjungi, 400 voucher jamaah, sales Rp 95.000.000',
      targetVisits: 12,
      targetVouchers: 400,
      targetSales: 95000000,
      schemeMechanism: 'Voucher Rp 50.000/jamaah + Commission Fee 5% untuk biro travel',
      notes: 'Menunggu persetujuan jadwal keberangkatan tim ke Malang.',
      approvalStatus: 'pending',
      submittedBy: 'Fajar Nugroho',
      submittedAtISO: '2026-12-14T09:20:00.000Z',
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
      updatedAtISO: now,
      history: [
        {
          id: 'h-5',
          action: 'submitted',
          byName: 'Fajar Nugroho',
          note: 'Menunggu approval Manager.',
          atISO: '2026-12-14T09:20:00.000Z',
        },
      ],
    },
  ];

  return {
    version: 1,
    seeded: true,
    campaigns,
    updatedAtISO: now,
  };
}

function dispatchUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(CAMPAIGN_UPDATED_EVENT));
  }
}

export function readCampaignStore(): CampaignStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_CAMPAIGN_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<CampaignStoreData>;
      if (parsed && typeof parsed === 'object' && Array.isArray(parsed.campaigns)) {
        memoryStore = {
          version: 1,
          seeded: Boolean(parsed.seeded),
          campaigns: parsed.campaigns,
          updatedAtISO: parsed.updatedAtISO,
        };
        return memoryStore;
      }
    }
  } catch {
    // Ignore parse errors
  }
  memoryStore = createSeedStore();
  try {
    localStorage.setItem(LS_CAMPAIGN_KEY, JSON.stringify(memoryStore));
  } catch {
    // Ignore quota errors
  }
  return memoryStore;
}

export async function writeCampaignStore(
  next: CampaignStoreData
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: CampaignStoreData = {
    version: 1,
    seeded: true,
    campaigns: Array.isArray(next.campaigns) ? next.campaigns : [],
    updatedAtISO: new Date().toISOString(),
  };

  memoryStore = normalized;
  void idbSet(LS_CAMPAIGN_KEY, normalized);
  try {
    localStorage.setItem(LS_CAMPAIGN_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota errors
  }
  dispatchUpdated();

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${CAMPAIGN_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[Campaign] Gagal menyimpan ke PostgreSQL:', res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateCampaignFromApi(): Promise<CampaignStoreData> {
  const idbData = await idbGet<CampaignStoreData>(LS_CAMPAIGN_KEY);
  if (idbData && typeof idbData === 'object' && Array.isArray(idbData.campaigns)) {
    memoryStore = {
      version: 1,
      seeded: true,
      campaigns: idbData.campaigns,
      updatedAtISO: idbData.updatedAtISO,
    };
    try {
      localStorage.setItem(LS_CAMPAIGN_KEY, JSON.stringify(memoryStore));
    } catch {
      // Ignore quota
    }
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: Partial<CampaignStoreData> | null }>(
      `/api/reports/config/${CAMPAIGN_API_KEY}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object' && Array.isArray(res.data.data.campaigns)) {
      memoryStore = {
        version: 1,
        seeded: true,
        campaigns: res.data.data.campaigns,
        updatedAtISO: res.data.data.updatedAtISO,
      };
      void idbSet(LS_CAMPAIGN_KEY, memoryStore);
      try {
        localStorage.setItem(LS_CAMPAIGN_KEY, JSON.stringify(memoryStore));
      } catch {
        // Ignore quota
      }
    }
  }

  const resolved = readCampaignStore();
  dispatchUpdated();
  return resolved;
}
