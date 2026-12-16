import { apiFetch, isDbConnected } from '../lib/apiClient';
import { canonicalizeSiteName } from './branchFilter';
import { idbGet, idbSet } from './indexedDb';

export type PromoMechanism =
  | 'Diskon %'
  | 'Potongan Rp'
  | 'Buy X Get Y'
  | 'Harga Spesial / Clearance';

export interface FlushOutPromoSimRow {
  id: string;
  mode: 'food' | 'non-food';
  programName: string;
  mechanism: PromoMechanism;
  targetLabel: string;
  periodLabel: string;
  hpp: number;
  normalPrice: number;
  discountValue: number; // % for Diskon %, Rp for Potongan Rp / Harga Spesial, bonus ratio % for Buy X Get Y
  estQtyLiftPct: number;
  baseStock: number;
  baseSoldQty: number;
  applied?: boolean;
}

export interface FlushOutFoodItem {
  id: string;
  site: string;
  itemCode: string;
  itemName: string;
  initialStock: number;
  soldQty: number;
  hpp: number;
  sellPrice: number;
  expiredDateISO: string;
  batchNo?: string;
  promoName?: string;
  notes: string;
}

export interface FlushOutNonFoodItem {
  id: string;
  poPeriod: string; // e.g. "2026-10" or "Okt 2026"
  poNumber?: string;
  supplier: string;
  site: string;
  itemCode: string;
  itemName: string;
  qtyPo: number;
  hpp: number;
  sellPrice: number;
  qtySold: number;
  promoName?: string;
  notes: string;
}

export interface FlushOutStoreData {
  version: 2;
  seeded: boolean;
  foodItems: FlushOutFoodItem[];
  nonFoodItems: FlushOutNonFoodItem[];
  promoSims: FlushOutPromoSimRow[];
  updatedAtISO?: string;
}

export const LS_FLUSH_OUT_V2_KEY = 'mdmkt_flush_out_v2';
export const FLUSH_OUT_V2_API_KEY = 'flush_out_v2';
export const FLUSH_OUT_UPDATED_EVENT = 'mdmkt:flush-out-updated';

let memoryStore: FlushOutStoreData | null = null;

export function createDefaultPromoSims(): FlushOutPromoSimRow[] {
  return [
    {
      id: 'sim-food-1',
      mode: 'food',
      programName: 'Clearance Kurma Near-ED 20%',
      mechanism: 'Diskon %',
      targetLabel: 'KURMA AJWA GRADE A 500 GR',
      periodLabel: '16–31 Des 2026',
      hpp: 46069,
      normalPrice: 78000,
      discountValue: 20,
      estQtyLiftPct: 35,
      baseStock: 120,
      baseSoldQty: 74,
      applied: true,
    },
    {
      id: 'sim-food-2',
      mode: 'food',
      programName: 'Potongan Grosir Kurma Khalas 10Kg',
      mechanism: 'Potongan Rp',
      targetLabel: 'KURMA KHALAS SAAD 10 KG',
      periodLabel: '16–31 Des 2026',
      hpp: 315464,
      normalPrice: 440000,
      discountValue: 35000,
      estQtyLiftPct: 45,
      baseStock: 45,
      baseSoldQty: 14,
      applied: true,
    },
    {
      id: 'sim-food-3',
      mode: 'food',
      programName: 'Clearance Abon Sapi Special Price',
      mechanism: 'Harga Spesial / Clearance',
      targetLabel: 'PAK GONDO ABON SAPI 100GR',
      periodLabel: '16–31 Des 2026',
      hpp: 25895,
      normalPrice: 46000,
      discountValue: 35000,
      estQtyLiftPct: 50,
      baseStock: 80,
      baseSoldQty: 52,
      applied: false,
    },
    {
      id: 'sim-nf-1',
      mode: 'non-food',
      programName: 'Flush Out Sajadah Travel 25%',
      mechanism: 'Diskon %',
      targetLabel: 'SAJADAH TRAVEL TURKI PREMIUM',
      periodLabel: '16–31 Des 2026',
      hpp: 42000,
      normalPrice: 79000,
      discountValue: 25,
      estQtyLiftPct: 40,
      baseStock: 240,
      baseSoldQty: 96,
      applied: true,
    },
    {
      id: 'sim-nf-2',
      mode: 'non-food',
      programName: 'Bundle Tas Ihram & Sabuk Haji',
      mechanism: 'Potongan Rp',
      targetLabel: 'TAS IHRAM KANVAS JUMBO',
      periodLabel: '16–31 Des 2026',
      hpp: 68000,
      normalPrice: 115000,
      discountValue: 18000,
      estQtyLiftPct: 30,
      baseStock: 150,
      baseSoldQty: 62,
      applied: true,
    },
  ];
}

function createSeedFoodItems(): FlushOutFoodItem[] {
  return [
    {
      id: 'fof-1',
      site: 'GSI',
      itemCode: '2202156',
      itemName: 'KURMA AJWA GRADE A 500 GR',
      initialStock: 120,
      soldQty: 74,
      hpp: 46069,
      sellPrice: 78000,
      expiredDateISO: '2027-01-08',
      batchNo: 'B-AJW-01',
      promoName: 'Clearance Kurma Near-ED 20%',
      notes: 'Near-ED <= 30 hari, pasang display kasir',
    },
    {
      id: 'fof-2',
      site: 'GSI',
      itemCode: '1605124',
      itemName: 'KURMA KHALAS SAAD 10 KG',
      initialStock: 45,
      soldQty: 14,
      hpp: 315464,
      sellPrice: 440000,
      expiredDateISO: '2026-12-10',
      batchNo: 'B-KHL-04',
      promoName: 'Potongan Grosir Kurma Khalas 10Kg',
      notes: 'Sudah lewat ED — tahan jual / tarik',
    },
    {
      id: 'fof-3',
      site: 'GSI',
      itemCode: '1006100',
      itemName: 'PAK GONDO ABON SAPI 100GR',
      initialStock: 80,
      soldQty: 52,
      hpp: 25895,
      sellPrice: 46000,
      expiredDateISO: '2027-01-28',
      batchNo: 'B-ABN-11',
      promoName: 'Clearance Abon Sapi Special Price',
      notes: 'Warning 31-60 hari',
    },
    {
      id: 'fof-4',
      site: 'GRS',
      itemCode: '2202156',
      itemName: 'KURMA AJWA GRADE A 500 GR',
      initialStock: 90,
      soldQty: 31,
      hpp: 46069,
      sellPrice: 78000,
      expiredDateISO: '2027-01-12',
      batchNo: 'B-AJW-02',
      promoName: 'Clearance Kurma Near-ED 20%',
      notes: 'Kritis <= 30 hari, behind target',
    },
    {
      id: 'fof-5',
      site: 'GRS',
      itemCode: '1006101',
      itemName: 'BUMBU GULE 100 GR',
      initialStock: 50,
      soldQty: 42,
      hpp: 40000,
      sellPrice: 71000,
      expiredDateISO: '2027-02-24',
      batchNo: 'B-BG-08',
      notes: 'Perhatian 61-90 hari',
    },
    {
      id: 'fof-6',
      site: 'MLG',
      itemCode: '2610043',
      itemName: 'MULTAZAM KURMA MESIR GOLDEN 10 KG',
      initialStock: 40,
      soldQty: 26,
      hpp: 197391,
      sellPrice: 290000,
      expiredDateISO: '2027-04-20',
      batchNo: 'B-MSR-03',
      notes: 'Aman > 90 hari, on track',
    },
    {
      id: 'fof-7',
      site: 'MLG',
      itemCode: '1006178',
      itemName: 'AZ ZAM-ZAM 5 L',
      initialStock: 30,
      soldQty: 30,
      hpp: 265415,
      sellPrice: 390000,
      expiredDateISO: '2027-06-30',
      batchNo: 'B-ZZ-10',
      notes: 'Habis terjual 100%',
    },
    {
      id: 'fof-8',
      site: 'NGL',
      itemCode: '2509035',
      itemName: 'KURMA AJWA 7 BUTIR',
      initialStock: 160,
      soldQty: 58,
      hpp: 6387,
      sellPrice: 12000,
      expiredDateISO: '2027-01-05',
      batchNo: 'B-AJ7-05',
      promoName: 'Clearance Kurma Near-ED 20%',
      notes: 'Prioritas push kasir & travel',
    },
    {
      id: 'fof-9',
      site: 'NYN',
      itemCode: '2202156',
      itemName: 'KURMA AJWA GRADE A 500 GR',
      initialStock: 110,
      soldQty: 78,
      hpp: 46069,
      sellPrice: 78000,
      expiredDateISO: '2027-02-04',
      batchNo: 'B-AJW-06',
      promoName: 'Clearance Kurma Near-ED 20%',
      notes: 'Warning 31-60 hari',
    },
    {
      id: 'fof-10',
      site: 'SDO',
      itemCode: '1006102',
      itemName: 'BUMBU GULE 50 GR',
      initialStock: 75,
      soldQty: 25,
      hpp: 20000,
      sellPrice: 36000,
      expiredDateISO: '2027-05-15',
      batchNo: 'B-BG5-02',
      notes: 'Behind target — bundle paket',
    },
  ];
}

function createSeedNonFoodItems(): FlushOutNonFoodItem[] {
  return [
    {
      id: 'fonf-1',
      poPeriod: '2026-10',
      poNumber: 'PO-NF-2610-01',
      supplier: 'CV AL-MANAR TEKSTIL',
      site: 'GSI',
      itemCode: '3001101',
      itemName: 'SAJADAH TRAVEL TURKI PREMIUM',
      qtyPo: 240,
      hpp: 42000,
      sellPrice: 79000,
      qtySold: 148,
      promoName: 'Flush Out Sajadah Travel 25%',
      notes: 'On track — stok sisa 92 pcs',
    },
    {
      id: 'fonf-2',
      poPeriod: '2026-10',
      poNumber: 'PO-NF-2610-02',
      supplier: 'PT KARYA HAJI MANDIRI',
      site: 'GSI',
      itemCode: '3001105',
      itemName: 'TAS IHRAM KANVAS JUMBO',
      qtyPo: 150,
      hpp: 68000,
      sellPrice: 115000,
      qtySold: 62,
      promoName: 'Bundle Tas Ihram & Sabuk Haji',
      notes: 'Behind — perlu bundling manasik',
    },
    {
      id: 'fonf-3',
      poPeriod: '2026-11',
      poNumber: 'PO-NF-2611-04',
      supplier: 'CV AL-MANAR TEKSTIL',
      site: 'GRS',
      itemCode: '3001101',
      itemName: 'SAJADAH TRAVEL TURKI PREMIUM',
      qtyPo: 120,
      hpp: 42000,
      sellPrice: 79000,
      qtySold: 38,
      promoName: 'Flush Out Sajadah Travel 25%',
      notes: 'Behind — pindah display depan',
    },
    {
      id: 'fonf-4',
      poPeriod: '2026-11',
      poNumber: 'PO-NF-2611-07',
      supplier: 'UMROH GEAR INDONESIA',
      site: 'MLG',
      itemCode: '3001112',
      itemName: 'MUKENA KATUN JEPANG TRAVEL',
      qtyPo: 90,
      hpp: 85000,
      sellPrice: 149000,
      qtySold: 90,
      notes: 'Habis terjual 100%',
    },
    {
      id: 'fonf-5',
      poPeriod: '2026-11',
      poNumber: 'PO-NF-2611-09',
      supplier: 'PT KARYA HAJI MANDIRI',
      site: 'NGL',
      itemCode: '3001118',
      itemName: 'SABUK HAJI KULIT ELASTIS',
      qtyPo: 180,
      hpp: 29000,
      sellPrice: 55000,
      qtySold: 98,
      promoName: 'Bundle Tas Ihram & Sabuk Haji',
      notes: 'Monitor mingguan',
    },
    {
      id: 'fonf-6',
      poPeriod: '2026-12',
      poNumber: 'PO-NF-2612-02',
      supplier: 'UMROH GEAR INDONESIA',
      site: 'NYN',
      itemCode: '3001125',
      itemName: 'KOPER KABIN HAJI 20 INCH',
      qtyPo: 60,
      hpp: 235000,
      sellPrice: 365000,
      qtySold: 39,
      notes: 'On track — demand travel bagus',
    },
    {
      id: 'fonf-7',
      poPeriod: '2026-12',
      poNumber: 'PO-NF-2612-05',
      supplier: 'CV AL-MANAR TEKSTIL',
      site: 'SDO',
      itemCode: '3001130',
      itemName: 'KAIN IHRAM MICROFIBER 2 PCS',
      qtyPo: 140,
      hpp: 72000,
      sellPrice: 125000,
      qtySold: 54,
      notes: 'Behind — tawarkan ke KBIH Sidoarjo',
    },
  ];
}

function createSeedStore(): FlushOutStoreData {
  return {
    version: 2,
    seeded: true,
    foodItems: createSeedFoodItems(),
    nonFoodItems: createSeedNonFoodItems(),
    promoSims: createDefaultPromoSims(),
    updatedAtISO: new Date().toISOString(),
  };
}

function dispatchUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(FLUSH_OUT_UPDATED_EVENT));
  }
}

export function readFlushOutStore(): FlushOutStoreData {
  if (memoryStore) return memoryStore;
  try {
    const raw = localStorage.getItem(LS_FLUSH_OUT_V2_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<FlushOutStoreData>;
      if (parsed && typeof parsed === 'object' && Array.isArray(parsed.foodItems)) {
        memoryStore = {
          version: 2,
          seeded: Boolean(parsed.seeded),
          foodItems: parsed.foodItems.map((it) => ({
            ...it,
            site: canonicalizeSiteName(it.site) || it.site,
          })),
          nonFoodItems: Array.isArray(parsed.nonFoodItems)
            ? parsed.nonFoodItems.map((it) => ({
                ...it,
                site: canonicalizeSiteName(it.site) || it.site,
              }))
            : createSeedNonFoodItems(),
          promoSims: Array.isArray(parsed.promoSims) ? parsed.promoSims : createDefaultPromoSims(),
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
    localStorage.setItem(LS_FLUSH_OUT_V2_KEY, JSON.stringify(memoryStore));
  } catch {
    // Ignore quota
  }
  return memoryStore;
}

export async function writeFlushOutStore(
  next: FlushOutStoreData
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: FlushOutStoreData = {
    version: 2,
    seeded: Boolean(next.seeded),
    foodItems: Array.isArray(next.foodItems) ? next.foodItems : [],
    nonFoodItems: Array.isArray(next.nonFoodItems) ? next.nonFoodItems : [],
    promoSims: Array.isArray(next.promoSims) ? next.promoSims : [],
    updatedAtISO: new Date().toISOString(),
  };

  memoryStore = normalized;
  void idbSet(LS_FLUSH_OUT_V2_KEY, normalized);
  try {
    localStorage.setItem(LS_FLUSH_OUT_V2_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchUpdated();

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${FLUSH_OUT_V2_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[FlushOut] Gagal menyimpan ke PostgreSQL:', res.error);
      return { ok: true, syncedToDb: false };
    }
    return { ok: true, syncedToDb: true };
  }

  return { ok: true, syncedToDb: false };
}

export async function hydrateFlushOutFromApi(): Promise<FlushOutStoreData> {
  const idbData = await idbGet<FlushOutStoreData>(LS_FLUSH_OUT_V2_KEY);
  if (idbData && typeof idbData === 'object' && Array.isArray(idbData.foodItems)) {
    memoryStore = {
      version: 2,
      seeded: Boolean(idbData.seeded),
      foodItems: idbData.foodItems,
      nonFoodItems: Array.isArray(idbData.nonFoodItems) ? idbData.nonFoodItems : [],
      promoSims: Array.isArray(idbData.promoSims) ? idbData.promoSims : createDefaultPromoSims(),
      updatedAtISO: idbData.updatedAtISO,
    };
    try {
      localStorage.setItem(LS_FLUSH_OUT_V2_KEY, JSON.stringify(memoryStore));
    } catch {
      // Ignore quota
    }
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: Partial<FlushOutStoreData> | null }>(
      `/api/reports/config/${FLUSH_OUT_V2_API_KEY}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object' && Array.isArray(res.data.data.foodItems)) {
      memoryStore = {
        version: 2,
        seeded: Boolean(res.data.data.seeded),
        foodItems: res.data.data.foodItems,
        nonFoodItems: Array.isArray(res.data.data.nonFoodItems) ? res.data.data.nonFoodItems : [],
        promoSims: Array.isArray(res.data.data.promoSims)
          ? res.data.data.promoSims
          : createDefaultPromoSims(),
        updatedAtISO: res.data.data.updatedAtISO,
      };
      void idbSet(LS_FLUSH_OUT_V2_KEY, memoryStore);
      try {
        localStorage.setItem(LS_FLUSH_OUT_V2_KEY, JSON.stringify(memoryStore));
      } catch {
        // Ignore quota
      }
    }
  }

  const resolved = readFlushOutStore();
  dispatchUpdated();
  return resolved;
}
