import * as XLSX from 'xlsx';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { parseLocaleNumber, round2 } from './excelImport';
import { normalizeItemCodeLoose } from './gmMetrics';

export type MpPlatformTab = 'shopee' | 'tokped-tiktok' | 'all-mp';
export type MpEditablePlatform = 'shopee' | 'tokped-tiktok';

export const MP_PPN_DIVISOR = 1.11;
export const MP_DEFAULT_CTR_RATIO = 0.06; // Product dilihat = Target Visitor / 6%
export const MP_OK_NET_GM_THRESHOLD = 5; // >= 5% -> OK (Untung), < 5% -> NOK (Rugi)

export interface MpTargetItemRow {
  id: string;
  productRole: string;
  sku: string;
  productName: string;
  tag: string;
  avgKompetitor: number;
  price: number;
  hargaCoret: number;
  diskon: number;
  hpp: number;
  qtyM2: number;
  qtyM1: number;
  targetQty: number;
  nsM2: number;
  nsM1: number;
  adsAllocationPct: number;
  targetCvrPct: number;
  biayaPerPesanan: number;
  adminFeePct: number;
  ongkirExtraPct: number;
  promoExtraPct: number;
  stokOnline: number;
}

export interface MpTargetComputedRow extends MpTargetItemRow {
  hargaFinal: number;
  totalSimulasi: number;
  targetSales: number;
  gmPct: number;
  targetGrossProfit: number;
  targetAdsBudget: number;
  roasProspektif: number;
  roasKonservatif: number;
  roasKompetitif: number;
  bepRoas: number;
  targetVisitor: number;
  productDilihat: number;
  totalCost: number;
  netProfit: number;
  netGmPct: number;
  keterangan: 'OK (Untung)' | 'NOK (Rugi)';
}

export interface MpTargetPeriodData {
  periodKey: string; // YYYY-MM
  shopee: MpTargetItemRow[];
  tokpedTiktok: MpTargetItemRow[];
  updatedAtISO: string;
  postedAtISO?: string;
  postedBy?: string;
}

export type MpTargetStoreMap = Record<string, MpTargetPeriodData>;

const IDB_KEY = 'mp_target_sim_store_v1';
const API_KEY = 'mp_target_sim_store';
export const MP_TARGET_SYNC_EVENT = 'mdmkt:mp-target-sim-updated';

let memStore: MpTargetStoreMap | null = null;

export const MONTHS_ID_MP = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
] as const;

export const MONTHS_SHORT_ID_MP = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
] as const;

export interface MpPeriodMonthLabels {
  curYear: number;
  curMonth: number;
  curShort: string;
  curUpper: string;
  curFull: string;
  m1PeriodKey: string;
  m1Short: string;
  m1Year2: string;
  m2PeriodKey: string;
  m2Short: string;
  m2Year2: string;
}

export function getMpPeriodMonthLabels(periodKey: string): MpPeriodMonthLabels {
  const [yRaw, mRaw] = periodKey.split('-').map(Number);
  const curYear = Number.isFinite(yRaw) && yRaw >= 2020 ? yRaw : 2026;
  const curMonth = Number.isFinite(mRaw) && mRaw >= 1 && mRaw <= 12 ? mRaw : 12;

  const dtM1 = new Date(Date.UTC(curYear, curMonth - 2, 1));
  const dtM2 = new Date(Date.UTC(curYear, curMonth - 3, 1));

  const m1Y = dtM1.getUTCFullYear();
  const m1M = dtM1.getUTCMonth() + 1;
  const m2Y = dtM2.getUTCFullYear();
  const m2M = dtM2.getUTCMonth() + 1;

  const curShort = MONTHS_SHORT_ID_MP[curMonth - 1];
  return {
    curYear,
    curMonth,
    curShort,
    curUpper: curShort.toUpperCase(),
    curFull: `${MONTHS_ID_MP[curMonth - 1]} ${curYear}`,
    m1PeriodKey: `${m1Y}-${String(m1M).padStart(2, '0')}`,
    m1Short: MONTHS_SHORT_ID_MP[m1M - 1],
    m1Year2: String(m1Y).slice(-2),
    m2PeriodKey: `${m2Y}-${String(m2M).padStart(2, '0')}`,
    m2Short: MONTHS_SHORT_ID_MP[m2M - 1],
    m2Year2: String(m2Y).slice(-2),
  };
}

export function createEmptyMpPeriodData(periodKey: string): MpTargetPeriodData {
  return {
    periodKey,
    shopee: [],
    tokpedTiktok: [],
    updatedAtISO: new Date().toISOString(),
  };
}

export function getDefaultFeesForPlatform(platform: MpEditablePlatform): {
  biayaPerPesanan: number;
  adminFeePct: number;
  ongkirExtraPct: number;
  promoExtraPct: number;
  adsAllocationPct: number;
  targetCvrPct: number;
} {
  if (platform === 'tokped-tiktok') {
    return {
      biayaPerPesanan: 1250,
      adminFeePct: 6.5,
      ongkirExtraPct: 5.0,
      promoExtraPct: 4.0,
      adsAllocationPct: 3.0,
      targetCvrPct: 3.5,
    };
  }
  return {
    biayaPerPesanan: 1250,
    adminFeePct: 6.75,
    ongkirExtraPct: 6.0,
    promoExtraPct: 4.5,
    adsAllocationPct: 2.0,
    targetCvrPct: 3.0,
  };
}

/**
 * Computes all 37 Marketplace Target Simulation columns with 100% exact spreadsheet parity.
 */
export function computeMpTargetRow(row: MpTargetItemRow): MpTargetComputedRow {
  const price = Math.max(0, Number(row.price) || 0);
  const diskon = Math.max(0, Number(row.diskon) || 0);
  const hargaFinal = Math.max(0, price - diskon);
  const hpp = Math.max(0, Number(row.hpp) || 0);
  const targetQty = Math.max(0, Number(row.targetQty) || 0);

  const totalSimulasi = Math.round(targetQty * hargaFinal);
  const targetSales = totalSimulasi;

  // GM% = ((Harga Final / 1.11) - HPP) / (Harga Final / 1.11)
  const hargaDpp = hargaFinal > 0 ? hargaFinal / MP_PPN_DIVISOR : 0;
  const gmRatio = hargaDpp > 0 ? (hargaDpp - hpp) / hargaDpp : 0;
  const gmPct = round2(gmRatio * 100);

  // Target Gross Profit = Target Sales * GM%
  const targetGrossProfit = Math.round(targetSales * gmRatio);

  // Ads & ROAS
  const adsAllocationPct = Math.max(0, Number(row.adsAllocationPct) || 0);
  const targetAdsBudget = Math.round(targetSales * (adsAllocationPct / 100));

  const bepRoas = gmRatio > 0 ? round2(1 / gmRatio) : 0;
  const roasProspektif = gmRatio > 0 ? round2((1 / gmRatio) * 4) : 0;
  const roasKonservatif = gmRatio > 0 ? round2((1 / gmRatio) * 2) : 0;
  const roasKompetitif = gmRatio > 0 ? round2((1 / gmRatio) * 2 * 0.85) : 0;

  // Traffic Funnel: Target Visitor = Target Qty / CVR ; Product dilihat = Visitor / 6%
  const targetCvrPct = Math.max(0, Number(row.targetCvrPct) || 0);
  const exactVisitor = targetCvrPct > 0 ? targetQty / (targetCvrPct / 100) : 0;
  const targetVisitor = Math.round(exactVisitor);
  const productDilihat = exactVisitor > 0 ? Math.round(exactVisitor / MP_DEFAULT_CTR_RATIO) : 0;

  // Costs: Total Cost = Target Ads Budget + Target Sales * (Admin% + Ongkir% + Promo%) + Biaya per pesanan
  const biayaPerPesanan = Math.max(0, Number(row.biayaPerPesanan) || 0);
  const adminFeePct = Math.max(0, Number(row.adminFeePct) || 0);
  const ongkirExtraPct = Math.max(0, Number(row.ongkirExtraPct) || 0);
  const promoExtraPct = Math.max(0, Number(row.promoExtraPct) || 0);

  const feePctSum = adminFeePct + ongkirExtraPct + promoExtraPct;
  const totalCost =
    targetSales > 0 || targetQty > 0
      ? Math.round(targetAdsBudget + targetSales * (feePctSum / 100) + biayaPerPesanan)
      : 0;

  const netProfit = targetGrossProfit - totalCost;
  const netGmPct = targetSales > 0 ? round2((netProfit / targetSales) * 100) : 0;
  const keterangan: 'OK (Untung)' | 'NOK (Rugi)' =
    netGmPct >= MP_OK_NET_GM_THRESHOLD ? 'OK (Untung)' : 'NOK (Rugi)';

  return {
    ...row,
    hargaFinal,
    totalSimulasi,
    targetSales,
    gmPct,
    targetGrossProfit,
    targetAdsBudget,
    roasProspektif,
    roasKonservatif,
    roasKompetitif,
    bepRoas,
    targetVisitor,
    productDilihat,
    totalCost,
    netProfit,
    netGmPct,
    keterangan,
  };
}

/**
 * Combines Shopee + Tokped & TikTok rows into All MP by normalized SKU.
 */
export function combineMpPlatformRows(
  shopeeRows: MpTargetItemRow[],
  tokpedRows: MpTargetItemRow[]
): MpTargetComputedRow[] {
  const map = new Map<
    string,
    {
      base: MpTargetItemRow;
      salesWeightSum: number;
      qtySum: number;
      priceWeighted: number;
      hppWeighted: number;
      adsBudgetSum: number;
      adminRpSum: number;
      ongkirRpSum: number;
      promoRpSum: number;
      biayaPesananSum: number;
      visitorSum: number;
      qtyM2: number;
      qtyM1: number;
      nsM2: number;
      nsM1: number;
      stokOnline: number;
      count: number;
    }
  >();

  const ingest = (list: MpTargetItemRow[]) => {
    for (const raw of list) {
      const c = computeMpTargetRow(raw);
      const key = normalizeItemCodeLoose(raw.sku) || raw.sku.trim().toLowerCase() || raw.id;
      const prev = map.get(key);
      const weight = Math.max(1, c.targetSales);
      const adminRp = c.targetSales * (c.adminFeePct / 100);
      const ongkirRp = c.targetSales * (c.ongkirExtraPct / 100);
      const promoRp = c.targetSales * (c.promoExtraPct / 100);

      if (!prev) {
        map.set(key, {
          base: { ...raw },
          salesWeightSum: c.targetSales,
          qtySum: c.targetQty,
          priceWeighted: c.hargaFinal * Math.max(1, c.targetQty),
          hppWeighted: c.hpp * Math.max(1, c.targetQty),
          adsBudgetSum: c.targetAdsBudget,
          adminRpSum: adminRp,
          ongkirRpSum: ongkirRp,
          promoRpSum: promoRp,
          biayaPesananSum: c.biayaPerPesanan,
          visitorSum: c.targetVisitor,
          qtyM2: c.qtyM2,
          qtyM1: c.qtyM1,
          nsM2: c.nsM2,
          nsM1: c.nsM1,
          stokOnline: c.stokOnline,
          count: 1,
        });
      } else {
        prev.salesWeightSum += c.targetSales;
        prev.qtySum += c.targetQty;
        prev.priceWeighted += c.hargaFinal * Math.max(1, c.targetQty);
        prev.hppWeighted += c.hpp * Math.max(1, c.targetQty);
        prev.adsBudgetSum += c.targetAdsBudget;
        prev.adminRpSum += adminRp;
        prev.ongkirRpSum += ongkirRp;
        prev.promoRpSum += promoRp;
        prev.biayaPesananSum += c.biayaPerPesanan;
        prev.visitorSum += c.targetVisitor;
        prev.qtyM2 += c.qtyM2;
        prev.qtyM1 += c.qtyM1;
        prev.nsM2 += c.nsM2;
        prev.nsM1 += c.nsM1;
        prev.stokOnline = Math.max(prev.stokOnline, c.stokOnline);
        prev.count += 1;
        if (!prev.base.avgKompetitor && raw.avgKompetitor > 0) {
          prev.base.avgKompetitor = raw.avgKompetitor;
        }
        if (weight > 0 && !prev.base.productName && raw.productName) {
          prev.base.productName = raw.productName;
        }
      }
    }
  };

  ingest(shopeeRows);
  ingest(tokpedRows);

  const out: MpTargetComputedRow[] = [];
  map.forEach((agg) => {
    if (agg.count === 1) {
      out.push(computeMpTargetRow(agg.base));
      return;
    }
    const denomQty = Math.max(1, agg.qtySum);
    const avgPrice = Math.round(agg.priceWeighted / denomQty);
    const avgHpp = Math.round(agg.hppWeighted / denomQty);
    const sales = Math.max(1, agg.salesWeightSum);
    const merged: MpTargetItemRow = {
      ...agg.base,
      price: avgPrice,
      diskon: 0,
      hpp: avgHpp,
      qtyM2: agg.qtyM2,
      qtyM1: agg.qtyM1,
      targetQty: agg.qtySum,
      nsM2: Math.round(agg.nsM2),
      nsM1: Math.round(agg.nsM1),
      adsAllocationPct: round2((agg.adsBudgetSum / sales) * 100),
      targetCvrPct: agg.visitorSum > 0 ? round2((agg.qtySum / agg.visitorSum) * 100) : agg.base.targetCvrPct,
      biayaPerPesanan: Math.round(agg.biayaPesananSum),
      adminFeePct: round2((agg.adminRpSum / sales) * 100),
      ongkirExtraPct: round2((agg.ongkirRpSum / sales) * 100),
      promoExtraPct: round2((agg.promoRpSum / sales) * 100),
      stokOnline: agg.stokOnline,
    };
    out.push(computeMpTargetRow(merged));
  });

  return out;
}

// ==================== STORAGE (INDEXEDDB + POSTGRESQL API) ====================

export async function loadMpTargetStore(): Promise<MpTargetStoreMap> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: MpTargetStoreMap }>(`/api/reports/config/${API_KEY}`, {
        silent: true,
      });
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        memStore = res.data.data;
        void idbSet(IDB_KEY, memStore).catch(() => {});
        return memStore;
      }
    } catch {
      // fall through to IDB
    }
  }
  const cached = await idbGet<MpTargetStoreMap>(IDB_KEY).catch(() => null);
  const resolved = memStore ?? (cached && typeof cached === 'object' ? cached : {});
  memStore = resolved;
  return resolved;
}

export async function saveMpTargetStore(
  store: MpTargetStoreMap
): Promise<{ ok: boolean; syncedToDb: boolean; error?: string }> {
  memStore = store;
  await idbSet(IDB_KEY, store).catch(() => {});
  let syncedToDb = false;
  let error: string | undefined;
  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: store }),
      silent: true,
    });
    if (res.ok) {
      syncedToDb = true;
    } else {
      error = res.error || `HTTP ${res.status}`;
      console.warn('[Marketplace Target] Gagal menyimpan ke PostgreSQL:', error);
    }
  }
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(MP_TARGET_SYNC_EVENT));
  }
  return { ok: true, syncedToDb, error };
}

// ==================== EXCEL IMPORT / TEMPLATE / EXPORT ====================

function normalizeHdr(raw: unknown): string {
  return String(raw ?? '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function parsePctCell(raw: unknown, fallback = 0): number {
  if (raw === null || raw === undefined || raw === '') return fallback;
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    // Excel percent cells are stored as decimals (e.g. 0.0675 for 6.75%, 0.1 for 10%)
    if (raw > 0 && raw < 1) return round2(raw * 100);
    return round2(raw);
  }
  const s = String(raw).trim();
  if (!s || s === '-') return fallback;
  const hasPct = s.includes('%');
  const num = parseLocaleNumber(s);
  if (!Number.isFinite(num)) return fallback;
  if (!hasPct && num > 0 && num < 1) return round2(num * 100);
  return round2(num);
}

function parseNumCell(raw: unknown, fallback = 0): number {
  if (raw === null || raw === undefined || raw === '') return fallback;
  const s = String(raw).trim();
  if (!s || s === '-') return fallback;
  const n = parseLocaleNumber(raw);
  return Number.isFinite(n) ? n : fallback;
}

export async function parseMpTargetImportFile(
  file: File,
  platform: MpEditablePlatform
): Promise<MpTargetItemRow[]> {
  const defaults = getDefaultFeesForPlatform(platform);
  const matrix: unknown[][] = await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const buf = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(buf, { type: 'array', cellDates: false });
        const ws = wb.Sheets[wb.SheetNames[0]];
        if (!ws) {
          resolve([]);
          return;
        }
        resolve(XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '', raw: true }));
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Gagal membaca file Excel/CSV.'));
    reader.readAsArrayBuffer(file);
  });

  if (matrix.length === 0) throw new Error('File kosong atau tidak dapat dibaca.');

  let headerIdx = -1;
  let headers: string[] = [];
  for (let r = 0; r < Math.min(15, matrix.length); r++) {
    const row = matrix[r] ?? [];
    const norm = row.map(normalizeHdr);
    const hasSku = norm.some((h) => h === 'sku' || h === 'item code' || h === 'kode item');
    const hasName = norm.some((h) => h.includes('product name') || h.includes('item name') || h.includes('nama produk'));
    if (hasSku && hasName) {
      headerIdx = r;
      headers = norm;
      break;
    }
  }

  if (headerIdx < 0) {
    throw new Error(
      'Header tabel tidak ditemukan. Pastikan terdapat kolom SKU, Product Name, Price, HPP, dan Target Qty.'
    );
  }

  const findCol = (cands: string[], exclude?: Set<number>): number => {
    for (const c of cands) {
      const idx = headers.findIndex((h, i) => !exclude?.has(i) && h === c);
      if (idx >= 0) return idx;
    }
    for (const c of cands) {
      const idx = headers.findIndex((h, i) => !exclude?.has(i) && h.includes(c));
      if (idx >= 0) return idx;
    }
    return -1;
  };

  const idxRole = findCol(['product role', 'role']);
  const idxSku = findCol(['item code', 'sku', 'kode item']);
  const idxName = findCol(['item name', 'product name', 'nama produk', 'nama item']);
  const idxTag = findCol(['tag', 'item tag']);
  const idxAvgKomp = findCol(['avg kompetitor', 'kompetitor']);
  const idxPrice = findCol(['harga jual', 'price', 'h.jual', 'h.jual act']);
  const idxHargaCoret = findCol(['harga coret']);
  const idxDiskon = findCol(['diskon', 'discount']);
  const idxHpp = findCol(['hpp', 'cogs', 'harga beli']);
  const idxTargetQty = findCol(['target qty', 'target sales qty']);

  // Detect M-2 and M-1 Qty columns (e.g. "qty okt", "qty nov") in left-to-right order
  const histQtyCols = headers
    .map((h, i) => ({ h, i }))
    .filter((x) => x.i !== idxTargetQty && /^qty\b/.test(x.h))
    .map((x) => x.i);
  const idxQtyM2 = histQtyCols[0] ?? -1;
  const idxQtyM1 = histQtyCols[1] ?? -1;

  // Detect M-2 and M-1 NS columns (e.g. "ns okt 26", "ns nov 26") in left-to-right order
  const histNsCols = headers
    .map((h, i) => ({ h, i }))
    .filter((x) => /^ns\b/.test(x.h))
    .map((x) => x.i);
  const idxNsM2 = histNsCols[0] ?? -1;
  const idxNsM1 = histNsCols[1] ?? -1;

  const idxAdsAlloc = findCol(['ads allocation %', 'ads allocation', 'ads %']);
  const idxCvr = findCol(['target cvr', 'cvr']);
  const idxBiayaPesanan = findCol(['biaya per pesanan', 'biaya pesanan', 'order fee']);
  const idxAdminFee = findCol(['admin fee', 'admin %']);
  const idxOngkirExtra = findCol(['ongkir extra', 'ongkir']);
  const idxPromoExtra = findCol(['promo extra', 'promo %']);
  const idxStok = findCol(['stok uub', 'stok 1', 'stok online', 'stok', 'stock']);

  const parsedRows: MpTargetItemRow[] = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const rawSku = String(idxSku >= 0 ? row[idxSku] ?? '' : '').trim();
    const sku = /^\d+\.0+$/.test(rawSku) ? rawSku.replace(/\.0+$/, '') : rawSku;
    const productName = String(idxName >= 0 ? row[idxName] ?? '' : '').trim();
    if (!sku && !productName) continue;
    if (sku.toLowerCase().startsWith('total') || productName.toLowerCase().startsWith('total')) continue;

    parsedRows.push({
      id: `${platform}::${normalizeItemCodeLoose(sku) || sku || r}`,
      productRole: String(idxRole >= 0 ? row[idxRole] ?? '' : '').trim().toUpperCase() || 'TRAFFIC',
      sku: sku || productName,
      productName: productName || sku,
      tag: String(idxTag >= 0 ? row[idxTag] ?? '' : '').trim().toUpperCase() || '-',
      avgKompetitor: Math.round(parseNumCell(idxAvgKomp >= 0 ? row[idxAvgKomp] : 0, 0)),
      price: Math.round(parseNumCell(idxPrice >= 0 ? row[idxPrice] : 0, 0)),
      hargaCoret: Math.round(parseNumCell(idxHargaCoret >= 0 ? row[idxHargaCoret] : 0, 0)),
      diskon: Math.round(parseNumCell(idxDiskon >= 0 ? row[idxDiskon] : 0, 0)),
      hpp: Math.round(parseNumCell(idxHpp >= 0 ? row[idxHpp] : 0, 0)),
      qtyM2: Math.round(parseNumCell(idxQtyM2 >= 0 ? row[idxQtyM2] : 0, 0)),
      qtyM1: Math.round(parseNumCell(idxQtyM1 >= 0 ? row[idxQtyM1] : 0, 0)),
      targetQty: Math.round(parseNumCell(idxTargetQty >= 0 ? row[idxTargetQty] : 0, 0)),
      nsM2: Math.round(parseNumCell(idxNsM2 >= 0 ? row[idxNsM2] : 0, 0)),
      nsM1: Math.round(parseNumCell(idxNsM1 >= 0 ? row[idxNsM1] : 0, 0)),
      adsAllocationPct: parsePctCell(
        idxAdsAlloc >= 0 ? row[idxAdsAlloc] : null,
        defaults.adsAllocationPct
      ),
      targetCvrPct: parsePctCell(idxCvr >= 0 ? row[idxCvr] : null, defaults.targetCvrPct),
      biayaPerPesanan: Math.round(
        parseNumCell(idxBiayaPesanan >= 0 ? row[idxBiayaPesanan] : null, defaults.biayaPerPesanan)
      ),
      adminFeePct: parsePctCell(idxAdminFee >= 0 ? row[idxAdminFee] : null, defaults.adminFeePct),
      ongkirExtraPct: parsePctCell(
        idxOngkirExtra >= 0 ? row[idxOngkirExtra] : null,
        defaults.ongkirExtraPct
      ),
      promoExtraPct: parsePctCell(
        idxPromoExtra >= 0 ? row[idxPromoExtra] : null,
        defaults.promoExtraPct
      ),
      stokOnline: Math.round(parseNumCell(idxStok >= 0 ? row[idxStok] : 0, 0)),
    });
  }

  return parsedRows;
}

export function buildMpHeaders(periodKey: string): string[] {
  const m = getMpPeriodMonthLabels(periodKey);
  return [
    'Product Role',
    'Item Code',
    'Item Name',
    'Tag',
    'Avg Kompetitor',
    'Harga Jual',
    'Harga Coret',
    'Diskon',
    'Harga Final',
    'HPP',
    `Qty ${m.m2Short}`,
    `Qty ${m.m1Short}`,
    'Target Qty',
    'Total Simulasi',
    `NS ${m.m2Short} ${m.m2Year2}`,
    `NS ${m.m1Short} ${m.m1Year2}`,
    `Target Sales ${m.curShort}`,
    'GM%',
    'Target GP',
    'Ads Allocation %',
    'Target Ads Budget',
    'Roas Prospektif',
    'Roas Konservatif',
    'Roas Kompetitif',
    'Rugi Roas (BEP)',
    'Target CVR',
    'Target Visitor',
    'Product di lihat',
    'Biaya per pesanan',
    'Admin Fee',
    'Ongkir Extra',
    'Promo Extra',
    'Total Cost',
    'Net Profit',
    'Stok UUB',
    'GM% Net',
    'Keterangan',
  ];
}

export function downloadMpTargetTemplateXlsx(periodKey: string): void {
  const headers = buildMpHeaders(periodKey);
  const sample = computeMpTargetRow({
    id: 'sample-1',
    productRole: 'TRAFFIC',
    sku: '2509035',
    productName: 'KURMA AJWA 7 BUTIR',
    tag: 'F',
    avgKompetitor: 20000,
    price: 12000,
    hargaCoret: 0,
    diskon: 0,
    hpp: 6387,
    qtyM2: 167,
    qtyM1: 124,
    targetQty: 76,
    nsM2: 1805407,
    nsM1: 1340542,
    adsAllocationPct: 10,
    targetCvrPct: 4,
    biayaPerPesanan: 1250,
    adminFeePct: 6.75,
    ongkirExtraPct: 6,
    promoExtraPct: 4.5,
    stokOnline: 76,
  });

  const row1 = computedRowToExcelArray(sample);
  const ws = XLSX.utils.aoa_to_sheet([headers, row1]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Simulasi_Target_MP');
  XLSX.writeFile(wb, `Template_Simulasi_Target_Marketplace_${periodKey}.xlsx`);
}

function computedRowToExcelArray(c: MpTargetComputedRow): Array<string | number> {
  return [
    c.productRole,
    c.sku,
    c.productName,
    c.tag,
    c.avgKompetitor,
    c.price,
    c.hargaCoret,
    c.diskon,
    c.hargaFinal,
    c.hpp,
    c.qtyM2,
    c.qtyM1,
    c.targetQty,
    c.totalSimulasi,
    c.nsM2,
    c.nsM1,
    c.targetSales,
    c.gmPct,
    c.targetGrossProfit,
    c.adsAllocationPct,
    c.targetAdsBudget,
    c.roasProspektif,
    c.roasKonservatif,
    c.roasKompetitif,
    c.bepRoas,
    c.targetCvrPct,
    c.targetVisitor,
    c.productDilihat,
    c.biayaPerPesanan,
    c.adminFeePct,
    c.ongkirExtraPct,
    c.promoExtraPct,
    c.totalCost,
    c.netProfit,
    c.stokOnline,
    c.netGmPct,
    c.keterangan,
  ];
}

export function exportMpTargetXlsx(
  rows: MpTargetComputedRow[],
  periodKey: string,
  platformLabel: string
): void {
  const headers = buildMpHeaders(periodKey);
  const data = rows.map(computedRowToExcelArray);
  const ws = XLSX.utils.aoa_to_sheet([headers, ...data]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Simulasi_Target_MP');
  const safePlat = platformLabel.replace(/[^a-zA-Z0-9]+/g, '_');
  XLSX.writeFile(wb, `Simulasi_Target_MP_${safePlat}_${periodKey}.xlsx`);
}
