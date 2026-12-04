import * as XLSX from 'xlsx';
import {
  Branch,
  DailyStockSnapshot,
  Product,
  Transaction,
} from '../types/retail';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from './gmMetrics';
import {
  JwpScheduleRow,
  PurchaseOrderLine,
  ReceiveOrderLine,
} from './purchaseOrderEngine';
import {
  PPN_DIVISOR,
  SimulasiPromoPeriodData,
  formatPeriodLabel,
  listSavedPromoPeriods,
  loadPromoPeriodData,
} from './promoMerchEngine';
import {
  TagProductRule,
  buildMasterTagItemIndex,
  normalizeTagCode,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from './tagProductRules';
import { parseLocaleNumber } from './excelImport';

// ==================== TYPES ====================

export interface ProductViewSpecRecord {
  itemCode: string;
  barcode?: string;
  minor?: number | null;
  mpkm?: number | null;
  pkm?: number | null;
  supplier?: string;
  ppn?: string;
  promo?: string;
  periodePromo?: string;
  updatedAtISO?: string;
}

export type ProductViewSpecsMap = Record<string, ProductViewSpecRecord>; // keyed by normalizeItemCodeLoose(itemCode)

export interface ProductViewPromoHit {
  periodKey: string;
  mekanisme: string;
  diskonRp: number;
  hargaJual: number;
  hargaPromo: number;
  periode: string;
  promoBerlaku: string;
  status: 'DRAFT' | 'POSTED';
  source: 'kkp' | 'program';
}

export type BranchStockStatus = 'Perlu Order' | 'Stok Aman' | 'Overstock';
export type PpnStatus = 'PKP' | 'NPKP';

export interface ProductBranchStockItem {
  branchId: string;
  branchName: string;
  branchCode: string;
  category: string;
  minor: number;
  pkm: number;
  qty: number;
  selisih: number; // qty - pkm
  statusStok: BranchStockStatus;
  dateISO?: string;
}

export function computeMarginPct(
  hargaBeli: number,
  hargaJual: number,
  ppnStatus: PpnStatus
): number | null {
  if (!Number.isFinite(hargaJual) || hargaJual <= 0) return null;
  const dpp = ppnStatus === 'PKP' ? hargaJual / PPN_DIVISOR : hargaJual;
  if (dpp <= 0) return null;
  const hpp = Number.isFinite(hargaBeli) && hargaBeli > 0 ? hargaBeli : 0;
  return ((dpp - hpp) / dpp) * 100;
}

export interface ResolvedProductViewData {
  product: Product;
  itemCode: string;
  itemName: string;
  barcode: string;
  tag: string;
  tagDescription: string;
  roleGroup: string;
  divisi: string;
  department: string;
  category: string;
  subCategory: string;
  minor: number | null;
  minorSource: 'spec' | 'master' | 'none';
  mpkm: number | null;
  mpkmSource: 'spec' | 'auto' | 'none';
  pkm: number | null;
  pkmSource: 'spec' | 'auto' | 'none';
  hargaBeli: number;
  hargaBeliDateISO?: string;
  hargaBeliSource: 'master-harga' | 'po' | 'master-product';
  hargaJual: number;
  hargaJualDateISO?: string;
  hargaJualSource: 'master-harga' | 'sales' | 'master-product';
  gmPct: number | null;
  hargaPromo: number;
  gmPromoPct: number | null;
  supplier: string;
  supplierSource: 'po' | 'ro' | 'spec' | 'brand' | 'none';
  supplierLastOrderDateISO?: string;
  supplierLeadTimeDays?: number | null;
  stokTotal: number;
  stokDateISO?: string;
  stokByBranch: ProductBranchStockItem[];
  ppnStatus: PpnStatus;
  ppnLabel: string;
  ppnSource: 'po' | 'sales' | 'spec' | 'default';
  promoLabel: string;
  promoDetail?: string;
  promoPeriode: string;
  promoActive: boolean;
  promoSource: 'kkp' | 'program' | 'spec' | 'none';
  avgDailySales30d: number;
  baseUom: string;
  status: 'Active' | 'Inactive';
}

// ==================== PERSISTENCE (PostgreSQL + IndexedDB) ====================

const IDB_SPECS_KEY = 'inv_product_view_specs_v1';
const API_SPECS_KEY = 'inv_product_view_specs';

let memSpecs: ProductViewSpecsMap | null = null;

export async function loadProductViewSpecs(): Promise<ProductViewSpecsMap> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: ProductViewSpecsMap }>(
        `/api/reports/config/${API_SPECS_KEY}`,
        { silent: true }
      );
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        memSpecs = res.data.data;
        void idbSet(IDB_SPECS_KEY, memSpecs).catch(() => {});
        return memSpecs;
      }
    } catch {
      // fallback to IDB
    }
  }
  const local = await idbGet<ProductViewSpecsMap>(IDB_SPECS_KEY).catch(() => null);
  memSpecs = local && typeof local === 'object' ? local : memSpecs ?? {};
  return memSpecs;
}

export async function saveProductViewSpecs(map: ProductViewSpecsMap): Promise<void> {
  memSpecs = map;
  await idbSet(IDB_SPECS_KEY, map).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_SPECS_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: map }),
      silent: true,
    });
  }
}

export async function upsertSingleProductViewSpec(
  currentMap: ProductViewSpecsMap,
  record: ProductViewSpecRecord
): Promise<ProductViewSpecsMap> {
  const key = normalizeItemCodeLoose(record.itemCode);
  if (!key) return currentMap;
  const next: ProductViewSpecsMap = {
    ...currentMap,
    [key]: {
      ...currentMap[key],
      ...record,
      itemCode: record.itemCode.trim(),
      updatedAtISO: new Date().toISOString(),
    },
  };
  await saveProductViewSpecs(next);
  return next;
}

// ==================== LIVE PROMO INDEX LOADER ====================

export async function loadLatestPromoIndex(): Promise<{
  byItemCode: Map<string, ProductViewPromoHit>;
  scannedPeriods: string[];
}> {
  const byItemCode = new Map<string, ProductViewPromoHit>();
  const savedPeriods = listSavedPromoPeriods()
    .slice()
    .sort((a, b) => b.periodKey.localeCompare(a.periodKey));

  const candidateKeys = savedPeriods.map((p) => p.periodKey).slice(0, 6);
  const scannedPeriods: string[] = [];

  for (const periodKey of candidateKeys) {
    let data: SimulasiPromoPeriodData | undefined;
    try {
      data = await loadPromoPeriodData(periodKey);
    } catch {
      data = undefined;
    }
    if (!data) continue;
    scannedPeriods.push(periodKey);

    const periodFallbackLabel = formatPeriodLabel(periodKey);

    // 1. KKP rows (contain mekanisme, diskonRp, periode, promoBerlaku)
    for (const row of data.kkpRows ?? []) {
      const codeLoose = normalizeItemCodeLoose(row.itemCode);
      if (!codeLoose || byItemCode.has(codeLoose)) continue;
      const hargaJual = Number(row.hargaJual) || 0;
      const diskonRp = Number(row.diskonRp) || 0;
      const hargaPromo = Math.max(0, hargaJual - diskonRp);
      byItemCode.set(codeLoose, {
        periodKey,
        mekanisme: (row.mekanisme || 'Promo Aktif').trim(),
        diskonRp,
        hargaJual,
        hargaPromo,
        periode: (row.periode || periodFallbackLabel).trim(),
        promoBerlaku: (row.promoBerlaku || '').trim(),
        status: data.status,
        source: 'kkp',
      });
    }

    // 2. Program Items (fallback if not present in KKP)
    const progMap = new Map((data.programs ?? []).map((p) => [p.id, p]));
    for (const item of data.programItems ?? []) {
      const codeLoose = normalizeItemCodeLoose(item.itemCode);
      if (!codeLoose || byItemCode.has(codeLoose)) continue;
      const prog = progMap.get(item.programId);
      const price = Number(item.price) || 0;
      const diskonRp = Number(item.diskonRp) || Number(item.potPerUnit) || 0;
      const mekanisme =
        prog?.namaProgram
          ? `${prog.namaProgram} (${item.tipePromo})`
          : item.tipePromo || 'Program Promo';
      byItemCode.set(codeLoose, {
        periodKey,
        mekanisme,
        diskonRp,
        hargaJual: price,
        hargaPromo: Math.max(0, price - diskonRp),
        periode: periodFallbackLabel,
        promoBerlaku: 'Semua Outlet',
        status: data.status,
        source: 'program',
      });
    }
  }

  return { byItemCode, scannedPeriods };
}

// ==================== MASTER INDEX BUILDER (FAST LOOKUPS) ====================

export interface ProductViewLiveIndices {
  latestStockByItemBranch: Map<string, Map<string, { dateISO: string; qty: number; tag?: string }>>;
  latestPoByItem: Map<string, PurchaseOrderLine>;
  latestRoByItem: Map<string, ReceiveOrderLine>;
  jwpLeadTimeBySupplier: Map<string, number>;
  latestTxInfoByItem: Map<
    string,
    {
      dateISO: string;
      unitPrice: number;
      vatPct: number | null;
      hasVat: boolean;
      qty30d: number;
      qty30dByBranch: Record<string, number>;
    }
  >;
  tagRules: TagProductRule[];
  masterTagIndex: ReturnType<typeof buildMasterTagItemIndex>;
}

function normSupplierKey(name: string): string {
  return String(name ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
}

export function buildProductViewLiveIndices(params: {
  dailyStockSnapshots: DailyStockSnapshot[];
  transactions: Transaction[];
  poLines: PurchaseOrderLine[];
  roLines: ReceiveOrderLine[];
  jwpRows: JwpScheduleRow[];
}): ProductViewLiveIndices {
  const { dailyStockSnapshots, transactions, poLines, roLines, jwpRows } = params;

  // 1. Latest stock snapshot per (itemCodeLoose, branchId)
  const latestStockByItemBranch = new Map<
    string,
    Map<string, { dateISO: string; qty: number; tag?: string }>
  >();
  for (let i = 0; i < dailyStockSnapshots.length; i++) {
    const s = dailyStockSnapshots[i];
    const key = normalizeItemCodeLoose(s.itemCode);
    if (!key) continue;
    let bMap = latestStockByItemBranch.get(key);
    if (!bMap) {
      bMap = new Map();
      latestStockByItemBranch.set(key, bMap);
    }
    const prev = bMap.get(s.branchId);
    if (!prev || s.dateISO > prev.dateISO) {
      bMap.set(s.branchId, {
        dateISO: s.dateISO,
        qty: Number(s.qty) || 0,
        tag: s.tag || undefined,
      });
    }
  }

  // 2. Latest Purchase Order line per item
  const latestPoByItem = new Map<string, PurchaseOrderLine>();
  for (let i = 0; i < poLines.length; i++) {
    const po = poLines[i];
    const key = normalizeItemCodeLoose(po.itemCode);
    if (!key) continue;
    const prev = latestPoByItem.get(key);
    if (!prev || (po.dateISO || '') >= (prev.dateISO || '')) {
      latestPoByItem.set(key, po);
    }
  }

  // 3. Latest Receive Order line per item
  const latestRoByItem = new Map<string, ReceiveOrderLine>();
  for (let i = 0; i < roLines.length; i++) {
    const ro = roLines[i];
    const key = normalizeItemCodeLoose(ro.itemCode);
    if (!key) continue;
    const prev = latestRoByItem.get(key);
    if (!prev || (ro.dateISO || '') >= (prev.dateISO || '')) {
      latestRoByItem.set(key, ro);
    }
  }

  // 4. JWP Lead Time per supplier
  const jwpLeadTimeBySupplier = new Map<string, number>();
  for (let i = 0; i < jwpRows.length; i++) {
    const r = jwpRows[i];
    const sk = normSupplierKey(r.supplier);
    if (sk && Number(r.leadTime) > 0) {
      jwpLeadTimeBySupplier.set(sk, Number(r.leadTime));
    }
  }

  // 5. Latest Sales Transaction unitPrice, VAT/PPN status & 30-day sales velocity
  let maxTxDateISO = '';
  for (let i = 0; i < transactions.length; i++) {
    const d = transactions[i].dateISO;
    if (d && d > maxTxDateISO) maxTxDateISO = d;
  }
  let cutoff30dISO = '';
  if (maxTxDateISO.length >= 10) {
    const dt = new Date(`${maxTxDateISO.slice(0, 10)}T00:00:00Z`);
    if (!Number.isNaN(dt.getTime())) {
      dt.setUTCDate(dt.getUTCDate() - 30);
      cutoff30dISO = dt.toISOString().slice(0, 10);
    }
  }

  const latestTxInfoByItem = new Map<
    string,
    {
      dateISO: string;
      unitPrice: number;
      vatPct: number | null;
      hasVat: boolean;
      qty30d: number;
      qty30dByBranch: Record<string, number>;
    }
  >();

  for (let i = 0; i < transactions.length; i++) {
    const tx = transactions[i];
    if (tx.status === 'Retur') continue;
    const inLast30 = cutoff30dISO ? tx.dateISO >= cutoff30dISO : true;
    const items = tx.items || [];
    for (let j = 0; j < items.length; j++) {
      const it = items[j];
      const key = normalizeItemCodeLoose(it.itemCode || it.sku);
      if (!key) continue;
      const qty = Number(it.qty) || 0;
      const unitPrice = Number(it.unitPrice) || 0;
      const dpp = Number(it.dpp) || 0;
      const vat = Number(it.vat) || 0;
      const vatPct = dpp > 0 ? Math.round((vat / dpp) * 100) : null;
      const hasVat = vat > 0.01;

      const cur = latestTxInfoByItem.get(key);
      if (!cur) {
        const qty30dByBranch: Record<string, number> = {};
        if (inLast30 && qty > 0) qty30dByBranch[tx.branchId] = qty;
        latestTxInfoByItem.set(key, {
          dateISO: tx.dateISO,
          unitPrice,
          vatPct,
          hasVat,
          qty30d: inLast30 && qty > 0 ? qty : 0,
          qty30dByBranch,
        });
      } else {
        if (inLast30 && qty > 0) {
          cur.qty30d += qty;
          cur.qty30dByBranch[tx.branchId] = (cur.qty30dByBranch[tx.branchId] || 0) + qty;
        }
        if (tx.dateISO > cur.dateISO && unitPrice > 0) {
          cur.dateISO = tx.dateISO;
          cur.unitPrice = unitPrice;
          cur.vatPct = vatPct;
          cur.hasVat = hasVat;
        }
      }
    }
  }

  const tagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(tagRules);

  return {
    latestStockByItemBranch,
    latestPoByItem,
    latestRoByItem,
    jwpLeadTimeBySupplier,
    latestTxInfoByItem,
    tagRules,
    masterTagIndex,
  };
}

// ==================== RESOLVE SINGLE PRODUCT VIEW (ALL 18 FIELDS) ====================

function pickLatestDateValue(
  map?: Record<string, number>
): { value: number; dateISO?: string } {
  if (!map) return { value: 0 };
  const keys = Object.keys(map);
  let bestDate = '';
  let bestVal = 0;
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    const v = map[k];
    if (typeof v === 'number' && Number.isFinite(v) && v > 0 && k > bestDate) {
      bestDate = k;
      bestVal = v;
    }
  }
  return bestVal > 0 ? { value: bestVal, dateISO: bestDate.slice(0, 10) } : { value: 0 };
}

export function resolveProductViewData(params: {
  product: Product;
  branches: Branch[];
  selectedBranchId: string; // 'all' or specific branchId
  indices: ProductViewLiveIndices;
  specsMap: ProductViewSpecsMap;
  promoByItem: Map<string, ProductViewPromoHit>;
}): ResolvedProductViewData {
  const { product, branches, selectedBranchId, indices, specsMap, promoByItem } = params;
  const codeLoose = normalizeItemCodeLoose(product.itemCode || product.sku);
  const spec = specsMap[codeLoose];
  const latestPo = indices.latestPoByItem.get(codeLoose);
  const latestRo = indices.latestRoByItem.get(codeLoose);
  const latestTx = indices.latestTxInfoByItem.get(codeLoose);
  const stockBranchMap = indices.latestStockByItemBranch.get(codeLoose);

  // 1. TAG & Role
  const masterTagHit = indices.masterTagIndex.lookup(product.sku, product.itemCode, product.name);
  let snapshotTag = '';
  if (stockBranchMap) {
    let newestDate = '';
    stockBranchMap.forEach((v) => {
      if (v.tag && v.dateISO >= newestDate) {
        newestDate = v.dateISO;
        snapshotTag = v.tag;
      }
    });
  }
  const rawTag =
    masterTagHit?.tag ||
    normalizeTagCode(snapshotTag, indices.tagRules) ||
    normalizeTagCode(product.tag, indices.tagRules) ||
    (product.tag || '').trim();
  const tagRule = indices.tagRules.find(
    (r) => r.tag.trim().toUpperCase() === rawTag.trim().toUpperCase()
  );
  const roleGroup = resolveRoleCategoryGroup(rawTag, indices.tagRules) || '';

  // 2. H.BELI (Harga Beli / HPP Terupdate)
  const latestDailyCost = pickLatestDateValue(product.dailyCostByDate);
  let hargaBeli = 0;
  let hargaBeliDateISO: string | undefined;
  let hargaBeliSource: ResolvedProductViewData['hargaBeliSource'] = 'master-product';
  if (latestDailyCost.value > 0) {
    hargaBeli = latestDailyCost.value;
    hargaBeliDateISO = latestDailyCost.dateISO;
    hargaBeliSource = 'master-harga';
  } else if (latestPo && latestPo.price > 0) {
    hargaBeli = latestPo.price;
    hargaBeliDateISO = latestPo.dateISO;
    hargaBeliSource = 'po';
  } else {
    hargaBeli = Number(product.costPrice) || 0;
    hargaBeliSource = 'master-product';
  }

  // 3. H.JUAL (Harga Jual Terupdate)
  const latestDailySell = pickLatestDateValue(product.dailySellPriceByDate);
  let hargaJual = 0;
  let hargaJualDateISO: string | undefined;
  let hargaJualSource: ResolvedProductViewData['hargaJualSource'] = 'master-product';
  if (latestDailySell.value > 0) {
    hargaJual = latestDailySell.value;
    hargaJualDateISO = latestDailySell.dateISO;
    hargaJualSource = 'master-harga';
  } else if (latestTx && latestTx.unitPrice > 0) {
    hargaJual = latestTx.unitPrice;
    hargaJualDateISO = latestTx.dateISO;
    hargaJualSource = 'sales';
  } else {
    hargaJual = Number(product.sellPrice) || 0;
    hargaJualSource = 'master-product';
  }

  // 4. PPN (strict PKP vs NPKP auto-detected from PO / Sales / Spec)
  let ppnLabel = 'PKP';
  let ppnStatus: PpnStatus = 'PKP';
  let ppnSource: ResolvedProductViewData['ppnSource'] = 'default';
  if (spec?.ppn && spec.ppn.trim()) {
    const rawPpn = spec.ppn.trim();
    const isNp = /\bnpkp\b|non[-\s]?ppn|0%|bebas/i.test(rawPpn);
    ppnStatus = isNp ? 'NPKP' : 'PKP';
    ppnLabel = ppnStatus;
    ppnSource = 'spec';
  } else if (latestPo) {
    if (latestPo.vat > 0 || latestPo.taxable > 0) {
      ppnStatus = 'PKP';
    } else if (latestPo.nontaxable > 0 && latestPo.vat === 0) {
      ppnStatus = 'NPKP';
    } else {
      ppnStatus = 'PKP';
    }
    ppnLabel = ppnStatus;
    ppnSource = 'po';
  } else if (latestTx) {
    ppnStatus = latestTx.hasVat ? 'PKP' : 'NPKP';
    ppnLabel = ppnStatus;
    ppnSource = 'sales';
  }

  // GM% Normal (computed from H. Jual & H. Beli respecting PKP/NPKP)
  const gmPct = computeMarginPct(hargaBeli, hargaJual, ppnStatus);

  // 5. SUPPLIER (Priority: PO -> RO -> Spec -> Brand)
  let supplier = '-';
  let supplierSource: ResolvedProductViewData['supplierSource'] = 'none';
  let supplierLastOrderDateISO: string | undefined;
  if (latestPo?.supplierName) {
    supplier = latestPo.supplierId
      ? `${latestPo.supplierName} (${latestPo.supplierId})`
      : latestPo.supplierName;
    supplierSource = 'po';
    supplierLastOrderDateISO = latestPo.dateISO;
  } else if (latestRo?.supplierName) {
    supplier = latestRo.supplierId
      ? `${latestRo.supplierName} (${latestRo.supplierId})`
      : latestRo.supplierName;
    supplierSource = 'ro';
    supplierLastOrderDateISO = latestRo.dateISO;
  } else if (spec?.supplier && spec.supplier.trim()) {
    supplier = spec.supplier.trim();
    supplierSource = 'spec';
  } else if (product.brand && product.brand.trim() && product.brand.trim().toUpperCase() !== 'XX') {
    supplier = product.brand.trim();
    supplierSource = 'brand';
  }

  const rawSupplierName = latestPo?.supplierName || latestRo?.supplierName || spec?.supplier || '';
  const supplierLeadTimeDays = rawSupplierName
    ? indices.jwpLeadTimeBySupplier.get(normSupplierKey(rawSupplierName)) ?? null
    : null;

  // 6. MINOR, PKM, MPKM (Base parameters + per-branch calculation)
  const avgDailySales30d = latestTx ? latestTx.qty30d / 30 : 0;
  const leadDays = supplierLeadTimeDays ?? 3;

  let minor: number | null = null;
  let minorSource: ResolvedProductViewData['minorSource'] = 'none';
  if (typeof spec?.minor === 'number' && Number.isFinite(spec.minor) && spec.minor >= 0) {
    minor = spec.minor;
    minorSource = 'spec';
  } else if (Number.isFinite(product.minStock) && product.minStock > 0) {
    minor = product.minStock;
    minorSource = 'master';
  }

  let pkm: number | null = null;
  let pkmSource: ResolvedProductViewData['pkmSource'] = 'none';
  if (typeof spec?.pkm === 'number' && Number.isFinite(spec.pkm) && spec.pkm >= 0) {
    pkm = spec.pkm;
    pkmSource = 'spec';
  } else if (avgDailySales30d > 0) {
    pkm = Math.max(minor ?? 1, Math.ceil(avgDailySales30d * (leadDays + 7)));
    pkmSource = 'auto';
  } else if (minor !== null && minor > 0) {
    pkm = minor;
    pkmSource = 'auto';
  }

  let mpkm: number | null = null;
  let mpkmSource: ResolvedProductViewData['mpkmSource'] = 'none';
  if (typeof spec?.mpkm === 'number' && Number.isFinite(spec.mpkm) && spec.mpkm >= 0) {
    mpkm = spec.mpkm;
    mpkmSource = 'spec';
  } else if (pkm !== null && pkm > 0) {
    mpkm = Math.ceil(pkm * 1.5);
    mpkmSource = 'auto';
  }

  // 7. STOK TERUPDATE PER TOKO (Latest dailyStockSnapshot per branch + per-branch MINOR, PKM, Selisih & Status Stok)
  const baseMinorPerStore = Math.max(1, Math.round(minor ?? product.minStock ?? 5));
  const stokByBranch: ProductBranchStockItem[] = branches.map((b) => {
    const snap = stockBranchMap?.get(b.id);
    const qty = snap ? snap.qty : Number(product.stockByBranch?.[b.id]) || 0;
    const isWarehouse = (b.category || '').toLowerCase() === 'warehouse';
    const branchQty30d = latestTx?.qty30dByBranch?.[b.id] ?? 0;
    const branchAvgDaily = branchQty30d / 30;
    const branchMinor = isWarehouse ? baseMinorPerStore * 2 : baseMinorPerStore;
    const branchPkm =
      branchAvgDaily > 0
        ? Math.max(branchMinor, Math.ceil(branchAvgDaily * (leadDays + 7)))
        : isWarehouse
          ? Math.max(branchMinor, Math.round((pkm ?? baseMinorPerStore) * 1.5))
          : Math.max(branchMinor, Math.round(pkm ? pkm / Math.max(1, branches.length - 1) : baseMinorPerStore * 2));
    const selisih = qty - branchPkm;
    const overstockLimit = Math.max(branchPkm * 1.5, branchMinor * 2);
    const statusStok: BranchStockStatus =
      qty <= 0 || qty < branchMinor || qty < branchPkm
        ? 'Perlu Order'
        : qty > overstockLimit
          ? 'Overstock'
          : 'Stok Aman';

    return {
      branchId: b.id,
      branchName: b.name,
      branchCode: b.code,
      category: b.category || 'Toko',
      minor: branchMinor,
      pkm: branchPkm,
      qty,
      selisih,
      statusStok,
      dateISO: snap?.dateISO,
    };
  });

  const filteredStockRows =
    selectedBranchId === 'all'
      ? stokByBranch
      : stokByBranch.filter((s) => s.branchId === selectedBranchId);

  const stokTotal = filteredStockRows.reduce((sum, r) => sum + r.qty, 0);
  let stokDateISO: string | undefined;
  for (const r of filteredStockRows) {
    if (r.dateISO && (!stokDateISO || r.dateISO > stokDateISO)) {
      stokDateISO = r.dateISO;
    }
  }

  // 8. BARCODE
  const barcode = (spec?.barcode || '').trim() || '-';

  // 9. PROMO, HARGA PROMO, GM% PROMO & PERIODE PROMO
  const promoHit = promoByItem.get(codeLoose);
  let promoLabel = 'Tidak Ada Promo';
  let promoDetail: string | undefined;
  let promoPeriode = '-';
  let promoActive = false;
  let promoSource: ResolvedProductViewData['promoSource'] = 'none';
  let hargaPromo = 0;

  if (promoHit) {
    promoActive = true;
    promoSource = promoHit.source;
    hargaPromo =
      promoHit.hargaPromo > 0
        ? promoHit.hargaPromo
        : promoHit.diskonRp > 0 && hargaJual > promoHit.diskonRp
          ? hargaJual - promoHit.diskonRp
          : hargaJual;
    const discTxt =
      promoHit.diskonRp > 0
        ? ` · Diskon Rp ${Math.round(promoHit.diskonRp).toLocaleString('id-ID')}`
        : '';
    promoLabel = `${promoHit.mekanisme}${discTxt}`;
    promoDetail =
      hargaPromo > 0
        ? `Harga Promo: Rp ${Math.round(hargaPromo).toLocaleString('id-ID')}`
        : undefined;
    promoPeriode = promoHit.periode || formatPeriodLabel(promoHit.periodKey);
  } else if (spec?.promo && spec.promo.trim()) {
    promoActive = true;
    promoSource = 'spec';
    promoLabel = spec.promo.trim();
    promoPeriode = (spec.periodePromo || '').trim() || '-';
    // Try extracting numeric promo price if written inside promo string
    const numMatch = spec.promo.match(/(\d[\d.,]{3,})/);
    if (numMatch) {
      const parsed = parseLocaleNumber(numMatch[1]);
      if (parsed > 0) hargaPromo = parsed;
    }
  }

  const gmPromoPct =
    hargaPromo > 0 ? computeMarginPct(hargaBeli, hargaPromo, ppnStatus) : null;

  return {
    product,
    itemCode: product.itemCode || product.sku,
    itemName: product.name,
    barcode,
    tag: rawTag || '-',
    tagDescription: tagRule?.description || '',
    roleGroup,
    divisi: (product.dept || '-').trim(),
    department: (product.subdept || '-').trim(),
    category: (product.category || '-').trim(),
    subCategory: (product.subcategory || '-').trim(),
    minor,
    minorSource,
    mpkm,
    mpkmSource,
    pkm,
    pkmSource,
    hargaBeli,
    hargaBeliDateISO,
    hargaBeliSource,
    hargaJual,
    hargaJualDateISO,
    hargaJualSource,
    gmPct,
    hargaPromo,
    gmPromoPct,
    supplier,
    supplierSource,
    supplierLastOrderDateISO,
    supplierLeadTimeDays,
    stokTotal,
    stokDateISO,
    stokByBranch,
    ppnStatus,
    ppnLabel,
    ppnSource,
    promoLabel,
    promoDetail,
    promoPeriode,
    promoActive,
    promoSource,
    avgDailySales30d,
    baseUom: product.baseUom || 'PC',
    status: product.status === 'Inactive' ? 'Inactive' : 'Active',
  };
}

// ==================== SEARCH HELPER ====================

export function searchProductsForProductView(
  products: Product[],
  specsMap: ProductViewSpecsMap,
  query: string,
  limit = 40
): Product[] {
  const q = query.trim().toLowerCase();
  if (!q) return products.slice(0, limit);

  const qLoose = normalizeItemCodeLoose(q);
  const exactCode: Product[] = [];
  const startsCode: Product[] = [];
  const matchName: Product[] = [];
  const matchOther: Product[] = [];

  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const code = normalizeItemCodeExact(p.itemCode || p.sku);
    const codeLoose = normalizeItemCodeLoose(p.itemCode || p.sku);
    const sku = normalizeItemCodeExact(p.sku);
    const name = (p.name || '').toLowerCase();
    const barcode = (specsMap[codeLoose]?.barcode || '').toLowerCase();

    if (code === q || codeLoose === qLoose || sku === q || (barcode && barcode === q)) {
      exactCode.push(p);
    } else if (code.startsWith(q) || sku.startsWith(q) || (barcode && barcode.startsWith(q))) {
      startsCode.push(p);
    } else if (name.includes(q)) {
      matchName.push(p);
    } else if (
      code.includes(q) ||
      (p.subdept || '').toLowerCase().includes(q) ||
      (p.category || '').toLowerCase().includes(q) ||
      (p.subcategory || '').toLowerCase().includes(q)
    ) {
      matchOther.push(p);
    }

    if (exactCode.length + startsCode.length + matchName.length >= limit * 2) {
      // keep scanning only if we haven't found an exact code yet
      if (exactCode.length > 0 && exactCode.length + startsCode.length >= limit) break;
    }
  }

  return [...exactCode, ...startsCode, ...matchName, ...matchOther].slice(0, limit);
}

// ==================== BULK SPEC EXCEL IMPORT & TEMPLATE ====================

function normHeader(s: unknown): string {
  return String(s ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

export async function parseProductViewSpecsFile(
  file: File
): Promise<{ records: ProductViewSpecRecord[]; skipped: number }> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', raw: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  if (!sheet) return { records: [], skipped: 0 };

  const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '', raw: true });
  if (rows.length < 2) return { records: [], skipped: 0 };

  // Find header row in first 10 rows
  let headerIdx = 0;
  for (let r = 0; r < Math.min(10, rows.length); r++) {
    const norms = (rows[r] || []).map(normHeader);
    if (norms.some((h) => h === 'itemcode' || h === 'sku' || h === 'kodeitem' || h === 'plu')) {
      headerIdx = r;
      break;
    }
  }

  const headers = (rows[headerIdx] || []).map(normHeader);
  const findCol = (cands: string[]) => headers.findIndex((h) => cands.includes(h));

  const idxCode = findCol(['itemcode', 'sku', 'kodeitem', 'plu', 'code']);
  const idxBarcode = findCol(['barcode', 'ean', 'ean13', 'upc', 'kodebarcode']);
  const idxMinor = findCol(['minor', 'minorder', 'minimumorder', 'minstock', 'minstok']);
  const idxMpkm = findCol(['mpkm', 'maxpkm', 'maksimumpkm', 'maxstock']);
  const idxPkm = findCol(['pkm', 'parstock', 'stdpkm']);
  const idxSupplier = findCol(['supplier', 'suppliername', 'namasupplier', 'vendor']);
  const idxPpn = findCol(['ppn', 'vat', 'pajak', 'tax', 'statusppn']);
  const idxPromo = findCol(['promo', 'namapromo', 'mekanisme', 'programpromo']);
  const idxPeriode = findCol(['periode', 'periodepromo', 'period']);

  if (idxCode < 0) return { records: [], skipped: rows.length - 1 };

  const records: ProductViewSpecRecord[] = [];
  let skipped = 0;
  const nowISO = new Date().toISOString();

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const rawCode = String(row[idxCode] ?? '').trim().replace(/\.0+$/, '');
    if (!rawCode) {
      skipped += 1;
      continue;
    }
    const readOptNum = (idx: number): number | undefined => {
      if (idx < 0) return undefined;
      const raw = String(row[idx] ?? '').trim();
      if (!raw || raw === '-') return undefined;
      const n = parseLocaleNumber(raw);
      return Number.isFinite(n) && n >= 0 ? n : undefined;
    };
    const readOptStr = (idx: number): string | undefined => {
      if (idx < 0) return undefined;
      const s = String(row[idx] ?? '').trim();
      return s && s !== '-' ? s : undefined;
    };

    records.push({
      itemCode: rawCode,
      barcode: readOptStr(idxBarcode)?.replace(/\.0+$/, ''),
      minor: readOptNum(idxMinor),
      mpkm: readOptNum(idxMpkm),
      pkm: readOptNum(idxPkm),
      supplier: readOptStr(idxSupplier),
      ppn: readOptStr(idxPpn),
      promo: readOptStr(idxPromo),
      periodePromo: readOptStr(idxPeriode),
      updatedAtISO: nowISO,
    });
  }

  return { records, skipped };
}

export function downloadProductViewSpecTemplate(): void {
  const ws = XLSX.utils.aoa_to_sheet([
    ['ITEM CODE', 'BARCODE', 'MINOR', 'MPKM', 'PKM', 'SUPPLIER', 'PPN', 'PROMO', 'PERIODE'],
    ['2407128', '8410179012345', 12, 48, 30, 'PT PRAMBANAN KENCANA', 'PPN 11% (BKP)', '', ''],
  ]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'ProductViewSpec');
  XLSX.writeFile(wb, 'Template_Spec_Product_View.xlsx');
}
