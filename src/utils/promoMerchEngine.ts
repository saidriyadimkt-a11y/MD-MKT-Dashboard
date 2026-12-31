import type { TargetChannel } from '../data/erpNavigation';
import {
  Branch,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  ItemTarget,
  Product,
  SalesTarget,
  Transaction,
} from '../types/retail';
import { idbGet, idbSet } from './indexedDb';
import { readStoredMasterDataset } from './masterSubmenuStorage';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { globalLoading } from './globalLoading';
import {
  buildCanonicalDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
} from './salesDedup';
import {
  MONTH_CODES,
  MonthCode,
  getCalendarDaysInMonth,
  readMasterTargetStore,
  writeMasterTargetStore,
} from './masterTargetStorage';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from './gmMetrics';
import {
  ROLE_CATEGORY_GROUPS,
  buildMasterTagItemIndex,
  normalizeTagCode,
  readGroupGmBudgets,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from './tagProductRules';

export const PPN_DIVISOR = 1.11;

/**
 * Returns true if a Master Product is active (excludes Inactive / Nonaktif / Discontinued).
 */
export function isActiveMasterProduct(product: Product | undefined): boolean {
  if (!product) return false;
  const raw = String(product.status ?? 'Active').trim().toLowerCase();
  return (
    raw !== 'inactive' &&
    raw !== 'nonaktif' &&
    raw !== 'non-aktif' &&
    raw !== 'tidak aktif' &&
    raw !== 'discontinued'
  );
}

/**
 * Resolve strictly the latest-date positive HPP & Sell Price from Master HPP / Master Harga Jual,
 * falling back to the product's static costPrice / sellPrice.
 */
export function resolveLatestMasterHarga(product: Product | undefined): {
  hpp: number;
  sellPrice: number;
  hppDateISO: string;
  sellPriceDateISO: string;
  hasDailySellPrice: boolean;
} {
  if (!product) {
    return {
      hpp: 0,
      sellPrice: 0,
      hppDateISO: '',
      sellPriceDateISO: '',
      hasDailySellPrice: false,
    };
  }

  const pickLatestEntry = (map?: Record<string, number>): { date: string; val: number } => {
    if (!map) return { date: '', val: 0 };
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
    return { date: bestDate, val: bestVal };
  };

  const latestCost = pickLatestEntry(product.dailyCostByDate);
  const latestSell = pickLatestEntry(product.dailySellPriceByDate);

  const hpp =
    latestCost.val > 0
      ? latestCost.val
      : Number.isFinite(product.costPrice) && product.costPrice > 0
        ? product.costPrice
        : 0;
  const sellPrice =
    latestSell.val > 0
      ? latestSell.val
      : Number.isFinite(product.sellPrice) && product.sellPrice > 0
        ? product.sellPrice
        : 0;

  return {
    hpp,
    sellPrice,
    hppDateISO: latestCost.date,
    sellPriceDateISO: latestSell.date,
    hasDailySellPrice: latestSell.val > 0,
  };
}

/**
 * Resolve latest-date total stock per item from Master Stok (`dailyStockSnapshots`),
 * falling back to `product.stockByBranch` when a branch has no snapshot entry.
 */
export function buildLatestMasterStockMap(
  products: Product[],
  branches: Branch[],
  snapshots: DailyStockSnapshot[]
): { stockByCode: Map<string, number>; latestDateISO: string } {
  const latestNonOos = new Map<string, Map<string, { date: string; qty: number }>>();
  const latestAny = new Map<string, Map<string, { date: string; qty: number }>>();
  let globalLatestDate = '';

  for (let i = 0; i < snapshots.length; i++) {
    const s = snapshots[i];
    const codeKey = normalizeItemCodeExact(s.itemCode);
    if (!codeKey) continue;
    const d = s.dateISO || '';
    if (d > globalLatestDate && !s.isOosReport) {
      globalLatestDate = d;
    }

    const targetMap = s.isOosReport ? latestAny : latestNonOos;
    let bMap = targetMap.get(codeKey);
    if (!bMap) {
      bMap = new Map();
      targetMap.set(codeKey, bMap);
    }
    const prev = bMap.get(s.branchId);
    if (!prev || d >= prev.date) {
      bMap.set(s.branchId, { date: d, qty: Math.max(0, Number(s.qty) || 0) });
    }
  }

  if (!globalLatestDate) {
    for (let i = 0; i < snapshots.length; i++) {
      const d = snapshots[i].dateISO || '';
      if (d > globalLatestDate) globalLatestDate = d;
    }
  }

  const activeBranchIds = branches
    .filter((b) => b.status !== 'nonaktif')
    .map((b) => b.id);

  const stockByCode = new Map<string, number>();

  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const codeKey = normalizeItemCodeExact(p.itemCode);
    if (!codeKey) continue;
    const nonOosBranches = latestNonOos.get(codeKey);
    const anyBranches = latestAny.get(codeKey);

    const branchIdSet = new Set<string>(activeBranchIds);
    if (nonOosBranches) nonOosBranches.forEach((_, bid) => branchIdSet.add(bid));
    if (p.stockByBranch) Object.keys(p.stockByBranch).forEach((bid) => branchIdSet.add(bid));

    let total = 0;
    branchIdSet.forEach((bid) => {
      if (nonOosBranches?.has(bid)) {
        total += nonOosBranches.get(bid)!.qty;
      } else if (anyBranches?.has(bid)) {
        total += anyBranches.get(bid)!.qty;
      } else {
        total += Math.max(0, Number(p.stockByBranch?.[bid]) || 0);
      }
    });

    stockByCode.set(codeKey, total);
    const looseKey = normalizeItemCodeLoose(p.itemCode);
    if (looseKey && !stockByCode.has(looseKey)) {
      stockByCode.set(looseKey, total);
    }
  }

  return { stockByCode, latestDateISO: globalLatestDate };
}

/**
 * Resolve latest positive daily HPP & Sell Price from Master Harga for an optional YYYY-MM periodKey,
 * falling back to product's static costPrice / sellPrice.
 */
export function resolveMasterHargaForPeriod(
  product: Product | undefined,
  periodKey?: string
): { hpp: number; sellPrice: number; hasDailySellPrice: boolean } {
  if (!product) return { hpp: 0, sellPrice: 0, hasDailySellPrice: false };
  const prefix = periodKey ? `${periodKey}-` : '';

  const pickLatest = (map?: Record<string, number>): number => {
    if (!map) return 0;
    const keys = Object.keys(map);
    if (keys.length === 0) return 0;
    let bestDate = '';
    let bestVal = 0;
    if (prefix) {
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        if (!k.startsWith(prefix)) continue;
        const v = map[k];
        if (typeof v === 'number' && Number.isFinite(v) && v > 0 && k > bestDate) {
          bestDate = k;
          bestVal = v;
        }
      }
      if (bestVal > 0) return bestVal;
    }
    for (let i = 0; i < keys.length; i++) {
      const k = keys[i];
      const v = map[k];
      if (typeof v === 'number' && Number.isFinite(v) && v > 0 && k > bestDate) {
        bestDate = k;
        bestVal = v;
      }
    }
    return bestVal;
  };

  const dailyHpp = pickLatest(product.dailyCostByDate);
  const dailySell = pickLatest(product.dailySellPriceByDate);
  const hpp =
    dailyHpp > 0
      ? dailyHpp
      : Number.isFinite(product.costPrice) && product.costPrice > 0
        ? product.costPrice
        : 0;
  const sellPrice =
    dailySell > 0
      ? dailySell
      : Number.isFinite(product.sellPrice) && product.sellPrice > 0
        ? product.sellPrice
        : 0;

  return { hpp, sellPrice, hasDailySellPrice: dailySell > 0 };
}

/**
 * Resolve updated retail selling price (Inc PPN 11%) prioritizing:
 * 1. Explicit Simulasi Harga period (when user selects one)
 * 2. Latest updated Master Harga Jual / Master Product sellPrice
 * 3. Historical transaction selling price fallback
 * 4. Implied selling price from HPP & Target GM% fallback
 */
export function resolveTargetUnitPriceIncPpn(params: {
  simulasiHargaUnitPrice?: number;
  histQty?: number;
  histDpp?: number;
  histGross?: number;
  masterSellPrice?: number;
  hasDailySellPrice?: boolean;
  hpp?: number;
  targetGmPct?: number;
}): number {
  const {
    simulasiHargaUnitPrice = 0,
    histQty = 0,
    histDpp = 0,
    histGross = 0,
    masterSellPrice = 0,
    hasDailySellPrice = false,
    hpp = 0,
    targetGmPct = 32,
  } = params;

  // 1. Explicit Simulasi Harga period (recFixed / recHargaJual is already Inc PPN 11%)
  if (simulasiHargaUnitPrice > 0) {
    return simulasiHargaUnitPrice;
  }

  const histUnitDpp = histQty > 0 && histDpp > 0 ? histDpp / histQty : 0;
  const histUnitGross = histQty > 0 && histGross > 0 ? histGross / histQty : 0;

  // 2. Latest updated Master Harga Jual / Master Product sellPrice
  if (masterSellPrice > 0) {
    if (hasDailySellPrice) {
      return masterSellPrice;
    }
    // Only adjust static product.sellPrice if historical gross confirms static price was stored Exc-PPN
    if (
      hpp > 0 &&
      masterSellPrice > hpp &&
      masterSellPrice / PPN_DIVISOR < hpp &&
      histUnitGross > masterSellPrice * 1.05
    ) {
      return Math.round(masterSellPrice * PPN_DIVISOR);
    }
    return masterSellPrice;
  }

  // 3. Realized historical selling price fallback when Master Harga Jual is empty
  if (histUnitDpp > 0) {
    return histUnitGross > histUnitDpp * 1.005 ? histUnitGross : histUnitDpp * PPN_DIVISOR;
  }

  // 4. Implied selling price from HPP & Target GM% so items with HPP > 0 never yield unitPrice = 0
  if (hpp > 0) {
    const safeGmFrac = Math.min(0.85, Math.max(0.05, (Number(targetGmPct) || 32) / 100));
    return Math.round((hpp / (1 - safeGmFrac)) * PPN_DIVISOR);
  }

  return 0;
}

export const STORE_COLS = ['GYS', 'GRS', 'MLG', 'NGL', 'NYP', 'SDA', 'DC'] as const;
export type StoreCol = (typeof STORE_COLS)[number];
export type StoreMatrix = Record<StoreCol, number>;

export const MONTHS_ID = [
  { value: 1, label: 'Januari' },
  { value: 2, label: 'Februari' },
  { value: 3, label: 'Maret' },
  { value: 4, label: 'April' },
  { value: 5, label: 'Mei' },
  { value: 6, label: 'Juni' },
  { value: 7, label: 'Juli' },
  { value: 8, label: 'Agustus' },
  { value: 9, label: 'September' },
  { value: 10, label: 'Oktober' },
  { value: 11, label: 'November' },
  { value: 12, label: 'Desember' },
];

export function formatPeriodKey(year: number, month: number): string {
  return `${year}-${String(month).padStart(2, '0')}`;
}

export function formatPeriodLabel(periodKey: string): string {
  const [yStr, mStr] = periodKey.split('-');
  const m = Number(mStr);
  const found = MONTHS_ID.find((x) => x.value === m);
  return found ? `${found.label} ${yStr}` : periodKey;
}

export function emptyStoreMatrix(): StoreMatrix {
  return { GYS: 0, GRS: 0, MLG: 0, NGL: 0, NYP: 0, SDA: 0, DC: 0 };
}

export function sumStoreMatrix(m: StoreMatrix): number {
  return STORE_COLS.reduce((acc, col) => acc + (Number(m[col]) || 0), 0);
}

export function mapBranchToStoreCol(branch: Branch): StoreCol {
  const hay = `${branch.code} ${branch.name} ${branch.id}`.toLowerCase();
  if (hay.includes('dc') || hay.includes('gudang') || hay.includes('warehouse')) return 'DC';
  if (hay.includes('gys') || hay.includes('gayung') || hay.includes('jmr') || hay.includes('jemursari')) return 'GYS';
  if (hay.includes('grs') || hay.includes('gresik')) return 'GRS';
  if (hay.includes('mlg') || hay.includes('malang')) return 'MLG';
  if (hay.includes('ngl') || hay.includes('ngagel')) return 'NGL';
  if (hay.includes('nyp') || hay.includes('nyamplung') || hay.includes('kmg') || hay.includes('kemang')) return 'NYP';
  if (hay.includes('sda') || hay.includes('sidoarjo') || hay.includes('dgo') || hay.includes('dago')) return 'SDA';
  return 'GYS';
}

export function buildTagProductMap(): Map<string, string> {
  const map = new Map<string, string>();
  const stored = readStoredMasterDataset('master-tag-product');
  stored.rows.forEach((row) => {
    const code = (
      row['Item Code'] ||
      row['itemCode'] ||
      row['ITEM CODE'] ||
      row['Kode Item'] ||
      ''
    )
      .trim()
      .toLowerCase();
    const tag = (
      row['Tag Product'] ||
      row['Tag'] ||
      row['TAG'] ||
      row['tag'] ||
      ''
    ).trim();
    if (code && tag) {
      map.set(code, tag);
    }
  });
  return map;
}

export function inferProductTag(prod: Product, tagMap: Map<string, string>): string {
  const explicit = tagMap.get(prod.itemCode.trim().toLowerCase());
  if (explicit) return explicit;
  if (prod.subdept === 'KURMA') return 'Fast Moving';
  if (prod.dept === 'NON FOOD') return 'Margin Builder';
  if (prod.sellPrice >= 50000) return 'Best Seller';
  return 'Regular';
}

export function inferProductRole(prod: Product, tag: string): string {
  const t = tag.toLowerCase();
  if (t.includes('best') || t.includes('fast') || prod.subdept === 'KURMA') return 'Traffic Driver';
  if (t.includes('seasonal') || prod.category.includes('HAJJ')) return 'Seasonal';
  if (prod.dept === 'NON FOOD' || t.includes('margin')) return 'Margin Builder';
  if (prod.dept === 'FRESH FOOD') return 'Image Builder';
  return 'Core Assortment';
}

// ==================== MODUL 1: PROMOSI ====================

export type TipePromo =
  | 'Diskon Langsung'
  | 'Buy X Get Y Item Sama'
  | 'Buy X Get Y Free Item Berbeda'
  | 'Potongan Rp + Min Qty';

export interface KkpPromoRow {
  id: string;
  mekanisme: string;
  itemCode: string;
  itemName: string;
  tag: string;
  qty: number;
  hpp: number;
  hargaJual: number;
  diskonRp: number;
  periode: string;
  support: string;
  promoBerlaku: string;
  stock: StoreMatrix;
  historySalesQty: StoreMatrix;
  targetSalesQty: StoreMatrix;
  syncedToProgram?: boolean;
}

export interface KkpDerived {
  hargaPromo: number;
  dppNormal: number;
  gmNormalPct: number;
  dppPromo: number;
  gmPromoPct: number;
  stockTotal: number;
  historyTotal: number;
  targetTotal: number;
}

export function computeKkpRowDerived(row: KkpPromoRow): KkpDerived {
  const hargaPromo = Math.max(0, (Number(row.hargaJual) || 0) - (Number(row.diskonRp) || 0));
  const dppNormal = (Number(row.hargaJual) || 0) / PPN_DIVISOR;
  const gmNormalPct = dppNormal > 0 ? ((dppNormal - (Number(row.hpp) || 0)) / dppNormal) * 100 : 0;
  const dppPromo = hargaPromo / PPN_DIVISOR;
  const gmPromoPct = dppPromo > 0 ? ((dppPromo - (Number(row.hpp) || 0)) / dppPromo) * 100 : 0;
  return {
    hargaPromo,
    dppNormal,
    gmNormalPct,
    dppPromo,
    gmPromoPct,
    stockTotal: sumStoreMatrix(row.stock),
    historyTotal: sumStoreMatrix(row.historySalesQty),
    targetTotal: sumStoreMatrix(row.targetSalesQty),
  };
}

export interface SimulasiProgram {
  id: string;
  namaProgram: string;
  estKenaikanPct: number;
}

export interface SimulasiProgramItem {
  id: string;
  programId: string;
  itemCode: string;
  itemName: string;
  tipePromo: TipePromo;
  buyQty: number;
  getQty: number;
  freeItemCode: string;
  minQty: number;
  potPerUnit: number;
  hpp: number;
  price: number;
  hppManualOverride?: boolean;
  priceManualOverride?: boolean;
  diskonRp: number;
  stockToko: number;
  stockDc: number;
  historyQty: number;
  historySameQty?: number;
  historyNewQty?: number;
  historySameNs?: number;
  historyNewNs?: number;
  targetQtyOverride: number | null;
  targetSameQtyOverride?: number | null;
  targetNewQtyOverride?: number | null;
}

export interface PromoItemHistorySplit {
  sameQty: number;
  newQty: number;
  totalQty: number;
  sameNs: number;
  newNs: number;
  totalNs: number;
}

export interface SimulasiProgramItemDerived {
  namaProgram: string;
  estKenaikanPct: number;
  hpp: number;
  price: number;
  fixPrice: number;
  gmNormalPct: number;
  gmPromoUnitPct: number;
  historySameQty: number;
  historyNewQty: number;
  historyQty: number;
  targetSameQty: number;
  targetNewQty: number;
  targetQty: number;
  qtyGrowthPct: number;
  paidQty: number;
  freeQty: number;
  stockNeed: number;
  historySameNs: number;
  historyNewNs: number;
  historyNs: number;
  targetSameNs: number;
  targetNewNs: number;
  targetNs: number;
  nsGrowthPct: number;
  promoCost: number;
  targetDpp: number;
  targetGp: number;
  gmProgramPct: number;
}

export function computeProgramItemDerived(
  item: SimulasiProgramItem,
  program: SimulasiProgram | undefined,
  productByCode: Map<string, Product>,
  liveHistory?: PromoItemHistorySplit
): SimulasiProgramItemDerived {
  const estPct = program?.estKenaikanPct ?? 0;
  const prod = productByCode.get(item.itemCode.trim().toLowerCase());
  const effectiveHpp =
    item.hppManualOverride && item.hpp > 0
      ? item.hpp
      : prod && prod.costPrice > 0
        ? prod.costPrice
        : item.hpp;
  const effectivePrice =
    item.priceManualOverride && item.price > 0
      ? item.price
      : prod && prod.sellPrice > 0
        ? prod.sellPrice
        : item.price;

  const historySameQty = liveHistory
    ? Math.max(0, liveHistory.sameQty)
    : item.historySameQty !== undefined
      ? Math.max(0, item.historySameQty)
      : Math.max(0, item.historyQty);
  const historyNewQty = liveHistory
    ? Math.max(0, liveHistory.newQty)
    : item.historyNewQty !== undefined
      ? Math.max(0, item.historyNewQty)
      : 0;
  const historyQty = historySameQty + historyNewQty;

  const hasSameOverride =
    item.targetSameQtyOverride !== undefined && item.targetSameQtyOverride !== null;
  const hasNewOverride =
    item.targetNewQtyOverride !== undefined && item.targetNewQtyOverride !== null;

  let targetSameQty: number;
  let targetNewQty: number;
  if (hasSameOverride || hasNewOverride) {
    targetSameQty = hasSameOverride
      ? Math.max(0, Number(item.targetSameQtyOverride) || 0)
      : 0;
    targetNewQty = hasNewOverride
      ? Math.max(0, Number(item.targetNewQtyOverride) || 0)
      : 0;
  } else if (item.targetQtyOverride !== null && item.targetQtyOverride !== undefined) {
    const legacyTotal = Math.max(0, Number(item.targetQtyOverride) || 0);
    if (historyQty > 0 && historyNewQty > 0) {
      targetNewQty = Math.round(legacyTotal * (historyNewQty / historyQty));
      targetSameQty = Math.max(0, legacyTotal - targetNewQty);
    } else {
      targetSameQty = legacyTotal;
      targetNewQty = 0;
    }
  } else {
    // Kosong (0) jika tidak ada di data import / belum diisi manual
    targetSameQty = 0;
    targetNewQty = 0;
  }

  const targetQty = targetSameQty + targetNewQty;
  const paidQty = targetQty;

  let freeQty = 0;
  if (
    (item.tipePromo === 'Buy X Get Y Item Sama' ||
      item.tipePromo === 'Buy X Get Y Free Item Berbeda') &&
    item.buyQty > 0
  ) {
    freeQty = Math.floor(paidQty / item.buyQty) * Math.max(0, item.getQty);
  }

  let fixPrice = effectivePrice;
  if (item.tipePromo === 'Diskon Langsung') {
    fixPrice = Math.max(0, effectivePrice - item.diskonRp);
  } else if (item.tipePromo === 'Potongan Rp + Min Qty') {
    fixPrice = paidQty >= item.minQty ? Math.max(0, effectivePrice - item.potPerUnit) : effectivePrice;
  }

  const dppNormal = effectivePrice / PPN_DIVISOR;
  const gmNormalPct = dppNormal > 0 ? ((dppNormal - effectiveHpp) / dppNormal) * 100 : 0;

  const stockNeed = item.tipePromo === 'Buy X Get Y Item Sama' ? paidQty + freeQty : paidQty;
  const historySameNs = liveHistory
    ? Math.max(0, liveHistory.sameNs)
    : item.historySameNs !== undefined
      ? Math.max(0, item.historySameNs)
      : historySameQty * effectivePrice;
  const historyNewNs = liveHistory
    ? Math.max(0, liveHistory.newNs)
    : item.historyNewNs !== undefined
      ? Math.max(0, item.historyNewNs)
      : historyNewQty * effectivePrice;
  const historyNs = historySameNs + historyNewNs;

  const targetSameNs = targetSameQty * fixPrice;
  const targetNewNs = targetNewQty * fixPrice;
  const targetNs = targetSameNs + targetNewNs;
  const targetDpp = targetNs / PPN_DIVISOR;

  const freeItemProd = item.freeItemCode
    ? productByCode.get(item.freeItemCode.trim().toLowerCase())
    : undefined;
  const freeItemHpp =
    item.tipePromo === 'Buy X Get Y Free Item Berbeda'
      ? freeItemProd?.costPrice ?? effectiveHpp
      : effectiveHpp;

  let promoCost = 0;
  if (item.tipePromo === 'Diskon Langsung') {
    promoCost = item.diskonRp * paidQty;
  } else if (item.tipePromo === 'Potongan Rp + Min Qty') {
    promoCost = Math.max(0, effectivePrice - fixPrice) * paidQty;
  } else {
    promoCost = freeQty * freeItemHpp;
  }

  const cogsTotal =
    paidQty * effectiveHpp +
    (item.tipePromo === 'Buy X Get Y Item Sama' || item.tipePromo === 'Buy X Get Y Free Item Berbeda'
      ? freeQty * freeItemHpp
      : 0);
  const targetGp = targetDpp - cogsTotal;
  const gmProgramPct = targetDpp > 0 ? (targetGp / targetDpp) * 100 : 0;

  // Unit promo margin considering effective discount / free cost per paid unit
  const effUnitPromoDpp = paidQty > 0 ? targetDpp / paidQty : fixPrice / PPN_DIVISOR;
  const effUnitPromoCogs = paidQty > 0 ? cogsTotal / paidQty : effectiveHpp;
  const gmPromoUnitPct =
    effUnitPromoDpp > 0 ? ((effUnitPromoDpp - effUnitPromoCogs) / effUnitPromoDpp) * 100 : 0;

  const qtyGrowthPct =
    historyQty > 0
      ? ((targetQty - historyQty) / historyQty) * 100
      : targetQty > 0
        ? 100
        : 0;
  const nsGrowthPct =
    historyNs > 0 ? ((targetNs - historyNs) / historyNs) * 100 : targetNs > 0 ? 100 : 0;

  return {
    namaProgram: program?.namaProgram ?? 'Program Promo',
    estKenaikanPct: estPct,
    hpp: effectiveHpp,
    price: effectivePrice,
    fixPrice,
    gmNormalPct,
    gmPromoUnitPct,
    historySameQty,
    historyNewQty,
    historyQty,
    targetSameQty,
    targetNewQty,
    targetQty,
    qtyGrowthPct,
    paidQty,
    freeQty,
    stockNeed,
    historySameNs,
    historyNewNs,
    historyNs,
    targetSameNs,
    targetNewNs,
    targetNs,
    nsGrowthPct,
    promoCost,
    targetDpp,
    targetGp,
    gmProgramPct,
  };
}

export interface SimulasiPromoPeriodData {
  periodKey: string;
  historyStartISO: string;
  historyEndISO: string;
  status: 'DRAFT' | 'POSTED';
  postedAtISO?: string;
  savedAtISO: string;
  kkpRows: KkpPromoRow[];
  programs: SimulasiProgram[];
  programItems: SimulasiProgramItem[];
}

export type LatestSnapshotIndex = Map<string, Map<string, number>>;

export function buildLatestSnapshotIndex(snapshots: DailyStockSnapshot[]): LatestSnapshotIndex {
  const byItem = new Map<string, Map<string, { date: string; qty: number }>>();
  for (let i = 0; i < snapshots.length; i++) {
    const s = snapshots[i];
    let bMap = byItem.get(s.itemCode);
    if (!bMap) {
      bMap = new Map<string, { date: string; qty: number }>();
      byItem.set(s.itemCode, bMap);
    }
    const cur = bMap.get(s.branchId);
    if (!cur || s.dateISO > cur.date) {
      bMap.set(s.branchId, { date: s.dateISO, qty: s.qty });
    }
  }
  const index: LatestSnapshotIndex = new Map();
  byItem.forEach((bMap, itemCode) => {
    const qtyMap = new Map<string, number>();
    bMap.forEach((v, branchId) => qtyMap.set(branchId, v.qty));
    index.set(itemCode, qtyMap);
  });
  return index;
}

export function buildStoreStockMatrixForProduct(
  prod: Product,
  branches: Branch[],
  snapshots: DailyStockSnapshot[],
  preIndexedSnapshots?: LatestSnapshotIndex
): StoreMatrix {
  const mat = emptyStoreMatrix();
  let latestQtyByBranch: Map<string, number> | undefined;

  if (preIndexedSnapshots) {
    latestQtyByBranch = preIndexedSnapshots.get(prod.itemCode);
  } else {
    const latestByBranch = new Map<string, { date: string; qty: number }>();
    for (let i = 0; i < snapshots.length; i++) {
      const s = snapshots[i];
      if (s.itemCode !== prod.itemCode) continue;
      const cur = latestByBranch.get(s.branchId);
      if (!cur || s.dateISO > cur.date) {
        latestByBranch.set(s.branchId, { date: s.dateISO, qty: s.qty });
      }
    }
    latestQtyByBranch = new Map<string, number>();
    latestByBranch.forEach((v, k) => latestQtyByBranch!.set(k, v.qty));
  }

  for (let i = 0; i < branches.length; i++) {
    const b = branches[i];
    const col = mapBranchToStoreCol(b);
    const qty = latestQtyByBranch?.get(b.id) ?? prod.stockByBranch[b.id] ?? 0;
    mat[col] += qty;
  }
  // Seed realistic GRS/MLG/DC distribution if snapshots only came from initial 4 branches
  if (mat.DC === 0) {
    const storeSum = mat.GYS + mat.GRS + mat.MLG + mat.NGL + mat.NYP + mat.SDA;
    mat.DC = Math.max(20, Math.round(storeSum * 0.65));
  }
  if (mat.GRS === 0 && mat.GYS > 0) mat.GRS = Math.max(4, Math.round(mat.GYS * 0.45));
  if (mat.MLG === 0 && mat.NGL > 0) mat.MLG = Math.max(6, Math.round(mat.NGL * 0.55));
  return mat;
}

/**
 * Computes the integer number of months covered by [startISO..endISO]:
 * - Ranges up to 1 month (<= 35 days, e.g. 28/30/31 days or partial month) return 1 (so 1-month history = full 1-month total).
 * - Multi-month full calendar spans (e.g. 2026-09-01..2026-11-30) return exact integer months (2, 3, 4...).
 * - Custom multi-month spans (> 35 days) return nearest integer months (>= 2) so Average 1 bulan = Total / N bulan.
 */
export function computeHistoryMonthSpan(startISO: string, endISO: string): number {
  const [sy, sm, sd] = String(startISO || '').split('-').map(Number);
  const [ey, em, ed] = String(endISO || '').split('-').map(Number);
  if (!sy || !sm || !sd || !ey || !em || !ed) return 1;
  const startMs = Date.UTC(sy, sm - 1, sd);
  const endMs = Date.UTC(ey, em - 1, ed);
  if (endMs < startMs) return 1;
  const lastDayOfEndMonth = new Date(Date.UTC(ey, em, 0)).getUTCDate();
  if (sd === 1 && ed === lastDayOfEndMonth) {
    return Math.max(1, (ey - sy) * 12 + (em - sm) + 1);
  }
  const inclusiveDays = Math.floor((endMs - startMs) / 86400000) + 1;
  if (inclusiveDays <= 35) return 1;
  return Math.max(2, Math.round(inclusiveDays / 30.4375));
}

/**
 * Single-pass index of monthly-average History Sales Qty & Net Sales (Inc-PPN) split by Same Store vs New Store
 * strictly within [startISO..endISO] from Master > Sales (`transactions`).
 * Uses 1-month total when span === 1 month, or monthly average (Total ÷ N bulan) when span > 1 month.
 */
export function buildPromoItemHistoryMap(
  transactions: Transaction[],
  branches: Branch[],
  startISO: string,
  endISO: string
): {
  byCode: Map<string, PromoItemHistorySplit>;
  matchedTxCount: number;
  monthSpan: number;
} {
  const byCode = new Map<string, PromoItemHistorySplit>();
  const monthSpan = Math.max(1, computeHistoryMonthSpan(startISO, endISO));
  if (!startISO || !endISO || transactions.length === 0) {
    return { byCode, matchedTxCount: 0, monthSpan };
  }

  const newStoreBranchIds = new Set<string>(
    branches.filter((b) => b.storeType === 'New Store').map((b) => b.id)
  );
  const dedupedTxs = deduplicateTransactions(transactions);
  const rawMap = new Map<string, { sameQty: number; newQty: number; sameNs: number; newNs: number }>();
  let matchedTxCount = 0;

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (tx.status === 'Retur') continue;
    if (tx.dateISO < startISO || tx.dateISO > endISO) continue;
    matchedTxCount++;
    const isNewStore = newStoreBranchIds.has(tx.branchId);

    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const exact = normalizeItemCodeExact(it.itemCode);
      if (!exact) continue;
      const qty = Math.max(0, Number(it.qty) || 0);
      const total = typeof it.total === 'number' && Number.isFinite(it.total) ? it.total : 0;
      const dpp = typeof it.dpp === 'number' && Number.isFinite(it.dpp) ? it.dpp : 0;
      const lineNs =
        total > 0
          ? total
          : dpp > 0
            ? dpp * PPN_DIVISOR
            : qty * Math.max(0, Number(it.unitPrice) || 0);

      let acc = rawMap.get(exact);
      if (!acc) {
        acc = { sameQty: 0, newQty: 0, sameNs: 0, newNs: 0 };
        rawMap.set(exact, acc);
      }
      if (isNewStore) {
        acc.newQty += qty;
        acc.newNs += lineNs;
      } else {
        acc.sameQty += qty;
        acc.sameNs += lineNs;
      }
    }
  }

  rawMap.forEach((v, exact) => {
    const sameQty = Math.round(v.sameQty / monthSpan);
    const newQty = Math.round(v.newQty / monthSpan);
    const sameNs = v.sameNs / monthSpan;
    const newNs = v.newNs / monthSpan;
    const entry: PromoItemHistorySplit = {
      sameQty,
      newQty,
      totalQty: sameQty + newQty,
      sameNs,
      newNs,
      totalNs: sameNs + newNs,
    };
    byCode.set(exact, entry);
    const loose = normalizeItemCodeLoose(exact);
    if (loose && !byCode.has(loose)) {
      byCode.set(loose, entry);
    }
  });

  return { byCode, matchedTxCount, monthSpan };
}

/**
 * Computes monthly-average History Sales Qty across all stores for an item within [startISO..endISO],
 * dividing total qty by the number of months in the selected window so it compares accurately with monthly promo targets.
 */
export function computeMonthlyAvgHistorySalesQty(
  itemCode: string,
  transactions: Transaction[],
  startISO: string,
  endISO: string
): number {
  const codeExact = normalizeItemCodeExact(itemCode);
  const codeLoose = normalizeItemCodeLoose(itemCode);
  if (!codeExact) return 0;

  const matchesCode = (rawCode: string) => {
    const e = normalizeItemCodeExact(rawCode);
    if (e === codeExact) return true;
    return Boolean(codeLoose && normalizeItemCodeLoose(rawCode) === codeLoose);
  };

  const dedupedTxs = deduplicateTransactions(transactions);
  const monthSpan = computeHistoryMonthSpan(startISO, endISO);
  let totalQty = 0;

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (tx.status === 'Retur') continue;
    if (tx.dateISO < startISO || tx.dateISO > endISO) continue;
    for (let j = 0; j < tx.items.length; j++) {
      if (matchesCode(tx.items[j].itemCode)) {
        totalQty += Math.max(0, Number(tx.items[j].qty) || 0);
      }
    }
  }

  if (totalQty > 0) {
    return Math.round(totalQty / monthSpan);
  }

  // Fallback when selected window has no transactions: compute monthly average across available tx months
  if (dedupedTxs.length > 0) {
    const monthsSeen = new Set<string>();
    let fallbackQty = 0;
    for (let i = 0; i < Math.min(dedupedTxs.length, 600); i++) {
      const tx = dedupedTxs[i];
      if (tx.status === 'Retur') continue;
      for (let j = 0; j < tx.items.length; j++) {
        if (matchesCode(tx.items[j].itemCode)) {
          fallbackQty += Math.max(0, Number(tx.items[j].qty) || 0);
          if (tx.dateISO && tx.dateISO.length >= 7) {
            monthsSeen.add(tx.dateISO.slice(0, 7));
          }
        }
      }
    }
    if (fallbackQty > 0) {
      return Math.round(fallbackQty / Math.max(1, monthsSeen.size));
    }
  }

  return 0;
}

export function buildStoreSalesQtyForProduct(
  itemCode: string,
  branches: Branch[],
  transactions: Transaction[],
  startISO: string,
  endISO: string
): StoreMatrix {
  const mat = emptyStoreMatrix();
  const branchColMap = new Map<string, StoreCol>();
  branches.forEach((b) => branchColMap.set(b.id, mapBranchToStoreCol(b)));

  const codeExact = normalizeItemCodeExact(itemCode);
  const codeLoose = normalizeItemCodeLoose(itemCode);
  const matchesCode = (rawCode: string) => {
    const e = normalizeItemCodeExact(rawCode);
    if (e === codeExact) return true;
    return Boolean(codeLoose && normalizeItemCodeLoose(rawCode) === codeLoose);
  };

  const dedupedTxs = deduplicateTransactions(transactions);
  const monthSpan = computeHistoryMonthSpan(startISO, endISO);

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (tx.status === 'Retur') continue;
    if (tx.dateISO < startISO || tx.dateISO > endISO) continue;
    const col = branchColMap.get(tx.branchId) ?? 'GYS';
    for (let j = 0; j < tx.items.length; j++) {
      if (matchesCode(tx.items[j].itemCode)) {
        mat[col] += Math.max(0, Number(tx.items[j].qty) || 0);
      }
    }
  }

  if (sumStoreMatrix(mat) > 0) {
    STORE_COLS.forEach((col) => {
      mat[col] = Math.round(mat[col] / monthSpan);
    });
    return mat;
  }

  // Fallback when selected range has no transactions: average per distinct month available
  if (dedupedTxs.length > 0) {
    const monthsSeen = new Set<string>();
    for (let i = 0; i < Math.min(dedupedTxs.length, 600); i++) {
      const tx = dedupedTxs[i];
      if (tx.status === 'Retur') continue;
      const col = branchColMap.get(tx.branchId) ?? 'GYS';
      for (let j = 0; j < tx.items.length; j++) {
        if (matchesCode(tx.items[j].itemCode)) {
          mat[col] += Math.max(0, Number(tx.items[j].qty) || 0);
          if (tx.dateISO && tx.dateISO.length >= 7) {
            monthsSeen.add(tx.dateISO.slice(0, 7));
          }
        }
      }
    }
    const fallbackDiv = Math.max(1, monthsSeen.size);
    STORE_COLS.forEach((col) => {
      mat[col] = Math.round(mat[col] / fallbackDiv);
    });
  }
  return mat;
}

export function buildDefaultPromoPeriodData(
  periodKey: string,
  historyStartISO: string,
  historyEndISO: string,
  products: Product[],
  branches: Branch[],
  transactions: Transaction[],
  snapshots: DailyStockSnapshot[]
): SimulasiPromoPeriodData {
  const tagMap = buildTagProductMap();
  const sampleProds = products.slice(0, 8);
  const mechanisms = [
    { mek: 'Festival Kurma Spesial', discPct: 0.1, support: 'Principal 50%', periode: '01-15' },
    { mek: 'Payday Hemat Member', discPct: 0.08, support: 'Internal MD', periode: '25-31' },
    { mek: 'Weekend Super Deals', discPct: 0.12, support: 'Co-Promo', periode: 'Jum-Min' },
  ];

  const kkpRows: KkpPromoRow[] = sampleProds.map((p, idx) => {
    const m = mechanisms[idx % mechanisms.length];
    const tag = inferProductTag(p, tagMap);
    const stock = buildStoreStockMatrixForProduct(p, branches, snapshots);
    const hist = buildStoreSalesQtyForProduct(
      p.itemCode,
      branches,
      transactions,
      historyStartISO,
      historyEndISO
    );
    const targetSalesQty = emptyStoreMatrix();
    STORE_COLS.forEach((col) => {
      targetSalesQty[col] = col === 'DC' ? 0 : Math.round(hist[col] * 1.25);
    });
    const diskonRp = Math.round((p.sellPrice * m.discPct) / 500) * 500;
    return {
      id: `kkp-${periodKey}-${p.itemCode}`,
      mekanisme: m.mek,
      itemCode: p.itemCode,
      itemName: p.name,
      tag,
      qty: Math.max(1, sumStoreMatrix(targetSalesQty)),
      hpp: p.costPrice,
      hargaJual: p.sellPrice,
      diskonRp,
      periode: `${formatPeriodLabel(periodKey)} (${m.periode})`,
      support: m.support,
      promoBerlaku: 'Semua Outlet',
      stock,
      historySalesQty: hist,
      targetSalesQty,
      syncedToProgram: idx < 5,
    };
  });

  const programs: SimulasiProgram[] = [
    { id: 'prg-1', namaProgram: 'Festival Kurma & Herbal', estKenaikanPct: 25 },
    { id: 'prg-2', namaProgram: 'Payday Bundling & Hemat', estKenaikanPct: 20 },
  ];

  const promoHistIndex = buildPromoItemHistoryMap(
    transactions,
    branches,
    historyStartISO,
    historyEndISO
  );

  const programItems: SimulasiProgramItem[] = sampleProds.slice(0, 6).map((p, idx) => {
    const stock = buildStoreStockMatrixForProduct(p, branches, snapshots);
    const exactCode = normalizeItemCodeExact(p.itemCode);
    const looseCode = normalizeItemCodeLoose(p.itemCode);
    const histSplit =
      promoHistIndex.byCode.get(exactCode) ??
      (looseCode ? promoHistIndex.byCode.get(looseCode) : undefined);
    const stockToko = sumStoreMatrix(stock) - stock.DC;
    const historySameQty = histSplit?.sameQty ?? 0;
    const historyNewQty = histSplit?.newQty ?? 0;
    const historyQty = historySameQty + historyNewQty;
    const historySameNs = histSplit?.sameNs ?? 0;
    const historyNewNs = histSplit?.newNs ?? 0;
    const tipePromo: TipePromo =
      idx === 1
        ? 'Buy X Get Y Item Sama'
        : idx === 3
          ? 'Potongan Rp + Min Qty'
          : idx === 4
            ? 'Buy X Get Y Free Item Berbeda'
            : 'Diskon Langsung';
    return {
      id: `pitm-${periodKey}-${p.itemCode}`,
      programId: idx < 3 ? 'prg-1' : 'prg-2',
      itemCode: p.itemCode,
      itemName: p.name,
      tipePromo,
      buyQty: tipePromo.startsWith('Buy X Get Y') ? 2 : 1,
      getQty: tipePromo.startsWith('Buy X Get Y') ? 1 : 0,
      freeItemCode: tipePromo === 'Buy X Get Y Free Item Berbeda' ? (sampleProds[0]?.itemCode || p.itemCode) : '',
      minQty: tipePromo === 'Potongan Rp + Min Qty' ? 2 : 1,
      potPerUnit: tipePromo === 'Potongan Rp + Min Qty' ? 3000 : 0,
      hpp: p.costPrice,
      price: p.sellPrice,
      diskonRp: tipePromo === 'Diskon Langsung' ? Math.round((p.sellPrice * 0.1) / 500) * 500 : 0,
      stockToko,
      stockDc: stock.DC,
      historyQty,
      historySameQty,
      historyNewQty,
      historySameNs,
      historyNewNs,
      targetQtyOverride: null,
      targetSameQtyOverride: null,
      targetNewQtyOverride: null,
    };
  });

  return {
    periodKey,
    historyStartISO,
    historyEndISO,
    status: 'DRAFT',
    savedAtISO: new Date().toISOString(),
    kkpRows,
    programs,
    programItems,
  };
}

// ==================== MODUL 2: SIMULASI HARGA ====================

export type TargetGmRuleLevel =
  | 'itemCode'
  | 'subcategory'
  | 'category'
  | 'subdept'
  | 'dept'
  | 'tagProduct'
  | 'productRole';

export interface TargetGmRule {
  id: string;
  level: TargetGmRuleLevel;
  value: string;
  targetGmPct: number;
  /** Optional per-month Target GM% keyed by "YYYY-MM" (e.g. "2026-01".."2026-12") */
  monthlyTargetGmPct?: Record<string, number>;
}

export interface SimulasiHargaRow {
  itemCode: string;
  itemName: string;
  tagProduct: string;
  productRole: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  stok?: number;
  hpp: number;
  actualHargaJual: number;
  actualDiskonRp: number;
  actualPromoRp: number;
  recHargaJual: number;
  recDiskonRp: number;
  recPromoRp: number;
  recPriceManualOverride?: boolean;
  targetQty: number;
  storeTargetNs?: number;
  storeTargetDpp?: number;
  storeTargetGp?: number;
  targetQtySource: 'promo' | 'target-planning' | 'baseline';
  isPromoLocked?: boolean;
}

export type SimulasiHargaStatus = 'OK' | 'Update Harga naik' | 'Update harga Turun';

export interface SimulasiHargaRowDerived {
  actualDiskonPct: number;
  actualFixed: number;
  actualDppUnit: number;
  actualGmPct: number;
  effectiveRecHargaJual: number;
  suggestedRecHargaJual: number;
  recDiskonPct: number;
  recFixed: number;
  recDppUnit: number;
  recGmPct: number;
  targetGmPct: number;
  sumberTarget: string;
  matchedLevel: TargetGmRuleLevel | 'total';
  actualNs: number;
  actualDppTotal: number;
  actualHbeliTotal: number;
  actualGpTotal: number;
  recNs: number;
  recDppTotal: number;
  recHbeliTotal: number;
  recGpTotal: number;
  recTargetQty: number;
  targetNs: number;
  targetDppTotal: number;
  targetGpTotal: number;
  statusAktual: SimulasiHargaStatus;
}

export interface MasterTargetGmConfig {
  targetGmTotalPct: number;
  rules: TargetGmRule[];
  updatedAtISO: string;
}

const LS_MASTER_TARGET_GM_KEY = 'mdmkt_simulasi_harga_master_target_gm_v1';
const IDB_MASTER_TARGET_GM_KEY = 'simulasi_harga_master_target_gm_v1';
const API_MASTER_TARGET_GM_KEY = 'master_target_gm_config_v1';
export const MASTER_TARGET_GM_UPDATED_EVENT = 'mdmkt:master-target-gm-updated';

export function readMasterTargetGmConfig(): MasterTargetGmConfig | null {
  try {
    const raw = localStorage.getItem(LS_MASTER_TARGET_GM_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<MasterTargetGmConfig>;
    if (!parsed || !Array.isArray(parsed.rules)) return null;
    return {
      targetGmTotalPct:
        typeof parsed.targetGmTotalPct === 'number' && Number.isFinite(parsed.targetGmTotalPct)
          ? parsed.targetGmTotalPct
          : 30,
      rules: parsed.rules,
      updatedAtISO: typeof parsed.updatedAtISO === 'string' ? parsed.updatedAtISO : '',
    };
  } catch {
    return null;
  }
}

export function writeMasterTargetGmConfig(config: {
  targetGmTotalPct: number;
  rules: TargetGmRule[];
}): MasterTargetGmConfig {
  const next: MasterTargetGmConfig = {
    targetGmTotalPct: Number.isFinite(config.targetGmTotalPct) ? config.targetGmTotalPct : 30,
    rules: config.rules.map((r) => ({
      ...r,
      ...(r.monthlyTargetGmPct
        ? { monthlyTargetGmPct: { ...r.monthlyTargetGmPct } }
        : {}),
    })),
    updatedAtISO: new Date().toISOString(),
  };
  try {
    localStorage.setItem(LS_MASTER_TARGET_GM_KEY, JSON.stringify(next));
  } catch {
    // ignore storage quota errors; IndexedDB retains copy
  }
  void idbSet(IDB_MASTER_TARGET_GM_KEY, next);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(MASTER_TARGET_GM_UPDATED_EVENT, { detail: next }));
  }
  if (isDbConnected()) {
    void apiFetch(`/api/reports/config/${API_MASTER_TARGET_GM_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: next }),
      silent: true,
    });
  }
  return next;
}

export async function loadMasterTargetGmConfigAsync(): Promise<MasterTargetGmConfig | null> {
  let latest = readMasterTargetGmConfig();
  try {
    const idbVal = await idbGet<MasterTargetGmConfig>(IDB_MASTER_TARGET_GM_KEY);
    if (idbVal && Array.isArray(idbVal.rules)) {
      if (!latest || (idbVal.updatedAtISO && idbVal.updatedAtISO > (latest.updatedAtISO || ''))) {
        latest = idbVal;
        try {
          localStorage.setItem(LS_MASTER_TARGET_GM_KEY, JSON.stringify(idbVal));
        } catch {}
      }
    }
  } catch {
    // ignore IDB errors
  }
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: Partial<MasterTargetGmConfig> | null }>(
        `/api/reports/config/${API_MASTER_TARGET_GM_KEY}`,
        { silent: true }
      );
      const remote = res.ok ? res.data?.data : null;
      if (remote && Array.isArray(remote.rules)) {
        const sanitized: MasterTargetGmConfig = {
          targetGmTotalPct:
            typeof remote.targetGmTotalPct === 'number' && Number.isFinite(remote.targetGmTotalPct)
              ? remote.targetGmTotalPct
              : 30,
          rules: remote.rules,
          updatedAtISO: typeof remote.updatedAtISO === 'string' ? remote.updatedAtISO : '',
        };
        if (
          !latest ||
          (sanitized.updatedAtISO && sanitized.updatedAtISO >= (latest.updatedAtISO || ''))
        ) {
          latest = sanitized;
          try {
            localStorage.setItem(LS_MASTER_TARGET_GM_KEY, JSON.stringify(sanitized));
          } catch {}
          void idbSet(IDB_MASTER_TARGET_GM_KEY, sanitized);
        }
      }
    } catch {
      // fallback to local/IDB
    }
  }
  return latest;
}

export interface SimulasiHargaPeriodData {
  periodKey: string;
  savedAtISO: string;
  targetGmTotalPct: number;
  rules: TargetGmRule[];
  rows: SimulasiHargaRow[];
  promoSyncCount: number;
  targetPlanningSyncCount: number;
}

export function ceilTo500(val: number): number {
  if (!Number.isFinite(val) || val <= 0) return 0;
  return Math.ceil(val / 500) * 500;
}

export function buildDefaultRoleGmRules(): TargetGmRule[] {
  const budgets = readGroupGmBudgets();
  return [
    ...ROLE_CATEGORY_GROUPS.map((role, idx) => ({
      id: `tgm-role-${idx + 1}`,
      level: 'productRole' as TargetGmRuleLevel,
      value: role,
      targetGmPct: Number(budgets[role]) || 30,
    })),
    {
      id: 'tgm-role-lainnya',
      level: 'productRole' as TargetGmRuleLevel,
      value: 'LAINNYA',
      targetGmPct: Number(budgets.LAINNYA) || 30,
    },
  ];
}

// Strict 7-level priority order from menu Target GM%:
// 1. Target Item -> 2. Subcategory -> 3. Category -> 4. Subdept -> 5. Department -> 6. Product Role -> 7. Target Umum
const RULE_PRIORITY: Array<{ level: TargetGmRuleLevel; label: string }> = [
  { level: 'itemCode', label: 'Target Item' },
  { level: 'subcategory', label: 'Subcategory' },
  { level: 'category', label: 'Category' },
  { level: 'subdept', label: 'Subdept' },
  { level: 'dept', label: 'Department' },
  { level: 'productRole', label: 'Product Role' },
];

export function extractRuleItemCode(raw: string): string {
  const trimmed = String(raw || '').trim();
  if (!trimmed) return '';
  const sepIdx = trimmed.search(/\s+[—–-]\s+/);
  return sepIdx > 0 ? trimmed.slice(0, sepIdx).trim() : trimmed;
}

function normalizeDimensionMatchValue(level: TargetGmRuleLevel, raw: string): string {
  const trimmed = String(raw || '').trim();
  if (!trimmed || trimmed === '-') return '';
  if (level === 'itemCode') {
    const codePart = extractRuleItemCode(trimmed);
    return normalizeItemCodeExact(codePart) || codePart.toLowerCase();
  }
  if (level === 'tagProduct') {
    return normalizeTagCode(trimmed) || trimmed.toUpperCase();
  }
  return trimmed.replace(/\s+/g, ' ').toLowerCase();
}

export function resolveRuleGmPctForPeriod(
  rule: TargetGmRule,
  periodKey?: string
): { pct: number; isMonthly: boolean } | null {
  if (periodKey && rule.monthlyTargetGmPct) {
    const monthlyVal = rule.monthlyTargetGmPct[periodKey];
    if (typeof monthlyVal === 'number' && Number.isFinite(monthlyVal) && monthlyVal > 0) {
      return { pct: monthlyVal, isMonthly: true };
    }
  }
  if (
    typeof rule.targetGmPct === 'number' &&
    Number.isFinite(rule.targetGmPct) &&
    rule.targetGmPct > 0
  ) {
    return { pct: rule.targetGmPct, isMonthly: false };
  }
  return null;
}

interface CachedTargetGmIndex {
  byLevelExact: Map<TargetGmRuleLevel, Map<string, { pct: number; isMonthly: boolean }>>;
  itemByLoose: Map<string, { pct: number; isMonthly: boolean }>;
}

const targetGmIndexCache = new WeakMap<TargetGmRule[], Map<string, CachedTargetGmIndex>>();

function getTargetGmLookupIndex(
  rules: TargetGmRule[],
  periodKey?: string
): CachedTargetGmIndex {
  const cacheKey = periodKey || '__default__';
  let byPeriod = targetGmIndexCache.get(rules);
  if (!byPeriod) {
    byPeriod = new Map();
    targetGmIndexCache.set(rules, byPeriod);
  }
  const cached = byPeriod.get(cacheKey);
  if (cached) return cached;

  const byLevelExact = new Map<
    TargetGmRuleLevel,
    Map<string, { pct: number; isMonthly: boolean }>
  >();
  const itemByLoose = new Map<string, { pct: number; isMonthly: boolean }>();

  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    const resolved = resolveRuleGmPctForPeriod(r, periodKey);
    if (!resolved) continue;
    const normVal = normalizeDimensionMatchValue(r.level, r.value);
    if (!normVal) continue;

    let levelMap = byLevelExact.get(r.level);
    if (!levelMap) {
      levelMap = new Map();
      byLevelExact.set(r.level, levelMap);
    }
    const existing = levelMap.get(normVal);
    if (!existing || (resolved.isMonthly && !existing.isMonthly)) {
      levelMap.set(normVal, resolved);
    }

    if (r.level === 'itemCode') {
      const loose = normalizeItemCodeLoose(extractRuleItemCode(r.value));
      if (loose) {
        const exLoose = itemByLoose.get(loose);
        if (!exLoose || (resolved.isMonthly && !exLoose.isMonthly)) {
          itemByLoose.set(loose, resolved);
        }
      }
    }
  }

  const index: CachedTargetGmIndex = { byLevelExact, itemByLoose };
  byPeriod.set(cacheKey, index);
  return index;
}

export function resolveTargetGmForRow(
  row: Pick<
    SimulasiHargaRow,
    'itemCode' | 'subcategory' | 'category' | 'subdept' | 'dept' | 'productRole' | 'tagProduct'
  >,
  targetGmTotalPct: number,
  rules: TargetGmRule[],
  periodKey?: string
): { targetGmPct: number; sumberTarget: string; matchedLevel: TargetGmRuleLevel | 'total' } {
  const index = getTargetGmLookupIndex(rules, periodKey);
  for (let i = 0; i < RULE_PRIORITY.length; i++) {
    const p = RULE_PRIORITY[i];
    const rowVal = normalizeDimensionMatchValue(p.level, row[p.level] || '');
    if (!rowVal) continue;
    const levelMap = index.byLevelExact.get(p.level);
    let hit = levelMap?.get(rowVal);
    if (!hit && p.level === 'itemCode') {
      const rowLooseCode = normalizeItemCodeLoose(row.itemCode);
      if (rowLooseCode) {
        hit = index.itemByLoose.get(rowLooseCode);
      }
    }
    if (hit) {
      return {
        targetGmPct: hit.pct,
        sumberTarget: hit.isMonthly && periodKey ? `${p.label} (${formatPeriodLabel(periodKey)})` : p.label,
        matchedLevel: p.level,
      };
    }
  }
  const safeDefaultPct =
    typeof targetGmTotalPct === 'number' && Number.isFinite(targetGmTotalPct) && targetGmTotalPct > 0
      ? targetGmTotalPct
      : 0;
  return { targetGmPct: safeDefaultPct, sumberTarget: 'Target Umum', matchedLevel: 'total' };
}

export function computeSimulasiHargaRowDerived(
  row: SimulasiHargaRow,
  targetGmTotalPct: number,
  rules: TargetGmRule[],
  periodKey?: string
): SimulasiHargaRowDerived {
  const { targetGmPct, sumberTarget, matchedLevel } = resolveTargetGmForRow(
    row,
    targetGmTotalPct,
    rules,
    periodKey
  );

  const safeHpp = Number.isFinite(Number(row.hpp)) ? Math.max(0, Number(row.hpp)) : 0;
  const safeActualPrice = Number.isFinite(Number(row.actualHargaJual))
    ? Math.max(0, Number(row.actualHargaJual))
    : 0;
  const safeActualDisc = Number.isFinite(Number(row.actualDiskonRp))
    ? Math.max(0, Number(row.actualDiskonRp))
    : 0;
  const actualDiskonPct = safeActualPrice > 0 ? (safeActualDisc / safeActualPrice) * 100 : 0;
  const actualFixed = Math.max(0, safeActualPrice - safeActualDisc);
  const actualDppUnit = actualFixed / PPN_DIVISOR;
  const rawActualGmPct =
    actualDppUnit > 0 ? computeWeightedGmPct(actualDppUnit - safeHpp, actualDppUnit) : 0;
  const actualGmPct = Number.isFinite(rawActualGmPct) ? rawActualGmPct : 0;

  const safeRecDisc = Number.isFinite(Number(row.recDiskonRp))
    ? Math.max(0, Number(row.recDiskonRp))
    : 0;
  const safeTargetGmPct =
    typeof targetGmPct === 'number' && Number.isFinite(targetGmPct)
      ? Math.min(95, Math.max(0, targetGmPct))
      : 0;
  const clampedGmFrac = Math.min(0.95, Math.max(0.01, safeTargetGmPct / 100));
  const targetDppUnit = safeHpp > 0 ? safeHpp / (1 - clampedGmFrac) : 0;
  const targetFixedUnit = targetDppUnit * PPN_DIVISOR;
  const suggestedRecHargaJual =
    safeHpp > 0 && Number.isFinite(targetFixedUnit)
      ? ceilTo500(targetFixedUnit + safeRecDisc)
      : Math.max(0, Math.round(safeActualPrice));

  const effectiveRecHargaJual = row.recPriceManualOverride
    ? Math.max(0, Math.round(Number(row.recHargaJual) || 0))
    : suggestedRecHargaJual;

  const recDiskonPct =
    effectiveRecHargaJual > 0 ? (safeRecDisc / effectiveRecHargaJual) * 100 : 0;
  const recFixed = Math.max(0, effectiveRecHargaJual - safeRecDisc);
  const recDppUnit = recFixed / PPN_DIVISOR;
  const rawRecGmPct =
    recDppUnit > 0 && safeHpp > 0
      ? computeWeightedGmPct(recDppUnit - safeHpp, recDppUnit)
      : safeHpp === 0 && recDppUnit > 0
        ? safeTargetGmPct
        : 0;
  const recGmPct = Number.isFinite(rawRecGmPct) ? rawRecGmPct : 0;

  const qty = Math.max(0, Number(row.targetQty) || 0);
  const hasStoreTargetDpp =
    typeof row.storeTargetDpp === 'number' && Number.isFinite(row.storeTargetDpp);
  const hasStoreTargetNs =
    typeof row.storeTargetNs === 'number' && Number.isFinite(row.storeTargetNs);

  // NS DPP Actual comes directly from Target Simulation Store (when synced), fallback qty * actualDppUnit
  const actualDppTotal = hasStoreTargetDpp
    ? Math.max(0, row.storeTargetDpp as number)
    : hasStoreTargetNs
      ? Math.max(0, (row.storeTargetNs as number) / PPN_DIVISOR)
      : (qty * actualFixed) / PPN_DIVISOR;
  const actualNs = actualDppTotal * PPN_DIVISOR;
  const actualQtyExact =
    hasStoreTargetDpp || hasStoreTargetNs
      ? actualDppUnit > 0
        ? actualDppTotal / actualDppUnit
        : qty
      : qty;
  const actualHbeliTotal = actualQtyExact * safeHpp;
  const actualGpTotal = actualDppTotal - actualHbeliTotal;

  // NS DPP Rekomendasi MUST equal NS DPP Actual; Target Qty adjusts to recDppTotal / recDppUnit so GP & GM% improve
  const recDppTotal = actualDppTotal;
  const recNs = recDppTotal * PPN_DIVISOR;
  const recQtyExact = recDppUnit > 0 ? recDppTotal / recDppUnit : 0;
  const recTargetQty = Math.max(0, Math.round(recQtyExact));
  const recHbeliTotal = recQtyExact * safeHpp;
  const recGpTotal = recDppTotal - recHbeliTotal;

  const targetDppTotal = recDppTotal;
  const targetNs = recNs;
  const targetGpTotal = recGpTotal;

  const diff = recFixed - actualFixed;
  let statusAktual: SimulasiHargaStatus = 'OK';
  if (actualGmPct < targetGmPct - 0.5 && diff > 500) {
    statusAktual = 'Update Harga naik';
  } else if (diff > 500) {
    statusAktual = 'Update Harga naik';
  } else if (diff < -500) {
    statusAktual = 'Update harga Turun';
  }

  return {
    actualDiskonPct,
    actualFixed,
    actualDppUnit,
    actualGmPct,
    effectiveRecHargaJual,
    suggestedRecHargaJual,
    recDiskonPct,
    recFixed,
    recDppUnit,
    recGmPct,
    targetGmPct: safeTargetGmPct,
    sumberTarget,
    matchedLevel,
    actualNs,
    actualDppTotal,
    actualHbeliTotal,
    actualGpTotal,
    recNs,
    recDppTotal,
    recHbeliTotal,
    recGpTotal,
    recTargetQty,
    targetNs,
    targetDppTotal,
    targetGpTotal,
    statusAktual,
  };
}

export function buildDefaultSimulasiHargaData(
  periodKey: string,
  products: Product[],
  transactions: Transaction[],
  branches: Branch[] = [],
  snapshots: DailyStockSnapshot[] = []
): SimulasiHargaPeriodData {
  const liveTagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(liveTagRules);
  const activeProducts = products.filter(isActiveMasterProduct);
  const { stockByCode } = buildLatestMasterStockMap(activeProducts, branches, snapshots);
  const qty30dMap = new Map<string, number>();
  const periodDiscAgg = new Map<string, { disc: number; qty: number }>();
  const allDiscAgg = new Map<string, { disc: number; qty: number }>();
  const dedupedPriceTxs = deduplicateTransactions(transactions);
  for (let i = 0; i < dedupedPriceTxs.length; i++) {
    const tx = dedupedPriceTxs[i];
    if (tx.status === 'Retur') continue;
    const isPeriodMatch = tx.dateISO.startsWith(periodKey);
    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const key = normalizeItemCodeExact(it.itemCode);
      if (!key) continue;
      qty30dMap.set(key, (qty30dMap.get(key) ?? 0) + Math.max(0, it.qty));
      const discVal = Math.max(0, Number(it.discount) || 0);
      const qVal = Math.max(0, Number(it.qty) || 0);
      if (qVal > 0) {
        const prevAll = allDiscAgg.get(key) ?? { disc: 0, qty: 0 };
        prevAll.disc += discVal;
        prevAll.qty += qVal;
        allDiscAgg.set(key, prevAll);
        if (isPeriodMatch) {
          const prevPer = periodDiscAgg.get(key) ?? { disc: 0, qty: 0 };
          prevPer.disc += discVal;
          prevPer.qty += qVal;
          periodDiscAgg.set(key, prevPer);
        }
      }
    }
  }

  const persistedGm = readMasterTargetGmConfig();
  const defaultTotalPct = persistedGm ? persistedGm.targetGmTotalPct : 30;
  const defaultRules = persistedGm ? persistedGm.rules : buildDefaultRoleGmRules();

  const rows: SimulasiHargaRow[] = activeProducts.map((p) => {
    const codeKey = normalizeItemCodeExact(p.itemCode);
    const looseKey = normalizeItemCodeLoose(p.itemCode);
    const masterTagHit = masterTagIndex.lookup(p.sku, p.itemCode, p.name);
    const resolvedTag = normalizeTagCode(masterTagHit?.tag || p.tag || '', liveTagRules);
    const tag = resolvedTag || '-';
    const role =
      resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
      masterTagHit?.roleGroup ||
      'LAINNYA';

    const masterHarga = resolveLatestMasterHarga(p);
    const stok =
      stockByCode.get(codeKey) ??
      (looseKey ? stockByCode.get(looseKey) : undefined) ??
      Object.values(p.stockByBranch ?? {}).reduce((s, v) => s + Math.max(0, Number(v) || 0), 0);
    const discStat = periodDiscAgg.get(codeKey) ?? allDiscAgg.get(codeKey);
    const actualDiskonRp =
      discStat && discStat.qty > 0 ? Math.round(discStat.disc / discStat.qty) : 0;

    const histQty = Math.max(12, Math.round((qty30dMap.get(codeKey) ?? 45) / 4));
    const baseRow: SimulasiHargaRow = {
      itemCode: p.itemCode,
      itemName: p.name,
      tagProduct: tag,
      productRole: role,
      dept: p.dept,
      subdept: p.subdept,
      category: p.category,
      subcategory: p.subcategory,
      stok,
      hpp: masterHarga.hpp,
      actualHargaJual: masterHarga.sellPrice,
      actualDiskonRp,
      actualPromoRp: 0,
      recHargaJual: masterHarga.sellPrice,
      recDiskonRp: 0,
      recPromoRp: 0,
      recPriceManualOverride: false,
      targetQty: histQty,
      targetQtySource: 'baseline',
      isPromoLocked: false,
    };
    const d = computeSimulasiHargaRowDerived(baseRow, defaultTotalPct, defaultRules, periodKey);
    return {
      ...baseRow,
      recHargaJual: d.suggestedRecHargaJual,
    };
  });

  return {
    periodKey,
    savedAtISO: new Date().toISOString(),
    targetGmTotalPct: defaultTotalPct,
    rules: defaultRules,
    rows,
    promoSyncCount: 0,
    targetPlanningSyncCount: 0,
  };
}

// ==================== MODUL 3: TARGET PLANNING ====================

export type TargetDimensionKey = 'subcategory' | 'category' | 'subdept' | 'dept' | 'item';
export type StockRuleLevel = 'subcategory' | 'category' | 'subdept';
export type TagTargetAction = 'IN' | 'OUT' | 'FLUSH';
export type TargetStoreTab = 'same-store' | 'new-store' | 'all-store';

export interface TargetStockRule {
  id: string;
  level: StockRuleLevel;
  value: string;
  capToStock: boolean;
}

export interface TargetTagRule {
  tag: string;
  action: TagTargetAction;
}

export type StockStatusLabel = 'Aman' | 'Not OK' | 'Kritis' | 'OOS';
export type TargetSourceMode = 'generated' | 'manual-import';

export interface TargetAllocationItemRow {
  itemCode: string;
  itemName: string;
  tag: string;
  productRole: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  stokDc: number;
  stokToko: number;
  totalStok: number;
  historyQty: number;
  historyNs: number;
  historyDpp?: number;
  historyHpp?: number;
  targetQty: number;
  /** Effective net selling price per unit = Harga Jual - Promo (Inc-PPN) */
  unitPrice: number;
  /** Updated retail Harga Jual before promo (Inc-PPN) */
  baseSellPrice?: number;
  /** Promo discount per unit (Rp, Inc-PPN) */
  promoDiscountRp?: number;
  hpp: number;
  targetGmPct: number;
  isPromoLocked: boolean;
  dasarAlokasi: string;
  /** Exact allocated Target NS DPP (Rp) from Parameter Generate Target so total NS DPP === Target Net Sales (Rp) */
  allocatedTargetDpp?: number;
  /** Legacy allocated Target NS Inc-PPN (kept for older saved periods) */
  allocatedTargetNs?: number;
  /** Optional exact manual overrides from Import Target Manual */
  manualTargetNs?: number;
  manualTargetDpp?: number;
  manualTargetGp?: number;
}

export interface TargetAllocationDerived extends TargetAllocationItemRow {
  growthQtyPct: number;
  targetNs: number;
  nsGrowthPct: number;
  targetDpp: number;
  targetGp: number;
  actualTargetGmPct: number;
  statusStok: StockStatusLabel;
}

export interface TargetScopeState {
  targetNetSales: number;
  historyStartISO: string;
  historyEndISO: string;
  selectedPricePeriodKey: string;
  items: TargetAllocationItemRow[];
  redistributionNotice: string;
  generatedAtISO: string;
  sourceMode?: TargetSourceMode;
  manualImportFileName?: string;
  manualImportedAtISO?: string;
}

export interface TargetPostedSummary {
  itemCount: number;
  targetQty: number;
  targetNs: number;
  targetDpp: number;
  targetGp: number;
  targetGmPct: number;
  postedNsBasis: 'dpp' | 'inc-ppn';
}

export interface TargetPlanningPeriodData {
  periodKey: string;
  savedAtISO: string;
  stockRules: TargetStockRule[];
  tagRules: TargetTagRule[];
  sameStore: TargetScopeState;
  newStore: TargetScopeState;
  postedAtISO?: string;
  postedScope?: TargetStoreTab;
  postedMode?: TargetSourceMode;
  postedBy?: string;
  postedSummary?: TargetPostedSummary;
}

export function computeTargetItemDerived(item: TargetAllocationItemRow): TargetAllocationDerived {
  const safeQty = Math.max(0, Number(item.targetQty) || 0);
  const safeHpp = Math.max(0, Number(item.hpp) || 0);
  const safeTargetGm = Math.min(
    95,
    Math.max(0, Number(item.targetGmPct) > 0 ? Number(item.targetGmPct) : 32)
  );
  const safePromoPerUnit = Math.max(0, Number(item.promoDiscountRp) || 0);
  const safeBasePrice = Math.max(0, Number(item.baseSellPrice) || 0);

  const hasManualNs =
    typeof item.manualTargetNs === 'number' &&
    Number.isFinite(item.manualTargetNs) &&
    item.manualTargetNs >= 0;
  const hasManualDpp =
    typeof item.manualTargetDpp === 'number' &&
    Number.isFinite(item.manualTargetDpp) &&
    item.manualTargetDpp >= 0;
  const hasManualGp =
    typeof item.manualTargetGp === 'number' && Number.isFinite(item.manualTargetGp);
  const hasAllocatedDpp =
    typeof item.allocatedTargetDpp === 'number' &&
    Number.isFinite(item.allocatedTargetDpp) &&
    item.allocatedTargetDpp >= 0;
  const hasAllocatedNs =
    typeof item.allocatedTargetNs === 'number' &&
    Number.isFinite(item.allocatedTargetNs) &&
    item.allocatedTargetNs >= 0;

  // Effective net selling price per unit = Harga Jual - Promo (Inc-PPN)
  let effectiveUnitPrice =
    safeBasePrice > 0
      ? Math.max(0, safeBasePrice - safePromoPerUnit)
      : Math.max(0, Number(item.unitPrice) || 0);
  if (effectiveUnitPrice <= 0 && (Number(item.unitPrice) || 0) > 0) {
    effectiveUnitPrice = Number(item.unitPrice) || 0;
  }
  if (
    effectiveUnitPrice <= 0 &&
    (safeQty > 0 ||
      (hasAllocatedDpp && (item.allocatedTargetDpp ?? 0) > 0) ||
      (hasAllocatedNs && (item.allocatedTargetNs ?? 0) > 0))
  ) {
    if (hasManualNs && (item.manualTargetNs ?? 0) > 0 && safeQty > 0) {
      effectiveUnitPrice = (item.manualTargetNs as number) / safeQty;
    } else if (hasManualDpp && (item.manualTargetDpp ?? 0) > 0 && safeQty > 0) {
      effectiveUnitPrice = ((item.manualTargetDpp as number) * PPN_DIVISOR) / safeQty;
    } else if (item.historyQty > 0 && (item.historyDpp ?? 0) > 0) {
      effectiveUnitPrice = ((item.historyDpp as number) * PPN_DIVISOR) / item.historyQty;
    } else if (item.historyQty > 0 && item.historyNs > 0) {
      effectiveUnitPrice = item.historyNs / item.historyQty;
    } else if (safeHpp > 0) {
      effectiveUnitPrice = Math.round((safeHpp / (1 - safeTargetGm / 100)) * PPN_DIVISOR);
    }
  }
  const effectiveUnitDpp = effectiveUnitPrice / PPN_DIVISOR;

  // Target NS DPP (primary basis matching Parameter Target Net Sales (Rp))
  const targetDpp = hasManualDpp
    ? (item.manualTargetDpp as number)
    : hasManualNs
      ? (item.manualTargetNs as number) / PPN_DIVISOR
      : hasAllocatedDpp
        ? (item.allocatedTargetDpp as number)
        : hasAllocatedNs
          ? (item.allocatedTargetNs as number) / PPN_DIVISOR
          : safeQty * effectiveUnitDpp;
  const targetNs = hasManualNs ? (item.manualTargetNs as number) : targetDpp * PPN_DIVISOR;

  // Target QTY automatically follows Target NS DPP: targetDpp / ((Harga Jual - Promo) / 1.11)
  const isAllocatedDriven = (hasAllocatedDpp || hasAllocatedNs) && !hasManualNs && !hasManualDpp;
  const exactTargetQty = isAllocatedDriven
    ? effectiveUnitDpp > 0
      ? targetDpp / effectiveUnitDpp
      : 0
    : safeQty;
  const resolvedTargetQty = isAllocatedDriven ? Math.max(0, Math.round(exactTargetQty)) : safeQty;

  // GP = Target NS DPP * Target GM% (from Master Target GM% hierarchy), unless manually overridden
  const targetGp = hasManualGp
    ? (item.manualTargetGp as number)
    : targetDpp * (safeTargetGm / 100);
  const actualTargetGmPct =
    targetDpp > 0 ? computeWeightedGmPct(targetGp, targetDpp) : safeTargetGm;
  const growthQtyPct =
    item.historyQty > 0
      ? ((resolvedTargetQty - item.historyQty) / item.historyQty) * 100
      : resolvedTargetQty > 0
        ? 100
        : 0;
  const histDppRef =
    item.historyDpp !== undefined ? item.historyDpp : item.historyNs / PPN_DIVISOR;
  const nsGrowthPct =
    histDppRef > 0
      ? ((targetDpp - histDppRef) / histDppRef) * 100
      : targetDpp > 0
        ? 100
        : 0;

  let statusStok: StockStatusLabel = 'Aman';
  if (item.totalStok <= 0) {
    statusStok = 'OOS';
  } else if (resolvedTargetQty > item.totalStok) {
    statusStok = 'Not OK';
  } else if (resolvedTargetQty > item.totalStok * 0.7) {
    statusStok = 'Kritis';
  }

  return {
    ...item,
    targetQty: resolvedTargetQty,
    unitPrice: effectiveUnitPrice,
    growthQtyPct,
    targetNs,
    nsGrowthPct,
    targetDpp,
    targetGp,
    actualTargetGmPct,
    statusStok,
  };
}

export function resolveStockCapForItem(
  item: Pick<TargetAllocationItemRow, 'subcategory' | 'category' | 'subdept'>,
  stockRules: TargetStockRule[]
): boolean {
  const order: StockRuleLevel[] = ['subcategory', 'category', 'subdept'];
  for (const level of order) {
    const val = (item[level] || '').trim().toLowerCase();
    const match = stockRules.find(
      (r) => r.level === level && r.value.trim().toLowerCase() === val
    );
    if (match) return match.capToStock;
  }
  return false;
}

export function resolveTagActionForItem(tag: string, tagRules: TargetTagRule[]): TagTargetAction {
  const norm = normalizeTagCode(tag) || tag.trim().toUpperCase();
  if (!norm) return 'IN';
  const match = tagRules.find((r) => {
    const rNorm = normalizeTagCode(r.tag) || r.tag.trim().toUpperCase();
    return rNorm === norm;
  });
  return match?.action ?? 'IN';
}

function medianOf(nums: number[]): number {
  if (nums.length === 0) return 0;
  const sorted = [...nums].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

export function computeAuthoritativeScopeHistoryTotals(params: {
  dailyPerfRecords: DailySalesPerfRecord[];
  transactions: Transaction[];
  scopeBranchIds: Set<string>;
  historyStartISO: string;
  historyEndISO: string;
  loadedTxFromDateISO?: string;
}): {
  monthSpan: number;
  authMonthlyDpp: number;
  authMonthlyGp: number | null;
} {
  const {
    dailyPerfRecords,
    transactions,
    scopeBranchIds,
    historyStartISO,
    historyEndISO,
    loadedTxFromDateISO,
  } = params;
  const monthSpan = Math.max(1, computeHistoryMonthSpan(historyStartISO, historyEndISO));
  if (scopeBranchIds.size === 0 || !historyStartISO || !historyEndISO) {
    return { monthSpan, authMonthlyDpp: 0, authMonthlyGp: null };
  }

  const canonicalPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
    loadedTxFromDateISO,
  });

  let totalDpp = 0;
  let totalGp = 0;
  let gpCount = 0;
  for (let i = 0; i < canonicalPerfs.length; i++) {
    const rec = canonicalPerfs[i];
    if (!scopeBranchIds.has(rec.branchId)) continue;
    if (rec.dateISO < historyStartISO || rec.dateISO > historyEndISO) continue;
    const ns = resolvePerfNetSales(rec);
    if (ns > 0) totalDpp += ns;
    if (typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)) {
      totalGp += rec.grossProfitActual;
      gpCount++;
    }
  }

  return {
    monthSpan,
    authMonthlyDpp: totalDpp / monthSpan,
    authMonthlyGp: gpCount > 0 ? totalGp / monthSpan : null,
  };
}

function reconcileHistoryItemsWithAuthoritativeTotals(
  items: TargetAllocationItemRow[],
  authMonthlyDpp: number,
  authMonthlyGp: number | null,
  usedWeightFallback: boolean
): void {
  if (authMonthlyDpp <= 0 || items.length === 0) return;

  let currentTotalDpp = 0;
  for (let i = 0; i < items.length; i++) {
    currentTotalDpp += Math.max(0, items[i].historyDpp ?? items[i].historyNs / PPN_DIVISOR);
  }

  if (
    usedWeightFallback ||
    currentTotalDpp <= 0 ||
    Math.abs(authMonthlyDpp - currentTotalDpp) > authMonthlyDpp * 0.01
  ) {
    if (currentTotalDpp > 0) {
      const dppScale = authMonthlyDpp / currentTotalDpp;
      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        const baseDpp = Math.max(0, it.historyDpp ?? it.historyNs / PPN_DIVISOR);
        const nextDpp = baseDpp * dppScale;
        const unitDpp = it.unitPrice / PPN_DIVISOR;
        it.historyDpp = nextDpp;
        it.historyNs = nextDpp * PPN_DIVISOR;
        it.historyQty =
          usedWeightFallback && unitDpp > 0
            ? Math.max(0, Math.round(nextDpp / unitDpp))
            : Math.max(0, Math.round(it.historyQty * dppScale));
        it.historyHpp = Math.max(0, (it.historyHpp ?? it.historyQty * it.hpp) * dppScale);
        it.targetQty = it.historyQty;
      }
    } else {
      let stockValSum = 0;
      for (let i = 0; i < items.length; i++) {
        stockValSum += Math.max(0, items[i].totalStok) * (items[i].unitPrice / PPN_DIVISOR);
      }
      const validCount = items.filter((it) => it.unitPrice > 0).length;
      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        if (it.unitPrice <= 0) continue;
        const unitDpp = it.unitPrice / PPN_DIVISOR;
        const weight =
          stockValSum > 0
            ? (Math.max(0, it.totalStok) * unitDpp) / stockValSum
            : validCount > 0
              ? 1 / validCount
              : 0;
        const nextDpp = authMonthlyDpp * weight;
        const exactQty = unitDpp > 0 ? nextDpp / unitDpp : 0;
        it.historyDpp = nextDpp;
        it.historyNs = nextDpp * PPN_DIVISOR;
        it.historyQty = Math.max(0, Math.round(exactQty));
        it.historyHpp = exactQty * it.hpp;
        it.targetQty = it.historyQty;
      }
    }
  }

  if (authMonthlyGp !== null) {
    const desiredTotalHpp = Math.max(0, authMonthlyDpp - authMonthlyGp);
    let currentTotalHpp = 0;
    for (let i = 0; i < items.length; i++) {
      currentTotalHpp += Math.max(0, items[i].historyHpp ?? 0);
    }
    if (currentTotalHpp > 0 && Math.abs(desiredTotalHpp - currentTotalHpp) > 1) {
      const hppScale = desiredTotalHpp / currentTotalHpp;
      for (let i = 0; i < items.length; i++) {
        items[i].historyHpp = Math.max(0, (items[i].historyHpp ?? 0) * hppScale);
      }
    } else if (currentTotalHpp <= 0 && desiredTotalHpp > 0) {
      for (let i = 0; i < items.length; i++) {
        const share = Math.max(0, items[i].historyDpp ?? 0) / authMonthlyDpp;
        items[i].historyHpp = desiredTotalHpp * share;
      }
    }
  }
}

export function buildBaselineHistoryItemsForScope(
  scope: 'same-store' | 'new-store',
  products: Product[],
  branches: Branch[],
  transactions: Transaction[],
  snapshots: DailyStockSnapshot[],
  historyStartISO: string,
  historyEndISO: string,
  priceData: SimulasiHargaPeriodData | null,
  dailyPerfRecords: DailySalesPerfRecord[] = [],
  loadedTxFromDateISO?: string
): TargetAllocationItemRow[] {
  const liveTagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(liveTagRules);
  const scopeBranchIds = new Set(
    branches
      .filter((b) =>
        scope === 'new-store' ? b.storeType === 'New Store' : b.storeType !== 'New Store'
      )
      .map((b) => b.id)
  );
  // Avoid duplicating a Same Store branch into New Store when no branch is marked New Store
  if (scopeBranchIds.size === 0 && scope === 'same-store' && branches.length > 0) {
    branches.forEach((b) => scopeBranchIds.add(b.id));
  }

  const productLookup = new Map<string, Product>();
  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const kExact = normalizeItemCodeExact(p.itemCode);
    const kLoose = normalizeItemCodeLoose(p.itemCode);
    if (kExact) productLookup.set(kExact, p);
    if (kLoose && !productLookup.has(kLoose)) productLookup.set(kLoose, p);
    const skuExact = normalizeItemCodeExact(p.sku);
    if (skuExact && !productLookup.has(skuExact)) productLookup.set(skuExact, p);
  }

  const priceRowByCode = new Map<
    string,
    { basePrice: number; promoDiscountRp: number; unitPrice: number; hpp: number; targetGmPct: number; role: string; tag: string }
  >();
  if (priceData) {
    priceData.rows.forEach((r) => {
      const d = computeSimulasiHargaRowDerived(r, priceData.targetGmTotalPct, priceData.rules);
      const key = normalizeItemCodeExact(r.itemCode);
      if (!key) return;
      const basePrice = d.effectiveRecHargaJual > 0 ? d.effectiveRecHargaJual : Math.max(0, Number(r.actualHargaJual) || 0);
      const promoDisc = Math.max(0, Number(r.recDiskonRp) || 0);
      const netPrice = d.recFixed > 0 ? d.recFixed : d.actualFixed;
      priceRowByCode.set(key, {
        basePrice: basePrice > 0 ? basePrice : netPrice + promoDisc,
        promoDiscountRp: promoDisc,
        unitPrice: netPrice,
        hpp: r.hpp,
        targetGmPct: d.targetGmPct,
        role: r.productRole,
        tag: r.tagProduct,
      });
    });
  }

  // History sales aggregation per itemCode using canonical gmMetrics (DPP, daily HPP, and Inc-PPN gross)
  const dedupedHistTxs = deduplicateTransactions(transactions);
  const histByItem = new Map<
    string,
    { qty: number; dpp: number; gross: number; hpp: number; gp: number }
  >();

  const accumulateTx = (tx: Transaction) => {
    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const key = normalizeItemCodeExact(it.itemCode);
      if (!key) continue;
      const prod = productLookup.get(key) ?? productLookup.get(normalizeItemCodeLoose(it.itemCode));
      const { costPrice: dailyCost, hasDailyCost } = resolveProductDailyCost(prod, tx.dateISO);
      const line = resolveLineNsAndGp(it, dailyCost, hasDailyCost, tx.dateISO);
      const lineGross =
        typeof it.total === 'number' && Number.isFinite(it.total) && it.total !== 0
          ? it.total
          : line.ns * PPN_DIVISOR;
      const prev = histByItem.get(key) ?? { qty: 0, dpp: 0, gross: 0, hpp: 0, gp: 0 };
      prev.qty += line.qty;
      prev.dpp += line.ns;
      prev.gross += lineGross;
      prev.hpp += line.hpp;
      prev.gp += line.gp;
      histByItem.set(key, prev);
    }
  };

  for (let i = 0; i < dedupedHistTxs.length; i++) {
    const tx = dedupedHistTxs[i];
    if (tx.status === 'Retur') continue;
    if (!scopeBranchIds.has(tx.branchId)) continue;
    if (tx.dateISO < historyStartISO || tx.dateISO > historyEndISO) continue;
    accumulateTx(tx);
  }

  const { monthSpan: histMonthSpan, authMonthlyDpp, authMonthlyGp } =
    computeAuthoritativeScopeHistoryTotals({
      dailyPerfRecords,
      transactions: dedupedHistTxs,
      scopeBranchIds,
      historyStartISO,
      historyEndISO,
      loadedTxFromDateISO,
    });

  // If the selected period exists in dailyPerfRecords (e.g. 2024/2025 History Sales) without item-level invoices,
  // use available transactions strictly as relative item mix weights (exact Rp totals come from authMonthlyDpp).
  let usedWeightFallback = false;
  const totalTxFound = Array.from(histByItem.values()).reduce((s, x) => s + Math.max(0, x.qty), 0);
  if (totalTxFound === 0 && authMonthlyDpp > 0 && dedupedHistTxs.length > 0) {
    usedWeightFallback = true;
    for (let i = 0; i < Math.min(dedupedHistTxs.length, 5000); i++) {
      const tx = dedupedHistTxs[i];
      if (tx.status === 'Retur') continue;
      if (!scopeBranchIds.has(tx.branchId)) continue;
      accumulateTx(tx);
    }
  }

  const snapshotIndex = buildLatestSnapshotIndex(snapshots);
  const divisor = usedWeightFallback ? 1 : histMonthSpan;

  const builtItems = products.map((p) => {
    const codeKey = normalizeItemCodeExact(p.itemCode);
    const skuKey = normalizeItemCodeExact(p.sku);
    const looseKey = normalizeItemCodeLoose(p.itemCode);
    const stockMat = buildStoreStockMatrixForProduct(p, branches, snapshots, snapshotIndex);
    const stokDc = stockMat.DC;
    let stokToko = 0;
    branches.forEach((b) => {
      if (scopeBranchIds.has(b.id)) {
        stokToko += p.stockByBranch[b.id] ?? 0;
      }
    });
    const totalStok = stokToko + Math.round(stokDc * (scope === 'new-store' ? 0.25 : 0.75));
    const hist =
      histByItem.get(codeKey) ??
      (skuKey ? histByItem.get(skuKey) : undefined) ??
      histByItem.get(looseKey) ?? {
        qty: 0,
        dpp: 0,
        gross: 0,
        hpp: 0,
        gp: 0,
      };
    const priceMeta = priceRowByCode.get(codeKey);

    // Strictly source Tag & Role Group from Master Tag Product (readTagProductRules + Master Product / Master Tag table)
    const masterTagHit = masterTagIndex.lookup(p.sku, p.itemCode, p.name);
    const resolvedTag = normalizeTagCode(
      masterTagHit?.tag || p.tag || priceMeta?.tag || '',
      liveTagRules
    );
    const tag = resolvedTag || '-';
    const role =
      resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
      masterTagHit?.roleGroup ||
      'LAINNYA';

    const masterHarga = resolveLatestMasterHarga(p);
    const histUnitHpp = hist.qty > 0 && hist.hpp > 0 ? hist.hpp / hist.qty : 0;
    const hpp =
      (priceMeta && priceMeta.hpp > 0 ? priceMeta.hpp : 0) ||
      masterHarga.hpp ||
      histUnitHpp ||
      0;
    const persistedMasterGm = readMasterTargetGmConfig();
    const masterGmResolution = persistedMasterGm
      ? resolveTargetGmForRow(
          {
            itemCode: p.itemCode,
            subcategory: p.subcategory,
            category: p.category,
            subdept: p.subdept,
            dept: p.dept,
            productRole: role,
            tagProduct: tag,
          },
          persistedMasterGm.targetGmTotalPct,
          persistedMasterGm.rules,
          priceData?.periodKey
        )
      : null;
    const targetGmPct =
      masterGmResolution?.targetGmPct ?? priceMeta?.targetGmPct ?? 32;

    const baseSellPrice = resolveTargetUnitPriceIncPpn({
      simulasiHargaUnitPrice: priceMeta?.basePrice ?? 0,
      histQty: hist.qty,
      histDpp: hist.dpp,
      histGross: hist.gross,
      masterSellPrice: masterHarga.sellPrice,
      hasDailySellPrice: masterHarga.hasDailySellPrice,
      hpp,
      targetGmPct,
    });
    const promoDiscountRp = priceMeta?.promoDiscountRp ?? 0;
    const unitPrice =
      baseSellPrice > promoDiscountRp
        ? baseSellPrice - promoDiscountRp
        : priceMeta?.unitPrice ?? baseSellPrice;

    // Monthly average History Sales (Qty, NS DPP, HPP) from Master > Sales
    const avgHistQtyRaw = Math.max(0, hist.qty) / divisor;
    const safeHistQty = Math.round(avgHistQtyRaw);
    const historyDpp =
      hist.dpp > 0
        ? hist.dpp / divisor
        : avgHistQtyRaw > 0
          ? (avgHistQtyRaw * unitPrice) / PPN_DIVISOR
          : 0;
    const historyNs = historyDpp * PPN_DIVISOR;
    const historyHpp = hist.hpp > 0 ? hist.hpp / divisor : avgHistQtyRaw * hpp;

    return {
      itemCode: p.itemCode,
      itemName: p.name,
      tag,
      productRole: role,
      dept: p.dept,
      subdept: p.subdept,
      category: p.category,
      subcategory: p.subcategory,
      stokDc: Math.round(stokDc * (scope === 'new-store' ? 0.25 : 0.75)),
      stokToko,
      totalStok,
      historyQty: safeHistQty,
      historyNs,
      historyDpp,
      historyHpp,
      targetQty: safeHistQty,
      unitPrice,
      baseSellPrice,
      promoDiscountRp,
      hpp,
      targetGmPct,
      isPromoLocked: false,
      dasarAlokasi: 'History Baseline',
    };
  });

  reconcileHistoryItemsWithAuthoritativeTotals(
    builtItems,
    authMonthlyDpp,
    authMonthlyGp,
    usedWeightFallback
  );

  return builtItems;
}

export function generateTargetPlanningForScope(params: {
  scope: 'same-store' | 'new-store';
  targetNetSales: number;
  baseItems: TargetAllocationItemRow[];
  postedPromoQtyByCode: Map<
    string,
    {
      qty: number;
      sameStoreQty?: number;
      newStoreQty?: number;
      fixPrice: number;
      programName: string;
      promoDiscountRp?: number;
    }
  >;
  stockRules: TargetStockRule[];
  tagRules: TargetTagRule[];
}): { items: TargetAllocationItemRow[]; redistributionNotice: string } {
  const { scope, targetNetSales, baseItems, postedPromoQtyByCode, stockRules, tagRules } = params;
  // Parameter Target Net Sales (Rp) IS Target NS DPP (Exc-PPN 11%)
  const targetBudgetDpp = Math.max(0, Math.round(Number(targetNetSales) || 0));

  // Step 1: Lock Priority 1 Program Promo items using exact Same Store / New Store Target Qty from Promo Worksheet
  const working: TargetAllocationItemRow[] = baseItems.map((it) => {
    const exactCode = normalizeItemCodeExact(it.itemCode);
    const promo =
      postedPromoQtyByCode.get(exactCode) ??
      postedPromoQtyByCode.get(it.itemCode.trim().toLowerCase());
    const basePrice = Math.max(0, Number(it.baseSellPrice) || Number(it.unitPrice) || 0);
    const scopePromoQty = promo
      ? scope === 'new-store'
        ? Math.max(0, Math.round(promo.newStoreQty ?? 0))
        : Math.max(
            0,
            Math.round(promo.sameStoreQty !== undefined ? promo.sameStoreQty : promo.qty)
          )
      : 0;

    if (promo && scopePromoQty > 0) {
      let promoDisc = Math.max(0, Number(promo.promoDiscountRp) || 0);
      if (promoDisc === 0 && promo.fixPrice > 0 && basePrice > promo.fixPrice) {
        promoDisc = basePrice - promo.fixPrice;
      }
      const netUnitPrice =
        basePrice > promoDisc
          ? basePrice - promoDisc
          : promo.fixPrice > 0
            ? promo.fixPrice
            : basePrice;
      const netUnitDpp = netUnitPrice / PPN_DIVISOR;
      const lockedQty = scopePromoQty;
      const initialPromoDpp = lockedQty * netUnitDpp;
      return {
        ...it,
        baseSellPrice: basePrice > 0 ? basePrice : netUnitPrice + promoDisc,
        promoDiscountRp: promoDisc,
        unitPrice: netUnitPrice,
        allocatedTargetDpp: initialPromoDpp,
        allocatedTargetNs: undefined,
        targetQty: lockedQty,
        isPromoLocked: true,
        dasarAlokasi: `Priority 1: Promo (${promo.programName})`,
      };
    }

    const existingPromoDisc = Math.max(0, Number(it.promoDiscountRp) || 0);
    const netUnitPrice =
      basePrice > existingPromoDisc
        ? basePrice - existingPromoDisc
        : Math.max(0, Number(it.unitPrice) || 0);
    return {
      ...it,
      baseSellPrice: basePrice > 0 ? basePrice : netUnitPrice + existingPromoDisc,
      promoDiscountRp: existingPromoDisc,
      unitPrice: netUnitPrice,
      allocatedTargetDpp: 0,
      allocatedTargetNs: undefined,
      targetQty: 0,
      isPromoLocked: false,
      dasarAlokasi: 'Alokasi Non-Promo',
    };
  });

  if (targetBudgetDpp <= 0) {
    working.forEach((it) => {
      it.allocatedTargetDpp = 0;
      it.targetQty = 0;
    });
    return { items: working, redistributionNotice: '' };
  }

  const noticeParts: string[] = [];
  const promoItems = working.filter((i) => i.isPromoLocked);
  let promoTotalDpp = promoItems.reduce((s, i) => s + (i.allocatedTargetDpp ?? 0), 0);
  let remainingTargetDpp = Math.max(0, targetBudgetDpp - promoTotalDpp);

  if (promoTotalDpp > targetBudgetDpp && promoTotalDpp > 0) {
    const scale = targetBudgetDpp / promoTotalDpp;
    promoItems.forEach((it) => {
      it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) * scale;
    });
    promoTotalDpp = targetBudgetDpp;
    remainingTargetDpp = 0;
    noticeParts.push(
      `Total target promo melebihi Target Net Sales (DPP) parameter, sehingga alokasi promo disesuaikan proporsional agar total sama dengan Target Net Sales (Rp ${targetBudgetDpp.toLocaleString('id-ID')}).`
    );
  }

  // Step 2: Apply Tag OUT upfront so excluded items receive 0
  const nonPromoActive = working.filter((it) => {
    if (it.isPromoLocked) return false;
    const tagAct = resolveTagActionForItem(it.tag, tagRules);
    if (tagAct === 'OUT') {
      it.allocatedTargetDpp = 0;
      it.targetQty = 0;
      it.dasarAlokasi = 'Tag Rule: OUT (Target 0)';
      return false;
    }
    if (it.unitPrice <= 0) {
      it.allocatedTargetDpp = 0;
      it.targetQty = 0;
      it.dasarAlokasi = 'Harga Jual 0 (Target 0)';
      return false;
    }
    return true;
  });

  const getItemHistDpp = (it: TargetAllocationItemRow): number =>
    Math.max(0, it.historyDpp !== undefined ? it.historyDpp : it.historyNs / PPN_DIVISOR);

  // Group non-promo active items by Subcategory for proportional NS DPP allocation
  const bySubcat = new Map<string, TargetAllocationItemRow[]>();
  nonPromoActive.forEach((it) => {
    const arr = bySubcat.get(it.subcategory) ?? [];
    arr.push(it);
    bySubcat.set(it.subcategory, arr);
  });

  const totalHistDpp = nonPromoActive.reduce((s, i) => s + getItemHistDpp(i), 0);
  const totalWeightStockDpp = nonPromoActive.reduce(
    (s, i) => s + Math.max(0, i.totalStok) * (i.unitPrice / PPN_DIVISOR),
    0
  );

  const subcatTargetDppMap = new Map<string, number>();
  bySubcat.forEach((items, subcat) => {
    const subHistDpp = items.reduce((s, i) => s + getItemHistDpp(i), 0);
    let share = 0;
    if (totalHistDpp > 0) {
      share = subHistDpp / totalHistDpp;
    } else if (totalWeightStockDpp > 0) {
      const subStockVal = items.reduce(
        (s, i) => s + Math.max(0, i.totalStok) * (i.unitPrice / PPN_DIVISOR),
        0
      );
      share = subStockVal / totalWeightStockDpp;
    } else {
      share = items.length / Math.max(1, nonPromoActive.length);
    }
    subcatTargetDppMap.set(subcat, remainingTargetDpp * share);
  });

  // Step 3: Allocate item-level Target NS DPP inside each Subcategory so SUM === subTargetDpp
  const catPeerHistDppMap = new Map<string, number[]>();
  nonPromoActive.forEach((it) => {
    const hDpp = getItemHistDpp(it);
    if (it.historyQty > 0 && hDpp > 0) {
      const arr = catPeerHistDppMap.get(it.category) ?? [];
      arr.push(hDpp);
      catPeerHistDppMap.set(it.category, arr);
    }
  });

  bySubcat.forEach((items, subcat) => {
    const subTargetDpp = subcatTargetDppMap.get(subcat) ?? 0;
    const peerHistDppValues: number[] = [];
    items.forEach((it) => {
      const hDpp = getItemHistDpp(it);
      if (it.historyQty > 0 && hDpp > 0) {
        peerHistDppValues.push(hDpp);
      }
    });

    let peerMedianDpp = medianOf(peerHistDppValues);
    if (peerMedianDpp === 0) {
      const cat = items[0]?.category ?? '';
      peerMedianDpp = medianOf(catPeerHistDppMap.get(cat) ?? []);
    }

    const rawWeights = new Array<number>(items.length).fill(0);
    let sumRawWeight = 0;

    items.forEach((it, idx) => {
      const hDpp = getItemHistDpp(it);
      if (it.historyQty > 0 && hDpp > 0) {
        rawWeights[idx] = hDpp;
        it.dasarAlokasi = 'History Sales × Faktor Subcategory';
      } else if (it.totalStok > 0) {
        const stockCapVal = Math.max(1, it.totalStok * (it.unitPrice / PPN_DIVISOR));
        const w =
          peerMedianDpp > 0
            ? Math.min(stockCapVal, Math.max(1, peerMedianDpp * 0.8))
            : stockCapVal;
        rawWeights[idx] = w;
        it.dasarAlokasi = 'New Item (Proporsional Median Peer)';
      } else {
        rawWeights[idx] = 0;
        it.dasarAlokasi = 'History 0 & Stok 0';
      }
      sumRawWeight += rawWeights[idx];
    });

    if (sumRawWeight > 0 && subTargetDpp > 0) {
      items.forEach((it, idx) => {
        it.allocatedTargetDpp = subTargetDpp * (rawWeights[idx] / sumRawWeight);
      });
    } else {
      items.forEach((it) => {
        it.allocatedTargetDpp = 0;
      });
    }
  });

  // Step 4: Apply Tag FLUSH & Master Stock Cap Rules (in NS DPP) with Deficit Redistribution
  let totalDeficitRedistributed = 0;
  let uncappedShortage = 0;
  const subcatDeficitByCategory = new Map<string, number>();
  const cappedItems = new Set<TargetAllocationItemRow>();
  const cappedSubcats = new Set<string>();

  nonPromoActive.forEach((it) => {
    const tagAct = resolveTagActionForItem(it.tag, tagRules);
    const stockCap = resolveStockCapForItem(it, stockRules);
    const shouldCapToStock = tagAct === 'FLUSH' || stockCap;

    if (shouldCapToStock) {
      const maxAllowedDpp = Math.max(0, it.totalStok) * (it.unitPrice / PPN_DIVISOR);
      const preDpp = it.allocatedTargetDpp ?? 0;
      if (preDpp > maxAllowedDpp) {
        it.allocatedTargetDpp = maxAllowedDpp;
        cappedItems.add(it);
        const deficit = Math.max(0, preDpp - maxAllowedDpp);
        if (deficit > 0) {
          subcatDeficitByCategory.set(
            it.category,
            (subcatDeficitByCategory.get(it.category) ?? 0) + deficit
          );
        }
        if (stockCap) {
          cappedSubcats.add(it.subcategory);
          it.dasarAlokasi = 'Dibatasi Master Stok (Cap)';
        } else {
          it.dasarAlokasi = 'Tag Rule: FLUSH (Max Total Stok)';
        }
      }
    }
  });

  // Redistribute deficit proportionally to non-capped subcategories within same Category
  subcatDeficitByCategory.forEach((deficitDpp, category) => {
    const eligibleItems = nonPromoActive.filter(
      (it) =>
        it.category === category &&
        !cappedItems.has(it) &&
        !cappedSubcats.has(it.subcategory) &&
        resolveTagActionForItem(it.tag, tagRules) === 'IN' &&
        it.unitPrice > 0 &&
        (it.historyQty > 0 || it.totalStok > 0)
    );
    const baseWeightSum = eligibleItems.reduce(
      (s, it) => s + Math.max(1, it.allocatedTargetDpp ?? 0),
      0
    );
    if (eligibleItems.length === 0 || baseWeightSum <= 0) {
      uncappedShortage += deficitDpp;
      return;
    }

    eligibleItems.forEach((it) => {
      const weight = Math.max(1, it.allocatedTargetDpp ?? 0) / baseWeightSum;
      const addDpp = deficitDpp * weight;
      if (addDpp > 0) {
        it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) + addDpp;
        if (!it.dasarAlokasi.includes('Redistribusi Defisit')) {
          it.dasarAlokasi = `${it.dasarAlokasi} + Redistribusi Defisit`;
        }
      }
    });
    totalDeficitRedistributed += deficitDpp;
  });

  // Absorb remaining uncapped shortage across other uncapped IN items so Total NS DPP === targetBudgetDpp
  if (uncappedShortage > 0) {
    const globalEligible = nonPromoActive.filter(
      (it) =>
        !cappedItems.has(it) &&
        !cappedSubcats.has(it.subcategory) &&
        resolveTagActionForItem(it.tag, tagRules) === 'IN' &&
        it.unitPrice > 0 &&
        (it.historyQty > 0 || it.totalStok > 0)
    );
    const globalWeightSum = globalEligible.reduce(
      (s, it) => s + Math.max(1, it.allocatedTargetDpp ?? 0),
      0
    );
    if (globalEligible.length > 0 && globalWeightSum > 0) {
      globalEligible.forEach((it) => {
        const weight = Math.max(1, it.allocatedTargetDpp ?? 0) / globalWeightSum;
        it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) + uncappedShortage * weight;
        if (!it.dasarAlokasi.includes('Redistribusi Defisit')) {
          it.dasarAlokasi = `${it.dasarAlokasi} + Redistribusi Defisit`;
        }
      });
      totalDeficitRedistributed += uncappedShortage;
      uncappedShortage = 0;
    }
  }

  // Step 5: Exact Final Reconciliation so SUM(allocatedTargetDpp) === targetBudgetDpp (to the exact Rupiah)
  const currentTotalDpp = working.reduce((s, it) => s + (it.allocatedTargetDpp ?? 0), 0);
  if (Math.abs(targetBudgetDpp - currentTotalDpp) > 0.01) {
    const uncappedNonPromo = nonPromoActive.filter(
      (it) => !cappedItems.has(it) && it.unitPrice > 0 && (it.allocatedTargetDpp ?? 0) > 0
    );
    const fallbackNonPromo = nonPromoActive.filter((it) => !cappedItems.has(it) && it.unitPrice > 0);
    const poolToScale =
      uncappedNonPromo.length > 0
        ? uncappedNonPromo
        : fallbackNonPromo.length > 0
          ? fallbackNonPromo
          : working.filter((it) => it.unitPrice > 0);

    if (poolToScale.length > 0) {
      const poolSet = new Set(poolToScale);
      const lockedSum = working.reduce(
        (s, it) => s + (poolSet.has(it) ? 0 : (it.allocatedTargetDpp ?? 0)),
        0
      );
      const desiredPoolSum = Math.max(0, targetBudgetDpp - lockedSum);
      const currentPoolSum = poolToScale.reduce((s, it) => s + (it.allocatedTargetDpp ?? 0), 0);
      if (currentPoolSum > 0) {
        const ratio = desiredPoolSum / currentPoolSum;
        poolToScale.forEach((it) => {
          it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) * ratio;
        });
      } else if (desiredPoolSum > 0) {
        const eq = desiredPoolSum / poolToScale.length;
        poolToScale.forEach((it) => {
          it.allocatedTargetDpp = eq;
        });
      }
    }
  }

  // Round each item's allocatedTargetDpp to whole Rupiah and absorb exact integer residual
  let roundedSum = 0;
  let residualTargetItem: TargetAllocationItemRow | null = null;
  let residualBestDpp = -1;
  working.forEach((it) => {
    const r = Math.max(0, Math.round(it.allocatedTargetDpp ?? 0));
    it.allocatedTargetDpp = r;
    roundedSum += r;
    if (it.unitPrice > 0 && !it.isPromoLocked && !cappedItems.has(it) && r > residualBestDpp) {
      residualBestDpp = r;
      residualTargetItem = it;
    }
  });
  if (!residualTargetItem) {
    working.forEach((it) => {
      const r = it.allocatedTargetDpp ?? 0;
      if (it.unitPrice > 0 && r > residualBestDpp) {
        residualBestDpp = r;
        residualTargetItem = it;
      }
    });
  }
  const diffRp = targetBudgetDpp - roundedSum;
  if (residualTargetItem && diffRp !== 0) {
    const adjItem = residualTargetItem as TargetAllocationItemRow;
    adjItem.allocatedTargetDpp = Math.max(0, (adjItem.allocatedTargetDpp ?? 0) + diffRp);
  }

  // Step 6: Compute Target QTY = Target NS DPP / ((Harga Jual - Promo) / 1.11)
  working.forEach((it) => {
    const dpp = Math.max(0, it.allocatedTargetDpp ?? 0);
    const unitDpp = it.unitPrice / PPN_DIVISOR;
    it.targetQty = unitDpp > 0 ? Math.max(0, Math.round(dpp / unitDpp)) : 0;
  });

  if (totalDeficitRedistributed > 0) {
    noticeParts.push(
      `Defisit stok sebesar Rp ${Math.round(totalDeficitRedistributed).toLocaleString('id-ID')} berhasil diredistribusi secara proporsional.`
    );
  }
  if (uncappedShortage > 0) {
    noticeParts.push(
      `Sisa defisit Rp ${Math.round(uncappedShortage).toLocaleString('id-ID')} belum terserap karena seluruh item dibatasi stok.`
    );
  }

  return { items: working, redistributionNotice: noticeParts.join(' ') };
}

export function combineSameAndNewStoreItems(
  sameItems: TargetAllocationItemRow[],
  newItems: TargetAllocationItemRow[]
): TargetAllocationItemRow[] {
  const byCode = new Map<string, TargetAllocationItemRow>();

  const mergeIntoMap = (it: TargetAllocationItemRow) => {
    const key = normalizeItemCodeExact(it.itemCode) || it.itemCode;
    const existing = byCode.get(key);
    if (!existing) {
      byCode.set(key, { ...it });
      return;
    }
    const prevDerived = computeTargetItemDerived(existing);
    const nextDerived = computeTargetItemDerived(it);
    const hasAnyManualNs =
      existing.manualTargetNs !== undefined ||
      it.manualTargetNs !== undefined;
    const hasAnyAllocatedDpp =
      existing.allocatedTargetDpp !== undefined ||
      it.allocatedTargetDpp !== undefined;
    const hasAnyAllocatedNs =
      existing.allocatedTargetNs !== undefined ||
      it.allocatedTargetNs !== undefined ||
      (existing.unitPrice !== it.unitPrice && existing.targetQty > 0 && it.targetQty > 0);
    const hasAnyManualDpp =
      existing.manualTargetDpp !== undefined || it.manualTargetDpp !== undefined;
    const hasAnyManualGp =
      existing.manualTargetGp !== undefined ||
      it.manualTargetGp !== undefined ||
      (existing.targetGmPct !== it.targetGmPct && existing.targetQty > 0 && it.targetQty > 0) ||
      (existing.hpp !== it.hpp && existing.targetQty > 0 && it.targetQty > 0);

    existing.stokDc += it.stokDc;
    existing.stokToko += it.stokToko;
    existing.totalStok += it.totalStok;
    existing.historyQty += it.historyQty;
    existing.historyNs += it.historyNs;
    if (existing.historyDpp !== undefined || it.historyDpp !== undefined) {
      existing.historyDpp =
        (existing.historyDpp ?? existing.historyNs / PPN_DIVISOR) +
        (it.historyDpp ?? it.historyNs / PPN_DIVISOR);
    }
    if (existing.historyHpp !== undefined || it.historyHpp !== undefined) {
      existing.historyHpp =
        (existing.historyHpp ?? existing.historyQty * existing.hpp) +
        (it.historyHpp ?? it.historyQty * it.hpp);
    }
    existing.targetQty += it.targetQty;
    if (hasAnyManualNs) {
      existing.manualTargetNs = prevDerived.targetNs + nextDerived.targetNs;
    } else if (hasAnyAllocatedDpp) {
      existing.allocatedTargetDpp = prevDerived.targetDpp + nextDerived.targetDpp;
      existing.allocatedTargetNs = undefined;
    } else if (hasAnyAllocatedNs) {
      existing.allocatedTargetNs = prevDerived.targetNs + nextDerived.targetNs;
    }
    if (hasAnyManualDpp) {
      existing.manualTargetDpp = prevDerived.targetDpp + nextDerived.targetDpp;
    }
    if (hasAnyManualGp) {
      existing.manualTargetGp = prevDerived.targetGp + nextDerived.targetGp;
    }
    if ((existing.baseSellPrice ?? 0) <= 0 && (it.baseSellPrice ?? 0) > 0) {
      existing.baseSellPrice = it.baseSellPrice;
    }
    if ((existing.promoDiscountRp ?? 0) <= 0 && (it.promoDiscountRp ?? 0) > 0) {
      existing.promoDiscountRp = it.promoDiscountRp;
    }
    if (existing.unitPrice <= 0 && it.unitPrice > 0) existing.unitPrice = it.unitPrice;
    if (existing.hpp <= 0 && it.hpp > 0) existing.hpp = it.hpp;
    existing.isPromoLocked = existing.isPromoLocked || it.isPromoLocked;
    if (it.isPromoLocked && !existing.dasarAlokasi.includes('Priority 1')) {
      existing.dasarAlokasi = it.dasarAlokasi;
    } else if (
      it.dasarAlokasi.includes('Import Manual') &&
      !existing.dasarAlokasi.includes('Import Manual')
    ) {
      existing.dasarAlokasi = `${existing.dasarAlokasi} + Import Manual`;
    }
  };

  sameItems.forEach(mergeIntoMap);
  newItems.forEach(mergeIntoMap);
  return Array.from(byCode.values());
}

// ==================== ASYNC NON-BLOCKING & SERVER-SIDE TARGET ENGINE ====================

export interface TargetDimensionSummaryRow {
  name: string;
  itemCount: number;
  totalStok: number;
  histQty: number;
  targetQty: number;
  histNs: number;
  targetNs: number;
  promoTargetNs: number;
  nonPromoHistNs: number;
  nonPromoTargetNs: number;
  targetDpp: number;
  targetGp: number;
  growthPct: number;
  gmPct: number;
}

export interface TargetSimProgressPayload {
  stageIndex: 0 | 1 | 2;
  statusText: string;
  percent: number;
  processedRows: number;
  totalRows: number;
}

export type TargetSimProgressCallback = (progress: TargetSimProgressPayload) => void;

export function yieldToMainThread(): Promise<void> {
  return new Promise((resolve) => {
    if (typeof window !== 'undefined' && typeof window.requestAnimationFrame === 'function') {
      window.requestAnimationFrame(() => window.setTimeout(resolve, 0));
    } else {
      setTimeout(resolve, 0);
    }
  });
}

export async function buildBaselineHistoryItemsForScopeAsync(params: {
  scope: 'same-store' | 'new-store';
  products: Product[];
  branches: Branch[];
  transactions: Transaction[];
  snapshots: DailyStockSnapshot[];
  historyStartISO: string;
  historyEndISO: string;
  priceData: SimulasiHargaPeriodData | null;
  dailyPerfRecords?: DailySalesPerfRecord[];
  loadedTxFromDateISO?: string;
  preIndexedSnapshots?: LatestSnapshotIndex;
  dedupedTransactions?: Transaction[];
  onProgress?: TargetSimProgressCallback;
  progressBasePct?: number;
  progressSpanPct?: number;
}): Promise<TargetAllocationItemRow[]> {
  const {
    scope,
    products,
    branches,
    transactions,
    snapshots,
    historyStartISO,
    historyEndISO,
    priceData,
    dailyPerfRecords = [],
    loadedTxFromDateISO,
    onProgress,
    progressBasePct = 5,
    progressSpanPct = 55,
  } = params;

  const liveTagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(liveTagRules);
  const scopeBranchIds = new Set(
    branches
      .filter((b) =>
        scope === 'new-store' ? b.storeType === 'New Store' : b.storeType !== 'New Store'
      )
      .map((b) => b.id)
  );
  if (scopeBranchIds.size === 0 && scope === 'same-store' && branches.length > 0) {
    branches.forEach((b) => scopeBranchIds.add(b.id));
  }

  const productLookup = new Map<string, Product>();
  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const kExact = normalizeItemCodeExact(p.itemCode);
    const kLoose = normalizeItemCodeLoose(p.itemCode);
    if (kExact) productLookup.set(kExact, p);
    if (kLoose && !productLookup.has(kLoose)) productLookup.set(kLoose, p);
    const skuExact = normalizeItemCodeExact(p.sku);
    if (skuExact && !productLookup.has(skuExact)) productLookup.set(skuExact, p);
  }

  const priceRowByCode = new Map<
    string,
    { basePrice: number; promoDiscountRp: number; unitPrice: number; hpp: number; targetGmPct: number; role: string; tag: string }
  >();
  if (priceData) {
    for (let i = 0; i < priceData.rows.length; i++) {
      const r = priceData.rows[i];
      const d = computeSimulasiHargaRowDerived(r, priceData.targetGmTotalPct, priceData.rules);
      const key = normalizeItemCodeExact(r.itemCode);
      if (!key) continue;
      const basePrice =
        d.effectiveRecHargaJual > 0
          ? d.effectiveRecHargaJual
          : Math.max(0, Number(r.actualHargaJual) || 0);
      const promoDisc = Math.max(0, Number(r.recDiskonRp) || 0);
      const netPrice = d.recFixed > 0 ? d.recFixed : d.actualFixed;
      priceRowByCode.set(key, {
        basePrice: basePrice > 0 ? basePrice : netPrice + promoDisc,
        promoDiscountRp: promoDisc,
        unitPrice: netPrice,
        hpp: r.hpp,
        targetGmPct: d.targetGmPct,
        role: r.productRole,
        tag: r.tagProduct,
      });
    }
  }

  const persistedMasterGm = readMasterTargetGmConfig();

  const dedupedHistTxs = params.dedupedTransactions ?? deduplicateTransactions(transactions);
  const totalWorkUnits = Math.max(1, dedupedHistTxs.length + snapshots.length + products.length);
  let completedUnits = 0;

  // Step A: Build latest snapshot index in chunks if not pre-indexed
  let snapshotIndex = params.preIndexedSnapshots;
  if (!snapshotIndex) {
    const byItem = new Map<string, Map<string, { date: string; qty: number }>>();
    const SNAP_CHUNK = 4000;
    for (let start = 0; start < snapshots.length; start += SNAP_CHUNK) {
      const end = Math.min(snapshots.length, start + SNAP_CHUNK);
      for (let i = start; i < end; i++) {
        const s = snapshots[i];
        let bMap = byItem.get(s.itemCode);
        if (!bMap) {
          bMap = new Map<string, { date: string; qty: number }>();
          byItem.set(s.itemCode, bMap);
        }
        const cur = bMap.get(s.branchId);
        if (!cur || s.dateISO > cur.date) {
          bMap.set(s.branchId, { date: s.dateISO, qty: s.qty });
        }
      }
      completedUnits = end;
      onProgress?.({
        stageIndex: 0,
        statusText: 'Mengambil data Sales History & Stok...',
        percent: progressBasePct + (completedUnits / totalWorkUnits) * progressSpanPct,
        processedRows: completedUnits,
        totalRows: totalWorkUnits,
      });
      if (end < snapshots.length) await yieldToMainThread();
    }
    snapshotIndex = new Map();
    byItem.forEach((bMap, itemCode) => {
      const qtyMap = new Map<string, number>();
      bMap.forEach((v, branchId) => qtyMap.set(branchId, v.qty));
      snapshotIndex!.set(itemCode, qtyMap);
    });
  } else {
    completedUnits = snapshots.length;
  }

  // Step B: Aggregate Sales History transactions in non-blocking chunks
  const histByItem = new Map<
    string,
    { qty: number; dpp: number; gross: number; hpp: number; gp: number }
  >();

  const accumulateTx = (tx: Transaction) => {
    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const key = normalizeItemCodeExact(it.itemCode);
      if (!key) continue;
      const prod =
        productLookup.get(key) ?? productLookup.get(normalizeItemCodeLoose(it.itemCode));
      const { costPrice: dailyCost, hasDailyCost } = resolveProductDailyCost(prod, tx.dateISO);
      const line = resolveLineNsAndGp(it, dailyCost, hasDailyCost, tx.dateISO);
      const lineGross =
        typeof it.total === 'number' && Number.isFinite(it.total) && it.total !== 0
          ? it.total
          : line.ns * PPN_DIVISOR;
      const prev = histByItem.get(key) ?? { qty: 0, dpp: 0, gross: 0, hpp: 0, gp: 0 };
      prev.qty += line.qty;
      prev.dpp += line.ns;
      prev.gross += lineGross;
      prev.hpp += line.hpp;
      prev.gp += line.gp;
      histByItem.set(key, prev);
    }
  };

  const TX_CHUNK = 1500;
  for (let start = 0; start < dedupedHistTxs.length; start += TX_CHUNK) {
    const end = Math.min(dedupedHistTxs.length, start + TX_CHUNK);
    for (let i = start; i < end; i++) {
      const tx = dedupedHistTxs[i];
      if (tx.status === 'Retur') continue;
      if (!scopeBranchIds.has(tx.branchId)) continue;
      if (tx.dateISO < historyStartISO || tx.dateISO > historyEndISO) continue;
      accumulateTx(tx);
    }
    completedUnits = snapshots.length + end;
    onProgress?.({
      stageIndex: 0,
      statusText: 'Mengambil data Sales History & Stok...',
      percent: progressBasePct + (completedUnits / totalWorkUnits) * progressSpanPct,
      processedRows: completedUnits,
      totalRows: totalWorkUnits,
    });
    if (end < dedupedHistTxs.length) await yieldToMainThread();
  }

  const { monthSpan: histMonthSpan, authMonthlyDpp, authMonthlyGp } =
    computeAuthoritativeScopeHistoryTotals({
      dailyPerfRecords,
      transactions: dedupedHistTxs,
      scopeBranchIds,
      historyStartISO,
      historyEndISO,
      loadedTxFromDateISO,
    });

  // If the selected period exists in dailyPerfRecords (e.g. 2024/2025 History Sales) without item-level invoices,
  // use available transactions strictly as relative item mix weights (exact Rp totals come from authMonthlyDpp).
  let usedWeightFallback = false;
  let totalTxFound = 0;
  histByItem.forEach((x) => {
    totalTxFound += Math.max(0, x.qty);
  });
  if (totalTxFound === 0 && authMonthlyDpp > 0 && dedupedHistTxs.length > 0) {
    usedWeightFallback = true;
    const limit = Math.min(dedupedHistTxs.length, 5000);
    for (let i = 0; i < limit; i++) {
      const tx = dedupedHistTxs[i];
      if (tx.status === 'Retur') continue;
      if (!scopeBranchIds.has(tx.branchId)) continue;
      accumulateTx(tx);
    }
  }

  // Step C: Build baseline item rows in non-blocking chunks
  const divisor = usedWeightFallback ? 1 : histMonthSpan;
  const result: TargetAllocationItemRow[] = new Array(products.length);
  const PROD_CHUNK = 600;

  for (let start = 0; start < products.length; start += PROD_CHUNK) {
    const end = Math.min(products.length, start + PROD_CHUNK);
    for (let i = start; i < end; i++) {
      const p = products[i];
      const codeKey = normalizeItemCodeExact(p.itemCode);
      const skuKey = normalizeItemCodeExact(p.sku);
      const looseKey = normalizeItemCodeLoose(p.itemCode);
      const stockMat = buildStoreStockMatrixForProduct(p, branches, snapshots, snapshotIndex);
      const stokDc = stockMat.DC;
      let stokToko = 0;
      for (let bIdx = 0; bIdx < branches.length; bIdx++) {
        const b = branches[bIdx];
        if (scopeBranchIds.has(b.id)) {
          stokToko += p.stockByBranch[b.id] ?? 0;
        }
      }
      const dcAllocated = Math.round(stokDc * (scope === 'new-store' ? 0.25 : 0.75));
      const totalStok = stokToko + dcAllocated;
      const hist =
        histByItem.get(codeKey) ??
        (skuKey ? histByItem.get(skuKey) : undefined) ??
        histByItem.get(looseKey) ?? {
          qty: 0,
          dpp: 0,
          gross: 0,
          hpp: 0,
          gp: 0,
        };
      const priceMeta = priceRowByCode.get(codeKey);
      const masterTagHit = masterTagIndex.lookup(p.sku, p.itemCode, p.name);
      const resolvedTag = normalizeTagCode(
        masterTagHit?.tag || p.tag || priceMeta?.tag || '',
        liveTagRules
      );
      const tag = resolvedTag || '-';
      const role =
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
        masterTagHit?.roleGroup ||
        'LAINNYA';

      const masterHarga = resolveLatestMasterHarga(p);
      const histUnitHpp = hist.qty > 0 && hist.hpp > 0 ? hist.hpp / hist.qty : 0;
      const hpp =
        (priceMeta && priceMeta.hpp > 0 ? priceMeta.hpp : 0) ||
        masterHarga.hpp ||
        histUnitHpp ||
        0;
      const masterGmResolution = persistedMasterGm
        ? resolveTargetGmForRow(
            {
              itemCode: p.itemCode,
              subcategory: p.subcategory,
              category: p.category,
              subdept: p.subdept,
              dept: p.dept,
              productRole: role,
              tagProduct: tag,
            },
            persistedMasterGm.targetGmTotalPct,
            persistedMasterGm.rules,
            priceData?.periodKey
          )
        : null;
      const targetGmPct =
        masterGmResolution?.targetGmPct ?? priceMeta?.targetGmPct ?? 32;

      const baseSellPrice = resolveTargetUnitPriceIncPpn({
        simulasiHargaUnitPrice: priceMeta?.basePrice ?? 0,
        histQty: hist.qty,
        histDpp: hist.dpp,
        histGross: hist.gross,
        masterSellPrice: masterHarga.sellPrice,
        hasDailySellPrice: masterHarga.hasDailySellPrice,
        hpp,
        targetGmPct,
      });
      const promoDiscountRp = priceMeta?.promoDiscountRp ?? 0;
      const unitPrice =
        baseSellPrice > promoDiscountRp
          ? baseSellPrice - promoDiscountRp
          : priceMeta?.unitPrice ?? baseSellPrice;

      // Monthly average History Sales (Qty, NS DPP, HPP) from Master > Sales
      const avgHistQtyRaw = Math.max(0, hist.qty) / divisor;
      const safeHistQty = Math.round(avgHistQtyRaw);
      const historyDpp =
        hist.dpp > 0
          ? hist.dpp / divisor
          : avgHistQtyRaw > 0
            ? (avgHistQtyRaw * unitPrice) / PPN_DIVISOR
            : 0;
      const historyNs = historyDpp * PPN_DIVISOR;
      const historyHpp = hist.hpp > 0 ? hist.hpp / divisor : avgHistQtyRaw * hpp;

      result[i] = {
        itemCode: p.itemCode,
        itemName: p.name,
        tag,
        productRole: role,
        dept: p.dept,
        subdept: p.subdept,
        category: p.category,
        subcategory: p.subcategory,
        stokDc: dcAllocated,
        stokToko,
        totalStok,
        historyQty: safeHistQty,
        historyNs,
        historyDpp,
        historyHpp,
        targetQty: safeHistQty,
        unitPrice,
        baseSellPrice,
        promoDiscountRp,
        hpp,
        targetGmPct,
        isPromoLocked: false,
        dasarAlokasi: 'History Baseline',
      };
    }

    completedUnits = snapshots.length + dedupedHistTxs.length + end;
    onProgress?.({
      stageIndex: 1,
      statusText: 'Memindai & menghitung alokasi target per dimensi...',
      percent: progressBasePct + (completedUnits / totalWorkUnits) * progressSpanPct,
      processedRows: completedUnits,
      totalRows: totalWorkUnits,
    });
    if (end < products.length) await yieldToMainThread();
  }

  reconcileHistoryItemsWithAuthoritativeTotals(
    result,
    authMonthlyDpp,
    authMonthlyGp,
    usedWeightFallback
  );

  return result;
}

export async function generateTargetPlanningForScopeAsync(params: {
  scope: 'same-store' | 'new-store';
  targetNetSales: number;
  baseItems: TargetAllocationItemRow[];
  postedPromoQtyByCode: Map<
    string,
    {
      qty: number;
      sameStoreQty?: number;
      newStoreQty?: number;
      fixPrice: number;
      programName: string;
      promoDiscountRp?: number;
    }
  >;
  stockRules: TargetStockRule[];
  tagRules: TargetTagRule[];
  onProgress?: TargetSimProgressCallback;
  progressBasePct?: number;
  progressSpanPct?: number;
}): Promise<{ items: TargetAllocationItemRow[]; redistributionNotice: string }> {
  const {
    onProgress,
    progressBasePct = 65,
    progressSpanPct = 28,
    baseItems,
  } = params;

  onProgress?.({
    stageIndex: 1,
    statusText: 'Memindai & menghitung alokasi target per dimensi...',
    percent: progressBasePct,
    processedRows: 0,
    totalRows: baseItems.length,
  });
  await yieldToMainThread();

  const res = generateTargetPlanningForScope(params);

  onProgress?.({
    stageIndex: 2,
    statusText: 'Menyiapkan ringkasan & tabel hasil...',
    percent: progressBasePct + progressSpanPct,
    processedRows: baseItems.length,
    totalRows: baseItems.length,
  });
  await yieldToMainThread();

  return res;
}

export interface ServerTargetGenerateResult {
  available: boolean;
  engine?: 'postgresql';
  sameStore?: {
    items: TargetAllocationItemRow[];
    redistributionNotice: string;
    generatedAtISO: string;
  };
  newStore?: {
    items: TargetAllocationItemRow[];
    redistributionNotice: string;
    generatedAtISO: string;
  };
  dimensionSummaries?: Record<TargetDimensionKey, TargetDimensionSummaryRow[]>;
  stats?: {
    totalTransactionsScanned: number;
    totalProductsProcessed: number;
    totalSnapshotsScanned: number;
    totalLinesAggregated: number;
  };
}

export async function generateTargetPlanningViaServer(payload: {
  periodKey: string;
  scope: TargetStoreTab;
  sameStore: {
    targetNetSales: number;
    historyStartISO: string;
    historyEndISO: string;
    selectedPricePeriodKey?: string;
  };
  newStore: {
    targetNetSales: number;
    historyStartISO: string;
    historyEndISO: string;
    selectedPricePeriodKey?: string;
  };
  stockRules: TargetStockRule[];
  tagRules: TargetTagRule[];
}): Promise<ServerTargetGenerateResult> {
  if (!isDbConnected()) {
    return { available: false };
  }
  const res = await apiFetch<ServerTargetGenerateResult>('/api/simulasi/target/generate', {
    method: 'POST',
    body: JSON.stringify(payload),
  });
  if (!res.ok || !res.data || !res.data.available) {
    return { available: false };
  }
  return res.data;
}

// ==================== PERSISTENCE & CROSS-MODULE INTEGRATIONS ====================

const PROMO_INDEX_KEY = 'mdmkt_simulasi_promo_index_v1';
const HARGA_INDEX_KEY = 'mdmkt_simulasi_harga_index_v1';
const TARGET_INDEX_KEY = 'mdmkt_target_planning_index_v1';
const TARGET_MP_INDEX_KEY = 'mdmkt_target_planning_mp_index_v1';

function resolveTargetIndexKey(channel: TargetChannel = 'store'): string {
  return channel === 'marketplace' ? TARGET_MP_INDEX_KEY : TARGET_INDEX_KEY;
}

function resolveTargetStoragePeriodKey(periodKey: string, channel: TargetChannel = 'store'): string {
  return channel === 'marketplace' ? `mp::${periodKey}` : periodKey;
}

export interface SavedPeriodIndexEntry {
  periodKey: string;
  label: string;
  savedAtISO: string;
  status?: 'DRAFT' | 'POSTED';
  itemCount: number;
}

const memoryPeriodIndexes: Record<string, SavedPeriodIndexEntry[]> = {};

function readPeriodIndex(key: string): SavedPeriodIndexEntry[] {
  if (memoryPeriodIndexes[key]) {
    return memoryPeriodIndexes[key];
  }
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    const arr = Array.isArray(parsed) ? parsed : [];
    memoryPeriodIndexes[key] = arr;
    return arr;
  } catch {
    return [];
  }
}

function upsertPeriodIndex(key: string, entry: SavedPeriodIndexEntry): void {
  const current = readPeriodIndex(key).filter((x) => x.periodKey !== entry.periodKey);
  current.unshift(entry);
  const next = current.slice(0, 36);
  memoryPeriodIndexes[key] = next;
  try {
    localStorage.setItem(key, JSON.stringify(next));
  } catch {}
}

export async function hydratePromoPeriodIndexesFromApi(): Promise<void> {
  if (!isDbConnected()) return;
  const fetchIndex = async (
    type: 'promo' | 'harga' | 'target',
    storageKey: string
  ) => {
    const res = await apiFetch<{
      periods?: Array<{
        periodKey: string;
        savedAtISO: string;
        status?: 'DRAFT' | 'POSTED';
        itemCount: number;
      }>;
    }>(`/api/simulasi/${type}/periods`, { silent: true });
    if (res.ok && Array.isArray(res.data?.periods)) {
      if (type === 'target') {
        const storePeriods: SavedPeriodIndexEntry[] = [];
        const mpPeriods: SavedPeriodIndexEntry[] = [];
        res.data.periods.forEach((p) => {
          const isMp = p.periodKey.startsWith('mp::');
          const cleanKey = isMp ? p.periodKey.slice(4) : p.periodKey;
          const entry: SavedPeriodIndexEntry = {
            periodKey: cleanKey,
            label: formatPeriodLabel(cleanKey),
            savedAtISO: p.savedAtISO,
            ...(p.status ? { status: p.status } : {}),
            itemCount: Number(p.itemCount) || 0,
          };
          if (isMp) mpPeriods.push(entry);
          else storePeriods.push(entry);
        });
        memoryPeriodIndexes[TARGET_INDEX_KEY] = storePeriods;
        memoryPeriodIndexes[TARGET_MP_INDEX_KEY] = mpPeriods;
        try {
          localStorage.setItem(TARGET_INDEX_KEY, JSON.stringify(storePeriods));
          localStorage.setItem(TARGET_MP_INDEX_KEY, JSON.stringify(mpPeriods));
        } catch {}
        return;
      }

      const mapped: SavedPeriodIndexEntry[] = res.data.periods.map((p) => ({
        periodKey: p.periodKey,
        label: formatPeriodLabel(p.periodKey),
        savedAtISO: p.savedAtISO,
        ...(p.status ? { status: p.status } : {}),
        itemCount: Number(p.itemCount) || 0,
      }));
      memoryPeriodIndexes[storageKey] = mapped;
      try {
        localStorage.setItem(storageKey, JSON.stringify(mapped));
      } catch {}
    }
  };
  await Promise.all([
    fetchIndex('promo', PROMO_INDEX_KEY),
    fetchIndex('harga', HARGA_INDEX_KEY),
    fetchIndex('target', TARGET_INDEX_KEY),
  ]);
}

export function listSavedPromoPeriods(): SavedPeriodIndexEntry[] {
  return readPeriodIndex(PROMO_INDEX_KEY);
}

export function listSavedHargaPeriods(): SavedPeriodIndexEntry[] {
  return readPeriodIndex(HARGA_INDEX_KEY);
}

export function listSavedTargetPeriods(
  channel: TargetChannel = 'store'
): SavedPeriodIndexEntry[] {
  return readPeriodIndex(resolveTargetIndexKey(channel));
}

export async function loadPromoPeriodData(
  periodKey: string
): Promise<SimulasiPromoPeriodData | undefined> {
  if (isDbConnected()) {
    const res = await apiFetch<{ data?: SimulasiPromoPeriodData | null }>(
      `/api/simulasi/promo/periods/${encodeURIComponent(periodKey)}`
    );
    if (res.ok && res.data?.data) {
      await idbSet(`promo_period_${periodKey}`, res.data.data);
      return res.data.data;
    }
  }
  return idbGet<SimulasiPromoPeriodData>(`promo_period_${periodKey}`);
}

export async function savePromoPeriodData(data: SimulasiPromoPeriodData): Promise<void> {
  const next = { ...data, savedAtISO: new Date().toISOString() };
  await idbSet(`promo_period_${data.periodKey}`, next);
  if (isDbConnected()) {
    const res = await apiFetch(
      `/api/simulasi/promo/periods/${encodeURIComponent(data.periodKey)}`,
      {
        method: 'PUT',
        body: JSON.stringify({ data: next }),
      }
    );
    if (!res.ok) {
      console.warn('[Simulasi Promo] Gagal menyimpan ke PostgreSQL:', res.error);
    }
  }
  upsertPeriodIndex(PROMO_INDEX_KEY, {
    periodKey: data.periodKey,
    label: formatPeriodLabel(data.periodKey),
    savedAtISO: next.savedAtISO,
    status: data.status,
    itemCount: data.programItems.length || data.kkpRows.length,
  });
  dispatchCrossModuleSync();
}

export async function loadHargaPeriodData(
  periodKey: string
): Promise<SimulasiHargaPeriodData | undefined> {
  if (isDbConnected()) {
    const res = await apiFetch<{ data?: SimulasiHargaPeriodData | null }>(
      `/api/simulasi/harga/periods/${encodeURIComponent(periodKey)}`
    );
    if (res.ok && res.data?.data) {
      await idbSet(`harga_period_${periodKey}`, res.data.data);
      return res.data.data;
    }
  }
  return idbGet<SimulasiHargaPeriodData>(`harga_period_${periodKey}`);
}

export async function saveHargaPeriodData(data: SimulasiHargaPeriodData): Promise<void> {
  const next = { ...data, savedAtISO: new Date().toISOString() };
  await idbSet(`harga_period_${data.periodKey}`, next);
  if (isDbConnected()) {
    const res = await apiFetch(
      `/api/simulasi/harga/periods/${encodeURIComponent(data.periodKey)}`,
      {
        method: 'PUT',
        body: JSON.stringify({ data: next }),
      }
    );
    if (!res.ok) {
      console.warn('[Simulasi Harga] Gagal menyimpan ke PostgreSQL:', res.error);
    }
  }
  upsertPeriodIndex(HARGA_INDEX_KEY, {
    periodKey: data.periodKey,
    label: formatPeriodLabel(data.periodKey),
    savedAtISO: next.savedAtISO,
    itemCount: data.rows.length,
  });
  dispatchCrossModuleSync();
}

export async function loadTargetPeriodData(
  periodKey: string,
  channel: TargetChannel = 'store'
): Promise<TargetPlanningPeriodData | undefined> {
  const storageKey = resolveTargetStoragePeriodKey(periodKey, channel);
  if (isDbConnected()) {
    const res = await apiFetch<{ data?: TargetPlanningPeriodData | null }>(
      `/api/simulasi/target/periods/${encodeURIComponent(storageKey)}`
    );
    if (res.ok && res.data?.data) {
      await idbSet(`target_period_${storageKey}`, res.data.data);
      return res.data.data;
    }
  }
  return idbGet<TargetPlanningPeriodData>(`target_period_${storageKey}`);
}

export async function saveTargetPeriodData(
  data: TargetPlanningPeriodData,
  channel: TargetChannel = 'store'
): Promise<void> {
  const next = { ...data, savedAtISO: new Date().toISOString() };
  const storageKey = resolveTargetStoragePeriodKey(data.periodKey, channel);
  await idbSet(`target_period_${storageKey}`, next);
  if (isDbConnected()) {
    const res = await apiFetch(
      `/api/simulasi/target/periods/${encodeURIComponent(storageKey)}`,
      {
        method: 'PUT',
        body: JSON.stringify({ data: next }),
      }
    );
    if (!res.ok) {
      console.warn(`[Target Planning ${channel}] Gagal menyimpan ke PostgreSQL:`, res.error);
    }
  }
  upsertPeriodIndex(resolveTargetIndexKey(channel), {
    periodKey: data.periodKey,
    label: formatPeriodLabel(data.periodKey),
    savedAtISO: next.savedAtISO,
    itemCount: data.sameStore.items.length + data.newStore.items.length,
  });
  dispatchCrossModuleSync();
}

export function dispatchCrossModuleSync(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('mdmkt:cross-module-sync'));
  }
}

export async function getPostedPromoItemsMap(
  periodKey: string,
  products: Product[]
): Promise<
  Map<
    string,
    {
      qty: number;
      sameStoreQty: number;
      newStoreQty: number;
      fixPrice: number;
      programName: string;
      promoDiscountRp: number;
    }
  >
> {
  const map = new Map<
    string,
    {
      qty: number;
      sameStoreQty: number;
      newStoreQty: number;
      fixPrice: number;
      programName: string;
      promoDiscountRp: number;
    }
  >();
  const promoData = await loadPromoPeriodData(periodKey);
  if (!promoData || promoData.status !== 'POSTED') return map;

  const prodMap = new Map<string, Product>();
  products.forEach((p) => {
    const exact = normalizeItemCodeExact(p.itemCode);
    if (exact) prodMap.set(exact, p);
    prodMap.set(p.itemCode.trim().toLowerCase(), p);
  });
  const programMap = new Map(promoData.programs.map((p) => [p.id, p]));

  promoData.programItems.forEach((it) => {
    const prog = programMap.get(it.programId);
    const derived = computeProgramItemDerived(it, prog, prodMap);
    const key = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
    const prev = map.get(key);
    const unitPromoDiscount =
      it.tipePromo === 'Diskon Langsung'
        ? Math.max(0, Number(it.diskonRp) || Math.max(0, it.price - derived.fixPrice))
        : Math.max(0, it.price - derived.fixPrice);
    if (!prev) {
      map.set(key, {
        qty: derived.paidQty,
        sameStoreQty: derived.targetSameQty,
        newStoreQty: derived.targetNewQty,
        fixPrice: derived.fixPrice,
        programName: derived.namaProgram,
        promoDiscountRp: unitPromoDiscount,
      });
    } else {
      prev.qty += derived.paidQty;
      prev.sameStoreQty += derived.targetSameQty;
      prev.newStoreQty += derived.targetNewQty;
      if (unitPromoDiscount > prev.promoDiscountRp) {
        prev.promoDiscountRp = unitPromoDiscount;
      }
    }
  });

  // Also include KKP rows from posted promo if an item wasn't in programItems
  promoData.kkpRows.forEach((kkp) => {
    const key = normalizeItemCodeExact(kkp.itemCode) || kkp.itemCode.trim().toLowerCase();
    if (!key) return;
    const disc = Math.max(0, Number(kkp.diskonRp) || 0);
    const existing = map.get(key);
    if (!existing) {
      const kkpDerived = computeKkpRowDerived(kkp);
      const totalQty = Math.max(0, kkpDerived.targetTotal || Number(kkp.qty) || 0);
      map.set(key, {
        qty: totalQty,
        sameStoreQty: totalQty,
        newStoreQty: 0,
        fixPrice: kkpDerived.hargaPromo,
        programName: kkp.mekanisme || 'Program Promo',
        promoDiscountRp: disc,
      });
    } else if (existing.promoDiscountRp === 0 && disc > 0) {
      existing.promoDiscountRp = disc;
    }
  });

  return map;
}

// Integration 1: Promosi (Posting) -> Simulasi Harga
export async function postPromoToSimulasiHarga(
  promoData: SimulasiPromoPeriodData,
  products: Product[],
  transactions: Transaction[]
): Promise<{
  syncedItemsCount: number;
  revisedProducts: Array<{ itemCode: string; hpp?: number; price?: number }>;
}> {
  const postedData: SimulasiPromoPeriodData = {
    ...promoData,
    status: 'POSTED',
    postedAtISO: new Date().toISOString(),
  };
  await savePromoPeriodData(postedData);

  const existingHarga =
    (await loadHargaPeriodData(promoData.periodKey)) ??
    buildDefaultSimulasiHargaData(promoData.periodKey, products, transactions);

  const liveTagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(liveTagRules);
  const prodMap = new Map<string, Product>();
  products.forEach((p) => {
    const exact = normalizeItemCodeExact(p.itemCode);
    if (exact) prodMap.set(exact, p);
    prodMap.set(p.itemCode.trim().toLowerCase(), p);
  });
  const programMap = new Map(postedData.programs.map((p) => [p.id, p]));

  const rowMap = new Map<string, SimulasiHargaRow>();
  existingHarga.rows.forEach((r) => {
    const key = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
    rowMap.set(key, { ...r });
  });

  let syncedCount = 0;
  const appliedKeys = new Set<string>();
  const revisedMap = new Map<string, { itemCode: string; hpp?: number; price?: number }>();

  postedData.programItems.forEach((it) => {
    const key = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
    if (!key) return;
    const prog = programMap.get(it.programId);
    const derived = computeProgramItemDerived(it, prog, prodMap);
    const prod = prodMap.get(key);
    const promoDisc =
      it.tipePromo === 'Diskon Langsung'
        ? Math.max(0, Number(it.diskonRp) || Math.max(0, derived.price - derived.fixPrice))
        : Math.max(0, derived.price - derived.fixPrice);
    const existing = rowMap.get(key);

    if (
      it.hppManualOverride ||
      it.priceManualOverride ||
      (prod && ((it.hpp > 0 && Math.abs(it.hpp - prod.costPrice) > 0.5) || (it.price > 0 && Math.abs(it.price - prod.sellPrice) > 0.5)))
    ) {
      revisedMap.set(key, {
        itemCode: it.itemCode,
        ...(it.hpp > 0 ? { hpp: it.hpp } : {}),
        ...(it.price > 0 ? { price: it.price } : {}),
      });
    }

    if (existing) {
      existing.recDiskonRp = promoDisc;
      existing.recPromoRp = 0;
      existing.actualPromoRp = 0;
      existing.targetQty = derived.paidQty;
      existing.targetQtySource = 'promo';
      existing.isPromoLocked = true;
      if (derived.hpp > 0 && (it.hppManualOverride || existing.hpp <= 0)) {
        existing.hpp = derived.hpp;
      }
      if (derived.price > 0 && it.priceManualOverride) {
        existing.actualHargaJual = derived.price;
        if (!existing.recPriceManualOverride) {
          existing.recHargaJual = derived.price;
        }
      }
    } else {
      const masterTagHit = masterTagIndex.lookup(prod?.sku ?? it.itemCode, it.itemCode, prod?.name ?? it.itemName);
      const resolvedTag = normalizeTagCode(masterTagHit?.tag || prod?.tag || '', liveTagRules);
      const tag = resolvedTag || '-';
      const role =
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
        masterTagHit?.roleGroup ||
        'LAINNYA';
      rowMap.set(key, {
        itemCode: it.itemCode,
        itemName: it.itemName,
        tagProduct: tag,
        productRole: role,
        dept: prod?.dept ?? 'FOOD',
        subdept: prod?.subdept ?? 'PROMO',
        category: prod?.category ?? 'PROMO',
        subcategory: prod?.subcategory ?? 'PROMO',
        hpp: it.hpp,
        actualHargaJual: it.price,
        actualDiskonRp: 0,
        actualPromoRp: 0,
        recHargaJual: it.price,
        recDiskonRp: promoDisc,
        recPromoRp: 0,
        recPriceManualOverride: false,
        targetQty: derived.paidQty,
        targetQtySource: 'promo',
        isPromoLocked: true,
      });
    }
    appliedKeys.add(key);
    syncedCount++;
  });

  // Also sync posted KKP discount rows that weren't in programItems
  postedData.kkpRows.forEach((kkp) => {
    const key = normalizeItemCodeExact(kkp.itemCode) || kkp.itemCode.trim().toLowerCase();
    if (!key || appliedKeys.has(key)) return;
    const promoDisc = Math.max(0, Number(kkp.diskonRp) || 0);
    const existing = rowMap.get(key);
    const kkpDerived = computeKkpRowDerived(kkp);
    if (existing) {
      existing.recDiskonRp = promoDisc;
      existing.recPromoRp = 0;
      existing.actualPromoRp = 0;
      if (kkpDerived.targetTotal > 0) {
        existing.targetQty = kkpDerived.targetTotal;
        existing.targetQtySource = 'promo';
        existing.isPromoLocked = true;
      }
      syncedCount++;
    }
  });

  await saveHargaPeriodData({
    ...existingHarga,
    rows: Array.from(rowMap.values()),
    promoSyncCount: syncedCount,
  });

  return {
    syncedItemsCount: syncedCount,
    revisedProducts: Array.from(revisedMap.values()),
  };
}

// Integration 3: Target Planning (Simpan Target) -> Simulasi Harga
export async function syncTargetPlanningToSimulasiHarga(
  targetData: TargetPlanningPeriodData,
  products: Product[],
  transactions: Transaction[],
  channel: TargetChannel = 'store'
): Promise<{ syncedCount: number }> {
  await saveTargetPeriodData(targetData, channel);

  // Price Simulation pulls All Store (gabungan) targets strictly from Target > Simulasi Target > Store
  if (channel !== 'store') {
    return { syncedCount: 0 };
  }

  const existingHarga =
    (await loadHargaPeriodData(targetData.periodKey)) ??
    buildDefaultSimulasiHargaData(targetData.periodKey, products, transactions);

  const allStoreItems = combineSameAndNewStoreItems(
    targetData.sameStore.items,
    targetData.newStore.items
  );
  const postedPromoMap = await getPostedPromoItemsMap(targetData.periodKey, products);

  const rowMap = new Map<string, SimulasiHargaRow>();
  existingHarga.rows.forEach((r) => {
    const key = normalizeItemCodeExact(r.itemCode) || r.itemCode.trim().toLowerCase();
    rowMap.set(key, { ...r });
  });

  let syncedCount = 0;
  allStoreItems.forEach((tItem) => {
    const key = normalizeItemCodeExact(tItem.itemCode) || tItem.itemCode.trim().toLowerCase();
    const promo = postedPromoMap.get(key);
    const derivedT = computeTargetItemDerived(tItem);
    const existing = rowMap.get(key);
    if (existing) {
      existing.targetQty = derivedT.targetQty;
      existing.storeTargetNs = derivedT.targetNs;
      existing.storeTargetDpp = derivedT.targetDpp;
      existing.storeTargetGp = derivedT.targetGp;
      existing.targetQtySource = 'target-planning';
      if (promo) {
        existing.recDiskonRp = promo.promoDiscountRp;
        existing.recPromoRp = 0;
        existing.isPromoLocked = true;
      } else {
        existing.isPromoLocked = false;
      }
      syncedCount++;
    } else {
      rowMap.set(key, {
        itemCode: tItem.itemCode,
        itemName: tItem.itemName,
        tagProduct: tItem.tag,
        productRole: tItem.productRole,
        dept: tItem.dept,
        subdept: tItem.subdept,
        category: tItem.category,
        subcategory: tItem.subcategory,
        stok: tItem.totalStok,
        hpp: tItem.hpp,
        actualHargaJual: tItem.unitPrice,
        actualDiskonRp: 0,
        actualPromoRp: 0,
        recHargaJual: tItem.unitPrice,
        recDiskonRp: promo?.promoDiscountRp ?? 0,
        recPromoRp: 0,
        targetQty: derivedT.targetQty,
        storeTargetNs: derivedT.targetNs,
        storeTargetDpp: derivedT.targetDpp,
        storeTargetGp: derivedT.targetGp,
        targetQtySource: 'target-planning',
        isPromoLocked: Boolean(promo),
      });
      syncedCount++;
    }
  });

  const persistedGm = readMasterTargetGmConfig();
  await saveHargaPeriodData({
    ...existingHarga,
    targetGmTotalPct: persistedGm?.targetGmTotalPct ?? existingHarga.targetGmTotalPct,
    rules:
      persistedGm && persistedGm.rules.length > 0 ? persistedGm.rules : existingHarga.rules,
    rows: Array.from(rowMap.values()),
    promoSyncCount: postedPromoMap.size,
    targetPlanningSyncCount: syncedCount,
  });

  return { syncedCount };
}

// ==================== EXCEL HELPERS ====================

export async function exportWorkbookXLSX(
  filename: string,
  sheets: Array<{ name: string; rows: Array<Record<string, string | number>> }>
): Promise<void> {
  await globalLoading.track('Mengexport Laporan...', async (setProgress) => {
    setProgress(25);
    const XLSX = await import('xlsx');
    setProgress(55);
    const wb = XLSX.utils.book_new();
    sheets.forEach((s) => {
      const ws = XLSX.utils.json_to_sheet(s.rows);
      XLSX.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
    });
    setProgress(85);
    XLSX.writeFile(wb, filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`);
    setProgress(98);
  });
}

export async function parseExcelObjects(file: File): Promise<Array<Record<string, unknown>>> {
  return globalLoading.track('Mengimpor File...', async (setProgress) => {
    setProgress(25);
    const XLSX = await import('xlsx');
    const buf = await file.arrayBuffer();
    setProgress(65);
    const wb = XLSX.read(buf, { type: 'array' });
    const firstSheet = wb.SheetNames[0];
    if (!firstSheet) return [];
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(wb.Sheets[firstSheet], {
      defval: '',
    });
    setProgress(95);
    return rows;
  });
}

export function parseFlexibleNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const s = String(val ?? '')
    .replace(/rp/gi, '')
    .replace(/\s+/g, '')
    .trim();
  if (!s) return 0;
  // Detect Indonesian format (e.g. 1.250.000,50) vs standard (1250000.5)
  if (/^\-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    const normalized = s.replace(/\./g, '').replace(',', '.');
    const n = Number(normalized);
    return Number.isFinite(n) ? n : 0;
  }
  const normalized = s.replace(/,/g, '');
  const n = Number(normalized);
  return Number.isFinite(n) ? n : 0;
}

// ==================== MANUAL TARGET IMPORT & POSTING ENGINE ====================

function normalizeHeaderKey(key: string): string {
  return key
    .toLowerCase()
    .replace(/[%()\[\]{}\-_./:]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function getRowCellByAliases(
  row: Record<string, unknown>,
  normalizedKeyMap: Map<string, string>,
  aliases: string[]
): unknown {
  for (let i = 0; i < aliases.length; i++) {
    const origKey = normalizedKeyMap.get(aliases[i]);
    if (origKey !== undefined) {
      const val = row[origKey];
      if (val !== undefined && val !== null && String(val).trim() !== '') {
        return val;
      }
    }
  }
  return undefined;
}

function hasPresentNumber(val: unknown): boolean {
  if (val === undefined || val === null) return false;
  if (typeof val === 'number') return Number.isFinite(val);
  const s = String(val).trim();
  return s !== '' && s !== '-';
}

function parsePercentFlexible(val: unknown): number | null {
  if (!hasPresentNumber(val)) return null;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return null;
    // Excel % cells often serialize as 0.325 for 32.5%
    return val > 0 && val <= 1 ? val * 100 : val;
  }
  const raw = String(val).trim();
  const hasPct = raw.includes('%');
  const num = parseFlexibleNumber(raw.replace(/%/g, ''));
  if (!Number.isFinite(num)) return null;
  if (!hasPct && num > 0 && num <= 1) return num * 100;
  return num;
}

function resolveImportRowScope(
  rawScope: unknown,
  defaultScope: 'same-store' | 'new-store'
): { scope: 'same-store' | 'new-store'; explicit: boolean } {
  const s = String(rawScope ?? '')
    .trim()
    .toLowerCase();
  if (!s) return { scope: defaultScope, explicit: false };
  if (s.includes('new') || s.includes('baru') || s === 'ns') {
    return { scope: 'new-store', explicit: true };
  }
  if (s.includes('same') || s.includes('lama') || s.includes('existing') || s === 'ss') {
    return { scope: 'same-store', explicit: true };
  }
  return { scope: defaultScope, explicit: false };
}

export interface ManualTargetImportSummary {
  sameStoreCount: number;
  newStoreCount: number;
  totalTargetQty: number;
  totalTargetNs: number;
  totalTargetDpp: number;
  totalTargetGp: number;
  targetGmPct: number;
}

export interface ManualTargetImportResult {
  sameStoreItems: TargetAllocationItemRow[];
  newStoreItems: TargetAllocationItemRow[];
  totalRowsRead: number;
  validItemCount: number;
  matchedMasterCount: number;
  unmatchedMasterCount: number;
  skippedRowCount: number;
  hasExplicitScopeColumn: boolean;
  summary: ManualTargetImportSummary;
  sampleRows: TargetAllocationDerived[];
}

export function parseManualTargetImportRows(
  rawRows: Array<Record<string, unknown>>,
  params: {
    defaultScope: 'same-store' | 'new-store';
    periodKey: string;
    products: Product[];
    branches: Branch[];
    snapshots: DailyStockSnapshot[];
    existingSameItems: TargetAllocationItemRow[];
    existingNewItems: TargetAllocationItemRow[];
    priceData?: SimulasiHargaPeriodData | null;
  }
): ManualTargetImportResult {
  const {
    defaultScope,
    periodKey,
    products,
    branches,
    snapshots,
    existingSameItems,
    existingNewItems,
    priceData,
  } = params;

  const liveTagRules = readTagProductRules();
  const masterTagIndex = buildMasterTagItemIndex(liveTagRules);
  const snapshotIndex = buildLatestSnapshotIndex(snapshots);

  const productLookup = new Map<string, Product>();
  for (let i = 0; i < products.length; i++) {
    const p = products[i];
    const kExact = normalizeItemCodeExact(p.itemCode);
    const kLoose = normalizeItemCodeLoose(p.itemCode);
    if (kExact) productLookup.set(kExact, p);
    if (kLoose && !productLookup.has(kLoose)) productLookup.set(kLoose, p);
    const skuExact = normalizeItemCodeExact(p.sku);
    if (skuExact && !productLookup.has(skuExact)) productLookup.set(skuExact, p);
  }

  const priceRowByCode = new Map<
    string,
    { basePrice: number; promoDiscountRp: number; unitPrice: number; hpp: number; targetGmPct: number; role: string; tag: string }
  >();
  if (priceData) {
    priceData.rows.forEach((r) => {
      const d = computeSimulasiHargaRowDerived(r, priceData.targetGmTotalPct, priceData.rules);
      const key = normalizeItemCodeExact(r.itemCode);
      if (!key) return;
      const basePrice = d.effectiveRecHargaJual > 0 ? d.effectiveRecHargaJual : Math.max(0, Number(r.actualHargaJual) || 0);
      const promoDisc = Math.max(0, Number(r.recDiskonRp) || 0);
      const netPrice = d.recFixed > 0 ? d.recFixed : d.actualFixed;
      priceRowByCode.set(key, {
        basePrice: basePrice > 0 ? basePrice : netPrice + promoDisc,
        promoDiscountRp: promoDisc,
        unitPrice: netPrice,
        hpp: r.hpp,
        targetGmPct: d.targetGmPct,
        role: r.productRole,
        tag: r.tagProduct,
      });
    });
  }

  const buildExistingMap = (items: TargetAllocationItemRow[]) => {
    const map = new Map<string, TargetAllocationItemRow>();
    items.forEach((it) => {
      const kExact = normalizeItemCodeExact(it.itemCode) || it.itemCode.trim().toLowerCase();
      const kLoose = normalizeItemCodeLoose(it.itemCode);
      if (kExact) map.set(kExact, it);
      if (kLoose && !map.has(kLoose)) map.set(kLoose, it);
    });
    return map;
  };
  const existingMapByScope = {
    'same-store': buildExistingMap(existingSameItems),
    'new-store': buildExistingMap(existingNewItems),
  };

  const scopeBranchesByScope = {
    'same-store': branches.filter((b) => b.storeType !== 'New Store'),
    'new-store': branches.filter((b) => b.storeType === 'New Store'),
  };

  interface RawAccum {
    scope: 'same-store' | 'new-store';
    itemCode: string;
    itemName?: string;
    dept?: string;
    subdept?: string;
    category?: string;
    subcategory?: string;
    tag?: string;
    productRole?: string;
    qty: number;
    hasQty: boolean;
    targetNs: number;
    hasTargetNs: boolean;
    targetDpp: number;
    hasTargetDpp: boolean;
    targetGp: number;
    hasTargetGp: boolean;
    gmPctSum: number;
    gmPctCount: number;
    unitPrice: number;
    hpp: number;
  }

  const accByScope = {
    'same-store': new Map<string, RawAccum>(),
    'new-store': new Map<string, RawAccum>(),
  };

  let skippedRowCount = 0;
  let hasExplicitScopeColumn = false;

  const SKU_ALIASES = [
    'sku',
    'item code',
    'itemcode',
    'kode item',
    'kode barang',
    'kode produk',
    'kode',
    'barcode',
    'plu',
  ];
  const NAME_ALIASES = [
    'item name',
    'itemname',
    'nama item',
    'nama produk',
    'nama barang',
    'product name',
    'deskripsi',
    'description',
  ];
  const SCOPE_ALIASES = ['scope', 'tipe toko', 'store scope', 'store type', 'jenis toko', 'grup toko'];
  const QTY_ALIASES = ['target qty', 'qty target', 'qty', 'target unit', 'unit target', 'targetqty'];
  const PRICE_ALIASES = [
    'harga jual inc ppn',
    'harga jual',
    'unit price',
    'sell price',
    'harga',
    'price',
    'rsp',
  ];
  const HPP_ALIASES = ['hpp', 'cost', 'cost price', 'avg cost', 'harga beli', 'cogs', 'hpp unit'];
  const NS_ALIASES = [
    'target ns rp',
    'target ns',
    'target net sales',
    'net sales',
    'ns target',
    'target sales',
    'omzet target',
    'target omzet',
    'ns',
  ];
  const DPP_ALIASES = [
    'target dpp rp',
    'target dpp',
    'dpp target',
    'net sales dpp',
    'ns dpp',
    'dpp',
  ];
  const GP_ALIASES = [
    'target gp rp',
    'target gp',
    'gp target',
    'gross profit',
    'target gross profit',
    'gp',
  ];
  const GM_ALIASES = ['target gm', 'target gm pct', 'gm', 'gm pct', 'margin', 'target margin'];
  const DEPT_ALIASES = ['dept', 'department', 'departemen'];
  const SUBDEPT_ALIASES = ['sub dept', 'subdept', 'sub department', 'subdepartment'];
  const CAT_ALIASES = ['category', 'kategori'];
  const SUBCAT_ALIASES = ['subcategory', 'sub category', 'sub kategori'];
  const TAG_ALIASES = ['tag', 'tag product', 'tag produk'];
  const ROLE_ALIASES = ['product role', 'role', 'role of group', 'role group'];

  for (let i = 0; i < rawRows.length; i++) {
    const row = rawRows[i];
    const normMap = new Map<string, string>();
    Object.keys(row).forEach((k) => {
      const nk = normalizeHeaderKey(k);
      if (nk && !normMap.has(nk)) normMap.set(nk, k);
    });

    const rawSku = getRowCellByAliases(row, normMap, SKU_ALIASES);
    const itemCode = String(rawSku ?? '').trim();
    if (!itemCode) {
      skippedRowCount++;
      continue;
    }

    const rawScope = getRowCellByAliases(row, normMap, SCOPE_ALIASES);
    const { scope, explicit } = resolveImportRowScope(rawScope, defaultScope);
    if (explicit) hasExplicitScopeColumn = true;

    const rawQty = getRowCellByAliases(row, normMap, QTY_ALIASES);
    const rawNs = getRowCellByAliases(row, normMap, NS_ALIASES);
    const rawDpp = getRowCellByAliases(row, normMap, DPP_ALIASES);
    const rawGp = getRowCellByAliases(row, normMap, GP_ALIASES);
    const rawGm = getRowCellByAliases(row, normMap, GM_ALIASES);
    const rawPrice = getRowCellByAliases(row, normMap, PRICE_ALIASES);
    const rawHpp = getRowCellByAliases(row, normMap, HPP_ALIASES);

    const hasQty = hasPresentNumber(rawQty);
    const hasNs = hasPresentNumber(rawNs);
    const hasDpp = hasPresentNumber(rawDpp);
    const hasGp = hasPresentNumber(rawGp);
    const gmPctVal = parsePercentFlexible(rawGm);

    if (!hasQty && !hasNs && !hasDpp && !hasGp) {
      skippedRowCount++;
      continue;
    }

    const qty = hasQty ? Math.max(0, parseFlexibleNumber(rawQty)) : 0;
    const ns = hasNs ? Math.max(0, parseFlexibleNumber(rawNs)) : 0;
    const dpp = hasDpp ? Math.max(0, parseFlexibleNumber(rawDpp)) : 0;
    const gp = hasGp ? parseFlexibleNumber(rawGp) : 0;
    const price = hasPresentNumber(rawPrice) ? Math.max(0, parseFlexibleNumber(rawPrice)) : 0;
    const hpp = hasPresentNumber(rawHpp) ? Math.max(0, parseFlexibleNumber(rawHpp)) : 0;

    const codeKey = normalizeItemCodeExact(itemCode) || itemCode.toLowerCase();
    const scopeMap = accByScope[scope];
    const prev = scopeMap.get(codeKey);
    if (prev) {
      if (hasQty) {
        prev.qty += qty;
        prev.hasQty = true;
      }
      if (hasNs) {
        prev.targetNs += ns;
        prev.hasTargetNs = true;
      }
      if (hasDpp) {
        prev.targetDpp += dpp;
        prev.hasTargetDpp = true;
      }
      if (hasGp) {
        prev.targetGp += gp;
        prev.hasTargetGp = true;
      }
      if (gmPctVal !== null) {
        prev.gmPctSum += gmPctVal;
        prev.gmPctCount += 1;
      }
      if (price > 0) prev.unitPrice = price;
      if (hpp > 0) prev.hpp = hpp;
    } else {
      scopeMap.set(codeKey, {
        scope,
        itemCode,
        itemName: String(getRowCellByAliases(row, normMap, NAME_ALIASES) ?? '').trim() || undefined,
        dept: String(getRowCellByAliases(row, normMap, DEPT_ALIASES) ?? '').trim() || undefined,
        subdept:
          String(getRowCellByAliases(row, normMap, SUBDEPT_ALIASES) ?? '').trim() || undefined,
        category: String(getRowCellByAliases(row, normMap, CAT_ALIASES) ?? '').trim() || undefined,
        subcategory:
          String(getRowCellByAliases(row, normMap, SUBCAT_ALIASES) ?? '').trim() || undefined,
        tag: String(getRowCellByAliases(row, normMap, TAG_ALIASES) ?? '').trim() || undefined,
        productRole:
          String(getRowCellByAliases(row, normMap, ROLE_ALIASES) ?? '').trim() || undefined,
        qty,
        hasQty,
        targetNs: ns,
        hasTargetNs: hasNs,
        targetDpp: dpp,
        hasTargetDpp: hasDpp,
        targetGp: gp,
        hasTargetGp: hasGp,
        gmPctSum: gmPctVal !== null ? gmPctVal : 0,
        gmPctCount: gmPctVal !== null ? 1 : 0,
        unitPrice: price,
        hpp,
      });
    }
  }

  let matchedMasterCount = 0;
  let unmatchedMasterCount = 0;

  const buildRowsForScope = (scope: 'same-store' | 'new-store'): TargetAllocationItemRow[] => {
    const out: TargetAllocationItemRow[] = [];
    const existingMap = existingMapByScope[scope];
    const scopeBranches = scopeBranchesByScope[scope];

    accByScope[scope].forEach((acc, codeKey) => {
      const looseKey = normalizeItemCodeLoose(acc.itemCode);
      const prod = productLookup.get(codeKey) ?? productLookup.get(looseKey);
      const existing = existingMap.get(codeKey) ?? existingMap.get(looseKey);
      const priceRow = priceRowByCode.get(codeKey);

      if (prod) matchedMasterCount++;
      else unmatchedMasterCount++;

      const masterHarga = resolveMasterHargaForPeriod(prod, periodKey);

      // Resolve stock from existing baseline or latest stock snapshots
      let stokDc = existing?.stokDc ?? 0;
      let stokToko = existing?.stokToko ?? 0;
      if (!existing && prod) {
        const snapMap = snapshotIndex.get(prod.itemCode);
        const stockMat = buildStoreStockMatrixForProduct(
          prod,
          scopeBranches.length > 0 ? scopeBranches : branches,
          snapshots,
          snapshotIndex
        );
        stokDc = stockMat.DC;
        stokToko =
          stockMat.GYS + stockMat.GRS + stockMat.MLG + stockMat.NGL + stockMat.NYP + stockMat.SDA;
        if (stokToko === 0 && snapMap) {
          let sum = 0;
          scopeBranches.forEach((b) => {
            sum += snapMap.get(b.id) ?? 0;
          });
          stokToko = sum;
        }
      }
      const totalStok = Math.max(0, stokDc + stokToko);

      // Resolve HPP & Unit Price (Inc-PPN)
      let resolvedHpp =
        acc.hpp > 0
          ? acc.hpp
          : priceRow?.hpp && priceRow.hpp > 0
            ? priceRow.hpp
            : existing?.hpp && existing.hpp > 0
              ? existing.hpp
              : masterHarga.hpp > 0
                ? masterHarga.hpp
                : prod?.costPrice ?? 0;

      let resolvedUnitPrice =
        acc.unitPrice > 0
          ? acc.unitPrice
          : priceRow?.unitPrice && priceRow.unitPrice > 0
            ? priceRow.unitPrice
            : existing?.unitPrice && existing.unitPrice > 0
              ? existing.unitPrice
              : masterHarga.sellPrice > 0
                ? masterHarga.sellPrice
                : prod?.sellPrice ?? 0;

      const avgManualGm = acc.gmPctCount > 0 ? acc.gmPctSum / acc.gmPctCount : null;
      const defaultGmPct =
        avgManualGm !== null
          ? avgManualGm
          : priceRow?.targetGmPct ?? existing?.targetGmPct ?? 32;

      // Determine final Target Qty, Target NS (Inc-PPN), Target DPP, Target GP
      let targetNsVal: number | undefined;
      let targetDppVal: number | undefined;
      let targetGpVal: number | undefined;
      let finalQty = acc.hasQty ? Math.round(acc.qty) : 0;

      if (acc.hasTargetNs) {
        targetNsVal = acc.targetNs;
      } else if (acc.hasTargetDpp) {
        targetDppVal = acc.targetDpp;
        targetNsVal = acc.targetDpp * PPN_DIVISOR;
      }

      if (acc.hasTargetDpp) {
        targetDppVal = acc.targetDpp;
      } else if (targetNsVal !== undefined) {
        targetDppVal = targetNsVal / PPN_DIVISOR;
      }

      if (!acc.hasQty && targetNsVal !== undefined && resolvedUnitPrice > 0) {
        finalQty = Math.max(0, Math.round(targetNsVal / resolvedUnitPrice));
      } else if (finalQty > 0 && resolvedUnitPrice <= 0 && targetNsVal !== undefined && targetNsVal > 0) {
        resolvedUnitPrice = targetNsVal / finalQty;
      }

      if (targetNsVal === undefined && finalQty > 0) {
        if (resolvedUnitPrice <= 0 && resolvedHpp > 0) {
          resolvedUnitPrice = Math.round(
            (resolvedHpp / (1 - Math.min(85, Math.max(5, defaultGmPct)) / 100)) * PPN_DIVISOR
          );
        }
        targetNsVal = finalQty * resolvedUnitPrice;
        targetDppVal = targetNsVal / PPN_DIVISOR;
      }

      if (acc.hasTargetGp) {
        targetGpVal = acc.targetGp;
      } else if (avgManualGm !== null && targetDppVal !== undefined) {
        targetGpVal = targetDppVal * (avgManualGm / 100);
      }

      // If HPP was still 0 and we have both Target DPP & Target GP & Qty > 0, back-solve HPP cleanly
      if (resolvedHpp <= 0 && targetDppVal !== undefined && targetGpVal !== undefined && finalQty > 0) {
        resolvedHpp = Math.max(0, (targetDppVal - targetGpVal) / finalQty);
      }

      const masterTagHit = masterTagIndex.lookup(
        prod?.sku ?? acc.itemCode,
        prod?.itemCode ?? acc.itemCode,
        acc.itemName || prod?.name || ''
      );
      const resolvedTag =
        normalizeTagCode(
          acc.tag || masterTagHit?.tag || prod?.tag || priceRow?.tag || existing?.tag || '',
          liveTagRules
        ) ||
        acc.tag ||
        existing?.tag ||
        '-';

      const dept = acc.dept || prod?.dept || existing?.dept || 'Lainnya';
      const subdept = acc.subdept || prod?.subdept || existing?.subdept || 'Lainnya';
      const category = acc.category || prod?.category || existing?.category || 'Lainnya';
      const subcategory = acc.subcategory || prod?.subcategory || existing?.subcategory || 'Lainnya';

      const resolvedRole =
        acc.productRole ||
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) ||
        masterTagHit?.roleGroup ||
        priceRow?.role ||
        existing?.productRole ||
        'LAINNYA';

      const computedGmPct =
        targetDppVal !== undefined && targetDppVal > 0 && targetGpVal !== undefined
          ? computeWeightedGmPct(targetGpVal, targetDppVal)
          : defaultGmPct;

      out.push({
        itemCode: prod?.itemCode ?? existing?.itemCode ?? acc.itemCode,
        itemName: acc.itemName || prod?.name || existing?.itemName || acc.itemCode,
        tag: resolvedTag,
        productRole: resolvedRole,
        dept,
        subdept,
        category,
        subcategory,
        stokDc,
        stokToko,
        totalStok,
        historyQty: existing?.historyQty ?? 0,
        historyNs: existing?.historyNs ?? 0,
        historyDpp: existing?.historyDpp,
        historyHpp: existing?.historyHpp,
        targetQty: finalQty,
        unitPrice: resolvedUnitPrice,
        hpp: resolvedHpp,
        targetGmPct: computedGmPct,
        isPromoLocked: false,
        dasarAlokasi: 'Import Manual',
        ...(acc.hasTargetNs || acc.hasTargetDpp ? { manualTargetNs: targetNsVal } : {}),
        ...(acc.hasTargetDpp ? { manualTargetDpp: targetDppVal } : {}),
        ...(acc.hasTargetGp || avgManualGm !== null ? { manualTargetGp: targetGpVal } : {}),
      });
    });

    return out;
  };

  const sameStoreItems = buildRowsForScope('same-store');
  const newStoreItems = buildRowsForScope('new-store');
  const combinedDerived = combineSameAndNewStoreItems(sameStoreItems, newStoreItems).map(
    computeTargetItemDerived
  );

  let totalTargetQty = 0;
  let totalTargetNs = 0;
  let totalTargetDpp = 0;
  let totalTargetGp = 0;
  combinedDerived.forEach((d) => {
    totalTargetQty += d.targetQty;
    totalTargetNs += d.targetNs;
    totalTargetDpp += d.targetDpp;
    totalTargetGp += d.targetGp;
  });

  return {
    sameStoreItems,
    newStoreItems,
    totalRowsRead: rawRows.length,
    validItemCount: sameStoreItems.length + newStoreItems.length,
    matchedMasterCount,
    unmatchedMasterCount,
    skippedRowCount,
    hasExplicitScopeColumn,
    summary: {
      sameStoreCount: sameStoreItems.length,
      newStoreCount: newStoreItems.length,
      totalTargetQty,
      totalTargetNs,
      totalTargetDpp,
      totalTargetGp,
      targetGmPct: computeWeightedGmPct(totalTargetGp, totalTargetDpp),
    },
    sampleRows: combinedDerived.slice(0, 10),
  };
}

export async function downloadManualTargetTemplateXLSX(params: {
  periodKey: string;
  scopeLabel: string;
  activeStoreTab: TargetStoreTab;
  existingItems: TargetAllocationDerived[];
  products: Product[];
}): Promise<void> {
  const { periodKey, scopeLabel, activeStoreTab, existingItems, products } = params;
  const defaultScopeText = activeStoreTab === 'new-store' ? 'New Store' : 'Same Store';

  const templateRows: Array<Record<string, string | number>> =
    existingItems.length > 0
      ? existingItems.slice(0, 500).map((d) => ({
          SKU: d.itemCode,
          'Item Name': d.itemName,
          Scope: defaultScopeText,
          'Target Qty': d.targetQty,
          'Harga Jual (Inc PPN)': Math.round(d.unitPrice),
          HPP: Math.round(d.hpp),
          'Target NS (Rp)': Math.round(d.targetNs),
          'Target DPP (Rp)': Math.round(d.targetDpp),
          'Target GP (Rp)': Math.round(d.targetGp),
          'Target GM%': Number(d.actualTargetGmPct.toFixed(2)),
        }))
      : products.slice(0, 50).map((p) => {
          const sellPrice = Math.round(p.sellPrice || 0);
          const hpp = Math.round(p.costPrice || 0);
          const sampleQty = 10;
          const ns = sampleQty * sellPrice;
          const dpp = ns / PPN_DIVISOR;
          const gp = dpp - sampleQty * hpp;
          return {
            SKU: p.itemCode,
            'Item Name': p.name,
            Scope: defaultScopeText,
            'Target Qty': sampleQty,
            'Harga Jual (Inc PPN)': sellPrice,
            HPP: hpp,
            'Target NS (Rp)': Math.round(ns),
            'Target DPP (Rp)': Math.round(dpp),
            'Target GP (Rp)': Math.round(gp),
            'Target GM%': Number(computeWeightedGmPct(gp, dpp).toFixed(2)),
          };
        });

  const guideRows: Array<Record<string, string | number>> = [
    {
      Kolom: 'SKU',
      Wajib: 'Ya',
      Keterangan: 'Kode Item / SKU sesuai Master Product (otomatis dipetakan ke Dept, Sub Dept, Category, Subcategory, Tag, dan Role).',
    },
    {
      Kolom: 'Item Name',
      Wajib: 'Opsional',
      Keterangan: 'Nama produk (jika kosong otomatis diambil dari Master Product).',
    },
    {
      Kolom: 'Scope',
      Wajib: 'Opsional',
      Keterangan: 'Isi "Same Store" atau "New Store". Jika kosong mengikuti tab aktif di Simulasi Target.',
    },
    {
      Kolom: 'Target Qty',
      Wajib: 'Ya / Opsional',
      Keterangan: 'Jumlah target unit terjual. Boleh kosong jika Target NS (Rp) diisi.',
    },
    {
      Kolom: 'Harga Jual (Inc PPN)',
      Wajib: 'Opsional',
      Keterangan: 'Jika kosong otomatis mengambil dari Simulasi Harga / Master Harga / Master Product.',
    },
    {
      Kolom: 'HPP',
      Wajib: 'Opsional',
      Keterangan: 'Jika kosong otomatis mengambil dari Simulasi Harga / Master Harga / Master Product.',
    },
    {
      Kolom: 'Target NS (Rp)',
      Wajib: 'Opsional',
      Keterangan: 'Isi langsung jika ingin angka hitungan manual Net Sales (Inc-PPN). Jika kosong dihitung = Target Qty × Harga Jual.',
    },
    {
      Kolom: 'Target DPP (Rp)',
      Wajib: 'Opsional',
      Keterangan: 'Net Sales Exc-PPN. Jika kosong dihitung otomatis = Target NS / 1.11.',
    },
    {
      Kolom: 'Target GP (Rp)',
      Wajib: 'Opsional',
      Keterangan: 'Gross Profit manual. Jika kosong dihitung dari Target GM% atau (Target DPP − Target Qty × HPP).',
    },
    {
      Kolom: 'Target GM%',
      Wajib: 'Opsional',
      Keterangan: 'Persentase margin manual (contoh: 32.5 atau 32.5%). Digunakan jika Target GP kosong.',
    },
  ];

  const safeScope = scopeLabel.replace(/[^a-zA-Z0-9_-]+/g, '_');
  await exportWorkbookXLSX(`Template_Import_Target_Manual_${periodKey}_${safeScope}.xlsx`, [
    { name: 'Import Target Manual', rows: templateRows },
    { name: 'Panduan Pengisian', rows: guideRows },
  ]);
}

function distributeTotalAcrossBranches(
  totalValue: number,
  branchIds: string[],
  weightsByBranch: Map<string, number>
): Map<string, number> {
  const result = new Map<string, number>();
  if (branchIds.length === 0) return result;
  const roundedTotal = Math.round(totalValue);

  const weights = branchIds.map((id) => Math.max(0, weightsByBranch.get(id) ?? 0));
  let weightSum = weights.reduce((s, w) => s + w, 0);
  if (weightSum <= 0) {
    for (let i = 0; i < weights.length; i++) weights[i] = 1;
    weightSum = weights.length;
  }

  let running = 0;
  let maxIdx = 0;
  for (let i = 0; i < branchIds.length; i++) {
    if (weights[i] > weights[maxIdx]) maxIdx = i;
    const share = Math.round((roundedTotal * weights[i]) / weightSum);
    result.set(branchIds[i], share);
    running += share;
  }
  const diff = roundedTotal - running;
  if (diff !== 0) {
    const targetId = branchIds[maxIdx];
    result.set(targetId, (result.get(targetId) ?? 0) + diff);
  }
  return result;
}

export interface PostTargetSimulationParams {
  targetData: TargetPlanningPeriodData;
  channel?: TargetChannel;
  scopeToPost: TargetStoreTab;
  postedNsBasis?: 'dpp' | 'inc-ppn';
  postedBy?: string;
  products: Product[];
  branches: Branch[];
  transactions: Transaction[];
  dailyPerfRecords: DailySalesPerfRecord[];
  existingTargets: SalesTarget[];
}

export interface PostTargetSimulationResult {
  updatedTargetData: TargetPlanningPeriodData;
  nextItemTargets: ItemTarget[];
  nextBranchTargets: SalesTarget[];
  postedSummary: TargetPostedSummary;
  syncedHargaCount: number;
  syncedMasterDb: boolean;
  affectedBranchCount: number;
}

/**
 * Post Target Simulation (generated or manual-import) for the selected YYYY-MM period
 * so all Sales Reports (Sales Perform, Detail Sales, Report SPD/STD/APC, Master Target, Simulasi Harga)
 * use the exact posted target figures.
 */
export async function postTargetSimulationToReports(
  params: PostTargetSimulationParams
): Promise<PostTargetSimulationResult> {
  const {
    targetData,
    channel = 'store',
    scopeToPost,
    postedNsBasis = 'dpp',
    postedBy,
    products,
    branches,
    transactions,
    dailyPerfRecords,
    existingTargets,
  } = params;

  const periodKey = targetData.periodKey;
  const [year, month] = periodKey.split('-').map(Number);
  const yearKey = String(year);
  const monthCode = String(month).padStart(2, '0') as MonthCode;
  const daysInMonth = Math.max(1, getCalendarDaysInMonth(year, month));

  const sameDerived = targetData.sameStore.items.map(computeTargetItemDerived);
  const newDerived = targetData.newStore.items.map(computeTargetItemDerived);

  const postedItemsDerived: TargetAllocationDerived[] =
    scopeToPost === 'all-store'
      ? combineSameAndNewStoreItems(targetData.sameStore.items, targetData.newStore.items).map(
          computeTargetItemDerived
        )
      : scopeToPost === 'new-store'
        ? newDerived
        : sameDerived;

  const pickNs = (d: TargetAllocationDerived) =>
    postedNsBasis === 'inc-ppn' ? d.targetNs : d.targetDpp;

  const sumDerived = (rows: TargetAllocationDerived[]) => {
    let qty = 0;
    let nsIncPpn = 0;
    let dpp = 0;
    let gp = 0;
    let postedNs = 0;
    rows.forEach((d) => {
      qty += d.targetQty;
      nsIncPpn += d.targetNs;
      dpp += d.targetDpp;
      gp += d.targetGp;
      postedNs += pickNs(d);
    });
    return {
      qty,
      nsIncPpn,
      dpp,
      gp,
      postedNs,
      gmPct: computeWeightedGmPct(gp, dpp),
    };
  };

  const sameTotals = sumDerived(sameDerived);
  const newTotals = sumDerived(newDerived);
  const postedTotals = sumDerived(postedItemsDerived);

  // 1. Build per-item targets for Detail Sales & Reports
  const nextItemTargets: ItemTarget[] = [];
  postedItemsDerived.forEach((d) => {
    const itemNs = Math.round(pickNs(d));
    const itemGp = Math.round(d.targetGp);
    if (itemNs <= 0 && itemGp === 0 && d.targetQty <= 0) return;
    nextItemTargets.push({
      id: `sim-post-${periodKey}-${d.itemCode}`,
      itemCode: d.itemCode,
      branchId: 'all',
      targetNs: itemNs,
      targetGp: itemGp,
      targetGmPct: Number(d.actualTargetGmPct.toFixed(2)),
    });
  });

  // 2. Compute allocation weights per active retail branch (Master Target -> Existing Monthly Target -> Actual Perf -> Daily SPD -> Equal)
  const retailBranches = branches.filter(
    (b) =>
      b.status === 'aktif' &&
      b.category !== 'Warehouse' &&
      !b.name.toLowerCase().includes('gudang') &&
      !b.name.toLowerCase().includes('warehouse')
  );
  const activeBranches = retailBranches.length > 0 ? retailBranches : branches;
  const sameBranches = activeBranches.filter((b) => b.storeType !== 'New Store');
  const newBranches = activeBranches.filter((b) => b.storeType === 'New Store');

  const masterStore = readMasterTargetStore(channel);
  const existingYearData = masterStore.years[yearKey];
  const existingTargetByBranch = new Map(existingTargets.map((t) => [t.branchId, t]));

  const perfNsByBranch = new Map<string, number>();
  dailyPerfRecords.forEach((rec) => {
    const ns = resolvePerfNetSales(rec);
    if (ns > 0) {
      perfNsByBranch.set(rec.branchId, (perfNsByBranch.get(rec.branchId) ?? 0) + ns);
    }
  });

  const buildBranchWeightMap = (scopeBranches: Branch[]): Map<string, number> => {
    const wMap = new Map<string, number>();
    // Priority 1: Master Target budget NS for this period
    let sum = 0;
    scopeBranches.forEach((b) => {
      const v = Math.max(0, existingYearData?.branches?.[b.id]?.[monthCode]?.ns ?? 0);
      wMap.set(b.id, v);
      sum += v;
    });
    if (sum > 0) return wMap;

    // Priority 2: Existing SalesTarget monthlyTargets[periodKey]
    sum = 0;
    scopeBranches.forEach((b) => {
      const v = Math.max(0, existingTargetByBranch.get(b.id)?.monthlyTargets?.[periodKey]?.targetNs ?? 0);
      wMap.set(b.id, v);
      sum += v;
    });
    if (sum > 0) return wMap;

    // Priority 3: Historical actual sales performance
    sum = 0;
    scopeBranches.forEach((b) => {
      const v = Math.max(0, perfNsByBranch.get(b.id) ?? 0);
      wMap.set(b.id, v);
      sum += v;
    });
    if (sum > 0) return wMap;

    // Priority 4: Existing dailySpdTarget
    sum = 0;
    scopeBranches.forEach((b) => {
      const v = Math.max(0, existingTargetByBranch.get(b.id)?.dailySpdTarget ?? 0);
      wMap.set(b.id, v);
      sum += v;
    });
    return wMap;
  };

  const allocatedNsByBranch = new Map<string, number>();
  const allocatedGpByBranch = new Map<string, number>();

  const allocateScopeToBranches = (
    scopeBranches: Branch[],
    totalNs: number,
    totalGp: number
  ) => {
    if (scopeBranches.length === 0) return;
    const ids = scopeBranches.map((b) => b.id);
    const weights = buildBranchWeightMap(scopeBranches);
    const nsDist = distributeTotalAcrossBranches(totalNs, ids, weights);
    const gpDist = distributeTotalAcrossBranches(totalGp, ids, weights);
    ids.forEach((id) => {
      allocatedNsByBranch.set(id, (allocatedNsByBranch.get(id) ?? 0) + (nsDist.get(id) ?? 0));
      allocatedGpByBranch.set(id, (allocatedGpByBranch.get(id) ?? 0) + (gpDist.get(id) ?? 0));
    });
  };

  if (scopeToPost === 'all-store') {
    const hasSameBranches = sameBranches.length > 0;
    const hasNewBranches = newBranches.length > 0;
    if (hasSameBranches && hasNewBranches) {
      allocateScopeToBranches(sameBranches, sameTotals.postedNs, sameTotals.gp);
      allocateScopeToBranches(newBranches, newTotals.postedNs, newTotals.gp);
    } else {
      allocateScopeToBranches(activeBranches, postedTotals.postedNs, postedTotals.gp);
    }
  } else if (scopeToPost === 'same-store') {
    allocateScopeToBranches(
      sameBranches.length > 0 ? sameBranches : activeBranches,
      sameTotals.postedNs,
      sameTotals.gp
    );
  } else {
    allocateScopeToBranches(
      newBranches.length > 0 ? newBranches : activeBranches,
      newTotals.postedNs,
      newTotals.gp
    );
  }

  // 3. Build updated SalesTarget[] preserving all other months & branches
  const nextBranchMap = new Map<string, SalesTarget>();
  existingTargets.forEach((t) => {
    nextBranchMap.set(t.branchId, {
      ...t,
      monthlyTargets: t.monthlyTargets ? { ...t.monthlyTargets } : {},
    });
  });

  allocatedNsByBranch.forEach((branchMonthNs, branchId) => {
    const branchMonthGp = allocatedGpByBranch.get(branchId) ?? 0;
    const prev = nextBranchMap.get(branchId);
    const nextDailySpd = Math.max(0, Math.round(branchMonthNs / daysInMonth));
    const apcTarget = prev?.apcTarget && prev.apcTarget > 0 ? prev.apcTarget : 200_000;
    const nextDailyStd =
      nextDailySpd > 0 && apcTarget > 0
        ? Math.max(1, Math.round(nextDailySpd / apcTarget))
        : prev?.dailyStdTarget ?? 15;

    nextBranchMap.set(branchId, {
      branchId,
      dailySpdTarget: nextDailySpd > 0 ? nextDailySpd : prev?.dailySpdTarget ?? 0,
      dailyStdTarget: nextDailyStd,
      apcTarget,
      monthlyTargets: {
        ...(prev?.monthlyTargets ?? {}),
        [periodKey]: {
          targetNs: branchMonthNs,
          targetGp: branchMonthGp,
        },
      },
    });
  });

  const nextBranchTargets = Array.from(nextBranchMap.values());

  // 4. Sync Master Target Budget store for (year, monthCode)
  let syncedMasterDb = false;
  if (MONTH_CODES.includes(monthCode)) {
    const nextMasterStore = {
      version: 1 as const,
      years: {
        ...masterStore.years,
      },
    };
    const prevYd = nextMasterStore.years[yearKey];
    const clonedBranches: Record<string, typeof prevYd.branches[string]> = {};
    if (prevYd?.branches) {
      Object.entries(prevYd.branches).forEach(([bId, months]) => {
        clonedBranches[bId] = { ...months };
      });
    }
    allocatedNsByBranch.forEach((branchMonthNs, branchId) => {
      const branchMonthGp = allocatedGpByBranch.get(branchId) ?? 0;
      if (!clonedBranches[branchId]) clonedBranches[branchId] = {};
      const prevCell = clonedBranches[branchId][monthCode];
      clonedBranches[branchId][monthCode] = {
        storeCount: prevCell?.storeCount ?? 1,
        hk: prevCell?.hk ?? daysInMonth,
        struk: prevCell?.struk ?? 0,
        ns: branchMonthNs,
        gp: branchMonthGp,
      };
    });

    nextMasterStore.years[yearKey] = {
      branches: clonedBranches,
      newStoreExtra: prevYd?.newStoreExtra ? { ...prevYd.newStoreExtra } : undefined,
      scopeOverrides: prevYd?.scopeOverrides ? { ...prevYd.scopeOverrides } : undefined,
      actualOverrides: prevYd?.actualOverrides ? { ...prevYd.actualOverrides } : undefined,
    };

    const masterWriteRes = await writeMasterTargetStore(nextMasterStore, channel);
    syncedMasterDb = masterWriteRes.syncedToDb;
  }

  // 5. Save posted status onto TargetPlanningPeriodData & sync to Simulasi Harga
  const resolvedMode: TargetSourceMode =
    scopeToPost === 'new-store'
      ? targetData.newStore.sourceMode ?? 'generated'
      : scopeToPost === 'same-store'
        ? targetData.sameStore.sourceMode ?? 'generated'
        : targetData.sameStore.sourceMode === 'manual-import' ||
            targetData.newStore.sourceMode === 'manual-import'
          ? 'manual-import'
          : 'generated';

  const postedSummary: TargetPostedSummary = {
    itemCount: postedItemsDerived.filter((d) => d.targetQty > 0 || d.targetNs > 0).length,
    targetQty: postedTotals.qty,
    targetNs: Math.round(postedTotals.nsIncPpn),
    targetDpp: Math.round(postedTotals.dpp),
    targetGp: Math.round(postedTotals.gp),
    targetGmPct: Number(postedTotals.gmPct.toFixed(2)),
    postedNsBasis,
  };

  const updatedTargetData: TargetPlanningPeriodData = {
    ...targetData,
    savedAtISO: new Date().toISOString(),
    postedAtISO: new Date().toISOString(),
    postedScope: scopeToPost,
    postedMode: resolvedMode,
    postedBy: postedBy || undefined,
    postedSummary,
  };

  const hargaRes = await syncTargetPlanningToSimulasiHarga(
    updatedTargetData,
    products,
    transactions,
    channel
  );

  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent('mdmkt:cross-module-sync', {
        detail: {
          source: 'simulasi-target-posting',
          channel,
          periodKey,
          scope: scopeToPost,
        },
      })
    );
  }

  return {
    updatedTargetData,
    nextItemTargets,
    nextBranchTargets,
    postedSummary,
    syncedHargaCount: hargaRes.syncedCount,
    syncedMasterDb,
    affectedBranchCount: allocatedNsByBranch.size,
  };
}
