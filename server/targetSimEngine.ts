import { getPool, isPgAvailable } from './db.ts';

const PPN_DIVISOR = 1.11;
const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const PERIOD_KEY_RE = /^\d{4}-\d{2}$/;

export type ServerTargetDimensionKey = 'subcategory' | 'category' | 'subdept' | 'dept';
export type ServerStockRuleLevel = 'subcategory' | 'category' | 'subdept';
export type ServerTagTargetAction = 'IN' | 'OUT' | 'FLUSH';
export type ServerTargetStoreTab = 'same-store' | 'new-store' | 'all-store';

export interface ServerTargetStockRule {
  id: string;
  level: ServerStockRuleLevel;
  value: string;
  capToStock: boolean;
}

export interface ServerTargetTagRule {
  tag: string;
  action: ServerTagTargetAction;
}

export interface ServerTargetItemRow {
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
  unitPrice: number;
  baseSellPrice?: number;
  promoDiscountRp?: number;
  hpp: number;
  targetGmPct: number;
  isPromoLocked: boolean;
  dasarAlokasi: string;
  allocatedTargetDpp?: number;
  allocatedTargetNs?: number;
}

export interface ServerDimensionSummaryRow {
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

export interface ServerTargetSimRequest {
  periodKey: string;
  scope: ServerTargetStoreTab;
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
  stockRules: ServerTargetStockRule[];
  tagRules: ServerTargetTagRule[];
}

export interface ServerTargetSimResponse {
  available: boolean;
  engine: 'postgresql';
  sameStore?: {
    items: ServerTargetItemRow[];
    redistributionNotice: string;
    generatedAtISO: string;
  };
  newStore?: {
    items: ServerTargetItemRow[];
    redistributionNotice: string;
    generatedAtISO: string;
  };
  dimensionSummaries: Record<ServerTargetDimensionKey, ServerDimensionSummaryRow[]>;
  stats: {
    totalTransactionsScanned: number;
    totalProductsProcessed: number;
    totalSnapshotsScanned: number;
    totalLinesAggregated: number;
  };
}

interface BranchRow {
  id: string;
  code: string;
  name: string;
  store_type: string;
}

interface ProductRow {
  id: string;
  item_code: string;
  sku: string;
  name: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  cost_price: number;
  sell_price: number;
  tag: string;
  stock_by_branch: Record<string, number> | null;
  daily_cost_by_date: Record<string, number> | null;
  daily_sell_price_by_date: Record<string, number> | null;
}

interface TagRuleRecord {
  tag: string;
  roleGroupOverride?: string;
}

const COMPLEMENTARY_TAGS = new Set([
  'B',
  'A',
  'C',
  'D',
  'G',
  'H',
  'I',
  'J',
  'K',
  'N',
  'P',
  'S',
  'T',
]);

function normalizeItemCodeExact(raw: unknown): string {
  return String(raw ?? '').trim().toUpperCase();
}

function normalizeItemCodeLoose(raw: unknown): string {
  const s = normalizeItemCodeExact(raw).replace(/[\s\-_.]+/g, '');
  if (!s) return '';
  if (/^\d+$/.test(s)) return s.replace(/^0+/, '') || '0';
  return s;
}

function computeWeightedGmPct(gp: number, dpp: number): number {
  if (!Number.isFinite(dpp) || dpp <= 0) return 0;
  return (gp / dpp) * 100;
}

function normalizeRoleGroupName(raw?: string | null): string {
  const cleaned = String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');
  if (cleaned === 'IMAGE BUILDER' || cleaned === 'IMAGEBUILDER') return 'IMAGE BUILDER';
  if (cleaned === 'CASH PROFIT' || cleaned === 'CASHPROFIT') return 'CASH PROFIT';
  if (cleaned === 'DESTINATION') return 'DESTINATION';
  if (cleaned === 'COMPLEMENTARY') return 'COMPLEMENTARY';
  return '';
}

function normalizeTagCodeServer(rawTag?: string | null, rules?: TagRuleRecord[]): string {
  let t = String(rawTag ?? '')
    .trim()
    .replace(/^['"`(\[]+|['"`)\]]+$/g, '')
    .trim()
    .toUpperCase();
  if (!t || t === '-' || t === 'N/A' || t === '#N/A' || t === 'NULL' || t === 'NONE') return '';
  if (/^\d+\.0+$/.test(t)) t = t.replace(/\.0+$/, '');
  if (/^0+[1-9]\d*$/.test(t)) t = t.replace(/^0+/, '');
  if (/^TAG[\s:_-]+/.test(t)) {
    t = t.replace(/^TAG[\s:_-]+/, '').trim();
    if (/^0+[1-9]\d*$/.test(t)) t = t.replace(/^0+/, '');
  }
  const list = rules ?? [];
  const exact = list.find((r) => String(r.tag ?? '').trim().toUpperCase() === t);
  if (exact) return String(exact.tag).trim().toUpperCase();
  const leading = t.match(/^([A-Z0-9]{1,4})(?:[\s]*[-–—:/(].*|\s+.*)$/);
  if (leading) {
    let cand = leading[1];
    if (/^0+[1-9]\d*$/.test(cand)) cand = cand.replace(/^0+/, '');
    const matched = list.find((r) => String(r.tag ?? '').trim().toUpperCase() === cand);
    if (matched) return String(matched.tag).trim().toUpperCase();
  }
  return t;
}

function resolveRoleCategoryGroupServer(tag: string, rules?: TagRuleRecord[]): string {
  const norm = normalizeTagCodeServer(tag, rules);
  if (!norm) return '';
  const rule = (rules ?? []).find((r) => String(r.tag ?? '').trim().toUpperCase() === norm);
  if (rule?.roleGroupOverride) {
    const ov = normalizeRoleGroupName(rule.roleGroupOverride);
    if (ov) return ov;
  }
  if (norm === 'O' || norm === '1') return 'IMAGE BUILDER';
  if (norm === 'F' || norm === '3') return 'CASH PROFIT';
  if (norm === 'M') return 'DESTINATION';
  if (COMPLEMENTARY_TAGS.has(norm)) return 'COMPLEMENTARY';
  return '';
}

function mapBranchToStoreColServer(branch: BranchRow): 'GYS' | 'GRS' | 'MLG' | 'NGL' | 'NYP' | 'SDA' | 'DC' {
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

function pickLatestPositiveMapValue(
  map: Record<string, number> | null | undefined
): number {
  if (!map || typeof map !== 'object') return 0;
  const keys = Object.keys(map);
  if (keys.length === 0) return 0;
  let bestDate = '';
  let bestVal = 0;
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    const v = Number(map[k]);
    if (Number.isFinite(v) && v > 0 && k > bestDate) {
      bestDate = k;
      bestVal = v;
    }
  }
  return bestVal;
}

function resolveTargetUnitPriceIncPpnServer(params: {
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

  if (simulasiHargaUnitPrice > 0) return simulasiHargaUnitPrice;

  const histUnitDpp = histQty > 0 && histDpp > 0 ? histDpp / histQty : 0;
  const histUnitGross = histQty > 0 && histGross > 0 ? histGross / histQty : 0;

  if (masterSellPrice > 0) {
    if (hasDailySellPrice) return masterSellPrice;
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

  if (histUnitDpp > 0) {
    return histUnitGross > histUnitDpp * 1.005 ? histUnitGross : histUnitDpp * PPN_DIVISOR;
  }

  if (hpp > 0) {
    const safeGmFrac = Math.min(0.85, Math.max(0.05, (Number(targetGmPct) || 32) / 100));
    return Math.round((hpp / (1 - safeGmFrac)) * PPN_DIVISOR);
  }
  return 0;
}

function computeHistoryMonthSpanServer(startISO: string, endISO: string): number {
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

function medianOf(nums: number[]): number {
  if (nums.length === 0) return 0;
  const sorted = [...nums].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

function resolveStockCapForItem(
  item: Pick<ServerTargetItemRow, 'subcategory' | 'category' | 'subdept'>,
  stockRules: ServerTargetStockRule[]
): boolean {
  const order: ServerStockRuleLevel[] = ['subcategory', 'category', 'subdept'];
  for (const level of order) {
    const val = (item[level] || '').trim().toLowerCase();
    const match = stockRules.find(
      (r) => r.level === level && r.value.trim().toLowerCase() === val
    );
    if (match) return match.capToStock;
  }
  return false;
}

function resolveTagActionForItem(
  tag: string,
  tagRules: ServerTargetTagRule[],
  masterRules: TagRuleRecord[]
): ServerTagTargetAction {
  const norm = normalizeTagCodeServer(tag, masterRules) || tag.trim().toUpperCase();
  if (!norm) return 'IN';
  const match = tagRules.find((r) => {
    const rNorm = normalizeTagCodeServer(r.tag, masterRules) || r.tag.trim().toUpperCase();
    return rNorm === norm;
  });
  return match?.action ?? 'IN';
}

function allocateTargetForScope(params: {
  scope: 'same-store' | 'new-store';
  targetNetSales: number;
  baseItems: ServerTargetItemRow[];
  postedPromoQtyByCode: Map<
    string,
    {
      qty: number;
      sameStoreQty: number;
      newStoreQty: number;
      fixPrice: number;
      programName: string;
      promoDiscountRp: number;
    }
  >;
  stockRules: ServerTargetStockRule[];
  tagRules: ServerTargetTagRule[];
  masterRules: TagRuleRecord[];
}): { items: ServerTargetItemRow[]; redistributionNotice: string } {
  const {
    scope,
    targetNetSales,
    baseItems,
    postedPromoQtyByCode,
    stockRules,
    tagRules,
    masterRules,
  } = params;
  // Parameter Target Net Sales (Rp) IS Target NS DPP (Exc-PPN 11%)
  const targetBudgetDpp = Math.max(0, Math.round(Number(targetNetSales) || 0));

  // Step 1: Lock Priority 1 Program Promo items using exact Same Store / New Store Target Qty from Promo Worksheet
  const working: ServerTargetItemRow[] = baseItems.map((it) => {
    const promo =
      postedPromoQtyByCode.get(normalizeItemCodeExact(it.itemCode)) ??
      postedPromoQtyByCode.get(it.itemCode.trim().toLowerCase());
    const basePrice = Math.max(0, Number(it.baseSellPrice) || Number(it.unitPrice) || 0);
    const scopePromoQty = promo
      ? scope === 'new-store'
        ? Math.max(0, Math.round(promo.newStoreQty))
        : Math.max(0, Math.round(promo.sameStoreQty))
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
    for (let i = 0; i < working.length; i++) {
      working[i].allocatedTargetDpp = 0;
      working[i].targetQty = 0;
    }
    return { items: working, redistributionNotice: '' };
  }

  const noticeParts: string[] = [];
  const promoItems = working.filter((i) => i.isPromoLocked);
  let promoTotalDpp = promoItems.reduce((s, i) => s + (i.allocatedTargetDpp ?? 0), 0);
  let remainingTargetDpp = Math.max(0, targetBudgetDpp - promoTotalDpp);

  if (promoTotalDpp > targetBudgetDpp && promoTotalDpp > 0) {
    const scale = targetBudgetDpp / promoTotalDpp;
    for (let i = 0; i < promoItems.length; i++) {
      promoItems[i].allocatedTargetDpp = (promoItems[i].allocatedTargetDpp ?? 0) * scale;
    }
    promoTotalDpp = targetBudgetDpp;
    remainingTargetDpp = 0;
    noticeParts.push(
      `Total target promo melebihi Target Net Sales (DPP) parameter, sehingga alokasi promo disesuaikan proporsional agar total sama dengan Target Net Sales (Rp ${targetBudgetDpp.toLocaleString('id-ID')}).`
    );
  }

  // Step 2: Apply Tag OUT upfront
  const nonPromoActive = working.filter((it) => {
    if (it.isPromoLocked) return false;
    const tagAct = resolveTagActionForItem(it.tag, tagRules, masterRules);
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

  const getItemHistDpp = (it: ServerTargetItemRow): number =>
    Math.max(0, it.historyDpp !== undefined ? it.historyDpp : it.historyNs / PPN_DIVISOR);

  // Group by Subcategory
  const bySubcat = new Map<string, ServerTargetItemRow[]>();
  const catPeerHistDppMap = new Map<string, number[]>();
  for (let i = 0; i < nonPromoActive.length; i++) {
    const it = nonPromoActive[i];
    const arr = bySubcat.get(it.subcategory);
    if (arr) arr.push(it);
    else bySubcat.set(it.subcategory, [it]);
    const hDpp = getItemHistDpp(it);
    if (it.historyQty > 0 && hDpp > 0) {
      const cArr = catPeerHistDppMap.get(it.category);
      if (cArr) cArr.push(hDpp);
      else catPeerHistDppMap.set(it.category, [hDpp]);
    }
  }

  let totalHistDpp = 0;
  let totalWeightStockDpp = 0;
  for (let i = 0; i < nonPromoActive.length; i++) {
    totalHistDpp += getItemHistDpp(nonPromoActive[i]);
    totalWeightStockDpp +=
      Math.max(0, nonPromoActive[i].totalStok) * (nonPromoActive[i].unitPrice / PPN_DIVISOR);
  }

  const subcatTargetDppMap = new Map<string, number>();
  bySubcat.forEach((items, subcat) => {
    let subHistDpp = 0;
    let subStockVal = 0;
    for (let i = 0; i < items.length; i++) {
      subHistDpp += getItemHistDpp(items[i]);
      subStockVal += Math.max(0, items[i].totalStok) * (items[i].unitPrice / PPN_DIVISOR);
    }
    let share = 0;
    if (totalHistDpp > 0) share = subHistDpp / totalHistDpp;
    else if (totalWeightStockDpp > 0) share = subStockVal / totalWeightStockDpp;
    else share = items.length / Math.max(1, nonPromoActive.length);
    subcatTargetDppMap.set(subcat, remainingTargetDpp * share);
  });

  // Step 3: Allocate item-level Target NS DPP inside each Subcategory so SUM === subTargetDpp
  bySubcat.forEach((items, subcat) => {
    const subTargetDpp = subcatTargetDppMap.get(subcat) ?? 0;
    const peerHistDppValues: number[] = [];
    for (let i = 0; i < items.length; i++) {
      const hDpp = getItemHistDpp(items[i]);
      if (items[i].historyQty > 0 && hDpp > 0) {
        peerHistDppValues.push(hDpp);
      }
    }

    let peerMedianDpp = medianOf(peerHistDppValues);
    if (peerMedianDpp === 0) {
      const cat = items[0]?.category ?? '';
      peerMedianDpp = medianOf(catPeerHistDppMap.get(cat) ?? []);
    }

    const rawWeights = new Array<number>(items.length).fill(0);
    let sumRawWeight = 0;
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const hDpp = getItemHistDpp(it);
      if (it.historyQty > 0 && hDpp > 0) {
        rawWeights[i] = hDpp;
        it.dasarAlokasi = 'History Sales × Faktor Subcategory';
      } else if (it.totalStok > 0) {
        const stockCapVal = Math.max(1, it.totalStok * (it.unitPrice / PPN_DIVISOR));
        rawWeights[i] =
          peerMedianDpp > 0
            ? Math.min(stockCapVal, Math.max(1, peerMedianDpp * 0.8))
            : stockCapVal;
        it.dasarAlokasi = 'New Item (Proporsional Median Peer)';
      } else {
        rawWeights[i] = 0;
        it.dasarAlokasi = 'History 0 & Stok 0';
      }
      sumRawWeight += rawWeights[i];
    }

    if (sumRawWeight > 0 && subTargetDpp > 0) {
      for (let i = 0; i < items.length; i++) {
        items[i].allocatedTargetDpp = subTargetDpp * (rawWeights[i] / sumRawWeight);
      }
    } else {
      for (let i = 0; i < items.length; i++) {
        items[i].allocatedTargetDpp = 0;
      }
    }
  });

  // Step 4: Apply Tag FLUSH & Master Stock Cap Rules (in NS DPP) with Deficit Redistribution
  let totalDeficitRedistributed = 0;
  let uncappedShortage = 0;
  const subcatDeficitByCategory = new Map<string, number>();
  const cappedItems = new Set<ServerTargetItemRow>();
  const cappedSubcats = new Set<string>();

  for (let i = 0; i < nonPromoActive.length; i++) {
    const it = nonPromoActive[i];
    const tagAct = resolveTagActionForItem(it.tag, tagRules, masterRules);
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
  }

  subcatDeficitByCategory.forEach((deficitDpp, category) => {
    const eligibleItems = nonPromoActive.filter(
      (it) =>
        it.category === category &&
        !cappedItems.has(it) &&
        !cappedSubcats.has(it.subcategory) &&
        resolveTagActionForItem(it.tag, tagRules, masterRules) === 'IN' &&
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

    for (let i = 0; i < eligibleItems.length; i++) {
      const it = eligibleItems[i];
      const weight = Math.max(1, it.allocatedTargetDpp ?? 0) / baseWeightSum;
      const addDpp = deficitDpp * weight;
      if (addDpp > 0) {
        it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) + addDpp;
        if (!it.dasarAlokasi.includes('Redistribusi Defisit')) {
          it.dasarAlokasi = `${it.dasarAlokasi} + Redistribusi Defisit`;
        }
      }
    }
    totalDeficitRedistributed += deficitDpp;
  });

  if (uncappedShortage > 0) {
    const globalEligible = nonPromoActive.filter(
      (it) =>
        !cappedItems.has(it) &&
        !cappedSubcats.has(it.subcategory) &&
        resolveTagActionForItem(it.tag, tagRules, masterRules) === 'IN' &&
        it.unitPrice > 0 &&
        (it.historyQty > 0 || it.totalStok > 0)
    );
    const globalWeightSum = globalEligible.reduce(
      (s, it) => s + Math.max(1, it.allocatedTargetDpp ?? 0),
      0
    );
    if (globalEligible.length > 0 && globalWeightSum > 0) {
      for (let i = 0; i < globalEligible.length; i++) {
        const it = globalEligible[i];
        const weight = Math.max(1, it.allocatedTargetDpp ?? 0) / globalWeightSum;
        it.allocatedTargetDpp = (it.allocatedTargetDpp ?? 0) + uncappedShortage * weight;
        if (!it.dasarAlokasi.includes('Redistribusi Defisit')) {
          it.dasarAlokasi = `${it.dasarAlokasi} + Redistribusi Defisit`;
        }
      }
      totalDeficitRedistributed += uncappedShortage;
      uncappedShortage = 0;
    }
  }

  // Step 5: Exact Final Reconciliation so SUM(allocatedTargetDpp) === targetBudgetDpp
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
        for (let i = 0; i < poolToScale.length; i++) {
          poolToScale[i].allocatedTargetDpp = (poolToScale[i].allocatedTargetDpp ?? 0) * ratio;
        }
      } else if (desiredPoolSum > 0) {
        const eq = desiredPoolSum / poolToScale.length;
        for (let i = 0; i < poolToScale.length; i++) {
          poolToScale[i].allocatedTargetDpp = eq;
        }
      }
    }
  }

  let roundedSum = 0;
  let residualTargetItem: ServerTargetItemRow | null = null;
  let residualBestDpp = -1;
  for (let i = 0; i < working.length; i++) {
    const it = working[i];
    const r = Math.max(0, Math.round(it.allocatedTargetDpp ?? 0));
    it.allocatedTargetDpp = r;
    roundedSum += r;
    if (it.unitPrice > 0 && !it.isPromoLocked && !cappedItems.has(it) && r > residualBestDpp) {
      residualBestDpp = r;
      residualTargetItem = it;
    }
  }
  if (!residualTargetItem) {
    for (let i = 0; i < working.length; i++) {
      const it = working[i];
      const r = it.allocatedTargetDpp ?? 0;
      if (it.unitPrice > 0 && r > residualBestDpp) {
        residualBestDpp = r;
        residualTargetItem = it;
      }
    }
  }
  const diffRp = targetBudgetDpp - roundedSum;
  if (residualTargetItem && diffRp !== 0) {
    residualTargetItem.allocatedTargetDpp = Math.max(
      0,
      (residualTargetItem.allocatedTargetDpp ?? 0) + diffRp
    );
  }

  // Step 6: Compute Target QTY = Target NS DPP / ((Harga Jual - Promo) / 1.11)
  for (let i = 0; i < working.length; i++) {
    const it = working[i];
    const dpp = Math.max(0, it.allocatedTargetDpp ?? 0);
    const unitDpp = it.unitPrice / PPN_DIVISOR;
    it.targetQty = unitDpp > 0 ? Math.max(0, Math.round(dpp / unitDpp)) : 0;
  }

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

function combineItems(
  sameItems: ServerTargetItemRow[],
  newItems: ServerTargetItemRow[]
): ServerTargetItemRow[] {
  const byCode = new Map<string, ServerTargetItemRow>();
  for (let i = 0; i < sameItems.length; i++) {
    byCode.set(sameItems[i].itemCode, { ...sameItems[i] });
  }
  for (let i = 0; i < newItems.length; i++) {
    const it = newItems[i];
    const existing = byCode.get(it.itemCode);
    if (!existing) {
      byCode.set(it.itemCode, { ...it });
      continue;
    }
    const prevDpp =
      existing.allocatedTargetDpp ??
      (existing.allocatedTargetNs !== undefined
        ? existing.allocatedTargetNs / PPN_DIVISOR
        : (existing.targetQty * existing.unitPrice) / PPN_DIVISOR);
    const nextDpp =
      it.allocatedTargetDpp ??
      (it.allocatedTargetNs !== undefined
        ? it.allocatedTargetNs / PPN_DIVISOR
        : (it.targetQty * it.unitPrice) / PPN_DIVISOR);
    existing.stokDc += it.stokDc;
    existing.stokToko += it.stokToko;
    existing.totalStok += it.totalStok;
    existing.historyQty += it.historyQty;
    existing.historyNs += it.historyNs;
    existing.historyDpp =
      (existing.historyDpp ?? existing.historyNs / PPN_DIVISOR) +
      (it.historyDpp ?? it.historyNs / PPN_DIVISOR);
    existing.historyHpp =
      (existing.historyHpp ?? existing.historyQty * existing.hpp) +
      (it.historyHpp ?? it.historyQty * it.hpp);
    existing.targetQty += it.targetQty;
    if (
      existing.allocatedTargetDpp !== undefined ||
      it.allocatedTargetDpp !== undefined ||
      existing.allocatedTargetNs !== undefined ||
      it.allocatedTargetNs !== undefined
    ) {
      existing.allocatedTargetDpp = prevDpp + nextDpp;
      existing.allocatedTargetNs = undefined;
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
    }
  }
  return Array.from(byCode.values());
}

function computeAllDimensionSummaries(
  items: ServerTargetItemRow[]
): Record<ServerTargetDimensionKey, ServerDimensionSummaryRow[]> {
  const dimensions: ServerTargetDimensionKey[] = ['subcategory', 'category', 'subdept', 'dept'];
  const result = {} as Record<ServerTargetDimensionKey, ServerDimensionSummaryRow[]>;

  for (const dim of dimensions) {
    const map = new Map<string, ServerDimensionSummaryRow & { gmSum: number; gmCnt: number }>();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const safeQty = Math.max(0, Number(it.targetQty) || 0);
      const safeHpp = Math.max(0, Number(it.hpp) || 0);
      const safeTargetGm = Math.min(
        95,
        Math.max(0, Number(it.targetGmPct) > 0 ? Number(it.targetGmPct) : 32)
      );
      const safePromo = Math.max(0, Number(it.promoDiscountRp) || 0);
      const safeBase = Math.max(0, Number(it.baseSellPrice) || 0);
      let effectivePrice =
        safeBase > 0 ? Math.max(0, safeBase - safePromo) : Math.max(0, Number(it.unitPrice) || 0);
      if (effectivePrice <= 0 && (Number(it.unitPrice) || 0) > 0) {
        effectivePrice = Number(it.unitPrice) || 0;
      }
      if (
        effectivePrice <= 0 &&
        (safeQty > 0 || (it.allocatedTargetDpp ?? 0) > 0 || (it.allocatedTargetNs ?? 0) > 0)
      ) {
        if (it.historyQty > 0 && it.historyNs > 0) {
          effectivePrice = it.historyNs / it.historyQty;
        } else if (safeHpp > 0) {
          effectivePrice = Math.round((safeHpp / (1 - safeTargetGm / 100)) * PPN_DIVISOR);
        }
      }
      const effectiveUnitDpp = effectivePrice / PPN_DIVISOR;
      const hasAllocatedDpp =
        typeof it.allocatedTargetDpp === 'number' &&
        Number.isFinite(it.allocatedTargetDpp) &&
        it.allocatedTargetDpp >= 0;
      const hasAllocatedNs =
        typeof it.allocatedTargetNs === 'number' &&
        Number.isFinite(it.allocatedTargetNs) &&
        it.allocatedTargetNs >= 0;
      const targetDpp = hasAllocatedDpp
        ? (it.allocatedTargetDpp as number)
        : hasAllocatedNs
          ? (it.allocatedTargetNs as number) / PPN_DIVISOR
          : safeQty * effectiveUnitDpp;
      const targetNs = targetDpp * PPN_DIVISOR;
      const exactQty =
        hasAllocatedDpp || hasAllocatedNs
          ? effectiveUnitDpp > 0
            ? targetDpp / effectiveUnitDpp
            : 0
          : safeQty;
      const resolvedQty =
        hasAllocatedDpp || hasAllocatedNs ? Math.max(0, Math.round(exactQty)) : safeQty;
      const targetGp = targetDpp * (safeTargetGm / 100);
      const histDpp = it.historyDpp !== undefined ? it.historyDpp : it.historyNs / PPN_DIVISOR;
      const key = it[dim] || 'Lainnya';

      let cur = map.get(key);
      if (!cur) {
        cur = {
          name: key,
          itemCount: 0,
          totalStok: 0,
          histQty: 0,
          targetQty: 0,
          histNs: 0,
          targetNs: 0,
          promoTargetNs: 0,
          nonPromoHistNs: 0,
          nonPromoTargetNs: 0,
          targetDpp: 0,
          targetGp: 0,
          growthPct: 0,
          gmPct: 0,
          gmSum: 0,
          gmCnt: 0,
        };
        map.set(key, cur);
      }
      cur.itemCount += 1;
      cur.totalStok += it.totalStok;
      cur.histQty += it.historyQty;
      cur.targetQty += resolvedQty;
      cur.histNs += histDpp;
      cur.targetNs += targetNs;
      if (it.isPromoLocked) cur.promoTargetNs += targetDpp;
      else {
        cur.nonPromoHistNs += histDpp;
        cur.nonPromoTargetNs += targetDpp;
      }
      cur.targetDpp += targetDpp;
      cur.targetGp += targetGp;
      cur.gmSum += safeTargetGm;
      cur.gmCnt += 1;
    }

    const rows: ServerDimensionSummaryRow[] = Array.from(map.values()).map(
      ({ gmSum, gmCnt, ...r }) => ({
        ...r,
        growthPct: r.histNs > 0 ? ((r.targetDpp - r.histNs) / r.histNs) * 100 : 0,
        gmPct:
          r.targetDpp > 0
            ? computeWeightedGmPct(r.targetGp, r.targetDpp)
            : gmCnt > 0
              ? gmSum / gmCnt
              : 0,
      })
    );
    rows.sort((a, b) => b.targetDpp - a.targetDpp);
    result[dim] = rows;
  }

  return result;
}

export function validateTargetSimRequest(body: unknown): {
  valid: boolean;
  error?: string;
  parsed?: ServerTargetSimRequest;
} {
  if (!body || typeof body !== 'object') {
    return { valid: false, error: 'Payload simulasi target tidak valid.' };
  }
  const b = body as Record<string, unknown>;
  const periodKey = String(b.periodKey ?? '').trim();
  if (!PERIOD_KEY_RE.test(periodKey)) {
    return { valid: false, error: 'Format periodKey harus YYYY-MM.' };
  }

  const scope = String(b.scope ?? '') as ServerTargetStoreTab;
  if (scope !== 'same-store' && scope !== 'new-store' && scope !== 'all-store') {
    return { valid: false, error: 'Scope simulasi tidak valid.' };
  }

  const parseScopeObj = (raw: unknown) => {
    const obj = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
    const targetNetSales = Number(obj.targetNetSales);
    const historyStartISO = String(obj.historyStartISO ?? '').trim();
    const historyEndISO = String(obj.historyEndISO ?? '').trim();
    const selectedPricePeriodKey = String(obj.selectedPricePeriodKey ?? '').trim();
    if (!Number.isFinite(targetNetSales) || targetNetSales < 0 || targetNetSales > 1e15) {
      return null;
    }
    if (!ISO_DATE_RE.test(historyStartISO) || !ISO_DATE_RE.test(historyEndISO)) {
      return null;
    }
    if (selectedPricePeriodKey && !PERIOD_KEY_RE.test(selectedPricePeriodKey)) {
      return null;
    }
    return {
      targetNetSales: Math.round(targetNetSales),
      historyStartISO,
      historyEndISO,
      selectedPricePeriodKey: selectedPricePeriodKey || undefined,
    };
  };

  const sameStore = parseScopeObj(b.sameStore);
  const newStore = parseScopeObj(b.newStore);
  if (!sameStore || !newStore) {
    return { valid: false, error: 'Parameter rentang tanggal atau Target Net Sales tidak valid.' };
  }

  const rawStockRules = Array.isArray(b.stockRules) ? b.stockRules.slice(0, 500) : [];
  const stockRules: ServerTargetStockRule[] = [];
  for (const r of rawStockRules) {
    if (!r || typeof r !== 'object') continue;
    const rec = r as Record<string, unknown>;
    const level = String(rec.level ?? '');
    if (level !== 'subcategory' && level !== 'category' && level !== 'subdept') continue;
    const value = String(rec.value ?? '').trim().slice(0, 120);
    if (!value) continue;
    stockRules.push({
      id: String(rec.id ?? `sr-${stockRules.length}`).slice(0, 64),
      level,
      value,
      capToStock: Boolean(rec.capToStock),
    });
  }

  const rawTagRules = Array.isArray(b.tagRules) ? b.tagRules.slice(0, 200) : [];
  const tagRules: ServerTargetTagRule[] = [];
  for (const r of rawTagRules) {
    if (!r || typeof r !== 'object') continue;
    const rec = r as Record<string, unknown>;
    const tag = String(rec.tag ?? '').trim().slice(0, 32);
    const action = String(rec.action ?? '');
    if (!tag || (action !== 'IN' && action !== 'OUT' && action !== 'FLUSH')) continue;
    tagRules.push({ tag, action });
  }

  return {
    valid: true,
    parsed: {
      periodKey,
      scope,
      sameStore,
      newStore,
      stockRules,
      tagRules,
    },
  };
}

export async function runServerTargetSimulation(
  req: ServerTargetSimRequest
): Promise<ServerTargetSimResponse> {
  if (!isPgAvailable()) {
    return {
      available: false,
      engine: 'postgresql',
      dimensionSummaries: { subcategory: [], category: [], subdept: [], dept: [] },
      stats: {
        totalTransactionsScanned: 0,
        totalProductsProcessed: 0,
        totalSnapshotsScanned: 0,
        totalLinesAggregated: 0,
      },
    };
  }

  const pool = getPool();

  // 1. Load branches, products, latest snapshots per (branch_id, item_code), tag rules, master tag dataset, promo, & optional explicit Simulasi Harga data in parallel
  const priceKeySame = req.sameStore.selectedPricePeriodKey || '';
  const priceKeyNew = req.newStore.selectedPricePeriodKey || '';
  const uniquePriceKeys = Array.from(new Set([priceKeySame, priceKeyNew].filter(Boolean)));

  const [
    branchesRes,
    productsRes,
    snapshotsRes,
    tagConfigRes,
    masterTagDatasetRes,
    promoRes,
    hargaRes,
    masterTargetGmRes,
    txCountRes,
  ] = await Promise.all([
    pool.query<BranchRow>(
      'SELECT id, code, name, store_type FROM branches ORDER BY code ASC'
    ),
    pool.query<ProductRow>(
      `SELECT id, item_code, sku, name, dept, subdept, category, subcategory,
              cost_price, sell_price, tag, stock_by_branch,
              daily_cost_by_date, daily_sell_price_by_date
       FROM products
       ORDER BY item_code ASC`
    ),
    pool.query<{ branch_id: string; item_code: string; qty: number }>(
      `SELECT DISTINCT ON (branch_id, item_code) branch_id, item_code, qty
       FROM daily_stock_snapshots
       ORDER BY branch_id, item_code, date_iso DESC`
    ),
    pool.query<{ data: unknown }>(
      'SELECT data FROM report_configs WHERE key = $1 LIMIT 1',
      ['master_tag_rules']
    ),
    pool.query<{ rows: unknown }>(
      'SELECT rows FROM master_datasets WHERE kind = $1 LIMIT 1',
      ['master-tag-product']
    ),
    pool.query<{ status: string; data: unknown }>(
      'SELECT status, data FROM simulasi_promo_periods WHERE period_key = $1 LIMIT 1',
      [req.periodKey]
    ),
    uniquePriceKeys.length > 0
      ? pool.query<{ period_key: string; data: unknown }>(
          'SELECT period_key, data FROM simulasi_harga_periods WHERE period_key = ANY($1::text[])',
          [uniquePriceKeys]
        )
      : Promise.resolve({ rows: [] as Array<{ period_key: string; data: unknown }> }),
    pool.query<{ data: unknown }>(
      'SELECT data FROM report_configs WHERE key = $1 LIMIT 1',
      ['master_target_gm_config_v1']
    ),
    pool.query<{ cnt: number }>('SELECT COUNT(*)::int AS cnt FROM transactions'),
  ]);

  const branches = branchesRes.rows;
  const products = productsRes.rows;

  // If PG has no products yet (e.g. brand-new PG before first client upload), let client handle it cleanly
  if (products.length === 0) {
    return {
      available: false,
      engine: 'postgresql',
      dimensionSummaries: { subcategory: [], category: [], subdept: [], dept: [] },
      stats: {
        totalTransactionsScanned: 0,
        totalProductsProcessed: 0,
        totalSnapshotsScanned: 0,
        totalLinesAggregated: 0,
      },
    };
  }

  // Index latest stock snapshots: itemCode -> Map<branchId, qty>
  const snapByItemBranch = new Map<string, Map<string, number>>();
  for (let i = 0; i < snapshotsRes.rows.length; i++) {
    const s = snapshotsRes.rows[i];
    let bMap = snapByItemBranch.get(s.item_code);
    if (!bMap) {
      bMap = new Map<string, number>();
      snapByItemBranch.set(s.item_code, bMap);
    }
    bMap.set(s.branch_id, Number(s.qty) || 0);
  }

  // Parse Master Tag Rules
  const masterTagRules: TagRuleRecord[] = Array.isArray(tagConfigRes.rows[0]?.data)
    ? (tagConfigRes.rows[0].data as TagRuleRecord[])
    : [];

  // Index Master Tag Product dataset rows (SKU / Item Code -> { tag, roleGroup })
  const masterTagByKey = new Map<string, { tag: string; roleGroup: string }>();
  const rawMasterTagRows = Array.isArray(masterTagDatasetRes.rows[0]?.rows)
    ? (masterTagDatasetRes.rows[0].rows as Array<Record<string, unknown>>)
    : [];
  for (let i = 0; i < rawMasterTagRows.length; i++) {
    const row = rawMasterTagRows[i];
    if (!row || typeof row !== 'object') continue;
    const code = normalizeItemCodeExact(
      row['Item Code'] ?? row['ITEM CODE'] ?? row['itemCode'] ?? row['SKU'] ?? row['sku'] ?? row['Kode Item'] ?? ''
    );
    const loose = normalizeItemCodeLoose(code);
    const tagVal = normalizeTagCodeServer(
      String(row['Tag Product'] ?? row['Tag'] ?? row['TAG'] ?? row['tag'] ?? ''),
      masterTagRules
    );
    const rgVal = normalizeRoleGroupName(
      String(row['Role Group'] ?? row['Product Role'] ?? row['Role'] ?? '')
    );
    if (code && (tagVal || rgVal)) {
      masterTagByKey.set(code, { tag: tagVal, roleGroup: rgVal });
      if (loose && !masterTagByKey.has(loose)) {
        masterTagByKey.set(loose, { tag: tagVal, roleGroup: rgVal });
      }
    }
  }

  // Parse Posted Promo Map (including exact Same Store / New Store Target Qty & promoDiscountRp per unit)
  const postedPromoMap = new Map<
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
  const promoRow = promoRes.rows[0];
  if (promoRow && promoRow.status === 'POSTED' && promoRow.data && typeof promoRow.data === 'object') {
    const pData = promoRow.data as {
      programs?: Array<{ id: string; namaProgram: string; estKenaikanPct: number }>;
      programItems?: Array<Record<string, unknown>>;
      kkpRows?: Array<Record<string, unknown>>;
    };
    const programMap = new Map((pData.programs ?? []).map((p) => [p.id, p]));
    for (const it of pData.programItems ?? []) {
      const key = normalizeItemCodeExact(it.itemCode);
      if (!key) continue;
      const prog = programMap.get(String(it.programId ?? ''));
      const estPct = Number(prog?.estKenaikanPct) || 0;
      const histSameQty =
        it.historySameQty !== null && it.historySameQty !== undefined
          ? Math.max(0, Number(it.historySameQty) || 0)
          : Math.max(0, Number(it.historyQty) || 0);
      const histNewQty =
        it.historyNewQty !== null && it.historyNewQty !== undefined
          ? Math.max(0, Number(it.historyNewQty) || 0)
          : 0;
      const histTotalQty = histSameQty + histNewQty;
      const defSame = Math.max(0, Math.round(histSameQty * (1 + estPct / 100)));
      const defNew = Math.max(0, Math.round(histNewQty * (1 + estPct / 100)));
      const hasSameOv = it.targetSameQtyOverride !== null && it.targetSameQtyOverride !== undefined;
      const hasNewOv = it.targetNewQtyOverride !== null && it.targetNewQtyOverride !== undefined;

      let targetSameQty: number;
      let targetNewQty: number;
      if (hasSameOv || hasNewOv) {
        targetSameQty = hasSameOv ? Math.max(0, Number(it.targetSameQtyOverride) || 0) : defSame;
        targetNewQty = hasNewOv ? Math.max(0, Number(it.targetNewQtyOverride) || 0) : defNew;
      } else if (it.targetQtyOverride !== null && it.targetQtyOverride !== undefined) {
        const legacyTotal = Math.max(0, Number(it.targetQtyOverride) || 0);
        if (histTotalQty > 0 && histNewQty > 0) {
          targetNewQty = Math.round(legacyTotal * (histNewQty / histTotalQty));
          targetSameQty = Math.max(0, legacyTotal - targetNewQty);
        } else {
          targetSameQty = legacyTotal;
          targetNewQty = 0;
        }
      } else {
        targetSameQty = defSame;
        targetNewQty = defNew;
      }

      const override = targetSameQty + targetNewQty;
      const price = Number(it.price) || 0;
      const diskonRp = Math.max(0, Number(it.diskonRp) || 0);
      const tipe = String(it.tipePromo ?? '');
      let fixPrice = price;
      let promoDiscountRp = 0;
      if (tipe === 'Diskon Langsung') {
        promoDiscountRp = diskonRp;
        fixPrice = Math.max(0, price - diskonRp);
      } else if (tipe === 'Potongan Rp + Min Qty') {
        const minQty = Number(it.minQty) || 0;
        const pot = Math.max(0, Number(it.potPerUnit) || 0);
        if (override >= minQty) {
          promoDiscountRp = pot;
          fixPrice = Math.max(0, price - pot);
        }
      }
      const prev = postedPromoMap.get(key);
      if (!prev) {
        postedPromoMap.set(key, {
          qty: override,
          sameStoreQty: targetSameQty,
          newStoreQty: targetNewQty,
          fixPrice,
          programName: prog?.namaProgram ?? 'Program Promo',
          promoDiscountRp,
        });
      } else {
        prev.qty += override;
        prev.sameStoreQty += targetSameQty;
        prev.newStoreQty += targetNewQty;
        if (promoDiscountRp > prev.promoDiscountRp) prev.promoDiscountRp = promoDiscountRp;
      }
    }
    for (const kkp of pData.kkpRows ?? []) {
      const key = normalizeItemCodeExact(kkp.itemCode);
      if (!key) continue;
      const hargaJual = Number(kkp.hargaJual) || 0;
      const diskonRp = Math.max(0, Number(kkp.diskonRp) || 0);
      const existing = postedPromoMap.get(key);
      if (!existing) {
        const stockObj = (kkp.targetSalesQty ?? {}) as Record<string, unknown>;
        const targetSum = Object.values(stockObj).reduce<number>((s, v) => s + (Number(v) || 0), 0);
        const totalQty = Math.max(0, targetSum || Number(kkp.qty) || 0);
        postedPromoMap.set(key, {
          qty: totalQty,
          sameStoreQty: totalQty,
          newStoreQty: 0,
          fixPrice: Math.max(0, hargaJual - diskonRp),
          programName: String(kkp.mekanisme ?? 'Program Promo'),
          promoDiscountRp: diskonRp,
        });
      } else if (existing.promoDiscountRp === 0 && diskonRp > 0) {
        existing.promoDiscountRp = diskonRp;
      }
    }
  }

  // Parse Master Target GM% config (Item -> Subcategory -> Category -> Subdept -> Dept -> Product Role -> Target Umum)
  interface ServerTargetGmRule {
    level?: string;
    value?: string;
    targetGmPct?: number;
    monthlyTargetGmPct?: Record<string, number>;
  }
  const rawMasterGm = masterTargetGmRes.rows[0]?.data as
    | { targetGmTotalPct?: unknown; rules?: unknown }
    | null
    | undefined;
  const hasMasterTargetGm = Boolean(rawMasterGm && Array.isArray(rawMasterGm.rules));
  const masterGmDefaultPct =
    hasMasterTargetGm &&
    typeof rawMasterGm?.targetGmTotalPct === 'number' &&
    Number.isFinite(rawMasterGm.targetGmTotalPct) &&
    rawMasterGm.targetGmTotalPct > 0
      ? rawMasterGm.targetGmTotalPct
      : 30;
  const masterGmRulesByLevel = new Map<string, Map<string, number>>();
  const masterGmItemByLoose = new Map<string, number>();

  const extractRuleCodeServer = (raw: string): string => {
    const trimmed = String(raw || '').trim();
    if (!trimmed) return '';
    const sepIdx = trimmed.search(/\s+[—–-]\s+/);
    return sepIdx > 0 ? trimmed.slice(0, sepIdx).trim() : trimmed;
  };
  const normGmDimVal = (level: string, raw: string): string => {
    const trimmed = String(raw || '').trim();
    if (!trimmed || trimmed === '-') return '';
    if (level === 'itemCode') {
      const codePart = extractRuleCodeServer(trimmed);
      return normalizeItemCodeExact(codePart) || codePart.toLowerCase();
    }
    return trimmed.replace(/\s+/g, ' ').toLowerCase();
  };

  if (hasMasterTargetGm) {
    for (const r of rawMasterGm!.rules as ServerTargetGmRule[]) {
      if (!r || typeof r !== 'object' || !r.level) continue;
      const monthlyVal = r.monthlyTargetGmPct?.[req.periodKey];
      const pct =
        typeof monthlyVal === 'number' && Number.isFinite(monthlyVal) && monthlyVal > 0
          ? monthlyVal
          : typeof r.targetGmPct === 'number' && Number.isFinite(r.targetGmPct) && r.targetGmPct > 0
            ? r.targetGmPct
            : 0;
      if (pct <= 0) continue;
      const normVal = normGmDimVal(r.level, String(r.value ?? ''));
      if (!normVal) continue;
      let lMap = masterGmRulesByLevel.get(r.level);
      if (!lMap) {
        lMap = new Map<string, number>();
        masterGmRulesByLevel.set(r.level, lMap);
      }
      lMap.set(normVal, pct);
      if (r.level === 'itemCode') {
        const loose = normalizeItemCodeLoose(extractRuleCodeServer(String(r.value ?? '')));
        if (loose) masterGmItemByLoose.set(loose, pct);
      }
    }
  }

  const resolveMasterTargetGmPctServer = (row: {
    itemCode: string;
    subcategory: string;
    category: string;
    subdept: string;
    dept: string;
    productRole: string;
  }): number | null => {
    if (!hasMasterTargetGm) return null;
    const itemExact = normGmDimVal('itemCode', row.itemCode);
    const itemMap = masterGmRulesByLevel.get('itemCode');
    if (itemExact && itemMap?.has(itemExact)) return itemMap.get(itemExact)!;
    const itemLoose = normalizeItemCodeLoose(row.itemCode);
    if (itemLoose && masterGmItemByLoose.has(itemLoose)) return masterGmItemByLoose.get(itemLoose)!;

    const hierarchyPairs: Array<[string, string]> = [
      ['subcategory', row.subcategory],
      ['category', row.category],
      ['subdept', row.subdept],
      ['dept', row.dept],
      ['productRole', row.productRole],
    ];
    for (const [lvl, rawVal] of hierarchyPairs) {
      const nv = normGmDimVal(lvl, rawVal);
      if (!nv) continue;
      const hit = masterGmRulesByLevel.get(lvl)?.get(nv);
      if (hit !== undefined) return hit;
    }
    return masterGmDefaultPct;
  };

  // Parse Simulasi Harga period maps (only populated when user selected a Simulasi Harga period)
  const hargaMapByPeriod = new Map<
    string,
    Map<
      string,
      { basePrice: number; promoDiscountRp: number; unitPrice: number; hpp: number; targetGmPct: number; tag: string }
    >
  >();
  for (const hRow of hargaRes.rows) {
    const map = new Map<
      string,
      { basePrice: number; promoDiscountRp: number; unitPrice: number; hpp: number; targetGmPct: number; tag: string }
    >();
    const hData = hRow.data as {
      targetGmTotalPct?: number;
      rows?: Array<Record<string, unknown>>;
    } | null;
    if (hData && Array.isArray(hData.rows)) {
      const fallbackGm = Number(hData.targetGmTotalPct) || 32;
      for (const r of hData.rows) {
        const key = normalizeItemCodeExact(r.itemCode);
        if (!key) continue;
        const recHarga = Math.max(0, Number(r.recHargaJual) || 0);
        const recDisc = Math.max(0, Number(r.recDiskonRp) || 0);
        const recFixed = Math.max(0, recHarga - recDisc);
        const actHarga = Math.max(0, Number(r.actualHargaJual) || 0);
        const actDisc = Math.max(0, Number(r.actualDiskonRp) || 0);
        const actFixed = Math.max(0, actHarga - actDisc);
        const basePrice = recHarga > 0 ? recHarga : actHarga;
        const promoDiscountRp = recHarga > 0 ? recDisc : actDisc;
        map.set(key, {
          basePrice,
          promoDiscountRp,
          unitPrice: recFixed > 0 ? recFixed : actFixed,
          hpp: Number(r.hpp) || 0,
          targetGmPct: fallbackGm,
          tag: String(r.tagProduct ?? ''),
        });
      }
    }
    hargaMapByPeriod.set(hRow.period_key, map);
  }

  // Pre-compute branch store column map & scope branch IDs
  const branchColMap = new Map<string, ReturnType<typeof mapBranchToStoreColServer>>();
  for (const b of branches) {
    branchColMap.set(b.id, mapBranchToStoreColServer(b));
  }

  const getScopeBranchIds = (scope: 'same-store' | 'new-store'): string[] => {
    const ids = branches
      .filter((b) =>
        scope === 'new-store' ? b.store_type === 'New Store' : b.store_type !== 'New Store'
      )
      .map((b) => b.id);
    if (ids.length === 0 && scope === 'same-store' && branches.length > 0) {
      return branches.map((b) => b.id);
    }
    return ids;
  };

  let totalLinesAggregated = 0;

  interface ScopeHistoryPayload {
    histMap: Map<string, { qty: number; dpp: number; gross: number; hpp: number }>;
    authMonthlyDpp: number;
    authMonthlyGp: number | null;
    usedWeightFallback: boolean;
  }

  // SQL-backed Sales History aggregation per scope (reconciled with authoritative daily_perf_records)
  const fetchSalesHistoryForScope = async (
    scope: 'same-store' | 'new-store',
    startISO: string,
    endISO: string
  ): Promise<ScopeHistoryPayload> => {
    const branchIds = getScopeBranchIds(scope);
    const histMap = new Map<string, { qty: number; dpp: number; gross: number; hpp: number }>();
    if (branchIds.length === 0) {
      return { histMap, authMonthlyDpp: 0, authMonthlyGp: null, usedWeightFallback: false };
    }

    const monthSpan = Math.max(1, computeHistoryMonthSpanServer(startISO, endISO));

    const sqlPrimary = `
      WITH dedup_tx AS (
        SELECT DISTINCT ON (date_iso, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id))
          id, date_iso, branch_id, items
        FROM transactions
        WHERE status <> 'Retur'
          AND date_iso >= $1
          AND date_iso <= $2
          AND branch_id = ANY($3::text[])
        ORDER BY date_iso, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id), id DESC
      )
      SELECT
        UPPER(TRIM(COALESCE(elem->>'itemCode', ''))) AS item_code,
        SUM(
          CASE WHEN (elem->>'qty') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'qty')::numeric ELSE 0 END
        )::float8 AS qty,
        SUM(
          CASE
            WHEN (elem->>'dpp') ~ '^-?[0-9]+(\\.[0-9]+)?$' AND (elem->>'dpp')::numeric <> 0
              THEN (elem->>'dpp')::numeric
            WHEN (elem->>'total') ~ '^-?[0-9]+(\\.[0-9]+)?$'
              THEN (elem->>'total')::numeric / 1.11
            ELSE 0
          END
        )::float8 AS dpp,
        SUM(
          CASE WHEN (elem->>'total') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'total')::numeric ELSE 0 END
        )::float8 AS gross,
        SUM(
          (CASE WHEN (elem->>'qty') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'qty')::numeric ELSE 0 END) *
          (CASE WHEN (elem->>'costPrice') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'costPrice')::numeric ELSE 0 END)
        )::float8 AS hpp,
        COUNT(*)::int AS line_count
      FROM dedup_tx t
      CROSS JOIN LATERAL jsonb_array_elements(
        CASE WHEN jsonb_typeof(t.items) = 'array' THEN t.items ELSE '[]'::jsonb END
      ) AS elem
      WHERE COALESCE(elem->>'itemCode', '') <> ''
      GROUP BY UPPER(TRIM(COALESCE(elem->>'itemCode', '')))
    `;

    // Authoritative daily_perf_records ledger (same source as Sales Perform — includes 2024/2025 History Sales)
    const sqlAuthPerf = `
      WITH dedup_perf AS (
        SELECT DISTINCT ON (date_iso, branch_id)
          date_iso,
          branch_id,
          spd_actual,
          gross_profit_actual
        FROM daily_perf_records
        WHERE date_iso >= $1
          AND date_iso <= $2
          AND branch_id = ANY($3::text[])
          AND (spd_actual > 0 OR std_actual > 0 OR apc_actual > 0)
        ORDER BY
          date_iso,
          branch_id,
          CASE WHEN source = 'tx-aggregated' THEN 0 ELSE 1 END,
          id DESC
      )
      SELECT
        COALESCE(SUM(spd_actual), 0)::float8 AS total_dpp,
        COALESCE(SUM(COALESCE(gross_profit_actual, 0)), 0)::float8 AS total_gp,
        COUNT(*) FILTER (WHERE gross_profit_actual IS NOT NULL)::int AS gp_rows_cnt
      FROM dedup_perf
    `;

    const [txRes, perfRes] = await Promise.all([
      pool.query<{
        item_code: string;
        qty: number;
        dpp: number;
        gross: number;
        hpp: number;
        line_count: number;
      }>(sqlPrimary, [startISO, endISO, branchIds]),
      pool.query<{
        total_dpp: number;
        total_gp: number;
        gp_rows_cnt: number;
      }>(sqlAuthPerf, [startISO, endISO, branchIds]),
    ]);

    let rows = txRes.rows;
    const perfRow = perfRes.rows[0];
    const authTotalDpp = Math.max(0, Number(perfRow?.total_dpp) || 0);
    const hasAuthGp = Number(perfRow?.gp_rows_cnt || 0) > 0;
    const authMonthlyDpp = authTotalDpp / monthSpan;
    const authMonthlyGp = hasAuthGp ? (Number(perfRow?.total_gp) || 0) / monthSpan : null;

    // If the selected period exists in daily_perf_records (e.g. 2024/2025 History Sales) without item-level invoices,
    // fetch recent item mix ONLY as relative share weights (exact Rp totals come strictly from authMonthlyDpp).
    let usedWeightFallback = false;
    if (rows.length === 0 && authMonthlyDpp > 0) {
      usedWeightFallback = true;
      const sqlItemWeights = `
        WITH dedup_tx AS (
          SELECT DISTINCT ON (date_iso, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id))
            id, date_iso, branch_id, items
          FROM transactions
          WHERE status <> 'Retur'
            AND branch_id = ANY($1::text[])
          ORDER BY date_iso DESC, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id), id DESC
          LIMIT 5000
        )
        SELECT
          UPPER(TRIM(COALESCE(elem->>'itemCode', ''))) AS item_code,
          SUM(
            CASE WHEN (elem->>'qty') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'qty')::numeric ELSE 0 END
          )::float8 AS qty,
          SUM(
            CASE
              WHEN (elem->>'dpp') ~ '^-?[0-9]+(\\.[0-9]+)?$' AND (elem->>'dpp')::numeric <> 0
                THEN (elem->>'dpp')::numeric
              WHEN (elem->>'total') ~ '^-?[0-9]+(\\.[0-9]+)?$'
                THEN (elem->>'total')::numeric / 1.11
              ELSE 0
            END
          )::float8 AS dpp,
          SUM(
            CASE WHEN (elem->>'total') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'total')::numeric ELSE 0 END
          )::float8 AS gross,
          SUM(
            (CASE WHEN (elem->>'qty') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'qty')::numeric ELSE 0 END) *
            (CASE WHEN (elem->>'costPrice') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (elem->>'costPrice')::numeric ELSE 0 END)
          )::float8 AS hpp,
          COUNT(*)::int AS line_count
        FROM dedup_tx t
        CROSS JOIN LATERAL jsonb_array_elements(
          CASE WHEN jsonb_typeof(t.items) = 'array' THEN t.items ELSE '[]'::jsonb END
        ) AS elem
        WHERE COALESCE(elem->>'itemCode', '') <> ''
        GROUP BY UPPER(TRIM(COALESCE(elem->>'itemCode', '')))
      `;
      rows = (
        await pool.query<{
          item_code: string;
          qty: number;
          dpp: number;
          gross: number;
          hpp: number;
          line_count: number;
        }>(sqlItemWeights, [branchIds])
      ).rows;
    }

    const divisor = usedWeightFallback ? 1 : monthSpan;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      totalLinesAggregated += Number(r.line_count) || 0;
      const exact = normalizeItemCodeExact(r.item_code);
      const loose = normalizeItemCodeLoose(r.item_code);
      const entry = {
        qty: (Number(r.qty) || 0) / divisor,
        dpp: (Number(r.dpp) || 0) / divisor,
        gross: (Number(r.gross) || 0) / divisor,
        hpp: (Number(r.hpp) || 0) / divisor,
      };
      if (exact) histMap.set(exact, entry);
      if (loose && !histMap.has(loose)) histMap.set(loose, entry);
    }

    return { histMap, authMonthlyDpp, authMonthlyGp, usedWeightFallback };
  };

  const buildBaseItemsForScope = (
    scope: 'same-store' | 'new-store',
    histPayload: ScopeHistoryPayload,
    pricePeriodKey: string
  ): ServerTargetItemRow[] => {
    const { histMap, authMonthlyDpp, authMonthlyGp, usedWeightFallback } = histPayload;
    const scopeBranchIds = new Set(getScopeBranchIds(scope));
    const priceRowMap = pricePeriodKey ? hargaMapByPeriod.get(pricePeriodKey) : undefined;

    const out: ServerTargetItemRow[] = new Array(products.length);
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const codeKey = normalizeItemCodeExact(p.item_code);
      const skuKey = normalizeItemCodeExact(p.sku);
      const looseKey = normalizeItemCodeLoose(p.item_code);
      const stockByBranch = p.stock_by_branch ?? {};
      const snapBranchMap = snapByItemBranch.get(p.item_code);

      // Compute DC & Store Stock in O(branches)
      let matGys = 0;
      let matGrs = 0;
      let matMlg = 0;
      let matNgl = 0;
      let matNyp = 0;
      let matSda = 0;
      let matDc = 0;
      let stokToko = 0;

      for (let bIdx = 0; bIdx < branches.length; bIdx++) {
        const b = branches[bIdx];
        const sQty = snapBranchMap?.get(b.id) ?? Number(stockByBranch[b.id]) ?? 0;
        const col = branchColMap.get(b.id) ?? 'GYS';
        if (col === 'DC') matDc += sQty;
        else if (col === 'GYS') matGys += sQty;
        else if (col === 'GRS') matGrs += sQty;
        else if (col === 'MLG') matMlg += sQty;
        else if (col === 'NGL') matNgl += sQty;
        else if (col === 'NYP') matNyp += sQty;
        else if (col === 'SDA') matSda += sQty;

        if (scopeBranchIds.has(b.id)) {
          stokToko += Number(stockByBranch[b.id]) || 0;
        }
      }
      if (matDc === 0) {
        const storeSum = matGys + matGrs + matMlg + matNgl + matNyp + matSda;
        matDc = Math.max(20, Math.round(storeSum * 0.65));
      }
      const stokDc = Math.round(matDc * (scope === 'new-store' ? 0.25 : 0.75));
      const totalStok = stokToko + stokDc;

      const hist = histMap.get(codeKey) ??
        (skuKey ? histMap.get(skuKey) : undefined) ??
        histMap.get(looseKey) ?? {
          qty: 0,
          dpp: 0,
          gross: 0,
          hpp: 0,
        };

      const priceMeta = priceRowMap?.get(codeKey);
      const masterTagHit =
        masterTagByKey.get(codeKey) ??
        masterTagByKey.get(skuKey) ??
        masterTagByKey.get(looseKey);
      const resolvedTag = normalizeTagCodeServer(
        masterTagHit?.tag || p.tag || priceMeta?.tag || '',
        masterTagRules
      );
      const tag = resolvedTag || '-';
      const productRole =
        resolveRoleCategoryGroupServer(resolvedTag, masterTagRules) ||
        masterTagHit?.roleGroup ||
        'LAINNYA';

      const dailyHpp = pickLatestPositiveMapValue(p.daily_cost_by_date);
      const dailySell = pickLatestPositiveMapValue(p.daily_sell_price_by_date);
      const masterHpp = dailyHpp > 0 ? dailyHpp : Math.max(0, Number(p.cost_price) || 0);
      const masterSell = dailySell > 0 ? dailySell : Math.max(0, Number(p.sell_price) || 0);
      const histUnitHpp = hist.qty > 0 && hist.hpp > 0 ? hist.hpp / hist.qty : 0;
      const hpp = (priceMeta && priceMeta.hpp > 0 ? priceMeta.hpp : 0) || masterHpp || histUnitHpp || 0;
      const masterGmPct = resolveMasterTargetGmPctServer({
        itemCode: p.item_code,
        subcategory: p.subcategory,
        category: p.category,
        subdept: p.subdept,
        dept: p.dept,
        productRole,
      });
      const targetGmPct = masterGmPct ?? priceMeta?.targetGmPct ?? 32;

      const baseSellPrice = resolveTargetUnitPriceIncPpnServer({
        simulasiHargaUnitPrice: priceMeta?.basePrice ?? 0,
        histQty: hist.qty,
        histDpp: hist.dpp,
        histGross: hist.gross,
        masterSellPrice: masterSell,
        hasDailySellPrice: dailySell > 0,
        hpp,
        targetGmPct,
      });
      const promoDiscountRp = priceMeta?.promoDiscountRp ?? 0;
      const unitPrice =
        baseSellPrice > promoDiscountRp
          ? baseSellPrice - promoDiscountRp
          : priceMeta?.unitPrice ?? baseSellPrice;

      const avgHistQtyRaw = Math.max(0, hist.qty);
      const safeHistQty = Math.round(avgHistQtyRaw);
      const historyDpp =
        hist.dpp > 0 ? hist.dpp : avgHistQtyRaw > 0 ? (avgHistQtyRaw * unitPrice) / PPN_DIVISOR : 0;
      const historyNs = historyDpp * PPN_DIVISOR;
      const historyHpp = hist.hpp > 0 ? hist.hpp : avgHistQtyRaw * hpp;

      out[i] = {
        itemCode: p.item_code,
        itemName: p.name,
        tag,
        productRole,
        dept: p.dept,
        subdept: p.subdept,
        category: p.category,
        subcategory: p.subcategory,
        stokDc,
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

    // Reconcile total History NS DPP (and History GP when available) against authoritative daily_perf_records
    if (authMonthlyDpp > 0) {
      let currentTotalDpp = 0;
      for (let i = 0; i < out.length; i++) {
        currentTotalDpp += Math.max(0, out[i].historyDpp ?? 0);
      }

      if (
        usedWeightFallback ||
        currentTotalDpp <= 0 ||
        Math.abs(authMonthlyDpp - currentTotalDpp) > authMonthlyDpp * 0.01
      ) {
        if (currentTotalDpp > 0) {
          const dppScale = authMonthlyDpp / currentTotalDpp;
          for (let i = 0; i < out.length; i++) {
            const it = out[i];
            const nextDpp = (it.historyDpp ?? 0) * dppScale;
            const unitDpp = it.unitPrice / PPN_DIVISOR;
            it.historyDpp = nextDpp;
            it.historyNs = nextDpp * PPN_DIVISOR;
            it.historyQty =
              usedWeightFallback && unitDpp > 0
                ? Math.max(0, Math.round(nextDpp / unitDpp))
                : Math.max(0, Math.round(it.historyQty * dppScale));
            it.historyHpp = (it.historyHpp ?? 0) * dppScale;
            it.targetQty = it.historyQty;
          }
        } else {
          // No item-level transactions at all: distribute authMonthlyDpp across stocked items
          let stockValSum = 0;
          for (let i = 0; i < out.length; i++) {
            stockValSum += Math.max(0, out[i].totalStok) * (out[i].unitPrice / PPN_DIVISOR);
          }
          const validCount = out.filter((it) => it.unitPrice > 0).length;
          for (let i = 0; i < out.length; i++) {
            const it = out[i];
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
        for (let i = 0; i < out.length; i++) {
          currentTotalHpp += Math.max(0, out[i].historyHpp ?? 0);
        }
        if (currentTotalHpp > 0 && Math.abs(desiredTotalHpp - currentTotalHpp) > 1) {
          const hppScale = desiredTotalHpp / currentTotalHpp;
          for (let i = 0; i < out.length; i++) {
            out[i].historyHpp = Math.max(0, (out[i].historyHpp ?? 0) * hppScale);
          }
        } else if (currentTotalHpp <= 0 && desiredTotalHpp > 0) {
          for (let i = 0; i < out.length; i++) {
            const share = (out[i].historyDpp ?? 0) / authMonthlyDpp;
            out[i].historyHpp = desiredTotalHpp * share;
          }
        }
      }
    }

    return out;
  };

  const nowISO = new Date().toISOString();
  const runSame = req.scope === 'same-store' || req.scope === 'all-store';
  const runNew = req.scope === 'new-store' || req.scope === 'all-store';

  const [sameHistMap, newHistMap] = await Promise.all([
    runSame
      ? fetchSalesHistoryForScope(
          'same-store',
          req.sameStore.historyStartISO,
          req.sameStore.historyEndISO
        )
      : Promise.resolve(null),
    runNew
      ? fetchSalesHistoryForScope(
          'new-store',
          req.newStore.historyStartISO,
          req.newStore.historyEndISO
        )
      : Promise.resolve(null),
  ]);

  let sameResult: { items: ServerTargetItemRow[]; redistributionNotice: string; generatedAtISO: string } | undefined;
  let newResult: { items: ServerTargetItemRow[]; redistributionNotice: string; generatedAtISO: string } | undefined;

  if (runSame && sameHistMap) {
    const baseSame = buildBaseItemsForScope('same-store', sameHistMap, priceKeySame);
    const allocated = allocateTargetForScope({
      scope: 'same-store',
      targetNetSales: req.sameStore.targetNetSales,
      baseItems: baseSame,
      postedPromoQtyByCode: postedPromoMap,
      stockRules: req.stockRules,
      tagRules: req.tagRules,
      masterRules: masterTagRules,
    });
    sameResult = {
      items: allocated.items,
      redistributionNotice: allocated.redistributionNotice,
      generatedAtISO: nowISO,
    };
  }

  if (runNew && newHistMap) {
    const baseNew = buildBaseItemsForScope('new-store', newHistMap, priceKeyNew);
    const allocated = allocateTargetForScope({
      scope: 'new-store',
      targetNetSales: req.newStore.targetNetSales,
      baseItems: baseNew,
      postedPromoQtyByCode: postedPromoMap,
      stockRules: req.stockRules,
      tagRules: req.tagRules,
      masterRules: masterTagRules,
    });
    newResult = {
      items: allocated.items,
      redistributionNotice: allocated.redistributionNotice,
      generatedAtISO: nowISO,
    };
  }

  const summarySourceItems =
    req.scope === 'all-store'
      ? combineItems(sameResult?.items ?? [], newResult?.items ?? [])
      : req.scope === 'new-store'
        ? (newResult?.items ?? [])
        : (sameResult?.items ?? []);

  const dimensionSummaries = computeAllDimensionSummaries(summarySourceItems);

  return {
    available: true,
    engine: 'postgresql',
    ...(sameResult ? { sameStore: sameResult } : {}),
    ...(newResult ? { newStore: newResult } : {}),
    dimensionSummaries,
    stats: {
      totalTransactionsScanned: Number(txCountRes.rows[0]?.cnt) || 0,
      totalProductsProcessed: products.length,
      totalSnapshotsScanned: snapshotsRes.rows.length,
      totalLinesAggregated,
    },
  };
}
