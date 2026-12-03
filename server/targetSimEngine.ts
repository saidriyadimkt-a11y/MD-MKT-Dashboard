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
  hpp: number;
  targetGmPct: number;
  isPromoLocked: boolean;
  dasarAlokasi: string;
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
  map: Record<string, number> | null | undefined,
  periodKey?: string
): number {
  if (!map || typeof map !== 'object') return 0;
  const keys = Object.keys(map);
  if (keys.length === 0) return 0;
  const prefix = periodKey ? `${periodKey}-` : '';
  let bestDate = '';
  let bestVal = 0;
  if (prefix) {
    for (let i = 0; i < keys.length; i++) {
      const k = keys[i];
      if (!k.startsWith(prefix)) continue;
      const v = Number(map[k]);
      if (Number.isFinite(v) && v > 0 && k > bestDate) {
        bestDate = k;
        bestVal = v;
      }
    }
    if (bestVal > 0) return bestVal;
  }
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
  if (histUnitDpp > 0) {
    return histUnitGross > histUnitDpp * 1.005 ? histUnitGross : histUnitDpp * PPN_DIVISOR;
  }

  if (masterSellPrice > 0) {
    if (!hasDailySellPrice) return Math.round(masterSellPrice * PPN_DIVISOR);
    if (hpp > 0 && masterSellPrice > hpp && masterSellPrice / PPN_DIVISOR < hpp) {
      return Math.round(masterSellPrice * PPN_DIVISOR);
    }
    return masterSellPrice;
  }

  if (hpp > 0) {
    const safeGmFrac = Math.min(0.85, Math.max(0.05, (Number(targetGmPct) || 32) / 100));
    return Math.round((hpp / (1 - safeGmFrac)) * PPN_DIVISOR);
  }
  return 0;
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
  postedPromoQtyByCode: Map<string, { qty: number; fixPrice: number; programName: string }>;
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
  const scopeShare = scope === 'new-store' ? 0.22 : 0.78;

  // Step 1: Lock Priority 1 Program Promo items
  const working: ServerTargetItemRow[] = baseItems.map((it) => {
    const promo =
      postedPromoQtyByCode.get(normalizeItemCodeExact(it.itemCode)) ??
      postedPromoQtyByCode.get(it.itemCode.trim().toLowerCase());
    if (promo && promo.qty > 0) {
      const lockedQty = Math.max(1, Math.round(promo.qty * scopeShare));
      return {
        ...it,
        targetQty: lockedQty,
        unitPrice: promo.fixPrice > 0 ? promo.fixPrice : it.unitPrice,
        isPromoLocked: true,
        dasarAlokasi: `Priority 1: Promo (${promo.programName})`,
      };
    }
    return {
      ...it,
      isPromoLocked: false,
      dasarAlokasi: 'Alokasi Non-Promo',
    };
  });

  const promoTotalNs = working
    .filter((i) => i.isPromoLocked)
    .reduce((s, i) => s + i.targetQty * i.unitPrice, 0);
  const remainingTargetNs = Math.max(0, targetNetSales - promoTotalNs);

  // Step 2: Apply Tag OUT upfront
  const nonPromoActive = working.filter((it) => {
    if (it.isPromoLocked) return false;
    const tagAct = resolveTagActionForItem(it.tag, tagRules, masterRules);
    if (tagAct === 'OUT') {
      it.targetQty = 0;
      it.dasarAlokasi = 'Tag Rule: OUT (Target 0)';
      return false;
    }
    return true;
  });

  // Group by Subcategory
  const bySubcat = new Map<string, ServerTargetItemRow[]>();
  for (let i = 0; i < nonPromoActive.length; i++) {
    const it = nonPromoActive[i];
    const arr = bySubcat.get(it.subcategory);
    if (arr) arr.push(it);
    else bySubcat.set(it.subcategory, [it]);
  }

  let totalHistNs = 0;
  let totalWeightStock = 0;
  for (let i = 0; i < nonPromoActive.length; i++) {
    totalHistNs += nonPromoActive[i].historyNs;
    totalWeightStock += Math.max(0, nonPromoActive[i].totalStok) * nonPromoActive[i].unitPrice;
  }

  const subcatTargetNsMap = new Map<string, number>();
  bySubcat.forEach((items, subcat) => {
    let subHistNs = 0;
    let subStockVal = 0;
    for (let i = 0; i < items.length; i++) {
      subHistNs += items[i].historyNs;
      subStockVal += Math.max(0, items[i].totalStok) * items[i].unitPrice;
    }
    let share = 0;
    if (totalHistNs > 0) share = subHistNs / totalHistNs;
    else if (totalWeightStock > 0) share = subStockVal / totalWeightStock;
    else share = items.length / Math.max(1, nonPromoActive.length);
    subcatTargetNsMap.set(subcat, remainingTargetNs * share);
  });

  // Step 3: Allocate item-level Target Qty inside each Subcategory
  const catPeerCache = new Map<string, number[]>();
  bySubcat.forEach((items, subcat) => {
    const subTargetNs = subcatTargetNsMap.get(subcat) ?? 0;
    let subHistNs = 0;
    for (let i = 0; i < items.length; i++) subHistNs += items[i].historyNs;
    const factor = subHistNs > 0 ? subTargetNs / subHistNs : 1;

    const peerTargetQtys: number[] = [];
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.historyQty > 0) {
        const calcQty = Math.max(0, Math.round(it.historyQty * factor));
        it.targetQty = calcQty;
        it.dasarAlokasi = 'History Sales × Faktor Subcategory';
        peerTargetQtys.push(calcQty);
        if (calcQty > 0) {
          const arr = catPeerCache.get(it.category);
          if (arr) arr.push(calcQty);
          else catPeerCache.set(it.category, [calcQty]);
        }
      }
    }

    let peerMedian = medianOf(peerTargetQtys);
    if (peerMedian === 0) {
      const cat = items[0]?.category ?? '';
      const catPeers = catPeerCache.get(cat) ?? [];
      peerMedian = medianOf(catPeers);
      if (peerMedian === 0 && subTargetNs > 0) {
        let sumPrice = 0;
        for (let i = 0; i < items.length; i++) sumPrice += items[i].unitPrice;
        const avgPrice = sumPrice / Math.max(1, items.length);
        peerMedian = Math.max(
          1,
          Math.round(subTargetNs / Math.max(1, items.length) / Math.max(1, avgPrice))
        );
      }
    }

    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.historyQty === 0) {
        if (it.totalStok > 0) {
          const rawNewQty = Math.round(peerMedian * 0.8);
          const cappedNewQty = Math.min(Math.round(peerMedian * 1.2), Math.max(1, rawNewQty));
          it.targetQty = cappedNewQty;
          it.dasarAlokasi = 'New Item (80% Median Peer, max 120%)';
        } else {
          it.targetQty = 0;
          it.dasarAlokasi = 'History 0 & Stok 0';
        }
      }
    }
  });

  // Step 4: Apply Tag FLUSH & Master Stock Cap Rules with Deficit Redistribution within Category
  let totalDeficitRedistributed = 0;
  let uncappedShortage = 0;
  const subcatDeficitByCategory = new Map<string, number>();
  const cappedSubcats = new Set<string>();

  for (let i = 0; i < nonPromoActive.length; i++) {
    const it = nonPromoActive[i];
    const tagAct = resolveTagActionForItem(it.tag, tagRules, masterRules);
    const stockCap = resolveStockCapForItem(it, stockRules);
    const shouldCapToStock = tagAct === 'FLUSH' || stockCap;

    if (shouldCapToStock && it.targetQty > it.totalStok) {
      const preNs = it.targetQty * it.unitPrice;
      it.targetQty = Math.max(0, it.totalStok);
      const postNs = it.targetQty * it.unitPrice;
      const deficit = Math.max(0, preNs - postNs);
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

  subcatDeficitByCategory.forEach((deficitNs, category) => {
    const eligibleItems = nonPromoActive.filter(
      (it) =>
        it.category === category &&
        !cappedSubcats.has(it.subcategory) &&
        resolveTagActionForItem(it.tag, tagRules, masterRules) === 'IN' &&
        it.unitPrice > 0 &&
        (it.historyQty > 0 || it.totalStok > 0)
    );
    const baseWeightSum = eligibleItems.reduce(
      (s, it) => s + Math.max(1, it.targetQty * it.unitPrice),
      0
    );
    if (eligibleItems.length === 0 || baseWeightSum <= 0) {
      uncappedShortage += deficitNs;
      return;
    }

    for (let i = 0; i < eligibleItems.length; i++) {
      const it = eligibleItems[i];
      const weight = Math.max(1, it.targetQty * it.unitPrice) / baseWeightSum;
      const addNs = deficitNs * weight;
      const addQty = Math.round(addNs / it.unitPrice);
      if (addQty > 0) {
        it.targetQty += addQty;
        it.dasarAlokasi = `${it.dasarAlokasi} + Redistribusi Defisit`;
      }
    }
    totalDeficitRedistributed += deficitNs;
  });

  let notice = '';
  if (totalDeficitRedistributed > 0 || uncappedShortage > 0) {
    const parts: string[] = [];
    if (totalDeficitRedistributed > 0) {
      parts.push(
        `Defisit stok sebesar Rp ${Math.round(totalDeficitRedistributed).toLocaleString('id-ID')} berhasil diredistribusi secara proporsional ke Subcategory lain dalam Category yang sama.`
      );
    }
    if (uncappedShortage > 0) {
      parts.push(
        `Sisa defisit Rp ${Math.round(uncappedShortage).toLocaleString('id-ID')} belum terserap karena seluruh Subcategory dalam Category tersebut dibatasi stok.`
      );
    }
    notice = parts.join(' ');
  }

  return { items: working, redistributionNotice: notice };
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
    const map = new Map<string, ServerDimensionSummaryRow>();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const safeQty = Math.max(0, Number(it.targetQty) || 0);
      const safeHpp = Math.max(0, Number(it.hpp) || 0);
      const safeTargetGm = Math.min(85, Math.max(5, Number(it.targetGmPct) || 32));
      let effectivePrice = Number(it.unitPrice) || 0;
      if (effectivePrice <= 0 && safeQty > 0) {
        if (it.historyQty > 0 && it.historyNs > 0) {
          effectivePrice = it.historyNs / it.historyQty;
        } else if (safeHpp > 0) {
          effectivePrice = Math.round((safeHpp / (1 - safeTargetGm / 100)) * PPN_DIVISOR);
        }
      }
      const targetNs = safeQty * effectivePrice;
      const targetDpp = targetNs / PPN_DIVISOR;
      const targetGp = targetDpp - safeQty * safeHpp;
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
        };
        map.set(key, cur);
      }
      cur.itemCount += 1;
      cur.totalStok += it.totalStok;
      cur.histQty += it.historyQty;
      cur.targetQty += safeQty;
      cur.histNs += it.historyNs;
      cur.targetNs += targetNs;
      if (it.isPromoLocked) cur.promoTargetNs += targetNs;
      else {
        cur.nonPromoHistNs += it.historyNs;
        cur.nonPromoTargetNs += targetNs;
      }
      cur.targetDpp += targetDpp;
      cur.targetGp += targetGp;
    }

    const rows = Array.from(map.values()).map((r) => ({
      ...r,
      growthPct: r.histNs > 0 ? ((r.targetNs - r.histNs) / r.histNs) * 100 : 0,
      gmPct: computeWeightedGmPct(r.targetGp, r.targetDpp),
    }));
    rows.sort((a, b) => b.targetNs - a.targetNs);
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

  // 1. Load branches, products, latest snapshots per (branch_id, item_code), tag rules, master tag dataset, promo, & price data in parallel
  const priceKeySame = req.sameStore.selectedPricePeriodKey || req.periodKey;
  const priceKeyNew = req.newStore.selectedPricePeriodKey || req.periodKey;
  const uniquePriceKeys = Array.from(new Set([priceKeySame, priceKeyNew]));

  const [
    branchesRes,
    productsRes,
    snapshotsRes,
    tagConfigRes,
    masterTagDatasetRes,
    promoRes,
    hargaRes,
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
    pool.query<{ period_key: string; data: unknown }>(
      'SELECT period_key, data FROM simulasi_harga_periods WHERE period_key = ANY($1::text[])',
      [uniquePriceKeys]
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

  // Parse Posted Promo Map
  const postedPromoMap = new Map<string, { qty: number; fixPrice: number; programName: string }>();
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
      const histQty = Number(it.historyQty) || 0;
      const override = it.targetQtyOverride !== null && it.targetQtyOverride !== undefined
        ? Math.max(0, Number(it.targetQtyOverride) || 0)
        : Math.max(0, Math.round(histQty * (1 + estPct / 100)));
      const price = Number(it.price) || 0;
      const diskonRp = Number(it.diskonRp) || 0;
      const tipe = String(it.tipePromo ?? '');
      let fixPrice = price;
      if (tipe === 'Diskon Langsung') fixPrice = Math.max(0, price - diskonRp);
      else if (tipe === 'Potongan Rp + Min Qty') {
        const minQty = Number(it.minQty) || 0;
        const pot = Number(it.potPerUnit) || 0;
        fixPrice = override >= minQty ? Math.max(0, price - pot) : price;
      }
      const prev = postedPromoMap.get(key);
      if (!prev) {
        postedPromoMap.set(key, {
          qty: override,
          fixPrice,
          programName: prog?.namaProgram ?? 'Program Promo',
        });
      } else {
        prev.qty += override;
      }
    }
    for (const kkp of pData.kkpRows ?? []) {
      const key = normalizeItemCodeExact(kkp.itemCode);
      if (!key || postedPromoMap.has(key)) continue;
      const hargaJual = Number(kkp.hargaJual) || 0;
      const diskonRp = Number(kkp.diskonRp) || 0;
      const stockObj = (kkp.targetSalesQty ?? {}) as Record<string, unknown>;
      const targetSum = Object.values(stockObj).reduce<number>((s, v) => s + (Number(v) || 0), 0);
      postedPromoMap.set(key, {
        qty: Math.max(0, targetSum || Number(kkp.qty) || 0),
        fixPrice: Math.max(0, hargaJual - diskonRp),
        programName: String(kkp.mekanisme ?? 'Program Promo'),
      });
    }
  }

  // Parse Simulasi Harga period maps
  const hargaMapByPeriod = new Map<
    string,
    Map<string, { unitPrice: number; hpp: number; targetGmPct: number; tag: string }>
  >();
  for (const hRow of hargaRes.rows) {
    const map = new Map<string, { unitPrice: number; hpp: number; targetGmPct: number; tag: string }>();
    const hData = hRow.data as {
      targetGmTotalPct?: number;
      rows?: Array<Record<string, unknown>>;
    } | null;
    if (hData && Array.isArray(hData.rows)) {
      const fallbackGm = Number(hData.targetGmTotalPct) || 32;
      for (const r of hData.rows) {
        const key = normalizeItemCodeExact(r.itemCode);
        if (!key) continue;
        const recHarga = Number(r.recHargaJual) || 0;
        const recDisc = Number(r.recDiskonRp) || 0;
        const recFixed = Math.max(0, recHarga - recDisc);
        const actHarga = Number(r.actualHargaJual) || 0;
        const actDisc = Number(r.actualDiskonRp) || 0;
        const actFixed = Math.max(0, actHarga - actDisc);
        map.set(key, {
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
    if (ids.length === 0 && branches.length > 0) {
      if (scope === 'new-store') return [branches[branches.length - 1].id];
      return branches.map((b) => b.id);
    }
    return ids;
  };

  let totalLinesAggregated = 0;

  // SQL-backed Sales History aggregation per scope
  const fetchSalesHistoryForScope = async (
    scope: 'same-store' | 'new-store',
    startISO: string,
    endISO: string
  ): Promise<Map<string, { qty: number; dpp: number; gross: number; hpp: number }>> => {
    const branchIds = getScopeBranchIds(scope);
    const histMap = new Map<string, { qty: number; dpp: number; gross: number; hpp: number }>();
    if (branchIds.length === 0) return histMap;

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

    let rows = (
      await pool.query<{
        item_code: string;
        qty: number;
        dpp: number;
        gross: number;
        hpp: number;
        line_count: number;
      }>(sqlPrimary, [startISO, endISO, branchIds])
    ).rows;

    // Fallback to latest 800 deduplicated transactions in scope if exact range has no sales
    if (rows.length === 0) {
      const sqlFallback = `
        WITH dedup_tx AS (
          SELECT DISTINCT ON (date_iso, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id))
            id, date_iso, branch_id, items
          FROM transactions
          WHERE status <> 'Retur'
            AND branch_id = ANY($1::text[])
          ORDER BY date_iso DESC, branch_id, COALESCE(NULLIF(TRIM(receipt_no), ''), id), id DESC
          LIMIT 800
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
        }>(sqlFallback, [branchIds])
      ).rows;
    }

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      totalLinesAggregated += Number(r.line_count) || 0;
      const exact = normalizeItemCodeExact(r.item_code);
      const loose = normalizeItemCodeLoose(r.item_code);
      const entry = {
        qty: Number(r.qty) || 0,
        dpp: Number(r.dpp) || 0,
        gross: Number(r.gross) || 0,
        hpp: Number(r.hpp) || 0,
      };
      if (exact) histMap.set(exact, entry);
      if (loose && !histMap.has(loose)) histMap.set(loose, entry);
    }

    return histMap;
  };

  const buildBaseItemsForScope = (
    scope: 'same-store' | 'new-store',
    histMap: Map<string, { qty: number; dpp: number; gross: number; hpp: number }>,
    pricePeriodKey: string,
    historyEndISO: string
  ): ServerTargetItemRow[] => {
    const scopeBranchIds = new Set(getScopeBranchIds(scope));
    const priceRowMap = hargaMapByPeriod.get(pricePeriodKey);
    const periodHint = pricePeriodKey || historyEndISO.slice(0, 7);

    const out: ServerTargetItemRow[] = new Array(products.length);
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const codeKey = normalizeItemCodeExact(p.item_code);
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

      const hist = histMap.get(codeKey) ?? histMap.get(looseKey) ?? {
        qty: 0,
        dpp: 0,
        gross: 0,
        hpp: 0,
      };

      const priceMeta = priceRowMap?.get(codeKey);
      const masterTagHit =
        masterTagByKey.get(codeKey) ??
        masterTagByKey.get(normalizeItemCodeExact(p.sku)) ??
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

      const dailyHpp = pickLatestPositiveMapValue(p.daily_cost_by_date, periodHint);
      const dailySell = pickLatestPositiveMapValue(p.daily_sell_price_by_date, periodHint);
      const masterHpp = dailyHpp > 0 ? dailyHpp : Math.max(0, Number(p.cost_price) || 0);
      const masterSell = dailySell > 0 ? dailySell : Math.max(0, Number(p.sell_price) || 0);
      const histUnitHpp = hist.qty > 0 && hist.hpp > 0 ? hist.hpp / hist.qty : 0;
      const hpp = (priceMeta && priceMeta.hpp > 0 ? priceMeta.hpp : 0) || masterHpp || histUnitHpp || 0;
      const targetGmPct = priceMeta?.targetGmPct ?? 32;

      const unitPrice = resolveTargetUnitPriceIncPpnServer({
        simulasiHargaUnitPrice: priceMeta?.unitPrice ?? 0,
        histQty: hist.qty,
        histDpp: hist.dpp,
        histGross: hist.gross,
        masterSellPrice: masterSell,
        hasDailySellPrice: dailySell > 0,
        hpp,
        targetGmPct,
      });

      const safeHistQty = Math.max(0, hist.qty);
      const historyDpp =
        hist.dpp > 0 ? hist.dpp : safeHistQty > 0 ? (safeHistQty * unitPrice) / PPN_DIVISOR : 0;
      const historyNs =
        hist.gross > historyDpp * 1.005 ? hist.gross : historyDpp * PPN_DIVISOR;
      const historyHpp = hist.hpp > 0 ? hist.hpp : safeHistQty * hpp;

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
        hpp,
        targetGmPct,
        isPromoLocked: false,
        dasarAlokasi: 'History Baseline',
      };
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
    const baseSame = buildBaseItemsForScope(
      'same-store',
      sameHistMap,
      priceKeySame,
      req.sameStore.historyEndISO
    );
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
    const baseNew = buildBaseItemsForScope(
      'new-store',
      newHistMap,
      priceKeyNew,
      req.newStore.historyEndISO
    );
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
