import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from './gmMetrics';
import { PPN_DIVISOR } from './promoMerchEngine';

export type WholesaleTierKey = 't1_5' | 't6_20' | 't21_50' | 't51_99' | 't100_299' | 't300_plus';

export interface WholesaleTierDef {
  key: WholesaleTierKey;
  label: string;
  minQty: number;
  maxQty: number | null;
}

export const WHOLESALE_TIERS: readonly WholesaleTierDef[] = [
  { key: 't1_5', label: '1-5', minQty: 1, maxQty: 5 },
  { key: 't6_20', label: '6-20', minQty: 6, maxQty: 20 },
  { key: 't21_50', label: '21-50', minQty: 21, maxQty: 50 },
  { key: 't51_99', label: '51-99', minQty: 51, maxQty: 99 },
  { key: 't100_299', label: '100-299', minQty: 100, maxQty: 299 },
  { key: 't300_plus', label: '>300', minQty: 300, maxQty: null },
] as const;

export type WholesaleDiscounts = Record<WholesaleTierKey, number>;

export type WholesaleRuleLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'item';

/**
 * - 'discount_pct': potongan % per 6 range qty dari H.Jual Retail
 * - 'markup_from_wholesale': harga jual di atas Harga Grosir Master (+XX%) untuk qty >= minQty
 * - 'hybrid': kombinasi per range qty (mis. < 100 potongan % dari Retail, >= 100 +XX% di atas H.Grs Master)
 */
export type WholesaleSpecialRuleMode = 'discount_pct' | 'markup_from_wholesale' | 'hybrid';

export interface WholesaleTierRuleConfig {
  method: 'discount_pct' | 'markup_from_wholesale';
  /** Discount % (0..99) when method === 'discount_pct', or Markup +% (0..500) when method === 'markup_from_wholesale' */
  value: number;
}

export type WholesaleTierConfigMap = Record<WholesaleTierKey, WholesaleTierRuleConfig>;

export const WHOLESALE_RULE_LEVEL_LABELS: Record<WholesaleRuleLevel, string> = {
  dept: 'Dept',
  subdept: 'Subdept',
  category: 'Category',
  subcategory: 'Subcategory',
  item: 'Item Code / Name',
};

/** Priority order: most specific wins over broader dimensions */
export const WHOLESALE_RULE_PRIORITY: readonly WholesaleRuleLevel[] = [
  'item',
  'subcategory',
  'category',
  'subdept',
  'dept',
];

export interface WholesaleSpecialRule {
  id: string;
  level: WholesaleRuleLevel;
  /** Dimension name (Dept/Subdept/Category/Subcategory) or Item Code when level === 'item' */
  value: string;
  /** Human-readable display label (e.g. "1006178 — ZAM-ZAM 5 L" for item level) */
  label: string;
  /** Mode penentuan skema khusus (default: 'discount_pct' untuk kompatibilitas lama) */
  mode?: WholesaleSpecialRuleMode;
  /** Digunakan ketika mode === 'discount_pct' (atau untuk range di bawah minQty jika diinginkan) */
  discounts: WholesaleDiscounts;
  /** Tambahan % di atas Harga Grosir Master (H.Grs × (1 + markupPct / 100)) ketika mode === 'markup_from_wholesale' */
  wholesaleMarkupPct?: number;
  /** Minimal pembelian (pcs) agar harga di atas Harga Grosir Master berlaku */
  minQty?: number;
  /** Konfigurasi eksplisit per tier (1-5 s.d. >300) untuk mode 'hybrid' (atau hasil penggabungan Skema 1 + Skema 2) */
  tierConfigs?: Partial<WholesaleTierConfigMap>;
  note?: string;
}

export interface WholesalePricingConfig {
  standardDiscounts: WholesaleDiscounts;
  specialRules: WholesaleSpecialRule[];
  updatedAtISO: string;
}

// ==================== MASTER HARGA GROSIR (TOKO GROSIR) ====================

export interface MasterWholesalePriceEntry {
  itemCode: string;
  itemName: string;
  /** Harga grosir terbaru (nilai positif di tanggal terakhir, dipakai oleh Target Simulation & Product View) */
  wholesalePrice: number;
  /** Riwayat harga jual grosir harian per tanggal YYYY-MM-DD (ditampilkan di Master Data > Pricing) */
  dailyWholesalePriceByDate?: Record<string, number>;
  updatedAtISO?: string;
}

export interface MasterWholesalePriceStore {
  items: MasterWholesalePriceEntry[];
  updatedAtISO: string;
  fileName?: string;
}

export const MASTER_WHOLESALE_PRICE_UPDATED_EVENT = 'mdmkt:master-wholesale-price-updated';
export const WHOLESALE_CONFIG_UPDATED_EVENT = 'mdmkt:wholesale-config-updated';

export const DEFAULT_WHOLESALE_STANDARD_DISCOUNTS: WholesaleDiscounts = {
  t1_5: 0,
  t6_20: 0,
  t21_50: 0,
  t51_99: 0,
  t100_299: 0,
  t300_plus: 0,
};

export function createDefaultWholesaleConfig(): WholesalePricingConfig {
  return {
    standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
    specialRules: [],
    updatedAtISO: new Date().toISOString(),
  };
}

export function clampDiscountPct(raw: unknown): number {
  const n = Number(raw);
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.min(99, Math.round(n * 100) / 100));
}

export function clampMarkupPct(raw: unknown): number {
  const n = Number(raw);
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.min(500, Math.round(n * 100) / 100));
}

export function clampMinQty(raw: unknown): number {
  const n = Number(raw);
  if (!Number.isFinite(n)) return 1;
  return Math.max(1, Math.min(100_000, Math.round(n)));
}

/**
 * Pembulatan harga skema grosir ke kelipatan Rp 500 yang paling mendekati.
 * Contoh: 12.249 -> 12.000, 12.250 -> 12.500, 12.749 -> 12.500, 12.750 -> 13.000.
 */
export function roundToNearest500(val: number): number {
  const n = Number(val);
  if (!Number.isFinite(n) || n <= 0) return 0;
  const rounded = Math.round(n / 500) * 500;
  return rounded > 0 ? rounded : 500;
}

export function tierQualifiesForMinQty(tier: WholesaleTierDef, minQty: number): boolean {
  const safeMin = Math.max(1, Math.round(Number(minQty) || 1));
  return tier.maxQty === null || tier.maxQty >= safeMin;
}

export function sanitizeWholesaleDiscounts(
  raw?: Partial<WholesaleDiscounts> | null
): WholesaleDiscounts {
  return {
    t1_5: clampDiscountPct(raw?.t1_5 ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t1_5),
    t6_20: clampDiscountPct(raw?.t6_20 ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t6_20),
    t21_50: clampDiscountPct(raw?.t21_50 ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t21_50),
    t51_99: clampDiscountPct(raw?.t51_99 ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t51_99),
    t100_299: clampDiscountPct(raw?.t100_299 ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t100_299),
    t300_plus: clampDiscountPct(raw?.t300_plus ?? DEFAULT_WHOLESALE_STANDARD_DISCOUNTS.t300_plus),
  };
}

export function createDefaultTierConfigMap(): WholesaleTierConfigMap {
  return {
    t1_5: { method: 'discount_pct', value: 0 },
    t6_20: { method: 'discount_pct', value: 0 },
    t21_50: { method: 'discount_pct', value: 0 },
    t51_99: { method: 'discount_pct', value: 0 },
    t100_299: { method: 'discount_pct', value: 0 },
    t300_plus: { method: 'discount_pct', value: 0 },
  };
}

export function createHybridPresetUnder100Over100(
  under100Discounts: Partial<Record<'t1_5' | 't6_20' | 't21_50' | 't51_99', number>> = {
    t1_5: 0,
    t6_20: 2,
    t21_50: 4,
    t51_99: 6,
  },
  over100MarkupPct = 5
): WholesaleTierConfigMap {
  const safeMarkup = clampMarkupPct(over100MarkupPct);
  return {
    t1_5: { method: 'discount_pct', value: clampDiscountPct(under100Discounts.t1_5 ?? 0) },
    t6_20: { method: 'discount_pct', value: clampDiscountPct(under100Discounts.t6_20 ?? 2) },
    t21_50: { method: 'discount_pct', value: clampDiscountPct(under100Discounts.t21_50 ?? 4) },
    t51_99: { method: 'discount_pct', value: clampDiscountPct(under100Discounts.t51_99 ?? 6) },
    t100_299: { method: 'markup_from_wholesale', value: safeMarkup },
    t300_plus: { method: 'markup_from_wholesale', value: safeMarkup },
  };
}

export function sanitizeTierConfigMap(
  raw?: Partial<WholesaleTierConfigMap> | null,
  fallbackDiscounts?: Partial<WholesaleDiscounts> | null
): WholesaleTierConfigMap {
  const fb = sanitizeWholesaleDiscounts(fallbackDiscounts);
  const out = {} as WholesaleTierConfigMap;
  for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
    const k = WHOLESALE_TIERS[i].key;
    const cell = raw?.[k];
    if (cell && cell.method === 'markup_from_wholesale') {
      out[k] = { method: 'markup_from_wholesale', value: clampMarkupPct(cell.value) };
    } else if (cell && cell.method === 'discount_pct') {
      out[k] = { method: 'discount_pct', value: clampDiscountPct(cell.value) };
    } else {
      out[k] = { method: 'discount_pct', value: fb[k] };
    }
  }
  return out;
}

/** Resolve effective per-tier method & value for any rule (supports discount_pct, markup_from_wholesale, and hybrid). */
export function getEffectiveTierConfigsForRule(rule: WholesaleSpecialRule): WholesaleTierConfigMap {
  if (rule.mode === 'hybrid' || (rule.tierConfigs && Object.keys(rule.tierConfigs).length > 0)) {
    return sanitizeTierConfigMap(rule.tierConfigs, rule.discounts);
  }
  if (rule.mode === 'markup_from_wholesale') {
    const markupPct = clampMarkupPct(rule.wholesaleMarkupPct ?? 0);
    const minQty = clampMinQty(rule.minQty ?? 1);
    const out = {} as WholesaleTierConfigMap;
    for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
      const def = WHOLESALE_TIERS[i];
      if (tierQualifiesForMinQty(def, minQty)) {
        out[def.key] = { method: 'markup_from_wholesale', value: markupPct };
      } else {
        out[def.key] = { method: 'discount_pct', value: clampDiscountPct(rule.discounts?.[def.key] ?? 0) };
      }
    }
    return out;
  }
  return sanitizeTierConfigMap(undefined, rule.discounts);
}

/** Infer canonical mode ('discount_pct' | 'markup_from_wholesale' | 'hybrid') from a tier config map. */
export function inferRuleModeFromTierConfigs(
  tierConfigs: WholesaleTierConfigMap
): WholesaleSpecialRuleMode {
  let hasMarkup = false;
  let hasActiveDiscount = false;
  for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
    const cfg = tierConfigs[WHOLESALE_TIERS[i].key];
    if (cfg.method === 'markup_from_wholesale') hasMarkup = true;
    else if (cfg.value > 0) hasActiveDiscount = true;
  }
  if (hasMarkup && hasActiveDiscount) return 'hybrid';
  if (hasMarkup) return 'markup_from_wholesale';
  return 'discount_pct';
}

/** Inspect whether an incoming tier config overlaps with an existing rule on the same target. */
export function detectTierConflict(
  existingRule: WholesaleSpecialRule,
  incomingTiers: WholesaleTierConfigMap,
  incomingActiveKeys?: WholesaleTierKey[]
): {
  overlappingTiers: WholesaleTierKey[];
  mergedTiers: WholesaleTierConfigMap;
  mergedMode: WholesaleSpecialRuleMode;
} {
  const existingTiers = getEffectiveTierConfigsForRule(existingRule);
  const activeSet = new Set<WholesaleTierKey>(
    incomingActiveKeys ??
      WHOLESALE_TIERS.filter((t) => {
        const c = incomingTiers[t.key];
        return c.method === 'markup_from_wholesale' || c.value > 0;
      }).map((t) => t.key)
  );

  const overlappingTiers: WholesaleTierKey[] = [];
  const mergedTiers = {} as WholesaleTierConfigMap;

  for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
    const k = WHOLESALE_TIERS[i].key;
    const ex = existingTiers[k];
    const inc = incomingTiers[k];
    const exActive = ex.method === 'markup_from_wholesale' || ex.value > 0;
    const incActive = activeSet.has(k);

    if (exActive && incActive) {
      overlappingTiers.push(k);
    }
    mergedTiers[k] = incActive ? { ...inc } : { ...ex };
  }

  return {
    overlappingTiers,
    mergedTiers,
    mergedMode: inferRuleModeFromTierConfigs(mergedTiers),
  };
}

export function sanitizeWholesaleConfig(
  raw?: Partial<WholesalePricingConfig> | null
): WholesalePricingConfig {
  const validLevels = new Set<WholesaleRuleLevel>([
    'dept',
    'subdept',
    'category',
    'subcategory',
    'item',
  ]);
  const specialRules: WholesaleSpecialRule[] = Array.isArray(raw?.specialRules)
    ? raw.specialRules
        .filter((r): r is WholesaleSpecialRule =>
          Boolean(r && typeof r === 'object' && validLevels.has(r.level))
        )
        .map((r, idx) => {
          const mode: WholesaleSpecialRuleMode =
            r.mode === 'hybrid'
              ? 'hybrid'
              : r.mode === 'markup_from_wholesale'
                ? 'markup_from_wholesale'
                : 'discount_pct';
          const cleanDiscounts = sanitizeWholesaleDiscounts(r.discounts);
          const hasExplicitTiers = Boolean(r.tierConfigs && Object.keys(r.tierConfigs).length > 0);
          const cleanTierConfigs = hasExplicitTiers
            ? sanitizeTierConfigMap(r.tierConfigs, cleanDiscounts)
            : undefined;
          return {
            id: String(r.id || `wrule-${Date.now()}-${idx}`),
            level: r.level,
            value: String(r.value || '').trim(),
            label: String(r.label || r.value || '').trim(),
            mode,
            discounts: cleanDiscounts,
            ...(cleanTierConfigs ? { tierConfigs: cleanTierConfigs } : {}),
            ...(mode === 'markup_from_wholesale' || mode === 'hybrid'
              ? {
                  wholesaleMarkupPct: clampMarkupPct(r.wholesaleMarkupPct ?? 5),
                  minQty: clampMinQty(r.minQty ?? 100),
                }
              : {}),
            note: r.note ? String(r.note).trim() : undefined,
          };
        })
        .filter((r) => r.value.length > 0)
    : [];

  return {
    standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
    specialRules,
    updatedAtISO: raw?.updatedAtISO || new Date().toISOString(),
  };
}

export function resolveLatestPositiveFromDailyMap(
  dailyMap?: Record<string, number> | null
): number {
  if (!dailyMap || typeof dailyMap !== 'object') return 0;
  let bestDate = '';
  let bestVal = 0;
  const keys = Object.keys(dailyMap);
  for (let i = 0; i < keys.length; i++) {
    const dt = keys[i];
    const v = Number(dailyMap[dt]);
    if (Number.isFinite(v) && v > 0 && dt > bestDate) {
      bestDate = dt;
      bestVal = Math.round(v);
    }
  }
  return bestVal;
}

export function sanitizeMasterWholesalePriceStore(
  raw?: Partial<MasterWholesalePriceStore> | null
): MasterWholesalePriceStore {
  const dedup = new Map<string, MasterWholesalePriceEntry>();
  if (Array.isArray(raw?.items)) {
    for (let i = 0; i < raw.items.length; i++) {
      const it = raw.items[i];
      if (!it || typeof it !== 'object') continue;
      const code = String(it.itemCode ?? '').trim();
      const exact = normalizeItemCodeExact(code);
      if (!exact) continue;

      const cleanDaily: Record<string, number> = {};
      if (it.dailyWholesalePriceByDate && typeof it.dailyWholesalePriceByDate === 'object') {
        for (const [dt, rawVal] of Object.entries(it.dailyWholesalePriceByDate)) {
          const v = Math.round(Number(rawVal) || 0);
          if (dt.length >= 10 && v > 0) {
            cleanDaily[dt.slice(0, 10)] = v;
          }
        }
      }
      const latestDaily = resolveLatestPositiveFromDailyMap(cleanDaily);
      const fallbackPrice = Math.max(0, Math.round(Number(it.wholesalePrice) || 0));
      const resolvedPrice = latestDaily > 0 ? latestDaily : fallbackPrice;
      if (resolvedPrice <= 0 && Object.keys(cleanDaily).length === 0) continue;

      dedup.set(exact, {
        itemCode: code,
        itemName: String(it.itemName ?? '').trim(),
        wholesalePrice: resolvedPrice,
        ...(Object.keys(cleanDaily).length > 0 ? { dailyWholesalePriceByDate: cleanDaily } : {}),
        updatedAtISO: it.updatedAtISO || raw.updatedAtISO || new Date().toISOString(),
      });
    }
  }
  return {
    items: Array.from(dedup.values()),
    updatedAtISO: raw?.updatedAtISO || '',
    fileName: raw?.fileName ? String(raw.fileName) : undefined,
  };
}

export function buildMasterWholesalePriceLookup(
  store: MasterWholesalePriceStore
): Map<string, MasterWholesalePriceEntry> {
  const map = new Map<string, MasterWholesalePriceEntry>();
  for (let i = 0; i < store.items.length; i++) {
    const entry = store.items[i];
    const exact = normalizeItemCodeExact(entry.itemCode);
    const loose = normalizeItemCodeLoose(entry.itemCode);
    if (exact) map.set(exact, entry);
    if (loose && !map.has(loose)) map.set(loose, entry);
  }
  return map;
}

export function lookupMasterWholesalePrice(
  itemCode: string,
  lookup: Map<string, MasterWholesalePriceEntry>
): number {
  const exact = normalizeItemCodeExact(itemCode);
  if (exact) {
    const hit = lookup.get(exact);
    if (hit && hit.wholesalePrice > 0) return hit.wholesalePrice;
  }
  const loose = normalizeItemCodeLoose(itemCode);
  if (loose) {
    const hit = lookup.get(loose);
    if (hit && hit.wholesalePrice > 0) return hit.wholesalePrice;
  }
  return 0;
}

export interface WholesaleItemInput {
  itemCode: string;
  itemName: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  hpp: number;
  sellPrice: number;
  /** Harga Jual Toko Grosir dari Master > Harga (H.Grs) */
  masterWholesalePrice?: number;
}

export interface WholesaleTierComputed {
  key: WholesaleTierKey;
  label: string;
  /** Sumber harga tier: potongan % dari H.Jual atau markup +XX% dari H.Grs Master */
  source: 'discount_pct' | 'markup_from_wholesale';
  discountPct: number;
  wholesaleMarkupPct?: number;
  /** True jika tier memakai skema di atas H.Grs namun Master H.Jual Grosir item masih 0 / belum diimport */
  missingMasterWholesale?: boolean;
  price: number;
  gmPct: number;
}

export interface WholesaleRowComputed extends WholesaleItemInput {
  gmPct: number;
  masterWholesalePrice: number;
  masterWholesaleGmPct: number;
  schemeType: 'standar' | 'khusus';
  matchedRule: WholesaleSpecialRule | null;
  missingMasterWholesaleForRule: boolean;
  tiers: Record<WholesaleTierKey, WholesaleTierComputed>;
  avgSellPrice: number;
  avgGmPct: number;
}

export function computeUnitGmPct(sellPriceIncPpn: number, hpp: number): number {
  const safePrice = Math.max(0, Number(sellPriceIncPpn) || 0);
  const safeHpp = Math.max(0, Number(hpp) || 0);
  const dpp = safePrice / PPN_DIVISOR;
  if (dpp <= 0) return 0;
  return ((dpp - safeHpp) / dpp) * 100;
}

export interface WholesaleRuleLookupIndex {
  itemExact: Map<string, WholesaleSpecialRule>;
  itemLoose: Map<string, WholesaleSpecialRule>;
  subcategory: Map<string, WholesaleSpecialRule>;
  category: Map<string, WholesaleSpecialRule>;
  subdept: Map<string, WholesaleSpecialRule>;
  dept: Map<string, WholesaleSpecialRule>;
}

export function buildWholesaleRuleLookupIndex(
  rules: WholesaleSpecialRule[]
): WholesaleRuleLookupIndex {
  const idx: WholesaleRuleLookupIndex = {
    itemExact: new Map(),
    itemLoose: new Map(),
    subcategory: new Map(),
    category: new Map(),
    subdept: new Map(),
    dept: new Map(),
  };

  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    if (!r.value) continue;
    if (r.level === 'item') {
      const exact = normalizeItemCodeExact(r.value);
      const loose = normalizeItemCodeLoose(r.value);
      if (exact) idx.itemExact.set(exact, r);
      if (loose) idx.itemLoose.set(loose, r);
    } else {
      const norm = r.value.trim().toLowerCase();
      if (!norm) continue;
      idx[r.level].set(norm, r);
    }
  }
  return idx;
}

function isUnassignedHierarchy(val?: string | null): boolean {
  const s = (val || '').trim().toLowerCase();
  return !s || s === '-' || s === 'lainnya' || s === 'other' || s === 'others' || s === 'unknown';
}

function tokenizeNameForRuleFallback(text: string): string[] {
  return text
    .toLowerCase()
    .replace(/(\d+)\s*(kg|gr|g|ml|l|ltr|pcs|btl|box|dus)\b/gi, '$1 $2')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
}

function matchRuleByNameTokens(
  itemName: string,
  map: Map<string, WholesaleSpecialRule>
): WholesaleSpecialRule | null {
  if (!itemName || map.size === 0) return null;
  const itemTokens = new Set(tokenizeNameForRuleFallback(itemName));
  if (itemTokens.size < 2) return null;

  let bestRule: WholesaleSpecialRule | null = null;
  let bestScore = 0;

  for (const [normKey, rule] of map.entries()) {
    const ruleTokens = tokenizeNameForRuleFallback(normKey);
    if (ruleTokens.length < 2) continue;
    // Ignore optional packaging filler words like "dus"/"box"/"reguler" only if at least 2 core tokens still match
    const allMatch = ruleTokens.every((t) => itemTokens.has(t));
    if (allMatch && ruleTokens.length > bestScore) {
      bestScore = ruleTokens.length;
      bestRule = rule;
    }
  }
  return bestRule;
}

export function resolveWholesaleRuleForItem(
  item: Pick<WholesaleItemInput, 'itemCode' | 'dept' | 'subdept' | 'category' | 'subcategory'> & {
    itemName?: string;
  },
  index: WholesaleRuleLookupIndex
): WholesaleSpecialRule | null {
  const exact = normalizeItemCodeExact(item.itemCode);
  if (exact) {
    const hit = index.itemExact.get(exact);
    if (hit) return hit;
  }
  const loose = normalizeItemCodeLoose(item.itemCode);
  if (loose) {
    const hit = index.itemLoose.get(loose);
    if (hit) return hit;
  }
  const subcatKey = (item.subcategory || '').trim().toLowerCase();
  if (subcatKey) {
    const hit = index.subcategory.get(subcatKey);
    if (hit) return hit;
  }
  const catKey = (item.category || '').trim().toLowerCase();
  if (catKey) {
    const hit = index.category.get(catKey);
    if (hit) return hit;
  }
  const subdeptKey = (item.subdept || '').trim().toLowerCase();
  if (subdeptKey) {
    const hit = index.subdept.get(subdeptKey);
    if (hit) return hit;
  }
  const deptKey = (item.dept || '').trim().toLowerCase();
  if (deptKey) {
    const hit = index.dept.get(deptKey);
    if (hit) return hit;
  }

  // Safe fallback ONLY for items whose Master Product hierarchy is unassigned ("LAINNYA"/empty):
  // match Subcategory/Category rule tokens against itemName so items imported without hierarchy still connect.
  if (item.itemName && isUnassignedHierarchy(item.subcategory)) {
    const subcatFallback = matchRuleByNameTokens(item.itemName, index.subcategory);
    if (subcatFallback) return subcatFallback;
    if (isUnassignedHierarchy(item.category)) {
      const catFallback = matchRuleByNameTokens(item.itemName, index.category);
      if (catFallback) return catFallback;
    }
  }
  return null;
}

export function computeWholesaleRow(
  item: WholesaleItemInput,
  config: WholesalePricingConfig,
  ruleIndex: WholesaleRuleLookupIndex
): WholesaleRowComputed {
  const safeHpp = Math.max(0, Number(item.hpp) || 0);
  const safePrice = Math.max(0, Number(item.sellPrice) || 0);
  const safeMasterGrs = Math.max(0, Math.round(Number(item.masterWholesalePrice) || 0));
  const gmPct = computeUnitGmPct(safePrice, safeHpp);
  const masterWholesaleGmPct = safeMasterGrs > 0 ? computeUnitGmPct(safeMasterGrs, safeHpp) : 0;

  const matchedRule = resolveWholesaleRuleForItem(item, ruleIndex);
  const effectiveTierConfigs = matchedRule
    ? getEffectiveTierConfigsForRule(matchedRule)
    : createDefaultTierConfigMap();

  const hasAnyMarkupTier = WHOLESALE_TIERS.some(
    (t) => effectiveTierConfigs[t.key].method === 'markup_from_wholesale'
  );
  const missingMasterWholesaleForRule = Boolean(matchedRule && hasAnyMarkupTier && safeMasterGrs <= 0);

  const tiers = {} as Record<WholesaleTierKey, WholesaleTierComputed>;
  let sumTierPrices = 0;

  for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
    const def = WHOLESALE_TIERS[i];
    const tierCfg = effectiveTierConfigs[def.key];

    if (tierCfg.method === 'markup_from_wholesale' && safeMasterGrs > 0) {
      const markupPct = clampMarkupPct(tierCfg.value);
      const tierPrice = roundToNearest500(safeMasterGrs * (1 + markupPct / 100));
      const effectiveDiscPct =
        safePrice > 0 ? Math.round(((safePrice - tierPrice) / safePrice) * 1000) / 10 : 0;
      sumTierPrices += tierPrice;
      tiers[def.key] = {
        key: def.key,
        label: def.label,
        source: 'markup_from_wholesale',
        discountPct: effectiveDiscPct,
        wholesaleMarkupPct: markupPct,
        price: tierPrice,
        gmPct: computeUnitGmPct(tierPrice, safeHpp),
      };
    } else if (tierCfg.method === 'markup_from_wholesale') {
      // Skema +XX% di atas H.Grs aktif, namun Master H.Jual Grosir item masih 0/kosong -> fallback ke Harga Fix (0%) dengan penanda jelas
      const markupPct = clampMarkupPct(tierCfg.value);
      const tierPrice = Math.max(0, Math.round(safePrice));
      sumTierPrices += tierPrice;
      tiers[def.key] = {
        key: def.key,
        label: def.label,
        source: 'discount_pct',
        discountPct: 0,
        wholesaleMarkupPct: markupPct,
        missingMasterWholesale: true,
        price: tierPrice,
        gmPct: computeUnitGmPct(tierPrice, safeHpp),
      };
    } else {
      const discountPct = clampDiscountPct(tierCfg.value);
      const rawTierPrice = safePrice * (1 - discountPct / 100);
      const tierPrice =
        discountPct > 0 ? roundToNearest500(rawTierPrice) : Math.max(0, Math.round(rawTierPrice));
      sumTierPrices += tierPrice;
      tiers[def.key] = {
        key: def.key,
        label: def.label,
        source: 'discount_pct',
        discountPct,
        price: tierPrice,
        gmPct: computeUnitGmPct(tierPrice, safeHpp),
      };
    }
  }

  const avgSellPrice =
    WHOLESALE_TIERS.length > 0 ? Math.round(sumTierPrices / WHOLESALE_TIERS.length) : 0;
  const avgGmPct = computeUnitGmPct(avgSellPrice, safeHpp);

  return {
    ...item,
    hpp: safeHpp,
    sellPrice: safePrice,
    masterWholesalePrice: safeMasterGrs,
    masterWholesaleGmPct,
    gmPct,
    schemeType: matchedRule ? 'khusus' : 'standar',
    matchedRule,
    missingMasterWholesaleForRule,
    tiers,
    avgSellPrice,
    avgGmPct,
  };
}

// ==================== STORAGE (localStorage + IndexedDB + PostgreSQL KV) ====================

const LS_WHOLESALE_CONFIG_KEY = 'mdmkt_wholesale_pricing_config_v1';
const API_WHOLESALE_CONFIG_KEY = 'target_sim_wholesale_pricing_v1';

const LS_MASTER_WHOLESALE_PRICES_KEY = 'mdmkt_master_wholesale_prices_v1';
const API_MASTER_WHOLESALE_PRICES_KEY = 'master_wholesale_prices_v1';

export function readWholesalePricingConfigSync(): WholesalePricingConfig {
  try {
    const raw = localStorage.getItem(LS_WHOLESALE_CONFIG_KEY);
    if (raw) {
      return sanitizeWholesaleConfig(JSON.parse(raw) as Partial<WholesalePricingConfig>);
    }
  } catch {
    // Ignore storage read error
  }
  return createDefaultWholesaleConfig();
}

export async function hydrateWholesalePricingConfig(): Promise<WholesalePricingConfig> {
  let latest = readWholesalePricingConfigSync();

  try {
    const idbData = await idbGet<Partial<WholesalePricingConfig>>(LS_WHOLESALE_CONFIG_KEY);
    if (idbData && typeof idbData === 'object') {
      const sanitized = sanitizeWholesaleConfig(idbData);
      if (!latest.updatedAtISO || sanitized.updatedAtISO >= latest.updatedAtISO) {
        latest = sanitized;
      }
    }
  } catch {
    // Ignore IDB read error
  }

  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: Partial<WholesalePricingConfig> | null }>(
        `/api/reports/config/${API_WHOLESALE_CONFIG_KEY}`,
        { silent: true }
      );
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        const remote = sanitizeWholesaleConfig(res.data.data);
        latest = remote;
        try {
          localStorage.setItem(LS_WHOLESALE_CONFIG_KEY, JSON.stringify(remote));
        } catch {
          // Ignore quota
        }
        void idbSet(LS_WHOLESALE_CONFIG_KEY, remote);
      }
    } catch {
      // Fallback gracefully to local cache
    }
  }

  return latest;
}

export async function saveWholesalePricingConfig(
  config: WholesalePricingConfig
): Promise<WholesalePricingConfig> {
  const normalized: WholesalePricingConfig = {
    ...sanitizeWholesaleConfig(config),
    updatedAtISO: new Date().toISOString(),
  };

  try {
    localStorage.setItem(LS_WHOLESALE_CONFIG_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  void idbSet(LS_WHOLESALE_CONFIG_KEY, normalized);

  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent(WHOLESALE_CONFIG_UPDATED_EVENT, { detail: normalized })
    );
  }

  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_WHOLESALE_CONFIG_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
      silent: true,
    });
  }

  return normalized;
}

// ---------- Master Harga Grosir (Toko Grosir) Persistence ----------

export function readMasterWholesalePricesSync(): MasterWholesalePriceStore {
  try {
    const raw = localStorage.getItem(LS_MASTER_WHOLESALE_PRICES_KEY);
    if (raw) {
      return sanitizeMasterWholesalePriceStore(
        JSON.parse(raw) as Partial<MasterWholesalePriceStore>
      );
    }
  } catch {
    // Ignore storage read error
  }
  return { items: [], updatedAtISO: '' };
}

export async function hydrateMasterWholesalePrices(): Promise<MasterWholesalePriceStore> {
  let latest = readMasterWholesalePricesSync();

  try {
    const idbData = await idbGet<Partial<MasterWholesalePriceStore>>(
      LS_MASTER_WHOLESALE_PRICES_KEY
    );
    if (idbData && typeof idbData === 'object') {
      const sanitized = sanitizeMasterWholesalePriceStore(idbData);
      if (!latest.updatedAtISO || sanitized.updatedAtISO >= latest.updatedAtISO) {
        latest = sanitized;
      }
    }
  } catch {
    // Ignore IDB read error
  }

  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: Partial<MasterWholesalePriceStore> | null }>(
        `/api/reports/config/${API_MASTER_WHOLESALE_PRICES_KEY}`,
        { silent: true }
      );
      if (res.ok && res.data?.data && typeof res.data.data === 'object') {
        const remote = sanitizeMasterWholesalePriceStore(res.data.data);
        latest = remote;
        try {
          localStorage.setItem(LS_MASTER_WHOLESALE_PRICES_KEY, JSON.stringify(remote));
        } catch {
          // Ignore quota
        }
        void idbSet(LS_MASTER_WHOLESALE_PRICES_KEY, remote);
      }
    } catch {
      // Fallback gracefully to local cache
    }
  }

  return latest;
}

export async function saveMasterWholesalePrices(
  store: MasterWholesalePriceStore
): Promise<MasterWholesalePriceStore> {
  const normalized: MasterWholesalePriceStore = {
    ...sanitizeMasterWholesalePriceStore(store),
    updatedAtISO: new Date().toISOString(),
  };

  try {
    localStorage.setItem(LS_MASTER_WHOLESALE_PRICES_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  void idbSet(LS_MASTER_WHOLESALE_PRICES_KEY, normalized);

  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent(MASTER_WHOLESALE_PRICE_UPDATED_EVENT, { detail: normalized })
    );
  }

  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_MASTER_WHOLESALE_PRICES_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
      silent: true,
    });
  }

  return normalized;
}
