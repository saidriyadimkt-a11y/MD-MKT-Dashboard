import * as XLSX from 'xlsx';
import { Branch } from '../types/retail';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { normalizeItemCodeLoose } from './gmMetrics';
import { parseLocaleNumber, round2 } from './excelImport';
import { TagProductRule } from './tagProductRules';
import { canonicalizeSiteName, isUsahaUtamaBersaudaraAlias } from './branchFilter';

export interface MinorMpkmStoreParam {
  minor: number | null;
  mpkm: number | null;
  nPlus: number | null;
  leadTime: number | null;
  safetyStock?: number | null;
  mindis?: number | null;
  saranMinorOverride?: number | null;
  asq?: number | null;
  growthPct?: number | null;
  growthDays?: number | null;
  oosDays?: number | null;
}

export interface MinorMpkmSiteDefaults {
  leadTime: number; // default LT (hari)
  safetyStock: number; // default SS (hari)
  mindis: number; // default Mindis (pcs)
  growthPct: number; // default Estimasi Growth Season/Promo (%)
  growthDays: number; // default Periode Hari Growth (hari)
  hkOverride: number | null; // null = otomatis jumlah hari kalender bulan berjalan
}

export const DEFAULT_SITE_PARAMS: MinorMpkmSiteDefaults = {
  leadTime: 7,
  safetyStock: 7,
  mindis: 2,
  growthPct: 0,
  growthDays: 0,
  hkOverride: null,
};

export interface MinorMpkmItemRecord {
  itemCode: string;
  itemName: string;
  tag: string;
  baseUom?: string;
  asq: number | null;
  bySite: Record<string, MinorMpkmStoreParam>; // keyed by siteId (branch.id or custom site slug)
}

export interface MinorMpkmSiteColumn {
  siteId: string;
  siteName: string;
  shortLabel: string;
  branchId?: string;
}

export interface MinorMpkmPeriodData {
  periodKey: string; // YYYY-MM
  extraSites: MinorMpkmSiteColumn[];
  siteDefaults?: Record<string, MinorMpkmSiteDefaults>;
  records: Record<string, MinorMpkmItemRecord>; // keyed by normalizeItemCodeLoose(itemCode)
  updatedAtISO: string;
  lastImportFileName?: string;
}

export type MinorMpkmStoreMap = Record<string, MinorMpkmPeriodData>;

const IDB_KEY = 'inv_minor_mpkm_store_v1';
const API_KEY = 'inv_minor_mpkm_store';
export const MINOR_MPKM_SYNC_EVENT = 'mdmkt:minor-mpkm-updated';

let memStore: MinorMpkmStoreMap | null = null;

function notifyUpdated(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(MINOR_MPKM_SYNC_EVENT));
  }
}

export async function loadMinorMpkmStore(): Promise<MinorMpkmStoreMap> {
  if (isDbConnected()) {
    try {
      const res = await apiFetch<{ data?: MinorMpkmStoreMap }>(`/api/reports/config/${API_KEY}`, {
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
  const cached = await idbGet<MinorMpkmStoreMap>(IDB_KEY).catch(() => null);
  const resolved = memStore ?? (cached && typeof cached === 'object' ? cached : {});
  memStore = resolved;
  return resolved;
}

export async function saveMinorMpkmStore(store: MinorMpkmStoreMap): Promise<void> {
  memStore = store;
  await idbSet(IDB_KEY, store).catch(() => {});
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: store }),
      silent: true,
    });
  }
  notifyUpdated();
}

export function normalizeSiteKey(raw: string): string {
  return String(raw || '')
    .toLowerCase()
    .replace(/\b(outlet|cabang|toko|store|pt|cv|ud)\b\.?/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function makeCustomSiteId(siteName: string): string {
  const slug = String(siteName || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 48);
  return `site::${slug || 'default'}`;
}

export function makeShortSiteLabel(siteName: string): string {
  const clean = String(siteName || '').trim();
  if (!clean) return 'Site';
  const stripped = clean
    .replace(/^outlet\s+/i, '')
    .replace(/^cabang\s+/i, '')
    .replace(/^toko\s+/i, '')
    .replace(/^pt\.?\s+/i, '')
    .trim();
  if (stripped.length <= 18) return stripped;
  const words = stripped.split(/\s+/);
  if (words.length >= 2) {
    const abbr = words.map((w) => w.slice(0, 4)).join(' ');
    if (abbr.length <= 20) return abbr;
  }
  return `${stripped.slice(0, 17)}…`;
}

export function matchSiteToBranch(siteName: string, branches: Branch[]): Branch | null {
  const canonical = canonicalizeSiteName(siteName);
  const norm = normalizeSiteKey(canonical);
  if (!norm) return null;

  // Direct alias guarantee: Usaha Utama Bersaudara -> UUB
  if (isUsahaUtamaBersaudaraAlias(siteName)) {
    const uub = branches.find(
      (b) =>
        b.name.trim().toUpperCase() === 'UUB' ||
        b.code.trim().toUpperCase() === 'UUB' ||
        normalizeSiteKey(b.name) === 'uub'
    );
    if (uub) return uub;
  }

  for (const b of branches) {
    const bn = normalizeSiteKey(b.name);
    const bc = normalizeSiteKey(b.code);
    if (bn && (bn === norm || bn.includes(norm) || norm.includes(bn))) return b;
    if (bc && (bc === norm || norm.includes(bc))) return b;
  }
  return null;
}

/**
 * Automatically merges any legacy stored "Usaha Utama Bersaudara" extraSite/records
 * into the canonical UUB branch and deletes the duplicate extraSite entry.
 */
export function migrateUsahaUtamaToUub(
  storeMap: MinorMpkmStoreMap,
  branches: Branch[]
): { nextStore: MinorMpkmStoreMap; changed: boolean } {
  const uubBranch = branches.find(
    (b) =>
      b.name.trim().toUpperCase() === 'UUB' ||
      b.code.trim().toUpperCase() === 'UUB' ||
      normalizeSiteKey(b.name) === 'uub'
  );
  if (!uubBranch) return { nextStore: storeMap, changed: false };
  const uubId = uubBranch.id;

  let changed = false;
  const nextStore: MinorMpkmStoreMap = {};

  for (const [pk, periodData] of Object.entries(storeMap)) {
    if (!periodData) continue;

    // Identify any alias siteIds to merge into uubId
    const aliasSiteIds = new Set<string>();
    const keptExtraSites: MinorMpkmSiteColumn[] = [];
    for (const extra of periodData.extraSites ?? []) {
      if (
        extra.siteId !== uubId &&
        (isUsahaUtamaBersaudaraAlias(extra.siteName) ||
          isUsahaUtamaBersaudaraAlias(extra.shortLabel) ||
          isUsahaUtamaBersaudaraAlias(extra.siteId.replace(/^site::/, '').replace(/-/g, ' ')))
      ) {
        aliasSiteIds.add(extra.siteId);
        changed = true;
      } else {
        keptExtraSites.push(extra);
      }
    }

    // Also scan records & siteDefaults for orphaned site::*usaha-utama* keys
    for (const rec of Object.values(periodData.records ?? {})) {
      for (const sid of Object.keys(rec.bySite ?? {})) {
        if (
          sid !== uubId &&
          sid.startsWith('site::') &&
          isUsahaUtamaBersaudaraAlias(sid.replace(/^site::/, '').replace(/-/g, ' '))
        ) {
          aliasSiteIds.add(sid);
          changed = true;
        }
      }
    }

    if (aliasSiteIds.size === 0) {
      nextStore[pk] = periodData;
      continue;
    }

    const nextRecords: Record<string, MinorMpkmItemRecord> = {};
    for (const [rk, rec] of Object.entries(periodData.records ?? {})) {
      const nextBySite: Record<string, MinorMpkmStoreParam> = {};
      let mergedUub: MinorMpkmStoreParam | null = rec.bySite?.[uubId]
        ? { ...rec.bySite[uubId] }
        : null;

      for (const [sid, sp] of Object.entries(rec.bySite ?? {})) {
        if (sid === uubId) continue;
        if (aliasSiteIds.has(sid)) {
          if (!mergedUub) {
            mergedUub = { ...sp };
          } else {
            mergedUub = {
              minor: mergedUub.minor !== null ? mergedUub.minor : sp.minor,
              mpkm: mergedUub.mpkm !== null ? mergedUub.mpkm : sp.mpkm,
              nPlus: mergedUub.nPlus !== null ? mergedUub.nPlus : sp.nPlus,
              leadTime: mergedUub.leadTime !== null ? mergedUub.leadTime : sp.leadTime,
              safetyStock:
                mergedUub.safetyStock !== undefined && mergedUub.safetyStock !== null
                  ? mergedUub.safetyStock
                  : sp.safetyStock ?? null,
              mindis:
                mergedUub.mindis !== undefined && mergedUub.mindis !== null
                  ? mergedUub.mindis
                  : sp.mindis ?? null,
              saranMinorOverride:
                mergedUub.saranMinorOverride !== undefined && mergedUub.saranMinorOverride !== null
                  ? mergedUub.saranMinorOverride
                  : sp.saranMinorOverride ?? null,
              asq: mergedUub.asq !== undefined && mergedUub.asq !== null ? mergedUub.asq : sp.asq,
              growthPct: mergedUub.growthPct ?? sp.growthPct,
              growthDays: mergedUub.growthDays ?? sp.growthDays,
              oosDays: mergedUub.oosDays ?? sp.oosDays,
            };
          }
        } else {
          nextBySite[sid] = sp;
        }
      }

      if (mergedUub) {
        nextBySite[uubId] = mergedUub;
      }

      nextRecords[rk] = {
        ...rec,
        bySite: nextBySite,
      };
    }

    const nextDefaults: Record<string, MinorMpkmSiteDefaults> = {
      ...(periodData.siteDefaults ?? {}),
    };
    for (const sid of aliasSiteIds) {
      if (nextDefaults[sid] && !nextDefaults[uubId]) {
        nextDefaults[uubId] = nextDefaults[sid];
      }
      delete nextDefaults[sid];
    }

    nextStore[pk] = {
      ...periodData,
      extraSites: keptExtraSites,
      siteDefaults: nextDefaults,
      records: nextRecords,
      updatedAtISO: new Date().toISOString(),
    };
  }

  return { nextStore, changed };
}

// ============================================================================
// FORMULA ENGINE — LAWANG AGUNG PKM / MINOR-MPKM / N+ / AUTOMATIC PO / TO & DSI
// ============================================================================

export type PbStatusCode =
  | 'PB_ORDER' // PB >= Minor -> Terjadi PB sesuai kelipatan Minor
  | 'BKL_PO_TOKO' // Khusus Tag K (BKL): PO & Receipt dilakukan di toko sesuai PKM
  | 'NO_PB_BELOW_MINOR' // 0 < PB Raw < Minor -> Tidak terjadi PB
  | 'STOCK_SUFFICIENT' // OH >= PKM Exist -> Stok cukup
  | 'NON_PB_TAG'; // Tag Product tidak aktif PB otomatis

export interface PkmCalculationInput {
  totalSalesQty: number;
  hk: number; // Hari Kerja periode
  oosDays: number; // Hari Out of Stock
  asqFallback: number | null; // fallback ASQ dari upload ERP jika sales master = 0
  oh: number; // On Hand (Stok Akhir)
  minorExist: number | null;
  mpkmExist: number | null;
  nPlusExist: number | null;
  saranMinorOverride?: number | null; // manual edit Saran Minor
  lt: number; // Lead Time (hari)
  ss: number; // Safety Stock (hari)
  mindis: number; // Minimal Display (pcs)
  growthPct: number; // Estimasi Growth Season/Promo (%)
  growthDays: number; // Periode Hari Season/Promo
  hpp: number;
  sellPrice: number;
  tag: string;
  tagRule?: TagProductRule | null;
  isWarehouse?: boolean;
}

export interface PkmCalculationResult {
  effectiveDays: number; // HK - OOS (minimal 1)
  asq: number; // Slide 2: Total Sales / (HK - OOS)
  asqSource: 'sales' | 'import' | 'zero';
  autoSaranMinor: number; // Saran Minor otomatis sebelum edit
  saranMinor: number; // Saran Minor aktif (override manual jika diisi, else otomatis)
  isSaranMinorEdited: boolean;
  saranMpkmRaw: number; // { ASQ * (LT + SS) } + Minor
  saranMpkm: number; // Slide 1: max(Mindis, ceil(saranMpkmRaw)) (wajib >= Mindis)
  saranNPlus: number; // Slide 3: (ASQ * Growth% * Hari Growth) + Mindis (bila aktif)
  pkmBase: number; // Basis PKM (MPKM Exist jika terisi, else Saran MPKM)
  nPlusActive: number; // N+ aktif (N+ Exist jika terisi, else Saran N+)
  pkmExist: number; // Slide 3: PKM + N+
  pkmSaranTotal: number; // Saran MPKM + Saran N+
  pbRaw: number; // Slide 4: PKM Exist - OH
  pbQty: number; // Slide 4: 0 jika < Minor, else kelipatan Minor
  pbStatus: PbStatusCode;
  pbStatusLabel: string;
  toDays: number | null; // Slide 5: OH / ASQ
  hppSpd: number; // Slide 5: Harga Jual - (Harga Jual * GM%) per hari (= ASQ * HPP)
  dsiMpkmDays: number | null; // DSI MPKM = MPKM / ASQ
  dsiDays: number | null; // Alias DSI MPKM (MPKM / ASQ)
  rpMpkm: number; // Rp. MPKM = PKM * Harga Beli (HPP)
  rpSaranMpkm: number; // Rp. Saran MPKM = Saran MPKM * Harga Beli (HPP)
  stockValueRp: number; // OH * HPP
  gmPct: number | null;
  mpkmDelta: number | null; // Saran MPKM - MPKM Exist
}

/**
 * Slide 2: ASQ = Total Sales / (HK - OOS)
 */
export function computeAsq(
  totalSalesQty: number,
  hk: number,
  oosDays: number,
  asqFallback: number | null
): { asq: number; effectiveDays: number; source: 'sales' | 'import' | 'zero' } {
  const safeHk = Math.max(1, Math.round(hk));
  const safeOos = Math.max(0, Math.min(safeHk - 1, Math.round(oosDays)));
  const effectiveDays = Math.max(1, safeHk - safeOos);

  if (totalSalesQty > 0) {
    return {
      asq: round2(totalSalesQty / effectiveDays),
      effectiveDays,
      source: 'sales',
    };
  }
  if (asqFallback !== null && Number.isFinite(asqFallback) && asqFallback > 0) {
    return {
      asq: round2(asqFallback),
      effectiveDays,
      source: 'import',
    };
  }
  return { asq: 0, effectiveDays, source: 'zero' };
}

/**
 * Saran Minor Otomatis:
 * - Mengacu pada kebutuhan minimum 1 siklus Lead Time (ceil(ASQ * LT)), minimal sebesar Mindis.
 * - Jika ASQ = 0, menggunakan Mindis (atau Minor Exist jika sudah terisi).
 */
export function computeSaranMinor(
  asq: number,
  lt: number,
  mindis: number,
  minorExist: number | null
): number {
  const safeMindis = Math.max(0, Math.ceil(mindis || 0));
  const safeLt = Math.max(0, lt || 0);
  if (asq > 0) {
    const cycleNeed = Math.ceil(asq * Math.max(1, safeLt));
    return Math.max(1, safeMindis, cycleNeed);
  }
  if (safeMindis > 0) return safeMindis;
  if (minorExist !== null && minorExist > 0) return Math.ceil(minorExist);
  return 0;
}

/**
 * Full 5-Slide Lawang Agung PKM, Minor-MPKM, N+, Automatic PO (PB), TO & DSI Engine
 */
export function calculatePkmRow(input: PkmCalculationInput): PkmCalculationResult {
  const { asq, effectiveDays, source: asqSource } = computeAsq(
    input.totalSalesQty,
    input.hk,
    input.oosDays,
    input.asqFallback
  );

  const lt = Math.max(0, Number.isFinite(input.lt) ? input.lt : 0);
  const ss = Math.max(0, Number.isFinite(input.ss) ? input.ss : 0);
  const mindis = Math.max(0, Number.isFinite(input.mindis) ? input.mindis : 0);
  const oh = Math.max(0, Number.isFinite(input.oh) ? input.oh : 0);
  const growthPct = Math.max(0, Number.isFinite(input.growthPct) ? input.growthPct : 0);
  const growthDays = Math.max(0, Number.isFinite(input.growthDays) ? input.growthDays : 0);

  // Saran Minor (otomatis vs edit manual user)
  const autoSaranMinor = computeSaranMinor(asq, lt, mindis, input.minorExist);
  const isSaranMinorEdited =
    input.saranMinorOverride !== undefined &&
    input.saranMinorOverride !== null &&
    Number.isFinite(input.saranMinorOverride);
  const saranMinor = isSaranMinorEdited
    ? Math.max(0, round2(input.saranMinorOverride as number))
    : autoSaranMinor;

  // Minor yang dipakai untuk rumus MPKM:
  // Prioritaskan Saran Minor hasil edit manual user -> lalu Minor Exist -> lalu Saran Minor otomatis
  const minorForMpkm = isSaranMinorEdited
    ? saranMinor
    : input.minorExist !== null && Number.isFinite(input.minorExist) && input.minorExist > 0
      ? input.minorExist
      : saranMinor;

  // Slide 1: MPKM = { AVG. SALES QTY × (LT + SS) } + MINOR ; wajib >= Mindis
  const saranMpkmRaw = round2(asq * (lt + ss) + minorForMpkm);
  const saranMpkm = Math.max(Math.ceil(mindis), Math.ceil(saranMpkmRaw));

  // Slide 3: N+ = (ASQ × Estimasi Growth% × Periode Hari Growth) + Mindis
  const saranNPlus =
    growthPct > 0 && growthDays > 0
      ? Math.ceil(asq * (growthPct / 100) * growthDays + mindis)
      : 0;

  // Slide 3: PKM Exist = PKM + N+
  const hasMpkmExist = input.mpkmExist !== null && Number.isFinite(input.mpkmExist);
  const pkmBase = hasMpkmExist ? Math.max(0, input.mpkmExist as number) : saranMpkm;
  const nPlusActive =
    input.nPlusExist !== null && Number.isFinite(input.nPlusExist)
      ? Math.max(0, input.nPlusExist)
      : saranNPlus;
  const pkmExist = round2(pkmBase + nPlusActive);
  const pkmSaranTotal = round2(saranMpkm + saranNPlus);

  // Slide 4: Automatic PO / PB = PKM Exist - OH
  const pbRaw = round2(pkmExist - oh);
  const cleanTag = String(input.tag || '').trim().toUpperCase();
  const isTagKBkl = cleanTag === 'K';

  // Determine PB eligibility from Master Tag Product rule
  const tagAllowsPb = input.tagRule
    ? input.isWarehouse
      ? input.tagRule.dc.p
      : input.tagRule.toko.p
    : !['H', 'D', 'N', 'X', 'I', 'G'].includes(cleanTag);

  let pbQty = 0;
  let pbStatus: PbStatusCode = 'STOCK_SUFFICIENT';
  let pbStatusLabel = 'Stok Cukup';

  if (isTagKBkl) {
    // Khusus Item Tag K (BKL): proses PO dan Receipt dilakukan di toko, qty PO ditentukan oleh PKM
    if (pbRaw <= 0) {
      pbQty = 0;
      pbStatus = 'STOCK_SUFFICIENT';
      pbStatusLabel = 'BKL · Stok Cukup';
    } else if (minorForMpkm > 0 && pbRaw < minorForMpkm) {
      pbQty = 0;
      pbStatus = 'NO_PB_BELOW_MINOR';
      pbStatusLabel = 'BKL · < Minor';
    } else {
      pbQty =
        minorForMpkm > 0
          ? Math.floor(pbRaw / minorForMpkm) * minorForMpkm
          : Math.max(0, Math.round(pbRaw));
      pbStatus = pbQty > 0 ? 'BKL_PO_TOKO' : 'STOCK_SUFFICIENT';
      pbStatusLabel = pbQty > 0 ? 'PO Toko (BKL)' : 'BKL · Stok Cukup';
    }
  } else if (!tagAllowsPb) {
    pbQty = 0;
    pbStatus = 'NON_PB_TAG';
    pbStatusLabel = cleanTag ? `Non-PB (Tag ${cleanTag})` : 'Non-PB';
  } else if (pbRaw <= 0) {
    pbQty = 0;
    pbStatus = 'STOCK_SUFFICIENT';
    pbStatusLabel = 'Stok Cukup';
  } else if (minorForMpkm > 0 && pbRaw < minorForMpkm) {
    // Jika jumlah PB < Minor, maka tidak terjadi PB
    pbQty = 0;
    pbStatus = 'NO_PB_BELOW_MINOR';
    pbStatusLabel = 'Tidak PB (< Minor)';
  } else {
    // Jika jumlah PB >= Minor, terjadi PB sesuai kelipatan Minor
    pbQty =
      minorForMpkm > 0
        ? Math.floor(pbRaw / minorForMpkm) * minorForMpkm
        : Math.max(0, Math.round(pbRaw));
    pbStatus = pbQty > 0 ? 'PB_ORDER' : 'NO_PB_BELOW_MINOR';
    pbStatusLabel = pbQty > 0 ? 'Perlu PB' : 'Tidak PB (< Minor)';
  }

  // Slide 5: TO = On Hand / ASQ ; HPP SPD = Harga Jual - (Harga Jual * GM%) ; DSI Harian = Total Stock / HPP SPD
  const hpp = Math.max(0, Number.isFinite(input.hpp) ? input.hpp : 0);
  const sellPrice = Math.max(0, Number.isFinite(input.sellPrice) ? input.sellPrice : 0);
  const gmPct = sellPrice > 0 && hpp > 0 ? round2(((sellPrice - hpp) / sellPrice) * 100) : null;
  const unitHppFromGm =
    sellPrice > 0 && gmPct !== null ? sellPrice - sellPrice * (gmPct / 100) : hpp;
  const effectiveUnitHpp = hpp > 0 ? hpp : unitHppFromGm;

  const stockValueRp = Math.round(oh * effectiveUnitHpp);
  const hppSpd = round2(asq * effectiveUnitHpp);
  const toDays = asq > 0 ? round2(oh / asq) : oh > 0 ? Infinity : null;

  // Rumus DSI MPKM = MPKM / ASQ
  const dsiMpkmDays = asq > 0 ? round2(saranMpkm / asq) : saranMpkm > 0 ? Infinity : null;
  const dsiDays = dsiMpkmDays;

  // Rp. MPKM = PKM * Harga Beli (HPP)
  const rpMpkm = Math.round(pkmExist * effectiveUnitHpp);
  const rpSaranMpkm = Math.round(saranMpkm * effectiveUnitHpp);

  const mpkmDelta = hasMpkmExist ? round2(saranMpkm - (input.mpkmExist as number)) : null;

  return {
    effectiveDays,
    asq,
    asqSource,
    autoSaranMinor,
    saranMinor,
    isSaranMinorEdited,
    saranMpkmRaw,
    saranMpkm,
    saranNPlus,
    pkmBase,
    nPlusActive,
    pkmExist,
    pkmSaranTotal,
    pbRaw,
    pbQty,
    pbStatus,
    pbStatusLabel,
    toDays,
    hppSpd,
    dsiMpkmDays,
    dsiDays,
    rpMpkm,
    rpSaranMpkm,
    stockValueRp,
    gmPct,
    mpkmDelta,
  };
}

// ============================================================================
// EXCEL / ERP IMPORT PARSER (MAX QTY DETERMINATION, PRICE LIST, CUSTOM TEMPLATE)
// ============================================================================

export interface ParsedMaxQtyRow {
  itemCode: string;
  itemName: string;
  tag: string;
  baseUom: string;
  minor: number | null;
  mpkm: number | null;
  nPlus: number | null;
  leadTime: number | null;
  safetyStock: number | null;
  mindis: number | null;
  asq: number | null;
  stockQty?: number | null;
  status?: string;
  bySiteName?: Record<string, MinorMpkmStoreParam>;
}

export interface ParsedMaxQtyFileResult {
  fileName: string;
  format: 'max-qty-determination' | 'price-list-report' | 'multi-store-template';
  siteName: string;
  systemName: string;
  periodKey: string; // YYYY-MM or ''
  rows: ParsedMaxQtyRow[];
  detectedSites: string[];
}

function normalizeHeader(cell: unknown): string {
  return String(cell ?? '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function parsePeriodToYYYYMM(raw: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s || s === '-') return '';
  const compact = s.match(/^(20\d{2})(0[1-9]|1[0-2])$/);
  if (compact) return `${compact[1]}-${compact[2]}`;
  const ym = s.match(/^(20\d{2})[-/](0?[1-9]|1[0-2])$/);
  if (ym) return `${ym[1]}-${String(Number(ym[2])).padStart(2, '0')}`;
  const my = s.match(/^(0?[1-9]|1[0-2])[-/](20\d{2})$/);
  if (my) return `${my[2]}-${String(Number(my[1])).padStart(2, '0')}`;
  const dmy = s.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](20\d{2})/);
  if (dmy) {
    const mo = Number(dmy[2]);
    if (mo >= 1 && mo <= 12) return `${dmy[3]}-${String(mo).padStart(2, '0')}`;
  }
  const MONTHS: Record<string, string> = {
    jan: '01',
    januari: '01',
    january: '01',
    feb: '02',
    februari: '02',
    february: '02',
    mar: '03',
    maret: '03',
    march: '03',
    apr: '04',
    april: '04',
    mei: '05',
    may: '05',
    jun: '06',
    juni: '06',
    june: '06',
    jul: '07',
    juli: '07',
    july: '07',
    agu: '08',
    ags: '08',
    agustus: '08',
    aug: '08',
    august: '08',
    sep: '09',
    sept: '09',
    september: '09',
    okt: '10',
    oktober: '10',
    oct: '10',
    october: '10',
    nov: '11',
    november: '11',
    des: '12',
    desember: '12',
    dec: '12',
    december: '12',
  };
  const mName = s.toLowerCase().match(/([a-z]+)[\s\-]+(20\d{2})/);
  if (mName && MONTHS[mName[1]]) {
    return `${mName[2]}-${MONTHS[mName[1]]}`;
  }
  return '';
}

function readOptionalNum(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  const s = String(raw).trim();
  if (!s || s === '-' || s === '#N/A') return null;
  const n = parseLocaleNumber(raw);
  return Number.isFinite(n) ? round2(n) : null;
}

function readSheetMatrix(file: File): Promise<unknown[][]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: 'array', cellDates: false });
        const ws = wb.Sheets[wb.SheetNames[0]];
        if (!ws) {
          resolve([]);
          return;
        }
        const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
          header: 1,
          defval: '',
          raw: true,
        });
        resolve(rows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Gagal membaca file Excel/CSV.'));
    reader.readAsArrayBuffer(file);
  });
}

export async function parseMaxQtyDeterminationFile(file: File): Promise<ParsedMaxQtyFileResult> {
  const matrix = await readSheetMatrix(file);
  if (matrix.length === 0) {
    throw new Error('File kosong atau tidak dapat dibaca.');
  }

  let siteName = '';
  let systemName = '';
  let periodKey = '';
  let headerIdx = -1;
  let headers: string[] = [];
  let rawHeaders: string[] = [];

  const getRightValue = (row: unknown[], colIdx: number): string => {
    const cell = String(row[colIdx] ?? '').trim();
    const colon = cell.indexOf(':');
    if (colon >= 0) {
      const after = cell.slice(colon + 1).trim();
      if (after && after !== '-') return after;
    }
    for (let c = colIdx + 1; c < Math.min(row.length, colIdx + 5); c++) {
      const val = String(row[c] ?? '').trim();
      if (val && !/^(system|site|period|periode|export date)\s*:?$/i.test(val)) {
        return val;
      }
    }
    return '';
  };

  for (let r = 0; r < Math.min(20, matrix.length); r++) {
    const row = matrix[r] ?? [];
    const normRow = row.map(normalizeHeader);

    const hasItemCode = normRow.some((h) => h === 'item code' || h === 'sku' || h === 'kode item');
    const hasItemName = normRow.some(
      (h) => h === 'item name' || h === 'nama produk' || h === 'product name'
    );
    const hasParam = normRow.some(
      (h) =>
        h.includes('mqd') ||
        h.includes('min order') ||
        h.includes('minor') ||
        h.includes('mpkm') ||
        h.includes('lead time') ||
        h.includes('safety stock') ||
        h.includes('min display') ||
        h.includes('mindis') ||
        h === 'n+' ||
        h === 'lt' ||
        h === 'ss'
    );

    if ((hasItemCode || hasItemName) && hasParam) {
      headerIdx = r;
      headers = normRow;
      rawHeaders = row.map((c) => String(c ?? '').trim());
      break;
    }

    for (let c = 0; c < Math.min(row.length, 10); c++) {
      const cell = String(row[c] ?? '').trim();
      if (!cell) continue;
      if (/^site\s*:?/i.test(cell)) {
        const v = canonicalizeSiteName(getRightValue(row, c));
        if (v && v !== '-') siteName = v;
      } else if (/^system\s*:?/i.test(cell)) {
        const v = getRightValue(row, c);
        if (v && v !== '-') systemName = v;
      } else if (/^(period|periode)\s*:?/i.test(cell)) {
        const v = getRightValue(row, c);
        const pk = parsePeriodToYYYYMM(v);
        if (pk) periodKey = pk;
      } else if (/^export\s*date\s*:?/i.test(cell) && !periodKey) {
        const v = getRightValue(row, c);
        const pk = parsePeriodToYYYYMM(v);
        if (pk) periodKey = pk;
      }
    }
  }

  if (headerIdx < 0) {
    throw new Error(
      'Header tabel MAX QTY DETERMINATION / Minor-MPKM tidak ditemukan. Pastikan terdapat kolom Item Code, Item Name, dan parameter (Minor, MPKM, LT, SS, Mindis, atau N+).'
    );
  }

  const findExactOrPartial = (cands: string[]): number => {
    for (const c of cands) {
      const i = headers.indexOf(c);
      if (i >= 0) return i;
    }
    for (const c of cands) {
      const i = headers.findIndex((h) => h.includes(c));
      if (i >= 0) return i;
    }
    return -1;
  };

  const idxCode = findExactOrPartial(['item code', 'sku', 'kode item', 'itemcode']);
  const idxName = findExactOrPartial(['item name', 'nama produk', 'product name', 'nama item']);
  const idxTag = findExactOrPartial(['item tag', 'tag']);
  const idxUom = findExactOrPartial(['base uom', 'uom', 'satuan']);
  const idxAsq = findExactOrPartial(['avg sales', 'asq', 'avg sales qty']);

  // Check for multi-store wide template
  const wideCols: Array<{
    colIdx: number;
    metric: 'minor' | 'mpkm' | 'nPlus' | 'leadTime' | 'safetyStock' | 'mindis';
    site: string;
  }> = [];

  rawHeaders.forEach((rawH, idx) => {
    if (idx === idxCode || idx === idxName || idx === idxTag || idx === idxUom || idx === idxAsq) {
      return;
    }
    const m = rawH.match(
      /^(minor|mpkm|mqd\s*man|n\+|lead\s*time|lt|safety\s*stock|ss|min\s*display|mindis)\s*[-:|]\s*(.+)$/i
    );
    if (m) {
      const keyRaw = m[1].toLowerCase().replace(/\s+/g, '');
      const site = canonicalizeSiteName(m[2].trim());
      const metric: 'minor' | 'mpkm' | 'nPlus' | 'leadTime' | 'safetyStock' | 'mindis' =
        keyRaw === 'minor'
          ? 'minor'
          : keyRaw === 'n+'
            ? 'nPlus'
            : keyRaw.startsWith('lead') || keyRaw === 'lt'
              ? 'leadTime'
              : keyRaw.startsWith('safety') || keyRaw === 'ss'
                ? 'safetyStock'
                : keyRaw.startsWith('mindis') || keyRaw.startsWith('mindisplay')
                  ? 'mindis'
                  : 'mpkm';
      wideCols.push({ colIdx: idx, metric, site });
    }
  });

  if (wideCols.length >= 2) {
    const siteOrder = Array.from(new Set(wideCols.map((w) => w.site)));
    const rows: ParsedMaxQtyRow[] = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] ?? [];
      const rawCode = String(idxCode >= 0 ? row[idxCode] ?? '' : '').trim();
      const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
      const itemName = String(idxName >= 0 ? row[idxName] ?? '' : '').trim();
      if (!itemCode && !itemName) continue;
      if (itemCode.toLowerCase().startsWith('total')) continue;

      const bySiteName: Record<string, MinorMpkmStoreParam> = {};
      for (const wc of wideCols) {
        const v = readOptionalNum(row[wc.colIdx]);
        if (v === null) continue;
        if (!bySiteName[wc.site]) {
          bySiteName[wc.site] = {
            minor: null,
            mpkm: null,
            nPlus: null,
            leadTime: null,
            safetyStock: null,
            mindis: null,
          };
        }
        bySiteName[wc.site][wc.metric] = v;
      }

      rows.push({
        itemCode: itemCode || itemName,
        itemName: itemName || itemCode,
        tag: String(idxTag >= 0 ? row[idxTag] ?? '' : '').trim().toUpperCase(),
        baseUom: String(idxUom >= 0 ? row[idxUom] ?? '' : '').trim(),
        minor: null,
        mpkm: null,
        nPlus: null,
        leadTime: null,
        safetyStock: null,
        mindis: null,
        asq: idxAsq >= 0 ? readOptionalNum(row[idxAsq]) : null,
        bySiteName,
      });
    }

    return {
      fileName: file.name,
      format: 'multi-store-template',
      siteName: siteOrder.join(', '),
      systemName,
      periodKey,
      rows,
      detectedSites: siteOrder,
    };
  }

  // Standard single-site ERP report: MAX QTY DETERMINATION, PRICE LIST REPORT, or Per-Store Template
  const idxMqdMan = findExactOrPartial(['mqd man', 'mpkm exist', 'mpkm']);
  const idxMqdGen = findExactOrPartial(['mqd gen', 'pkm']);
  const idxMinOrderMan = findExactOrPartial(['min order man', 'minor exist', 'minor']);
  const idxMinOrderGen = findExactOrPartial(['min order gen']);
  const idxSafetyStock = findExactOrPartial(['safety stock man', 'safety stock', 'ss']);
  const idxMinDisplay = findExactOrPartial(['min display', 'mindis', 'mondis']);
  const idxNPlus = findExactOrPartial(['n+ exist', 'n+', 'n plus', 'nplus']);
  const idxLeadTime = findExactOrPartial(['lead time', 'leadtime', 'lt']);
  const idxStockQty = findExactOrPartial(['stock qty', 'stok', 'oh']);
  const idxStatus = findExactOrPartial(['status']);

  if (!siteName) {
    for (const rawH of rawHeaders) {
      const m = rawH.match(/^(?:minor|mqd\s*man)\s+(.+)$/i);
      if (m && m[1].trim()) {
        siteName = m[1].trim();
        break;
      }
    }
  }

  const isPriceList = headers.some((h) => h.startsWith('cogs') || h.startsWith('unit price'));

  const rows: ParsedMaxQtyRow[] = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const rawCode = String(idxCode >= 0 ? row[idxCode] ?? '' : '').trim();
    const itemCode = /^\d+\.0+$/.test(rawCode) ? rawCode.replace(/\.0+$/, '') : rawCode;
    const itemName = String(idxName >= 0 ? row[idxName] ?? '' : '').trim();
    if (!itemCode && !itemName) continue;
    const lowerCode = itemCode.toLowerCase();
    if (lowerCode === 'item code' || lowerCode === 'sku' || lowerCode.startsWith('total')) continue;

    const mqdMan = idxMqdMan >= 0 ? readOptionalNum(row[idxMqdMan]) : null;
    const mqdGen = idxMqdGen >= 0 ? readOptionalNum(row[idxMqdGen]) : null;
    const minOrderMan = idxMinOrderMan >= 0 ? readOptionalNum(row[idxMinOrderMan]) : null;
    const minOrderGen = idxMinOrderGen >= 0 ? readOptionalNum(row[idxMinOrderGen]) : null;
    const safetyStock = idxSafetyStock >= 0 ? readOptionalNum(row[idxSafetyStock]) : null;
    const mindis = idxMinDisplay >= 0 ? readOptionalNum(row[idxMinDisplay]) : null;

    const mpkm = mqdMan !== null ? mqdMan : mqdGen;
    const minor =
      minOrderMan !== null
        ? minOrderMan
        : minOrderGen !== null && minOrderGen > 0
          ? minOrderGen
          : null;

    rows.push({
      itemCode: itemCode || itemName,
      itemName: itemName || itemCode,
      tag: String(idxTag >= 0 ? row[idxTag] ?? '' : '').trim().toUpperCase(),
      baseUom: String(idxUom >= 0 ? row[idxUom] ?? '' : '').trim(),
      minor,
      mpkm,
      nPlus: idxNPlus >= 0 ? readOptionalNum(row[idxNPlus]) : null,
      leadTime: idxLeadTime >= 0 ? readOptionalNum(row[idxLeadTime]) : null,
      safetyStock,
      mindis,
      asq: idxAsq >= 0 ? readOptionalNum(row[idxAsq]) : null,
      stockQty: idxStockQty >= 0 ? readOptionalNum(row[idxStockQty]) : null,
      status: idxStatus >= 0 ? String(row[idxStatus] ?? '').trim() : undefined,
    });
  }

  const canonicalSiteName = canonicalizeSiteName(siteName || file.name.replace(/\.[^.]+$/, ''));

  return {
    fileName: file.name,
    format: isPriceList ? 'price-list-report' : 'max-qty-determination',
    siteName: canonicalSiteName,
    systemName,
    periodKey,
    rows,
    detectedSites: canonicalSiteName ? [canonicalSiteName] : [],
  };
}

export function downloadMinorMpkmTemplateXlsx(
  branches: Branch[],
  activeSiteName?: string,
  periodKey?: string
): void {
  const siteLabel = activeSiteName || branches[0]?.name || 'Outlet Gayungsari';
  const periodCompact = (periodKey || '2026-12').replace('-', '');
  const metaRows: Array<Array<string | number>> = [
    ['MAX QTY DETERMINATION', '', '', '', '', '', '', '', '', '', ''],
    ['System:', 'Finished Goods', 'Site:', siteLabel, '', '', '', '', '', '', ''],
    ['Period:', periodCompact, '', '', '', '', '', '', '', '', ''],
    [],
    [
      'Item Code',
      'Item Name',
      'Item Tag',
      'Base UOM',
      'Min Order Man',
      'MQD Man',
      'Safety Stock Man',
      'Min Display',
      'N+',
      'Lead Time',
      'Avg Sales',
    ],
    ['1006100', 'PAK GONDO ABON SAPI 100GR', 'B', 'Piece', 5, 12, 7, 2, 0, 7, 1.5],
    ['1006101', 'BUMBU GULE 100 GR', 'B', 'Pack', 5, 15, 7, 2, 0, 7, 1.2],
  ];

  const ws = XLSX.utils.aoa_to_sheet(metaRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Minor_MPKM');
  const safeSite = siteLabel.replace(/[^a-zA-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
  XLSX.writeFile(wb, `Template_Minor_MPKM_${safeSite || 'Toko'}.xlsx`);
}

export function buildEmptyPeriodData(periodKey: string): MinorMpkmPeriodData {
  return {
    periodKey,
    extraSites: [],
    siteDefaults: {},
    records: {},
    updatedAtISO: new Date().toISOString(),
  };
}

export function resolveRecordKey(itemCode: string): string {
  return normalizeItemCodeLoose(itemCode) || String(itemCode || '').trim().toLowerCase();
}
