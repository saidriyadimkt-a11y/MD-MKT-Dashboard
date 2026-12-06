import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import { readStoredMasterDataset } from './masterSubmenuStorage';

export type RoleCategoryGroup =
  | 'IMAGE BUILDER'
  | 'CASH PROFIT'
  | 'DESTINATION'
  | 'COMPLEMENTARY'
  | '';

export const ROLE_CATEGORY_GROUPS: Exclude<RoleCategoryGroup, ''>[] = [
  'IMAGE BUILDER',
  'CASH PROFIT',
  'DESTINATION',
  'COMPLEMENTARY',
];

export interface TagProductRule {
  id: string;
  no: number;
  tag: string;
  description: string;
  keterangan: string;
  toko: {
    o: boolean; // Order manual ke supplier
    p: boolean; // PB otomatis toko ke DC
    j: boolean; // Jual
    r: boolean; // Return
  };
  dc: {
    o: boolean; // Order Manual ke supplier
    p: boolean; // PB Otomatis ke supplier
    t: boolean; // TO ke toko
    r: boolean; // Return ke supplier
  };
  highlightType?: 'none' | 'primary' | 'grosir';
  roleGroupOverride?: RoleCategoryGroup;
}

export interface GroupGmBudgetMap {
  'IMAGE BUILDER': number;
  'CASH PROFIT': number;
  DESTINATION: number;
  COMPLEMENTARY: number;
  LAINNYA: number;
}

export const DEFAULT_GROUP_GM_BUDGETS: GroupGmBudgetMap = {
  'IMAGE BUILDER': 20,
  'CASH PROFIT': 27,
  DESTINATION: 32,
  COMPLEMENTARY: 37,
  LAINNYA: 30,
};

export const TOKO_FLAG_LEGEND: Array<{ key: keyof TagProductRule['toko']; code: string; label: string }> = [
  { key: 'o', code: 'O', label: 'Order manual ke supplier' },
  { key: 'p', code: 'P', label: 'PB otomatis toko ke DC' },
  { key: 'j', code: 'J', label: 'Jual' },
  { key: 'r', code: 'R', label: 'Return' },
];

export const DC_FLAG_LEGEND: Array<{ key: keyof TagProductRule['dc']; code: string; label: string }> = [
  { key: 'o', code: 'O', label: 'Order Manual ke supplier' },
  { key: 'p', code: 'P', label: 'PB Otomatis ke supplier' },
  { key: 't', code: 'T', label: 'TO ke toko' },
  { key: 'r', code: 'R', label: 'Return ke supplier' },
];

/**
 * Exact Excel formula for Role of Category Group:
 * =IF(OR(TAG="O";TAG="1");"IMAGE BUILDER";
 *   IF(OR(TAG="F";TAG="3");"CASH PROFIT";
 *     IF(TAG="M";"DESTINATION";
 *       IF(OR(TAG="B";TAG="A";TAG="C";TAG="D";TAG="G";TAG="H";TAG="I";TAG="J";TAG="K";TAG="N";TAG="P";TAG="S";TAG="T");"COMPLEMENTARY";""))))
 */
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

export function normalizeRoleCategoryGroupName(raw?: string | null): RoleCategoryGroup {
  const cleaned = String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');
  if (!cleaned) return '';
  if (cleaned === 'IMAGE BUILDER' || cleaned === 'IMAGEBUILDER') return 'IMAGE BUILDER';
  if (cleaned === 'CASH PROFIT' || cleaned === 'CASHPROFIT') return 'CASH PROFIT';
  if (cleaned === 'DESTINATION') return 'DESTINATION';
  if (cleaned === 'COMPLEMENTARY') return 'COMPLEMENTARY';
  return '';
}

export function normalizeTagCode(
  rawTag?: string | null,
  rules?: TagProductRule[]
): string {
  let t = String(rawTag ?? '')
    .trim()
    .replace(/^['"`(\[]+|['"`)\]]+$/g, '')
    .trim()
    .toUpperCase();
  if (!t || t === '-' || t === 'N/A' || t === '#N/A' || t === 'NULL' || t === 'NONE') return '';

  // Strip Excel numeric ".0" suffix (e.g. "1.0" -> "1", "3.0" -> "3")
  if (/^\d+\.0+$/.test(t)) {
    t = t.replace(/\.0+$/, '');
  }

  // Strip leading zeros on numeric tag codes (e.g. "01" -> "1", "03" -> "3")
  if (/^0+[1-9]\d*$/.test(t)) {
    t = t.replace(/^0+/, '');
  }

  // Strip optional "TAG " / "TAG-" / "TAG:" prefix (e.g. "TAG O" -> "O", "TAG 1" -> "1")
  if (/^TAG[\s:_-]+/.test(t)) {
    t = t.replace(/^TAG[\s:_-]+/, '').trim();
    if (/^0+[1-9]\d*$/.test(t)) {
      t = t.replace(/^0+/, '');
    }
  }

  const list = rules ?? readTagProductRules();
  // 1. Exact tag match
  const exact = list.find((r) => r.tag.trim().toUpperCase() === t);
  if (exact) return exact.tag.trim().toUpperCase();

  // 2. Leading token before separator (e.g. "O - ONE HUNDRED ITEM", "F (FAST MOVING)", "M / MEDIUM", "01 - ONE HUNDRED")
  const leadingMatch = t.match(/^([A-Z0-9]{1,4})(?:[\s]*[-–—:/(].*|\s+.*)$/);
  if (leadingMatch) {
    let candidate = leadingMatch[1];
    if (/^0+[1-9]\d*$/.test(candidate)) candidate = candidate.replace(/^0+/, '');
    const matched = list.find((r) => r.tag.trim().toUpperCase() === candidate);
    if (matched) return matched.tag.trim().toUpperCase();
  }

  // 3. Description match (e.g. "ONE HUNDRED ITEM" -> "O", "FAST MOVING" -> "F")
  const byDesc = list.find((r) => r.description.trim().toUpperCase() === t);
  if (byDesc) return byDesc.tag.trim().toUpperCase();

  return t;
}

export function resolveDefaultRoleGroupByTag(tag?: string): RoleCategoryGroup {
  let t = String(tag ?? '').trim().toUpperCase().replace(/\.0+$/, '');
  if (/^0+[1-9]\d*$/.test(t)) t = t.replace(/^0+/, '');
  if (!t) return '';
  if (t === 'O' || t === '1') return 'IMAGE BUILDER';
  if (t === 'F' || t === '3') return 'CASH PROFIT';
  if (t === 'M') return 'DESTINATION';
  if (COMPLEMENTARY_TAGS.has(t)) return 'COMPLEMENTARY';
  return '';
}

export function getCanonicalTagForRoleGroup(roleGroup?: RoleCategoryGroup | string | null): string {
  const norm = normalizeRoleCategoryGroupName(roleGroup);
  if (norm === 'IMAGE BUILDER') return 'O';
  if (norm === 'CASH PROFIT') return 'F';
  if (norm === 'DESTINATION') return 'M';
  if (norm === 'COMPLEMENTARY') return 'B';
  return '';
}

export function resolveRoleCategoryGroup(
  tag?: string | null,
  rules?: TagProductRule[]
): RoleCategoryGroup {
  const raw = String(tag ?? '').trim();
  if (!raw) return '';

  // Direct Role of Category label (e.g. "IMAGE BUILDER", "CASH PROFIT")
  const directRole = normalizeRoleCategoryGroupName(raw);
  if (directRole) return directRole;

  const list = rules ?? readTagProductRules();
  const code = normalizeTagCode(raw, list);
  if (!code) return '';

  const found = list.find((r) => r.tag.trim().toUpperCase() === code);
  if (found && found.roleGroupOverride !== undefined) {
    return found.roleGroupOverride;
  }
  return resolveDefaultRoleGroupByTag(code);
}

export interface MasterTagItemEntry {
  tag: string;
  roleGroup: RoleCategoryGroup;
}

export interface MasterTagItemIndex {
  size: number;
  lookup: (code?: string, sku?: string, productName?: string) => MasterTagItemEntry | undefined;
}

function normTagLookupCodeExact(raw?: string): string {
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return '';
  return /^\d+\.0+$/.test(s) ? s.replace(/\.0+$/, '') : s;
}

function normTagLookupCodeLoose(raw?: string): string {
  let s = normTagLookupCodeExact(raw);
  if (!s) return '';
  if (s.startsWith('sku-') || s.startsWith('prd-')) {
    s = s.slice(4);
  }
  return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
}

function normTagLookupCodeCompact(raw?: string): string {
  let s = normTagLookupCodeLoose(raw);
  if (!s) return '';
  s = s.replace(/[^a-z0-9]/g, '');
  return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
}

function normTagLookupName(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function readRowField(row: Record<string, string>, keys: string[]): string {
  const entries = Object.entries(row);
  for (const k of keys) {
    const val = row[k];
    if (val !== undefined && String(val).trim() !== '') return String(val).trim();
  }
  const normalizedTargetKeys = keys.map((k) => k.toLowerCase().replace(/[^a-z0-9]/g, ''));
  for (const target of normalizedTargetKeys) {
    for (const [rk, rv] of entries) {
      if (rv === undefined || String(rv).trim() === '') continue;
      const nrk = rk.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (nrk === target) return String(rv).trim();
    }
  }
  return '';
}

/**
 * Builds an O(1) per-item lookup index from the uploaded "master-tag-product" dataset
 * (keyed by exact SKU/ItemCode, loose SKU/ItemCode, compact alphanumeric SKU, and normalized Product Name).
 * Accepts optional customRows so Web Workers can use it without localStorage.
 */
export function buildMasterTagItemIndex(
  rules?: TagProductRule[],
  customRows?: Array<Record<string, string>>
): MasterTagItemIndex {
  const rows = customRows ?? readStoredMasterDataset('master-tag-product')?.rows ?? [];
  const byExact = new Map<string, MasterTagItemEntry>();
  const byLoose = new Map<string, MasterTagItemEntry>();
  const byCompact = new Map<string, MasterTagItemEntry>();
  const byName = new Map<string, MasterTagItemEntry>();

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const rawCode = readRowField(row, [
      'SKU',
      'sku',
      'Item Code',
      'itemCode',
      'ITEM CODE',
      'Kode Item',
      'Kode Produk',
      'Kode Barang',
      'PLU',
      'Kode',
    ]);
    const rawName = readRowField(row, [
      'Product Name',
      'Item Name',
      'Nama Produk',
      'Nama Item',
      'Nama Barang',
      'SKU/Product',
    ]);
    const rawTag = readRowField(row, [
      'Tag Product',
      'Tag Produk',
      'Product Tag',
      'Item Tag',
      'Tag Item',
      'Tag Toko',
      'Tagging',
      'Kode Tag',
      'Tag',
      'TAG',
      'tag',
    ]);
    const rawRole = readRowField(row, [
      'Role of Category',
      'Role Category',
      'Category Role',
      'Role Group',
      'Group Role',
      'Group',
    ]);

    const cleanTag = normalizeTagCode(rawTag, rules);
    const cleanRole =
      normalizeRoleCategoryGroupName(rawRole) || resolveRoleCategoryGroup(cleanTag, rules);
    if (!cleanTag && !cleanRole) continue;

    const entry: MasterTagItemEntry = {
      tag: cleanTag || getCanonicalTagForRoleGroup(cleanRole),
      roleGroup: cleanRole,
    };
    if (rawCode) {
      const ek = normTagLookupCodeExact(rawCode);
      const lk = normTagLookupCodeLoose(rawCode);
      const ck = normTagLookupCodeCompact(rawCode);
      if (ek) byExact.set(ek, entry);
      if (lk) byLoose.set(lk, entry);
      if (ck) byCompact.set(ck, entry);
    }
    if (rawName) {
      const nk = normTagLookupName(rawName);
      if (nk) byName.set(nk, entry);
    }
  }

  return {
    size: byExact.size + byName.size,
    lookup: (code?: string, sku?: string, productName?: string) => {
      if (byExact.size === 0 && byName.size === 0) return undefined;
      if (code) {
        const ek = normTagLookupCodeExact(code);
        if (ek) {
          const hit =
            byExact.get(ek) ??
            byLoose.get(normTagLookupCodeLoose(ek)) ??
            byCompact.get(normTagLookupCodeCompact(ek));
          if (hit) return hit;
        }
      }
      if (sku && sku !== code) {
        const ek = normTagLookupCodeExact(sku);
        if (ek) {
          const hit =
            byExact.get(ek) ??
            byLoose.get(normTagLookupCodeLoose(ek)) ??
            byCompact.get(normTagLookupCodeCompact(ek));
          if (hit) return hit;
        }
      }
      if (productName) {
        const nk = normTagLookupName(productName);
        if (nk) return byName.get(nk);
      }
      return undefined;
    },
  };
}

export const DEFAULT_TAG_PRODUCT_RULES: TagProductRule[] = [
  {
    id: 'tag-1',
    no: 1,
    tag: '1',
    description: 'ONE HUNDRED TAG A',
    keterangan: 'Item sensitive harga dan kondisi alokasi',
    toko: { o: false, p: false, j: true, r: true },
    dc: { o: true, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-2',
    no: 2,
    tag: '2',
    description: 'ONE HUNDRED TAG C',
    keterangan: 'Item sensitive harga dan kondisi konsinyasi',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: true, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-3',
    no: 3,
    tag: '3',
    description: 'FAST MOVING TAG A',
    keterangan: 'Item fast moving dan kondisi alokasi',
    toko: { o: false, p: false, j: true, r: true },
    dc: { o: true, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-4',
    no: 4,
    tag: '4',
    description: 'FAST MOVING TAG C',
    keterangan: 'Item fast moving dan kondisi konsinyasi',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: true, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-A',
    no: 5,
    tag: 'A',
    description: 'ALOKASI',
    keterangan: 'Barang yang dapat dialokasikan secara manual/sesuai permintaan',
    toko: { o: false, p: false, j: true, r: true },
    dc: { o: true, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-B',
    no: 6,
    tag: 'B',
    description: 'BAIK DAN AKTIF',
    keterangan: 'Item aktif di toko',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'primary',
  },
  {
    id: 'tag-C',
    no: 7,
    tag: 'C',
    description: 'CONSIGNMENT',
    keterangan: 'Produk-produk konsinyasi',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-D',
    no: 8,
    tag: 'D',
    description: 'DISCONTINUE',
    keterangan: 'Item yang harus segera di retur ke D.C & D.C retur ke supplier',
    toko: { o: false, p: false, j: false, r: true },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-F',
    no: 9,
    tag: 'F',
    description: 'FAST MOVING',
    keterangan: '200 item fast moving atas dasar kontribusi 60 % di sub dept',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'primary',
  },
  {
    id: 'tag-G',
    no: 10,
    tag: 'G',
    description: 'RETURN KE DC',
    keterangan: 'Tindak lanjut dari tag H yang tidak habis di jual di toko',
    toko: { o: false, p: false, j: false, r: true },
    dc: { o: false, p: false, t: false, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-H',
    no: 11,
    tag: 'H',
    description: 'NO ORDER',
    keterangan: 'Item discontinue yang tidak dapat di retur ke supplier',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: false, t: true, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-I',
    no: 12,
    tag: 'I',
    description: 'ONE SHOOT',
    keterangan: 'Produk-produk Import/sekali main',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: true, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-J',
    no: 13,
    tag: 'J',
    description: 'CONSIGNMENT BKL',
    keterangan: 'Produk-produk konsinyasi yang dikirim langsung ke toko',
    toko: { o: true, p: false, j: true, r: true },
    dc: { o: false, p: false, t: false, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-K',
    no: 14,
    tag: 'K',
    description: 'KIRIM LANGSUNG',
    keterangan: 'Item aktif yang dikirim langsung dari supplier ke toko-toko',
    toko: { o: true, p: false, j: true, r: true },
    dc: { o: false, p: false, t: false, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-L',
    no: 15,
    tag: 'L',
    description: 'ITEM IMPORT',
    keterangan: 'Item khusus import',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-M',
    no: 16,
    tag: 'M',
    description: 'MEDIUM',
    keterangan: '500 item medium moving di luar tag O dan tag F',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'primary',
  },
  {
    id: 'tag-N',
    no: 17,
    tag: 'N',
    description: 'NO ORDER',
    keterangan: 'Item yang akan di tag "D" (flush out)',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-O',
    no: 18,
    tag: 'O',
    description: 'ONE HUNDRED ITEM',
    keterangan: '100 Item sensitive harga',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'primary',
  },
  {
    id: 'tag-P',
    no: 19,
    tag: 'P',
    description: 'PROMOSI',
    keterangan: 'Item yang pada waktu tertentu di promosikan',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: true, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-Q',
    no: 20,
    tag: 'Q',
    description: 'ITEM JWK SEASONAL',
    keterangan: 'Item JWK setiap hari khusus seasonal',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: true, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-R',
    no: 21,
    tag: 'R',
    description: 'REPACKING',
    keterangan: 'Item Repacking',
    toko: { o: false, p: false, j: false, r: true },
    dc: { o: false, p: false, t: false, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-S',
    no: 22,
    tag: 'S',
    description: 'SEASONAL',
    keterangan: 'Item musiman',
    toko: { o: false, p: false, j: false, r: true },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-T',
    no: 23,
    tag: 'T',
    description: 'TEMPORARI',
    keterangan: 'Item yang mengalami kekosongan sementara dari supplier',
    toko: { o: false, p: true, j: true, r: true },
    dc: { o: false, p: false, t: true, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-U',
    no: 24,
    tag: 'U',
    description: 'ITEM GROSIR',
    keterangan: 'Item jual khusus grosir',
    toko: { o: false, p: false, j: true, r: false },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'grosir',
  },
  {
    id: 'tag-V',
    no: 25,
    tag: 'V',
    description: 'NO ORDER ITEM GROSIR',
    keterangan: 'Item flushout khusus grosir',
    toko: { o: false, p: false, j: true, r: false },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'grosir',
  },
  {
    id: 'tag-W',
    no: 26,
    tag: 'W',
    description: 'DISCONTINUE ITEM GROSIR',
    keterangan: 'Item discontinue khusus grosir',
    toko: { o: false, p: false, j: false, r: false },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'grosir',
  },
  {
    id: 'tag-X',
    no: 27,
    tag: 'X',
    description: 'ATK',
    keterangan: 'Item perlengkapan barang dagangan',
    toko: { o: true, p: true, j: false, r: true },
    dc: { o: true, p: true, t: true, r: false },
    highlightType: 'none',
  },
  {
    id: 'tag-Y',
    no: 28,
    tag: 'Y',
    description: 'RAW MATERIAL',
    keterangan: 'Raw material',
    toko: { o: false, p: false, j: false, r: false },
    dc: { o: true, p: true, t: false, r: true },
    highlightType: 'none',
  },
  {
    id: 'tag-Z',
    no: 29,
    tag: 'Z',
    description: 'ITEM MARKET PLACE',
    keterangan: 'Item jual khusus market place',
    toko: { o: false, p: false, j: true, r: false },
    dc: { o: false, p: false, t: false, r: true },
    highlightType: 'none',
  },
];

const LS_TAG_RULES_KEY = 'mdmkt_master_tag_rules_v2';
const LS_GROUP_BUDGET_KEY = 'mdmkt_report_gm_group_budgets_v1';

let memoryTagRules: TagProductRule[] | null = null;
let memoryGroupBudgets: GroupGmBudgetMap | null = null;

function dispatchTagRulesEvent(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('mdmkt:tag-rules-updated'));
  }
}

export function readTagProductRules(): TagProductRule[] {
  if (memoryTagRules) return memoryTagRules;
  try {
    const raw = localStorage.getItem(LS_TAG_RULES_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        memoryTagRules = parsed as TagProductRule[];
        return memoryTagRules;
      }
    }
  } catch {
    // Fallback to defaults
  }
  memoryTagRules = DEFAULT_TAG_PRODUCT_RULES.map((r) => ({
    ...r,
    toko: { ...r.toko },
    dc: { ...r.dc },
  }));
  return memoryTagRules;
}

export function writeTagProductRules(rules: TagProductRule[]): void {
  const normalized = rules.map((r, idx) => ({
    ...r,
    no: idx + 1,
    tag: r.tag.trim().toUpperCase(),
  }));
  memoryTagRules = normalized;
  void idbSet(LS_TAG_RULES_KEY, normalized);
  try {
    localStorage.setItem(LS_TAG_RULES_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchTagRulesEvent();
  if (isDbConnected()) {
    void apiFetch('/api/reports/config/master_tag_rules', {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    }).then((res) => {
      if (!res.ok) {
        console.warn('[Master Tag Rules] Gagal menyimpan ke PostgreSQL:', res.error);
      }
    });
  }
}

export function resetTagProductRules(): TagProductRule[] {
  const defaults = DEFAULT_TAG_PRODUCT_RULES.map((r) => ({
    ...r,
    toko: { ...r.toko },
    dc: { ...r.dc },
  }));
  writeTagProductRules(defaults);
  return defaults;
}

export function readGroupGmBudgets(): GroupGmBudgetMap {
  if (memoryGroupBudgets) return memoryGroupBudgets;
  try {
    const raw = localStorage.getItem(LS_GROUP_BUDGET_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<GroupGmBudgetMap>;
      memoryGroupBudgets = {
        ...DEFAULT_GROUP_GM_BUDGETS,
        ...parsed,
      };
      return memoryGroupBudgets;
    }
  } catch {
    // Fallback
  }
  memoryGroupBudgets = { ...DEFAULT_GROUP_GM_BUDGETS };
  return memoryGroupBudgets;
}

export function writeGroupGmBudgets(budgets: GroupGmBudgetMap): void {
  const normalized: GroupGmBudgetMap = {
    'IMAGE BUILDER': Number(budgets['IMAGE BUILDER']) || 0,
    'CASH PROFIT': Number(budgets['CASH PROFIT']) || 0,
    DESTINATION: Number(budgets.DESTINATION) || 0,
    COMPLEMENTARY: Number(budgets.COMPLEMENTARY) || 0,
    LAINNYA: Number(budgets.LAINNYA) || 0,
  };
  memoryGroupBudgets = normalized;
  void idbSet(LS_GROUP_BUDGET_KEY, normalized);
  try {
    localStorage.setItem(LS_GROUP_BUDGET_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore quota
  }
  dispatchTagRulesEvent();
  if (isDbConnected()) {
    void apiFetch('/api/reports/config/report_gm_group_budgets', {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    }).then((res) => {
      if (!res.ok) {
        console.warn('[Report GM% Budgets] Gagal menyimpan ke PostgreSQL:', res.error);
      }
    });
  }
}

export function getBudgetForRoleGroup(group: string, budgets?: GroupGmBudgetMap): number {
  const map = budgets ?? readGroupGmBudgets();
  const key = group.trim().toUpperCase();
  if (key === 'IMAGE BUILDER') return map['IMAGE BUILDER'];
  if (key === 'CASH PROFIT') return map['CASH PROFIT'];
  if (key === 'DESTINATION') return map.DESTINATION;
  if (key === 'COMPLEMENTARY') return map.COMPLEMENTARY;
  return map.LAINNYA;
}

export async function hydrateTagProductRulesFromApi(): Promise<void> {
  // Always hydrate from IndexedDB first so local mode survives refresh reliably
  const [idbRules, idbBudgets] = await Promise.all([
    idbGet<TagProductRule[]>(LS_TAG_RULES_KEY),
    idbGet<Partial<GroupGmBudgetMap>>(LS_GROUP_BUDGET_KEY),
  ]);
  if (Array.isArray(idbRules) && idbRules.length > 0) {
    memoryTagRules = idbRules;
    try {
      localStorage.setItem(LS_TAG_RULES_KEY, JSON.stringify(idbRules));
    } catch {}
  }
  if (idbBudgets && typeof idbBudgets === 'object') {
    memoryGroupBudgets = {
      ...DEFAULT_GROUP_GM_BUDGETS,
      ...idbBudgets,
    };
    try {
      localStorage.setItem(LS_GROUP_BUDGET_KEY, JSON.stringify(memoryGroupBudgets));
    } catch {}
  }

  if (!isDbConnected()) {
    dispatchTagRulesEvent();
    return;
  }

  const [rulesRes, budgetsRes] = await Promise.all([
    apiFetch<{ data?: TagProductRule[] | null }>('/api/reports/config/master_tag_rules', { silent: true }),
    apiFetch<{ data?: Partial<GroupGmBudgetMap> | null }>('/api/reports/config/report_gm_group_budgets', { silent: true }),
  ]);

  if (rulesRes.ok && Array.isArray(rulesRes.data?.data) && rulesRes.data.data.length > 0) {
    memoryTagRules = rulesRes.data.data;
    void idbSet(LS_TAG_RULES_KEY, memoryTagRules);
    try {
      localStorage.setItem(LS_TAG_RULES_KEY, JSON.stringify(memoryTagRules));
    } catch {}
  }

  if (budgetsRes.ok && budgetsRes.data?.data && typeof budgetsRes.data.data === 'object') {
    memoryGroupBudgets = {
      ...DEFAULT_GROUP_GM_BUDGETS,
      ...budgetsRes.data.data,
    };
    void idbSet(LS_GROUP_BUDGET_KEY, memoryGroupBudgets);
    try {
      localStorage.setItem(LS_GROUP_BUDGET_KEY, JSON.stringify(memoryGroupBudgets));
    } catch {}
  }

  dispatchTagRulesEvent();
}

/**
 * Checks whether a product status is considered Active (not Inactive/Nonaktif/Discontinue).
 * Products without an explicit status default to Active for backward compatibility.
 */
export function isProductActiveStatus(status?: string | null): boolean {
  const normalized = String(status ?? '').trim().toLowerCase();
  if (!normalized) return true;
  if (
    normalized === 'inactive' ||
    normalized === 'nonaktif' ||
    normalized === 'non active' ||
    normalized === 'non-active' ||
    normalized === 'not active' ||
    normalized === 'not-active' ||
    normalized === 'tidak aktif' ||
    normalized === 'discontinue' ||
    normalized === 'discontinued'
  ) {
    return false;
  }
  return true;
}

/**
 * Lookup Master Tag Product rule by tag code (case-insensitive).
 */
export function getTagProductRule(
  tag?: string | null,
  rules?: TagProductRule[]
): TagProductRule | undefined {
  const code = String(tag ?? '').trim().toUpperCase();
  if (!code) return undefined;
  const list = rules ?? readTagProductRules();
  return list.find((r) => r.tag.trim().toUpperCase() === code);
}

/**
 * Determines whether a product is eligible for Report OOS based on Master Tag Product rules:
 * - Must have Active status (non-Inactive)
 * - Must have a valid Tag in Master Tag Product with checkbox P (PB otomatis) checked:
 *   - For Warehouse / DC branches -> rule.dc.p === true
 *   - For Toko / Store branches (or default/all) -> rule.toko.p === true
 */
export function isEligibleForOosByTag(params: {
  status?: string | null;
  tag?: string | null;
  branchCategory?: 'Toko' | 'Warehouse' | string;
  rules?: TagProductRule[];
}): boolean {
  if (!isProductActiveStatus(params.status)) return false;
  const rule = getTagProductRule(params.tag, params.rules);
  if (!rule) return false;
  const isWarehouse = String(params.branchCategory ?? '').trim().toLowerCase() === 'warehouse';
  return isWarehouse ? Boolean(rule.dc.p) : Boolean(rule.toko.p);
}

/**
 * Returns sorted list of Tag codes that have P (PB otomatis) checked.
 */
export function getPbOtomatisTagCodes(
  rules?: TagProductRule[],
  branchCategory?: 'Toko' | 'Warehouse' | string
): string[] {
  const list = rules ?? readTagProductRules();
  const isWarehouse = String(branchCategory ?? '').trim().toLowerCase() === 'warehouse';
  return list
    .filter((r) => (isWarehouse ? Boolean(r.dc.p) : Boolean(r.toko.p)))
    .map((r) => r.tag.trim().toUpperCase())
    .filter(Boolean);
}

