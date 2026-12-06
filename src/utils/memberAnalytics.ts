import { Branch, Product, Transaction } from '../types/retail';
import { idbDelete, idbGet, idbSet } from './indexedDb';
import { readStoredMasterDataset } from './masterSubmenuStorage';
import { apiFetch, isDbConnected } from '../lib/apiClient';

export interface MemberCustomerRecord {
  customerId: string;
  customerName: string;
  site: string;
  registerPeriod: string;
  registerDateISO: string; // YYYY-MM-DD
  totalPoints: number;
}

export interface MemberInvoiceLine {
  dateISO: string; // YYYY-MM-DD
  orderNo: string;
  customerId: string;
  customerName: string;
  itemCode: string;
  itemName: string;
  itemDivision: string;
  itemDepartment: string;
  itemFamily: string;
  itemBrand: string;
  baseQty: number;
  amount: number;
  discount: number;
  total: number;
  site: string;
}

export type RfmSegmentId = string;

export type SegmentFreqPeriod = 'month' | 'year';

export interface MasterSegmentRule {
  id: string;
  groupSegment: string;
  minFrequency: number;
  freqPeriod: SegmentFreqPeriod;
  minTotalQty: number;
  minNetSales: number;
  colorHex: string;
  description?: string;
}

export const DEFAULT_MASTER_SEGMENT_RULES: MasterSegmentRule[] = [
  {
    id: 'seg-champions',
    groupSegment: 'Champions (VIP)',
    minFrequency: 4,
    freqPeriod: 'month',
    minTotalQty: 20,
    minNetSales: 2_000_000,
    colorHex: '#10B981',
    description: 'Belanja paling sering dengan qty & nilai Net Sales tertinggi',
  },
  {
    id: 'seg-loyal',
    groupSegment: 'Loyal Customers',
    minFrequency: 2,
    freqPeriod: 'month',
    minTotalQty: 10,
    minNetSales: 750_000,
    colorHex: '#F9A602',
    description: 'Pelanggan rutin dengan frekuensi & total belanja konsisten',
  },
  {
    id: 'seg-potential',
    groupSegment: 'Potential Loyalist',
    minFrequency: 1,
    freqPeriod: 'month',
    minTotalQty: 3,
    minNetSales: 250_000,
    colorHex: '#0EA5E9',
    description: 'Member aktif berpotensi naik ke segmen Loyal / VIP',
  },
  {
    id: 'seg-at-risk',
    groupSegment: 'At Risk / Regular',
    minFrequency: 1,
    freqPeriod: 'year',
    minTotalQty: 1,
    minNetSales: 1,
    colorHex: '#F59E0B',
    description: 'Frekuensi belanja rendah atau mulai jarang bertransaksi',
  },
  {
    id: 'seg-dormant',
    groupSegment: 'Dormant (0 Transaksi)',
    minFrequency: 0,
    freqPeriod: 'year',
    minTotalQty: 0,
    minNetSales: 0,
    colorHex: '#64748B',
    description: 'Terdaftar namun belum melakukan transaksi pada periode ini',
  },
];

export const SEGMENT_COLOR_PALETTE = [
  '#10B981',
  '#F9A602',
  '#0EA5E9',
  '#F59E0B',
  '#EC4899',
  '#8B5CF6',
  '#14B8A6',
  '#EF4444',
  '#64748B',
];

const MASTER_SEGMENTS_LS_KEY = 'mdmkt_member_master_segments_v1';
const MASTER_SEGMENTS_API_KEY = 'member_master_segments';
let memoryMasterSegments: MasterSegmentRule[] | null = null;

export function loadMasterSegmentRules(): MasterSegmentRule[] {
  if (memoryMasterSegments && memoryMasterSegments.length > 0) {
    return memoryMasterSegments;
  }
  try {
    const raw = localStorage.getItem(MASTER_SEGMENTS_LS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        memoryMasterSegments = parsed;
        return parsed;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryMasterSegments = DEFAULT_MASTER_SEGMENT_RULES.map((r) => ({ ...r }));
  return memoryMasterSegments;
}

export async function saveMasterSegmentRules(
  rules: MasterSegmentRule[]
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const sanitized: MasterSegmentRule[] = rules
    .map((r, idx) => ({
      id: r.id || `seg-${Date.now()}-${idx}`,
      groupSegment: String(r.groupSegment || '').trim() || `Segment ${idx + 1}`,
      minFrequency: Math.max(0, Number(r.minFrequency) || 0),
      freqPeriod: (r.freqPeriod === 'year' ? 'year' : 'month') as SegmentFreqPeriod,
      minTotalQty: Math.max(0, Number(r.minTotalQty) || 0),
      minNetSales: Math.max(0, Number(r.minNetSales) || 0),
      colorHex: r.colorHex || SEGMENT_COLOR_PALETTE[idx % SEGMENT_COLOR_PALETTE.length],
      description: r.description?.trim() || undefined,
    }))
    .filter((r) => r.groupSegment.length > 0);

  const finalRules =
    sanitized.length > 0 ? sanitized : DEFAULT_MASTER_SEGMENT_RULES.map((r) => ({ ...r }));
  memoryMasterSegments = finalRules;
  void idbSet(MASTER_SEGMENTS_LS_KEY, finalRules);
  try {
    localStorage.setItem(MASTER_SEGMENTS_LS_KEY, JSON.stringify(finalRules));
  } catch {
    // Ignore storage quota
  }

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${MASTER_SEGMENTS_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: finalRules }),
    });
    return { ok: true, syncedToDb: res.ok };
  }
  return { ok: true, syncedToDb: false };
}

export async function hydrateMasterSegmentRulesFromApi(): Promise<MasterSegmentRule[]> {
  const idbVal = await idbGet<MasterSegmentRule[]>(MASTER_SEGMENTS_LS_KEY);
  if (Array.isArray(idbVal) && idbVal.length > 0) {
    memoryMasterSegments = idbVal;
    try {
      localStorage.setItem(MASTER_SEGMENTS_LS_KEY, JSON.stringify(idbVal));
    } catch {}
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: MasterSegmentRule[] | null }>(
      `/api/reports/config/${MASTER_SEGMENTS_API_KEY}`,
      { silent: true }
    );
    if (res.ok && Array.isArray(res.data?.data) && res.data.data.length > 0) {
      memoryMasterSegments = res.data.data;
      void idbSet(MASTER_SEGMENTS_LS_KEY, res.data.data);
      try {
        localStorage.setItem(MASTER_SEGMENTS_LS_KEY, JSON.stringify(res.data.data));
      } catch {}
    }
  }
  return loadMasterSegmentRules();
}

export function normalizeMemberSiteName(rawSite: string, branches?: Branch[]): string {
  const cleaned = String(rawSite ?? '')
    .trim()
    .replace(/\s+/g, ' ');
  if (!cleaned) return 'NGAGEL';

  const stripPrefix = (s: string) =>
    s
      .replace(/^(outlet|cabang|toko|store|gerai)\s+/i, '')
      .replace(/\s+/g, ' ')
      .trim();

  const stripped = stripPrefix(cleaned);
  const strippedUpper = stripped.toUpperCase();

  if (branches && branches.length > 0) {
    for (let i = 0; i < branches.length; i++) {
      const b = branches[i];
      const bStripped = stripPrefix(b.name).toUpperCase();
      const bCode = String(b.code || '').trim().toUpperCase();
      if (
        strippedUpper === bStripped ||
        strippedUpper === bCode ||
        cleaned.toUpperCase() === b.name.trim().toUpperCase()
      ) {
        return bStripped || strippedUpper;
      }
    }
  }

  return strippedUpper || 'NGAGEL';
}

export function classifyMemberByMasterSegments(params: {
  frequency: number;
  totalQty: number;
  netSales: number;
  rangeDays: number;
  rules: MasterSegmentRule[];
}): MasterSegmentRule {
  const { frequency, totalQty, netSales, rangeDays, rules } = params;
  const activeRules = rules.length > 0 ? rules : DEFAULT_MASTER_SEGMENT_RULES;
  const periodMonths = Math.max(1, rangeDays / 30);
  const periodYears = Math.max(1, rangeDays / 365);

  const freqPerMonth = frequency / periodMonths;
  const freqPerYear = frequency / periodYears;

  for (let i = 0; i < activeRules.length; i++) {
    const rule = activeRules[i];
    const memberFreq = rule.freqPeriod === 'year' ? freqPerYear : freqPerMonth;
    // If all thresholds are 0, treat as catch-all / Dormant rule
    if (rule.minFrequency <= 0 && rule.minTotalQty <= 0 && rule.minNetSales <= 0) {
      if (frequency === 0 || i === activeRules.length - 1) {
        return rule;
      }
      continue;
    }
    if (
      memberFreq >= rule.minFrequency &&
      totalQty >= rule.minTotalQty &&
      netSales >= rule.minNetSales
    ) {
      return rule;
    }
  }

  return activeRules[activeRules.length - 1];
}

export type DiscountSensitivityId =
  | 'Full-Price Buyer'
  | 'Moderate Buyer'
  | 'Promo Hunter'
  | 'Belum Transaksi';

export interface MemberFavoriteItem {
  itemCode: string;
  itemName: string;
  itemDepartment: string;
  itemFamily: string;
  qty: number;
  totalSpend: number;
  orderCount: number;
}

export interface MemberRecentOrder {
  orderNo: string;
  dateISO: string;
  site: string;
  itemCount: number;
  total: number;
  discount: number;
}

export interface MemberRfmProfile {
  customerId: string;
  customerName: string;
  site: string;
  registerPeriod: string;
  registerDateISO: string;
  totalPoints: number;
  frequency: number;
  totalQty: number;
  monetary: number;
  totalDiscount: number;
  totalGrossAmount: number;
  discountRatioPct: number;
  lastTransactionISO: string;
  recencyDays: number | null;
  rScore: number;
  fScore: number;
  mScore: number;
  segment: RfmSegmentId;
  segmentColorHex?: string;
  sensitivity: DiscountSensitivityId;
  favoriteItems: MemberFavoriteItem[];
  recentOrders: MemberRecentOrder[];
}

export interface RfmSegmentSummary {
  segment: RfmSegmentId;
  label: string;
  description: string;
  count: number;
  sharePct: number;
  totalSpend: number;
  avgSpend: number;
  colorHex: string;
}

export interface MemberTrendPoint {
  key: string;
  label: string;
  memberSales: number;
  nonMemberSales: number;
  memberOrders: number;
  nonMemberOrders: number;
  memberSharePct: number;
}

export interface CategoryRankItem {
  name: string;
  totalSpend: number;
  qty: number;
  orderCount: number;
  sharePct: number;
}

export interface DiscountSensitivitySummary {
  tier: Exclude<DiscountSensitivityId, 'Belum Transaksi'>;
  label: string;
  ruleLabel: string;
  memberCount: number;
  sharePct: number;
  totalSpend: number;
  avgSpend: number;
  avgDiscountPct: number;
  colorHex: string;
}

export interface BundlingRecommendationPair {
  familyA: string;
  familyB: string;
  coOrderCount: number;
  combinedSales: number;
}

export interface MemberCampaignRecommendation {
  id: 'point-burning' | 'win-back' | 'instant-signup' | 'bundling';
  title: string;
  statusTag: string;
  priority: 'high' | 'medium' | 'healthy';
  metricHighlight: string;
  summary: string;
  suggestedAction: string;
  filterSegment?: RfmSegmentId;
}

export interface MemberKpiSummary {
  memberSales: number;
  nonMemberSales: number;
  totalSales: number;
  memberContributionPct: number;
  nonMemberContributionPct: number;
  activeMemberCount: number;
  totalRegisteredMembers: number;
  activeMemberRatePct: number;
  memberOrderCount: number;
  nonMemberOrderCount: number;
  memberAbs: number;
  nonMemberAbs: number;
  absDeltaPct: number;
  newMemberAcquisition: number;
  totalOutstandingPoints: number;
  highPointMembersCount: number;
  highPointSum: number;
}

export interface MemberAnalyticsResult {
  kpis: MemberKpiSummary;
  rfmBreakdown: RfmSegmentSummary[];
  salesTrend: MemberTrendPoint[];
  trendGranularity: 'daily' | 'monthly';
  topDepartmentsBySegment: Record<string, CategoryRankItem[]>;
  topFamiliesBySegment: Record<string, CategoryRankItem[]>;
  discountSensitivity: DiscountSensitivitySummary[];
  bundlingPairs: BundlingRecommendationPair[];
  recommendations: MemberCampaignRecommendation[];
  allMemberProfiles: MemberRfmProfile[];
  filteredMemberProfiles: MemberRfmProfile[];
  availableSites: string[];
}

export const RFM_SEGMENT_META: Record<
  string,
  { label: string; shortLabel: string; description: string; colorHex: string; badgeClass: string }
> = {
  Champions: {
    label: 'Champions (VIP)',
    shortLabel: 'Champions',
    description: 'Belanja paling baru, sering, & nilai belanja tertinggi',
    colorHex: '#10B981',
    badgeClass:
      'bg-emerald-50 text-emerald-800 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70',
  },
  'Champions (VIP)': {
    label: 'Champions (VIP)',
    shortLabel: 'Champions',
    description: 'Belanja paling sering dengan qty & nilai Net Sales tertinggi',
    colorHex: '#10B981',
    badgeClass:
      'bg-emerald-50 text-emerald-800 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800/70',
  },
  Loyal: {
    label: 'Loyal Customers',
    shortLabel: 'Loyal',
    description: 'Pelanggan rutin dengan frekuensi & nominal konsisten',
    colorHex: '#F9A602',
    badgeClass:
      'bg-indigo-50 text-indigo-800 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800/70',
  },
  'Loyal Customers': {
    label: 'Loyal Customers',
    shortLabel: 'Loyal',
    description: 'Pelanggan rutin dengan frekuensi & total belanja konsisten',
    colorHex: '#F9A602',
    badgeClass:
      'bg-indigo-50 text-indigo-800 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800/70',
  },
  Potential: {
    label: 'Potential Loyalist',
    shortLabel: 'Potential',
    description: 'Member baru / transaksi terkini yang berpotensi naik kelas',
    colorHex: '#0EA5E9',
    badgeClass:
      'bg-sky-50 text-sky-800 border-sky-200 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800/70',
  },
  'Potential Loyalist': {
    label: 'Potential Loyalist',
    shortLabel: 'Potential',
    description: 'Member aktif berpotensi naik ke segmen Loyal / VIP',
    colorHex: '#0EA5E9',
    badgeClass:
      'bg-sky-50 text-sky-800 border-sky-200 dark:bg-sky-950/60 dark:text-sky-300 dark:border-sky-800/70',
  },
  'At Risk': {
    label: 'At Risk / Hibernating',
    shortLabel: 'At Risk',
    description: 'Sudah >60 hari tidak bertransaksi atau lama pasif',
    colorHex: '#F59E0B',
    badgeClass:
      'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800/70',
  },
  'At Risk / Regular': {
    label: 'At Risk / Regular',
    shortLabel: 'At Risk',
    description: 'Frekuensi belanja rendah atau mulai jarang bertransaksi',
    colorHex: '#F59E0B',
    badgeClass:
      'bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800/70',
  },
  Dormant: {
    label: 'Dormant (0 Transaksi)',
    shortLabel: 'Dormant',
    description: 'Terdaftar dengan 0 poin & belum pernah melakukan transaksi',
    colorHex: '#64748B',
    badgeClass:
      'bg-slate-100 text-slate-700 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700',
  },
  'Dormant (0 Transaksi)': {
    label: 'Dormant (0 Transaksi)',
    shortLabel: 'Dormant',
    description: 'Terdaftar namun belum melakukan transaksi pada periode ini',
    colorHex: '#64748B',
    badgeClass:
      'bg-slate-100 text-slate-700 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700',
  },
};

export function resolveSegmentMeta(
  segment: string,
  rules?: MasterSegmentRule[],
  fallbackColorHex?: string
): { label: string; shortLabel: string; description: string; colorHex: string; badgeClass: string } {
  const known = RFM_SEGMENT_META[segment];
  const matchedRule = rules?.find((r) => r.groupSegment === segment);
  if (known && !matchedRule) return known;
  const colorHex = matchedRule?.colorHex || known?.colorHex || fallbackColorHex || '#F9A602';
  const freqLabel = matchedRule
    ? `Min. ${matchedRule.minFrequency}x/${matchedRule.freqPeriod === 'year' ? 'thn' : 'bln'} · Qty ≥ ${matchedRule.minTotalQty} · NS ≥ Rp ${Math.round(matchedRule.minNetSales).toLocaleString('id-ID')}`
    : known?.description || 'Segmen Master Member';
  return {
    label: matchedRule?.groupSegment || known?.label || segment,
    shortLabel: (matchedRule?.groupSegment || known?.shortLabel || segment).slice(0, 18),
    description: matchedRule?.description || freqLabel,
    colorHex,
    badgeClass:
      known?.badgeClass ||
      'bg-indigo-50 text-indigo-800 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800/70',
  };
}

export function isNonMemberCustomerId(rawId?: string): boolean {
  const norm = String(rawId ?? '')
    .trim()
    .toUpperCase();
  return !norm || norm === 'NONMEMBER' || norm === 'NON MEMBER' || norm === 'NON-MEMBER' || norm === '-';
}

function diffDaysISO(laterISO: string, earlierISO: string): number {
  const a = new Date(`${laterISO}T00:00:00Z`).getTime();
  const b = new Date(`${earlierISO}T00:00:00Z`).getTime();
  if (Number.isNaN(a) || Number.isNaN(b)) return 999;
  return Math.max(0, Math.round((a - b) / 86400000));
}

function assignQuintileScores(
  values: number[],
  higherIsBetter: boolean
): number[] {
  const n = values.length;
  if (n === 0) return [];
  if (n === 1) return [5];

  const indexed = values.map((v, idx) => ({ v, idx }));
  indexed.sort((a, b) => (higherIsBetter ? a.v - b.v : b.v - a.v));

  const scores = new Array<number>(n).fill(3);
  for (let i = 0; i < n; i++) {
    const pct = i / Math.max(1, n - 1);
    const score = Math.min(5, Math.max(1, Math.floor(pct * 4.999) + 1));
    scores[indexed[i].idx] = score;
  }
  return scores;
}

export function computeMemberAnalytics(params: {
  customers: MemberCustomerRecord[];
  invoices: MemberInvoiceLine[];
  siteFilter?: string;
  siteFilters?: string[];
  startDateISO: string;
  endDateISO: string;
  segmentFilter?: 'all' | RfmSegmentId;
  segmentFilters?: string[];
  masterSegments?: MasterSegmentRule[];
}): MemberAnalyticsResult {
  const {
    customers,
    invoices,
    siteFilter = 'all',
    siteFilters,
    startDateISO,
    endDateISO,
    segmentFilter = 'all',
    segmentFilters,
    masterSegments,
  } = params;

  const activeSegmentRules =
    masterSegments && masterSegments.length > 0 ? masterSegments : loadMasterSegmentRules();

  const normalizedSelectedSites =
    siteFilters && siteFilters.length > 0
      ? new Set(siteFilters.map((s) => normalizeMemberSiteName(s).toLowerCase()))
      : siteFilter && siteFilter !== 'all'
        ? new Set([normalizeMemberSiteName(siteFilter).toLowerCase()])
        : null;

  const normalizedSelectedSegments =
    segmentFilters && segmentFilters.length > 0
      ? new Set(segmentFilters)
      : segmentFilter && segmentFilter !== 'all'
        ? new Set([segmentFilter])
        : null;

  const siteSet = new Set<string>();
  customers.forEach((c) => {
    const norm = normalizeMemberSiteName(c.site);
    if (norm) siteSet.add(norm);
  });
  invoices.forEach((inv) => {
    const norm = normalizeMemberSiteName(inv.site);
    if (norm) siteSet.add(norm);
  });
  const availableSites = Array.from(siteSet).sort((a, b) => a.localeCompare(b));

  const matchesSite = (site: string) =>
    !normalizedSelectedSites ||
    normalizedSelectedSites.has(normalizeMemberSiteName(site).toLowerCase());

  const matchesDate = (dateISO: string) => {
    if (!dateISO) return false;
    if (startDateISO && dateISO < startDateISO) return false;
    if (endDateISO && dateISO > endDateISO) return false;
    return true;
  };

  // Master customers scoped by Site
  const customerMap = new Map<string, MemberCustomerRecord>();
  customers.forEach((c) => {
    const id = c.customerId.trim();
    if (!id || isNonMemberCustomerId(id)) return;
    const normSite = normalizeMemberSiteName(c.site);
    if (!matchesSite(normSite)) return;
    customerMap.set(id.toUpperCase(), { ...c, site: normSite });
  });

  // Invoices scoped by Site & Date Range
  const scopedInvoices = invoices
    .map((inv) => ({ ...inv, site: normalizeMemberSiteName(inv.site) }))
    .filter((inv) => matchesSite(inv.site) && matchesDate(inv.dateISO));

  // Separate Member vs NONMEMBER
  let memberSales = 0;
  let nonMemberSales = 0;
  const memberOrderSet = new Set<string>();
  const nonMemberOrderSet = new Set<string>();

  // Trend aggregation buckets
  const rangeDays =
    startDateISO && endDateISO ? Math.max(1, diffDaysISO(endDateISO, startDateISO) + 1) : 180;
  const trendGranularity: 'daily' | 'monthly' = rangeDays <= 45 ? 'daily' : 'monthly';
  const trendMap = new Map<
    string,
    {
      key: string;
      label: string;
      memberSales: number;
      nonMemberSales: number;
      memberOrders: Set<string>;
      nonMemberOrders: Set<string>;
    }
  >();

  // Per-member aggregation
  interface MemberAgg {
    customerId: string;
    customerName: string;
    site: string;
    orderSet: Set<string>;
    totalQty: number;
    monetary: number;
    totalDiscount: number;
    totalGrossAmount: number;
    lastTransactionISO: string;
    itemMap: Map<
      string,
      {
        itemCode: string;
        itemName: string;
        itemDepartment: string;
        itemFamily: string;
        qty: number;
        totalSpend: number;
        orders: Set<string>;
      }
    >;
    orderSummaryMap: Map<
      string,
      { orderNo: string; dateISO: string; site: string; itemCount: number; total: number; discount: number }
    >;
    lines: MemberInvoiceLine[];
  }

  const memberAggMap = new Map<string, MemberAgg>();

  // Market-basket map across Member orders for bundling detection
  const basketFamilyMap = new Map<string, { families: Set<string>; orderTotal: number }>();

  const MONTH_SHORT_ID = [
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
  ];

  const getTrendKeyAndLabel = (iso: string): { key: string; label: string } => {
    if (trendGranularity === 'daily') {
      const [, m, d] = iso.split('-');
      const mIdx = Math.max(0, Number(m) - 1);
      return { key: iso, label: `${Number(d)} ${MONTH_SHORT_ID[mIdx] ?? m}` };
    }
    const [y, m] = iso.split('-');
    const mIdx = Math.max(0, Number(m) - 1);
    return { key: `${y}-${m}`, label: `${MONTH_SHORT_ID[mIdx] ?? m} ${y.slice(2)}` };
  };

  for (let i = 0; i < scopedInvoices.length; i++) {
    const line = scopedInvoices[i];
    const orderKey = `${line.site}::${line.orderNo}`;
    const isNonMember = isNonMemberCustomerId(line.customerId);

    const tInfo = getTrendKeyAndLabel(line.dateISO);
    let tBucket = trendMap.get(tInfo.key);
    if (!tBucket) {
      tBucket = {
        key: tInfo.key,
        label: tInfo.label,
        memberSales: 0,
        nonMemberSales: 0,
        memberOrders: new Set(),
        nonMemberOrders: new Set(),
      };
      trendMap.set(tInfo.key, tBucket);
    }

    if (isNonMember) {
      nonMemberSales += line.total;
      nonMemberOrderSet.add(orderKey);
      tBucket.nonMemberSales += line.total;
      tBucket.nonMemberOrders.add(orderKey);
      continue;
    }

    memberSales += line.total;
    memberOrderSet.add(orderKey);
    tBucket.memberSales += line.total;
    tBucket.memberOrders.add(orderKey);

    // Basket co-occurrence tracking
    const familyName = (line.itemFamily || line.itemDepartment || 'Lainnya').trim();
    let basket = basketFamilyMap.get(orderKey);
    if (!basket) {
      basket = { families: new Set(), orderTotal: 0 };
      basketFamilyMap.set(orderKey, basket);
    }
    basket.families.add(familyName);
    basket.orderTotal += line.total;

    const cidNorm = line.customerId.trim().toUpperCase();
    let agg = memberAggMap.get(cidNorm);
    if (!agg) {
      const masterRec = customerMap.get(cidNorm);
      agg = {
        customerId: masterRec?.customerId ?? line.customerId.trim(),
        customerName: masterRec?.customerName || line.customerName || line.customerId.trim(),
        site: masterRec?.site || line.site,
        orderSet: new Set(),
        totalQty: 0,
        monetary: 0,
        totalDiscount: 0,
        totalGrossAmount: 0,
        lastTransactionISO: '',
        itemMap: new Map(),
        orderSummaryMap: new Map(),
        lines: [],
      };
      memberAggMap.set(cidNorm, agg);
    }

    agg.orderSet.add(orderKey);
    agg.totalQty += Math.max(0, Number(line.baseQty) || 0);
    agg.monetary += line.total;
    agg.totalDiscount += line.discount;
    const grossLine = line.amount > 0 ? line.amount : line.total + line.discount;
    agg.totalGrossAmount += grossLine;
    if (!agg.lastTransactionISO || line.dateISO > agg.lastTransactionISO) {
      agg.lastTransactionISO = line.dateISO;
    }
    agg.lines.push(line);

    const itemKey = line.itemCode || line.itemName;
    let itEntry = agg.itemMap.get(itemKey);
    if (!itEntry) {
      itEntry = {
        itemCode: line.itemCode,
        itemName: line.itemName,
        itemDepartment: line.itemDepartment || line.itemDivision || 'Umum',
        itemFamily: line.itemFamily || line.itemDepartment || 'Umum',
        qty: 0,
        totalSpend: 0,
        orders: new Set(),
      };
      agg.itemMap.set(itemKey, itEntry);
    }
    itEntry.qty += line.baseQty;
    itEntry.totalSpend += line.total;
    itEntry.orders.add(orderKey);

    let ordSum = agg.orderSummaryMap.get(orderKey);
    if (!ordSum) {
      ordSum = {
        orderNo: line.orderNo,
        dateISO: line.dateISO,
        site: line.site,
        itemCount: 0,
        total: 0,
        discount: 0,
      };
      agg.orderSummaryMap.set(orderKey, ordSum);
    }
    ordSum.itemCount += 1;
    ordSum.total += line.total;
    ordSum.discount += line.discount;

    // Ensure every transacting member is represented in customerMap for complete reconciliation
    if (!customerMap.has(cidNorm)) {
      customerMap.set(cidNorm, {
        customerId: line.customerId.trim(),
        customerName: line.customerName || line.customerId.trim(),
        site: line.site,
        registerPeriod: line.dateISO.slice(0, 7),
        registerDateISO: line.dateISO,
        totalPoints: 0,
      });
    }
  }

  const refEndISO =
    endDateISO ||
    scopedInvoices.reduce((max, x) => (x.dateISO > max ? x.dateISO : max), '') ||
    new Date().toISOString().slice(0, 10);

  // Collect active members for quantile RFM scoring
  const allCustomersList = Array.from(customerMap.values());
  const activeRecords = allCustomersList
    .map((cust) => {
      const agg = memberAggMap.get(cust.customerId.trim().toUpperCase());
      if (!agg || agg.orderSet.size === 0) return null;
      return {
        cust,
        agg,
        recencyDays: diffDaysISO(refEndISO, agg.lastTransactionISO),
        frequency: agg.orderSet.size,
        monetary: agg.monetary,
      };
    })
    .filter((x): x is NonNullable<typeof x> => x !== null);

  const rScores = assignQuintileScores(
    activeRecords.map((x) => x.recencyDays),
    false
  );
  const fScores = assignQuintileScores(
    activeRecords.map((x) => x.frequency),
    true
  );
  const mScores = assignQuintileScores(
    activeRecords.map((x) => x.monetary),
    true
  );

  const activeScoreById = new Map<
    string,
    { r: number; f: number; m: number; recencyDays: number }
  >();
  activeRecords.forEach((rec, idx) => {
    activeScoreById.set(rec.cust.customerId.trim().toUpperCase(), {
      r: rScores[idx],
      f: fScores[idx],
      m: mScores[idx],
      recencyDays: rec.recencyDays,
    });
  });

  // Build full MemberRfmProfile list classified automatically using Master Segment rules
  const allMemberProfiles: MemberRfmProfile[] = allCustomersList.map((cust) => {
    const cidNorm = cust.customerId.trim().toUpperCase();
    const agg = memberAggMap.get(cidNorm);
    const frequency = agg ? agg.orderSet.size : 0;
    const totalQty = agg ? agg.totalQty : 0;
    const monetary = agg ? agg.monetary : 0;
    const totalDiscount = agg ? agg.totalDiscount : 0;
    const totalGrossAmount = agg ? agg.totalGrossAmount : 0;
    const discountRatioPct =
      totalGrossAmount > 0 ? Math.min(100, (totalDiscount / totalGrossAmount) * 100) : 0;
    const lastTransactionISO = agg?.lastTransactionISO ?? '';
    const scoreObj = activeScoreById.get(cidNorm);
    const recencyDays = scoreObj ? scoreObj.recencyDays : null;

    const rScore = frequency === 0 ? 1 : scoreObj?.r ?? 1;
    const fScore = frequency === 0 ? 1 : scoreObj?.f ?? 1;
    const mScore = frequency === 0 ? 1 : scoreObj?.m ?? 1;

    const matchedSegmentRule = classifyMemberByMasterSegments({
      frequency,
      totalQty,
      netSales: monetary,
      rangeDays,
      rules: activeSegmentRules,
    });
    const segment: RfmSegmentId = matchedSegmentRule.groupSegment;
    const segmentColorHex = matchedSegmentRule.colorHex;

    const sensitivity: DiscountSensitivityId =
      frequency === 0
        ? 'Belum Transaksi'
        : discountRatioPct <= 2
          ? 'Full-Price Buyer'
          : discountRatioPct <= 10
            ? 'Moderate Buyer'
            : 'Promo Hunter';

    const favoriteItems: MemberFavoriteItem[] = agg
      ? Array.from(agg.itemMap.values())
          .map((it) => ({
            itemCode: it.itemCode,
            itemName: it.itemName,
            itemDepartment: it.itemDepartment,
            itemFamily: it.itemFamily,
            qty: it.qty,
            totalSpend: it.totalSpend,
            orderCount: it.orders.size,
          }))
          .sort((a, b) => b.totalSpend - a.totalSpend)
          .slice(0, 8)
      : [];

    const recentOrders: MemberRecentOrder[] = agg
      ? Array.from(agg.orderSummaryMap.values())
          .sort((a, b) => b.dateISO.localeCompare(a.dateISO))
          .slice(0, 6)
      : [];

    return {
      customerId: cust.customerId,
      customerName: cust.customerName,
      site: cust.site,
      registerPeriod: cust.registerPeriod,
      registerDateISO: cust.registerDateISO,
      totalPoints: cust.totalPoints,
      frequency,
      totalQty,
      monetary,
      totalDiscount,
      totalGrossAmount,
      discountRatioPct,
      lastTransactionISO,
      recencyDays,
      rScore,
      fScore,
      mScore,
      segment,
      segmentColorHex,
      sensitivity,
      favoriteItems,
      recentOrders,
    };
  });

  // Apply Master Segment multi-filter for table & segment-filtered views
  const filteredMemberProfiles = !normalizedSelectedSegments
    ? allMemberProfiles
    : allMemberProfiles.filter((m) => normalizedSelectedSegments.has(m.segment));

  // KPI calculations
  const totalSales = memberSales + nonMemberSales;
  const memberContributionPct = totalSales > 0 ? (memberSales / totalSales) * 100 : 0;
  const nonMemberContributionPct = totalSales > 0 ? (nonMemberSales / totalSales) * 100 : 0;

  const totalRegisteredMembers = allMemberProfiles.length;
  const activeMemberCount = allMemberProfiles.filter((m) => m.frequency > 0).length;
  const activeMemberRatePct =
    totalRegisteredMembers > 0 ? (activeMemberCount / totalRegisteredMembers) * 100 : 0;

  const memberOrderCount = memberOrderSet.size;
  const nonMemberOrderCount = nonMemberOrderSet.size;
  const memberAbs = memberOrderCount > 0 ? memberSales / memberOrderCount : 0;
  const nonMemberAbs = nonMemberOrderCount > 0 ? nonMemberSales / nonMemberOrderCount : 0;
  const absDeltaPct = nonMemberAbs > 0 ? ((memberAbs - nonMemberAbs) / nonMemberAbs) * 100 : 0;

  const newMemberAcquisition = allCustomersList.filter((c) => {
    if (!c.registerDateISO) return false;
    if (startDateISO && c.registerDateISO < startDateISO) return false;
    if (endDateISO && c.registerDateISO > endDateISO) return false;
    return true;
  }).length;

  const pointsPool = !normalizedSelectedSegments ? allMemberProfiles : filteredMemberProfiles;
  const totalOutstandingPoints = pointsPool.reduce((sum, m) => sum + m.totalPoints, 0);
  const highPointMembers = allMemberProfiles.filter((m) => m.totalPoints > 500);
  const highPointMembersCount = highPointMembers.length;
  const highPointSum = highPointMembers.reduce((sum, m) => sum + m.totalPoints, 0);

  // Dynamic Segment Breakdown across all Master Segment rules
  const segmentOrder: RfmSegmentId[] = activeSegmentRules.map((r) => r.groupSegment);
  const rfmBreakdown: RfmSegmentSummary[] = segmentOrder.map((seg) => {
    const list = allMemberProfiles.filter((m) => m.segment === seg);
    const totalSpend = list.reduce((s, m) => s + m.monetary, 0);
    const meta = resolveSegmentMeta(seg, activeSegmentRules);
    return {
      segment: seg,
      label: meta.label,
      description: meta.description,
      count: list.length,
      sharePct: totalRegisteredMembers > 0 ? (list.length / totalRegisteredMembers) * 100 : 0,
      totalSpend,
      avgSpend: list.length > 0 ? totalSpend / list.length : 0,
      colorHex: meta.colorHex,
    };
  });

  // Sales Trend
  const salesTrend: MemberTrendPoint[] = Array.from(trendMap.values())
    .sort((a, b) => a.key.localeCompare(b.key))
    .map((b) => {
      const total = b.memberSales + b.nonMemberSales;
      return {
        key: b.key,
        label: b.label,
        memberSales: b.memberSales,
        nonMemberSales: b.nonMemberSales,
        memberOrders: b.memberOrders.size,
        nonMemberOrders: b.nonMemberOrders.size,
        memberSharePct: total > 0 ? (b.memberSales / total) * 100 : 0,
      };
    });

  // Top Item Department & Item Family per Master Segment
  const segmentByMemberId = new Map<string, RfmSegmentId>();
  allMemberProfiles.forEach((m) => {
    segmentByMemberId.set(m.customerId.trim().toUpperCase(), m.segment);
  });

  const buildCategoryRankings = (
    extractor: (line: MemberInvoiceLine) => string
  ): Record<string, CategoryRankItem[]> => {
    const scopes: string[] = ['all', ...segmentOrder];
    const buckets: Record<
      string,
      Map<string, { totalSpend: number; qty: number; orders: Set<string> }>
    > = {};
    scopes.forEach((s) => {
      buckets[s] = new Map();
    });

    for (let i = 0; i < scopedInvoices.length; i++) {
      const line = scopedInvoices[i];
      if (isNonMemberCustomerId(line.customerId)) continue;
      const cidNorm = line.customerId.trim().toUpperCase();
      const seg = segmentByMemberId.get(cidNorm) ?? segmentOrder[segmentOrder.length - 1] ?? 'all';
      const catName = extractor(line).trim() || 'Lainnya';
      const orderKey = `${line.site}::${line.orderNo}`;

      const targetScopes = seg === 'all' ? ['all'] : ['all', seg];
      targetScopes.forEach((sc) => {
        if (!buckets[sc]) buckets[sc] = new Map();
        let entry = buckets[sc].get(catName);
        if (!entry) {
          entry = { totalSpend: 0, qty: 0, orders: new Set() };
          buckets[sc].set(catName, entry);
        }
        entry.totalSpend += line.total;
        entry.qty += line.baseQty;
        entry.orders.add(orderKey);
      });
    }

    const result: Record<string, CategoryRankItem[]> = {};
    scopes.forEach((sc) => {
      const list = Array.from(buckets[sc].entries()).map(([name, val]) => ({
        name,
        totalSpend: val.totalSpend,
        qty: val.qty,
        orderCount: val.orders.size,
      }));
      const sumAll = list.reduce((s, x) => s + x.totalSpend, 0);
      result[sc] = list
        .sort((a, b) => b.totalSpend - a.totalSpend)
        .slice(0, 7)
        .map((x) => ({
          ...x,
          sharePct: sumAll > 0 ? (x.totalSpend / sumAll) * 100 : 0,
        }));
    });
    return result;
  };

  const topDepartmentsBySegment = buildCategoryRankings(
    (l) => l.itemDepartment || l.itemDivision || 'Umum'
  );
  const topFamiliesBySegment = buildCategoryRankings(
    (l) => l.itemFamily || l.itemDepartment || 'Umum'
  );

  // Discount Sensitivity Analysis across transacting members
  const activeProfiles = allMemberProfiles.filter((m) => m.frequency > 0);
  const sensitivityDefs: Array<{
    tier: Exclude<DiscountSensitivityId, 'Belum Transaksi'>;
    label: string;
    ruleLabel: string;
    colorHex: string;
  }> = [
    {
      tier: 'Full-Price Buyer',
      label: 'Full-Price Buyer',
      ruleLabel: 'Rasio Diskon ≤ 2%',
      colorHex: '#10B981',
    },
    {
      tier: 'Moderate Buyer',
      label: 'Moderate Buyer',
      ruleLabel: 'Rasio Diskon 2% – 10%',
      colorHex: '#F9A602',
    },
    {
      tier: 'Promo Hunter',
      label: 'Promo Hunter',
      ruleLabel: 'Rasio Diskon > 10%',
      colorHex: '#F59E0B',
    },
  ];

  const discountSensitivity: DiscountSensitivitySummary[] = sensitivityDefs.map((def) => {
    const list = activeProfiles.filter((m) => m.sensitivity === def.tier);
    const spend = list.reduce((s, m) => s + m.monetary, 0);
    const avgDiscountPct =
      list.length > 0
        ? list.reduce((s, m) => s + m.discountRatioPct, 0) / list.length
        : 0;
    return {
      tier: def.tier,
      label: def.label,
      ruleLabel: def.ruleLabel,
      memberCount: list.length,
      sharePct: activeProfiles.length > 0 ? (list.length / activeProfiles.length) * 100 : 0,
      totalSpend: spend,
      avgSpend: list.length > 0 ? spend / list.length : 0,
      avgDiscountPct,
      colorHex: def.colorHex,
    };
  });

  // Bundling Co-Occurrence Pairs from unique orders
  const pairStats = new Map<string, { familyA: string; familyB: string; count: number; sales: number }>();
  basketFamilyMap.forEach((basket) => {
    if (basket.families.size < 2) return;
    const fams = Array.from(basket.families).sort();
    for (let i = 0; i < fams.length; i++) {
      for (let j = i + 1; j < fams.length; j++) {
        const key = `${fams[i]}|||${fams[j]}`;
        const existing = pairStats.get(key);
        if (existing) {
          existing.count += 1;
          existing.sales += basket.orderTotal;
        } else {
          pairStats.set(key, {
            familyA: fams[i],
            familyB: fams[j],
            count: 1,
            sales: basket.orderTotal,
          });
        }
      }
    }
  });

  const bundlingPairs: BundlingRecommendationPair[] = Array.from(pairStats.values())
    .sort((a, b) => b.count - a.count || b.sales - a.sales)
    .slice(0, 5)
    .map((p) => ({
      familyA: p.familyA,
      familyB: p.familyB,
      coOrderCount: p.count,
      combinedSales: p.sales,
    }));

  const firstSeg = segmentOrder[0];
  const atRiskSeg =
    segmentOrder.find((s) => s.toLowerCase().includes('risk') || s.toLowerCase().includes('regular')) ??
    segmentOrder[Math.max(0, segmentOrder.length - 2)];
  const potentialSeg =
    segmentOrder.find((s) => s.toLowerCase().includes('potential')) ?? segmentOrder[Math.min(2, segmentOrder.length - 1)];

  // Actionable Campaign Recommendations
  const atRiskMembers = allMemberProfiles.filter(
    (m) => m.segment === atRiskSeg || (m.recencyDays !== null && m.recencyDays > 60)
  );
  const topPair = bundlingPairs[0];

  const recommendations: MemberCampaignRecommendation[] = [
    {
      id: 'point-burning',
      title: 'Point Burning Campaign',
      statusTag: highPointMembersCount > 0 ? 'Siap Dieksekusi' : 'Terpantau Aman',
      priority: highPointMembersCount >= 5 ? 'high' : 'medium',
      metricHighlight: `${highPointMembersCount.toLocaleString('id-ID')} member (>500 poin)`,
      summary:
        highPointMembersCount > 0
          ? `Terdapat ${highPointMembersCount} member dengan akumulasi ${highPointSum.toLocaleString('id-ID')} poin siap tukar.`
          : 'Belum ada penumpukan poin berlebih (>500 poin) pada filter outlet saat ini.',
      suggestedAction:
        highPointMembersCount > 0
          ? 'Tawarkan penukaran voucher belanja Rp 25rb–50rb atau hadiah produk margin tinggi sebelum akhir bulan.'
          : 'Dorong pengumpulan poin dengan bonus double point di hari kerja.',
      filterSegment: firstSeg,
    },
    {
      id: 'win-back',
      title: 'Win-Back Campaign',
      statusTag: atRiskMembers.length > 0 ? 'Perlu Reaktivasi' : 'Retensi Terjaga',
      priority: atRiskMembers.length >= 4 ? 'high' : 'medium',
      metricHighlight: `${atRiskMembers.length.toLocaleString('id-ID')} member At Risk`,
      summary:
        atRiskMembers.length > 0
          ? `${atRiskMembers.length} member tidak bertransaksi >60 hari atau belum repeat order kembali.`
          : 'Mayoritas member aktif masih berbelanja dalam rentang 60 hari terakhir.',
      suggestedAction:
        atRiskMembers.length > 0
          ? 'Kirim WhatsApp Blast berisi voucher "Kangen Belanja" potongan 10% khusus untuk kunjungan outlet berikutnya.'
          : 'Pertahankan reminder berkala H-7 promo gajian.',
      filterSegment: atRiskSeg,
    },
    {
      id: 'instant-signup',
      title: 'Instant Sign-Up Promo',
      statusTag: nonMemberContributionPct > 40 ? 'Peluang Konversi Tinggi' : 'Kontribusi Sehat',
      priority: nonMemberContributionPct > 40 ? 'high' : 'healthy',
      metricHighlight: `${nonMemberContributionPct.toFixed(1)}% omzet Non-Member`,
      summary:
        nonMemberContributionPct > 40
          ? `Kontribusi transaksi NONMEMBER masih ${nonMemberContributionPct.toFixed(1)}% (>40%), potensi besar akuisisi member baru di kasir.`
          : `Kontribusi NONMEMBER berada di ${nonMemberContributionPct.toFixed(1)}% (≤40%), dominasi belanja sudah berasal dari member.`,
      suggestedAction:
        nonMemberContributionPct > 40
          ? 'Aktifkan program "Daftar Member Gratis + Langsung Potongan Rp 10.000 / Welcome 100 Poin" di meja kasir.'
          : 'Lanjutkan program referral member untuk memperluas basis pelanggan baru.',
      filterSegment: potentialSeg,
    },
    {
      id: 'bundling',
      title: 'Bundling Promo',
      statusTag: topPair ? `${topPair.coOrderCount}x Terbeli Bersama` : 'Butuh Data Struk',
      priority: topPair ? 'medium' : 'healthy',
      metricHighlight: topPair ? `${topPair.familyA} + ${topPair.familyB}` : 'Belum ada pasangan dominan',
      summary: topPair
        ? `Kombinasi "${topPair.familyA}" dan "${topPair.familyB}" muncul bersamaan dalam ${topPair.coOrderCount} struk Order No. yang sama.`
        : 'Belum ditemukan kombinasi Item Family berbeda dalam satu Order No. pada periode ini.',
      suggestedAction: topPair
        ? `Buat paket hemat "Bundling ${topPair.familyA} & ${topPair.familyB}" di rak kasir & katalog WhatsApp member.`
        : 'Upload file CUSTOMER INVOICES multi-item untuk memetakan peluang bundling otomatis.',
    },
  ];

  return {
    kpis: {
      memberSales,
      nonMemberSales,
      totalSales,
      memberContributionPct,
      nonMemberContributionPct,
      activeMemberCount,
      totalRegisteredMembers,
      activeMemberRatePct,
      memberOrderCount,
      nonMemberOrderCount,
      memberAbs,
      nonMemberAbs,
      absDeltaPct,
      newMemberAcquisition,
      totalOutstandingPoints,
      highPointMembersCount,
      highPointSum,
    },
    rfmBreakdown,
    salesTrend,
    trendGranularity,
    topDepartmentsBySegment,
    topFamiliesBySegment,
    discountSensitivity,
    bundlingPairs,
    recommendations,
    allMemberProfiles,
    filteredMemberProfiles,
    availableSites,
  };
}

/* -------------------------------------------------------------------------- */
/* Excel / CSV Parsers (Dynamic xlsx import kept in view/caller)              */
/* -------------------------------------------------------------------------- */

function parseFlexibleNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  let s = String(val ?? '').trim();
  if (!s) return 0;
  s = s.replace(/rp\.?\s*/gi, '').replace(/\s+/g, '');
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^\d+(,\d{1,2})$/.test(s)) {
    s = s.replace(',', '.');
  } else {
    s = s.replace(/,/g, '');
  }
  const num = Number(s);
  return Number.isFinite(num) ? num : 0;
}

function parseFlexibleDateISO(val: unknown): string {
  if (typeof val === 'number' && val > 25000 && val < 70000) {
    const ms = Math.round((val - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().slice(0, 10);
  }
  const s = String(val ?? '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const dmy = s.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})/);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]);
    let y = Number(dmy[3]);
    if (y < 100) y += 2000;
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }
  return '';
}

function normalizeHeaderToken(h: unknown): string {
  return String(h ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function findColumnIdx(headers: string[], aliases: string[]): number {
  const normAliases = aliases.map(normalizeHeaderToken);
  for (let i = 0; i < headers.length; i++) {
    if (normAliases.includes(headers[i])) return i;
  }
  for (let i = 0; i < headers.length; i++) {
    if (normAliases.some((a) => headers[i].includes(a) || a.includes(headers[i]))) {
      if (headers[i].length > 1) return i;
    }
  }
  return -1;
}

function detectSheetHeader(rows: unknown[][], keywords: string[]): { headerIndex: number; headers: string[] } {
  const limit = Math.min(20, rows.length);
  let bestIdx = 0;
  let bestScore = -1;
  const kwLower = keywords.map(normalizeHeaderToken);

  for (let r = 0; r < limit; r++) {
    const normCells = (rows[r] || []).map(normalizeHeaderToken);
    let score = 0;
    kwLower.forEach((kw) => {
      if (normCells.some((c) => c === kw || (c && c.includes(kw)))) score++;
    });
    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
  }
  return {
    headerIndex: bestIdx,
    headers: (rows[bestIdx] || []).map(normalizeHeaderToken),
  };
}

export function parseCustomersSheetRows(rows: unknown[][]): MemberCustomerRecord[] {
  const { headerIndex, headers } = detectSheetHeader(rows, [
    'Customer ID',
    'ID Member',
    'Customer Name',
    'Nama Member',
    'Total Points',
    'Poin Aktif',
    'Register Date',
    'Site',
  ]);

  const idxSite = findColumnIdx(headers, ['Site', 'Outlet Daftar', 'Outlet', 'Branch', 'Cabang']);
  const idxRegPeriod = findColumnIdx(headers, ['Register Period', 'Periode Daftar', 'Period']);
  const idxRegDate = findColumnIdx(headers, ['Register Date', 'Tanggal Daftar', 'Join Date', 'Date']);
  const idxCustId = findColumnIdx(headers, ['Customer ID', 'ID Member', 'Member ID', 'Cust ID', 'Kode Member']);
  const idxCustName = findColumnIdx(headers, ['Customer Name', 'Nama Member', 'Nama Pelanggan', 'Name']);
  const idxPoints = findColumnIdx(headers, ['Total Points', 'Poin Aktif', 'Points', 'Poin', 'Point']);

  const map = new Map<string, MemberCustomerRecord>();
  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every((c) => String(c ?? '').trim() === '')) continue;

    const customerId = String(idxCustId >= 0 ? row[idxCustId] : '').trim();
    const customerName = String(idxCustName >= 0 ? row[idxCustName] : '').trim();
    if (!customerId || isNonMemberCustomerId(customerId)) continue;

    const regDateISO =
      (idxRegDate >= 0 ? parseFlexibleDateISO(row[idxRegDate]) : '') || '2026-01-01';
    const rawRegPeriod = String(idxRegPeriod >= 0 ? row[idxRegPeriod] : '').trim();
    const registerPeriod = rawRegPeriod || regDateISO.slice(0, 7);
    const site = normalizeMemberSiteName(
      String(idxSite >= 0 ? row[idxSite] : '').trim() || 'NGAGEL'
    );
    const totalPoints = Math.max(0, Math.round(parseFlexibleNumber(idxPoints >= 0 ? row[idxPoints] : 0)));

    map.set(customerId.toUpperCase(), {
      customerId,
      customerName: customerName || customerId,
      site,
      registerPeriod,
      registerDateISO: regDateISO,
      totalPoints,
    });
  }
  return Array.from(map.values());
}

export function parseMemberInvoicesSheetRows(rows: unknown[][]): MemberInvoiceLine[] {
  const { headerIndex, headers } = detectSheetHeader(rows, [
    'Order No',
    'Customer ID',
    'Item Code',
    'Item Name',
    'Item Department',
    'Item Family',
    'Amount',
    'Discount',
    'Total',
    'Site',
  ]);

  const idxDate = findColumnIdx(headers, ['Date', 'Tanggal', 'DO Date', 'Invoice Date']);
  const idxOrder = findColumnIdx(headers, ['Order No.', 'Order No', 'OrderNo', 'No Struk', 'Invoice']);
  const idxCustId = findColumnIdx(headers, ['Customer ID', 'Cust ID', 'ID Member']);
  const idxCustName = findColumnIdx(headers, ['Customer Name', 'Nama Member', 'Customer']);
  const idxItemCode = findColumnIdx(headers, ['SKU', 'Item Code', 'ItemCode', 'Kode Item']);
  const idxItemName = findColumnIdx(headers, ['Item Name', 'Product Name', 'Nama Barang']);
  const idxDiv = findColumnIdx(headers, ['Item Division', 'Division', 'Dept']);
  const idxDept = findColumnIdx(headers, ['Item Department', 'Department', 'Subdept']);
  const idxFam = findColumnIdx(headers, ['Item Family', 'Family', 'Category']);
  const idxBrand = findColumnIdx(headers, ['Item Brand', 'Brand', 'Merek']);
  const idxQty = findColumnIdx(headers, ['Base Qty', 'Sales Qty', 'Qty']);
  const idxAmount = findColumnIdx(headers, ['Amount', 'Gross', 'Net Sales DPP', 'DPP']);
  const idxDiscount = findColumnIdx(headers, ['Discount', 'Disc', 'Diskon']);
  const idxTotal = findColumnIdx(headers, ['Total', 'Grand Total', 'Net Total']);
  const idxSite = findColumnIdx(headers, ['Site', 'Outlet', 'Branch', 'Cabang']);

  const lines: MemberInvoiceLine[] = [];
  let lastDate = '2026-11-19';

  for (let r = headerIndex + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every((c) => String(c ?? '').trim() === '')) continue;

    const firstCell = String(row[0] ?? '').trim().toLowerCase();
    if (firstCell.startsWith('total') || firstCell.startsWith('grand total')) continue;

    const parsedDate = idxDate >= 0 ? parseFlexibleDateISO(row[idxDate]) : '';
    if (parsedDate) lastDate = parsedDate;
    const dateISO = parsedDate || lastDate;

    const orderNo = String(idxOrder >= 0 ? row[idxOrder] : '').trim() || `INV-${dateISO}-${r}`;
    const customerId = String(idxCustId >= 0 ? row[idxCustId] : 'NONMEMBER').trim() || 'NONMEMBER';
    const customerName = String(idxCustName >= 0 ? row[idxCustName] : 'Nonmember').trim() || 'Nonmember';
    const itemCode = String(idxItemCode >= 0 ? row[idxItemCode] : '').trim() || `SKU-${r}`;
    const itemName = String(idxItemName >= 0 ? row[idxItemName] : '').trim();
    if (!itemName && !itemCode) continue;

    const baseQty = Math.max(1, parseFlexibleNumber(idxQty >= 0 ? row[idxQty] : 1));
    const discount = Math.max(0, parseFlexibleNumber(idxDiscount >= 0 ? row[idxDiscount] : 0));
    const rawTotal = parseFlexibleNumber(idxTotal >= 0 ? row[idxTotal] : 0);
    const rawAmount = parseFlexibleNumber(idxAmount >= 0 ? row[idxAmount] : 0);
    const total = rawTotal > 0 ? rawTotal : Math.max(0, rawAmount - discount);
    const amount = rawAmount > 0 ? rawAmount : total + discount;

    if (total <= 0 && amount <= 0) continue;

    lines.push({
      dateISO,
      orderNo,
      customerId,
      customerName,
      itemCode,
      itemName: itemName || itemCode,
      itemDivision: String(idxDiv >= 0 ? row[idxDiv] : '').trim() || 'RETAIL',
      itemDepartment: String(idxDept >= 0 ? row[idxDept] : '').trim() || 'GENERAL',
      itemFamily: String(idxFam >= 0 ? row[idxFam] : '').trim() || 'UMUM',
      itemBrand: String(idxBrand >= 0 ? row[idxBrand] : '').trim() || '-',
      baseQty,
      amount,
      discount,
      total,
      site: normalizeMemberSiteName(
        String(idxSite >= 0 ? row[idxSite] : '').trim() || 'NGAGEL'
      ),
    });
  }
  return lines;
}

export async function readSpreadsheetMatrixDynamic(file: File): Promise<unknown[][]> {
  const XLSX = await import('xlsx');
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const firstSheet = wb.SheetNames[0];
  if (!firstSheet) return [];
  return XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[firstSheet], {
    header: 1,
    defval: '',
    raw: true,
  });
}

export async function downloadMemberTemplateXLSX(type: 'customers' | 'invoices'): Promise<void> {
  const XLSX = await import('xlsx');
  const aoa: Array<Array<string | number>> =
    type === 'customers'
      ? [
          ['Site', 'Register Period', 'Register Date', 'Customer ID', 'Customer Name', 'Total Points'],
          ['Outlet Ngagel', '2026-02', '2026-02-14', 'CU35995', 'Anifai Rahmawati', 1420],
          ['Outlet Nyamplungan', '2026-11', '2026-11-05', 'CU51008', 'Farhan Alamsyah', 185],
        ]
      : [
          [
            'Date',
            'Order No.',
            'Customer ID',
            'Customer Name',
            'SKU',
            'Item Name',
            'Item Division',
            'Item Department',
            'Item Family',
            'Item Brand',
            'Base Qty',
            'Amount',
            'Discount',
            'Total',
            'Site',
          ],
          [
            '2026-11-18',
            'INV-20261118-001',
            'CU35995',
            'Anifai Rahmawati',
            '1704127',
            'KURMA BAM BARARI 500G',
            'FOOD',
            'KURMA',
            'Kurma Premium',
            'BARARI',
            2,
            110000,
            5000,
            105000,
            'Outlet Ngagel',
          ],
          [
            '2026-11-18',
            'INV-20261118-002',
            'NONMEMBER',
            'Nonmember',
            '2407128',
            'MINYAK ZAITUN BORGES EV 250ML',
            'FOOD',
            'PHARMACEUTICAL & HONEY',
            'Olive Oil & Madu',
            'BORGES',
            1,
            115000,
            0,
            115000,
            'Outlet Nyamplungan',
          ],
        ];

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, type === 'customers' ? 'CUSTOMERS' : 'CUSTOMER INVOICES');
  XLSX.writeFile(
    wb,
    type === 'customers' ? 'template-customers-member.xlsx' : 'template-customer-invoices-member.xlsx'
  );
}

export async function exportMemberReportXLSX(
  profiles: MemberRfmProfile[],
  kpis: MemberKpiSummary,
  filterInfo: string
): Promise<void> {
  const XLSX = await import('xlsx');
  const summaryRows: Array<Array<string | number>> = [
    ['REPORT MEMBER (MEMBERSHIP & CUSTOMER ANALYTICS)'],
    ['Filter Aktif', filterInfo],
    [],
    ['Metrik Executive Summary', 'Nilai'],
    ['Member Sales Contribution (%)', `${kpis.memberContributionPct.toFixed(1)}%`],
    ['Omzet Member (Rp)', Math.round(kpis.memberSales)],
    ['Omzet Non-Member (Rp)', Math.round(kpis.nonMemberSales)],
    ['Active Member Rate (%)', `${kpis.activeMemberRatePct.toFixed(1)}% (${kpis.activeMemberCount}/${kpis.totalRegisteredMembers})`],
    ['Average Basket Size Member (Rp)', Math.round(kpis.memberAbs)],
    ['Average Basket Size Non-Member (Rp)', Math.round(kpis.nonMemberAbs)],
    ['New Member Acquisition', kpis.newMemberAcquisition],
    ['Total Outstanding Points', kpis.totalOutstandingPoints],
  ];

  const detailRows: Array<Array<string | number>> = [
    [
      'Customer ID',
      'Customer Name',
      'Site',
      'Register Date',
      'Total Points',
      'Frekuensi Belanja',
      'Total Qty Belanja',
      'Total Spend (Rp)',
      'Total Diskon (Rp)',
      'Rasio Diskon (%)',
      'Last Transaction',
      'Group Segment',
      'Sensitivitas Promo',
    ],
    ...profiles.map((m) => [
      m.customerId,
      m.customerName,
      m.site,
      m.registerDateISO,
      m.totalPoints,
      m.frequency,
      Math.round(m.totalQty),
      Math.round(m.monetary),
      Math.round(m.totalDiscount),
      Number(m.discountRatioPct.toFixed(2)),
      m.lastTransactionISO || '-',
      resolveSegmentMeta(m.segment).label,
      m.sensitivity,
    ]),
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summaryRows), 'Ringkasan KPI');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detailRows), 'Detail Member RFM');
  XLSX.writeFile(wb, `report-member-analytics-${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportMemberReportCSV(profiles: MemberRfmProfile[]): void {
  const headers = [
    'Customer ID',
    'Customer Name',
    'Site',
    'Register Date',
    'Total Points',
    'Frekuensi Belanja',
    'Total Qty Belanja',
    'Total Spend (Rp)',
    'Rasio Diskon (%)',
    'Last Transaction',
    'Group Segment',
    'Sensitivitas Promo',
  ];
  const escape = (v: unknown) => {
    const s = String(v ?? '');
    return s.includes(',') || s.includes('"') || s.includes('\n')
      ? `"${s.replace(/"/g, '""')}"`
      : s;
  };
  const lines = [
    headers.map(escape).join(','),
    ...profiles.map((m) =>
      [
        m.customerId,
        m.customerName,
        m.site,
        m.registerDateISO,
        m.totalPoints,
        m.frequency,
        Math.round(m.totalQty),
        Math.round(m.monetary),
        m.discountRatioPct.toFixed(2),
        m.lastTransactionISO || '-',
        resolveSegmentMeta(m.segment).label,
        m.sensitivity,
      ]
        .map(escape)
        .join(',')
    ),
  ];
  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `report-member-rfm-${new Date().toISOString().slice(0, 10)}.csv`;
  a.click();
  URL.revokeObjectURL(url);
}

/* -------------------------------------------------------------------------- */
/* IndexedDB Storage & ERP Store Adapter                                      */
/* -------------------------------------------------------------------------- */

const IDB_CUSTOMERS_KEY = 'report_member_uploaded_customers_v1';
const IDB_INVOICES_KEY = 'report_member_uploaded_invoices_v1';

export interface StoredMemberAnalyticsDataset {
  customers: MemberCustomerRecord[];
  invoices: MemberInvoiceLine[];
  customersFileName?: string;
  invoicesFileName?: string;
}

export async function loadMemberUploadedDataset(): Promise<StoredMemberAnalyticsDataset> {
  if (isDbConnected()) {
    const [custRes, invRes] = await Promise.all([
      apiFetch<{ data?: MemberCustomerRecord[] | null }>('/api/reports/config/member_uploaded_customers', { silent: true }),
      apiFetch<{ data?: MemberInvoiceLine[] | null }>('/api/reports/config/member_uploaded_invoices', { silent: true }),
    ]);
    if (custRes.ok || invRes.ok) {
      const customers = Array.isArray(custRes.data?.data) ? custRes.data.data : [];
      const invoices = Array.isArray(invRes.data?.data) ? invRes.data.data : [];
      return { customers, invoices };
    }
  }
  const [customers, invoices] = await Promise.all([
    idbGet<MemberCustomerRecord[]>(IDB_CUSTOMERS_KEY),
    idbGet<MemberInvoiceLine[]>(IDB_INVOICES_KEY),
  ]);
  return {
    customers: Array.isArray(customers) ? customers : [],
    invoices: Array.isArray(invoices) ? invoices : [],
  };
}

export async function saveMemberUploadedCustomers(rows: MemberCustomerRecord[]): Promise<void> {
  await idbSet(IDB_CUSTOMERS_KEY, rows);
  if (isDbConnected()) {
    await apiFetch('/api/reports/config/member_uploaded_customers', {
      method: 'PUT',
      body: JSON.stringify({ data: rows }),
    });
  }
}

export async function saveMemberUploadedInvoices(rows: MemberInvoiceLine[]): Promise<void> {
  await idbSet(IDB_INVOICES_KEY, rows);
  if (isDbConnected()) {
    await apiFetch('/api/reports/config/member_uploaded_invoices', {
      method: 'PUT',
      body: JSON.stringify({ data: rows }),
    });
  }
}

export async function clearMemberUploadedDataset(): Promise<void> {
  await Promise.all([idbDelete(IDB_CUSTOMERS_KEY), idbDelete(IDB_INVOICES_KEY)]);
  if (isDbConnected()) {
    await Promise.all([
      apiFetch('/api/reports/config/member_uploaded_customers', { method: 'DELETE' }),
      apiFetch('/api/reports/config/member_uploaded_invoices', { method: 'DELETE' }),
    ]);
  }
}

export function convertErpStoreToMemberDataset(params: {
  transactions: Transaction[];
  branches: Branch[];
  products: Product[];
}): { customers: MemberCustomerRecord[]; invoices: MemberInvoiceLine[] } {
  const { transactions, branches, products } = params;
  const branchMap = new Map(branches.map((b) => [b.id, b.name]));
  const productMap = new Map(products.map((p) => [p.itemCode.trim().toLowerCase(), p]));

  // Pull Master Member from Master > Member if available
  const storedMember = readStoredMasterDataset('master-member');
  const customersMap = new Map<string, MemberCustomerRecord>();

  if (storedMember.rows.length > 0) {
    storedMember.rows.forEach((r) => {
      const id = String(r['Customer ID'] || r['ID Member'] || r['Member ID'] || '').trim();
      if (!id || isNonMemberCustomerId(id)) return;
      const name = String(r['Customer Name'] || r['Nama Member'] || id).trim();
      const site = normalizeMemberSiteName(
        String(r['Site'] || r['Outlet Daftar'] || r['Outlet'] || 'NGAGEL'),
        branches
      );
      const regDate =
        parseFlexibleDateISO(r['Register Date'] || r['Tanggal Daftar']) || '2026-01-15';
      const points = Math.round(
        parseFlexibleNumber(r['Total Points'] ?? r['Poin Aktif'] ?? r['Poin'] ?? 0)
      );
      customersMap.set(id.toUpperCase(), {
        customerId: id,
        customerName: name,
        site,
        registerPeriod: String(r['Register Period'] || regDate.slice(0, 7)),
        registerDateISO: regDate,
        totalPoints: points,
      });
    });
  }

  const invoices: MemberInvoiceLine[] = [];
  transactions.forEach((tx) => {
    if (tx.status === 'Retur') return;
    const site = normalizeMemberSiteName(branchMap.get(tx.branchId) || tx.branchId, branches);
    const custId = tx.customerId?.trim() || 'NONMEMBER';
    const custName = tx.customerName?.trim() || 'Nonmember';

    if (!isNonMemberCustomerId(custId) && !customersMap.has(custId.toUpperCase())) {
      customersMap.set(custId.toUpperCase(), {
        customerId: custId,
        customerName: custName,
        site,
        registerPeriod: tx.dateISO.slice(0, 7),
        registerDateISO: tx.dateISO,
        totalPoints: Math.round(tx.totalAmount / 10000),
      });
    }

    tx.items.forEach((it) => {
      const prod = productMap.get(it.itemCode.trim().toLowerCase());
      const amount = Math.max(it.qty * it.unitPrice, it.total + it.discount);
      invoices.push({
        dateISO: tx.dateISO,
        orderNo: tx.receiptNo,
        customerId: custId,
        customerName: custName,
        itemCode: it.itemCode,
        itemName: it.productName,
        itemDivision: it.dept || prod?.dept || 'FOOD',
        itemDepartment: it.subdept || prod?.subdept || 'GENERAL',
        itemFamily: it.category || prod?.category || 'UMUM',
        itemBrand: prod?.brand || '-',
        baseQty: it.qty,
        amount,
        discount: it.discount,
        total: it.total,
        site,
      });
    });
  });

  return {
    customers: Array.from(customersMap.values()),
    invoices,
  };
}

/* -------------------------------------------------------------------------- */
/* Realistic Demo Dataset Generator (Direct Out-of-the-Box Experience)        */
/* -------------------------------------------------------------------------- */

function seededRand(seed: number) {
  let s = seed % 2147483647;
  if (s <= 0) s += 2147483646;
  return () => {
    s = (s * 16807) % 2147483647;
    return (s - 1) / 2147483646;
  };
}

function addDaysDemo(baseISO: string, delta: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d + delta)).toISOString().slice(0, 10);
}

export function generateDemoMemberDataset(): {
  customers: MemberCustomerRecord[];
  invoices: MemberInvoiceLine[];
} {
  const rand = seededRand(20261121);
  const sites = [
    'NYAMPLUNGAN',
    'GAYUNGSARI',
    'MALANG',
    'SIDOARJO',
    'GRESIK',
    'NGAGEL',
  ];

  const catalog = [
    { code: '1704127', name: 'KURMA BAM BARARI 500G', div: 'FRESH FOOD', dept: 'KURMA', fam: 'Kurma Premium', brand: 'BARARI', price: 118000 },
    { code: '1704199', name: 'KURMA MEDJOOL PALESTINA 500G', div: 'FRESH FOOD', dept: 'KURMA', fam: 'Kurma Premium', brand: 'AL-QUDS', price: 185000 },
    { code: '2407128', name: 'MINYAK ZAITUN BORGES EV 250ML', div: 'FOOD', dept: 'PHARMACEUTICAL & HONEY', fam: 'Olive Oil & Madu', brand: 'BORGES', price: 139000 },
    { code: '2407305', name: 'MADU YAMAN SIDR ASLI 250G', div: 'FOOD', dept: 'PHARMACEUTICAL & HONEY', fam: 'Olive Oil & Madu', brand: 'HADRAMAUT', price: 245000 },
    { code: '3101102', name: 'SAMBOSA DAGING SAPI FROZEN 12PCS', div: 'FRESH FOOD', dept: 'DAIRY, DELI & FROZEN FOOD', fam: 'Frozen Food', brand: 'LA DELI', price: 68000 },
    { code: '3101148', name: 'KEBAB TURKI BEEF FROZEN 8PCS', div: 'FRESH FOOD', dept: 'DAIRY, DELI & FROZEN FOOD', fam: 'Frozen Food', brand: 'LA DELI', price: 74000 },
    { code: '4105201', name: 'TEH TARIK ARAB KAPULAGA 10S', div: 'FOOD', dept: 'BEVERAGES', fam: 'Beverages', brand: 'AL-WADI', price: 54000 },
    { code: '4105244', name: 'SARI KURMA ARABIA BOTOL 350ML', div: 'FOOD', dept: 'BEVERAGES', fam: 'Beverages', brand: 'ARABIA', price: 48500 },
    { code: '5109003', name: 'KACANG ARAB & PISTACHIO MIX 250G', div: 'FOOD', dept: 'SNACK & BISCUIT', fam: 'Snack & Kacang Arab', brand: 'EL-NOUR', price: 89000 },
    { code: '6102015', name: 'SAJADAH TURKI VELVET PREMIUM', div: 'NON FOOD', dept: 'ACCESSORIES & RELIGIOUS', fam: 'Perlengkapan Ibadah', brand: 'ISTANBUL', price: 195000 },
  ];

  type ProfileArchetype = 'champion' | 'loyal' | 'potential' | 'atrisk' | 'dormant';
  const memberSeeds: Array<{
    id: string;
    name: string;
    site: string;
    regDate: string;
    points: number;
    archetype: ProfileArchetype;
    promoBias: 'full' | 'moderate' | 'hunter';
  }> = [
    // Existing Members (Registered 2025 - Jun 2026)
    { id: 'CU35995', name: 'Anifai Rahmawati', site: 'NGAGEL', regDate: '2025-02-14', points: 2480, archetype: 'champion', promoBias: 'full' },
    { id: 'CU29104', name: 'Siska Permatasari', site: 'NYAMPLUNGAN', regDate: '2025-04-08', points: 1860, archetype: 'champion', promoBias: 'moderate' },
    { id: 'CU40112', name: 'Kevin Wijaya', site: 'GAYUNGSARI', regDate: '2025-05-19', points: 1640, archetype: 'champion', promoBias: 'full' },
    { id: 'CU38210', name: 'Hajah Aminah Zuhri', site: 'NYAMPLUNGAN', regDate: '2025-01-22', points: 2150, archetype: 'champion', promoBias: 'full' },
    { id: 'CU41009', name: 'Dr. Hendra Kusuma', site: 'SIDOARJO', regDate: '2025-07-03', points: 1290, archetype: 'champion', promoBias: 'moderate' },
    { id: 'CU42118', name: 'Nadia Alatas', site: 'GAYUNGSARI', regDate: '2025-08-11', points: 980, archetype: 'champion', promoBias: 'hunter' },
    { id: 'CU43055', name: 'Faisal Al-Habsyi', site: 'NYAMPLUNGAN', regDate: '2025-09-18', points: 790, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU43902', name: 'Dewi Anggraini', site: 'NGAGEL', regDate: '2025-10-02', points: 640, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU44120', name: 'Rizky Ramadhan', site: 'MALANG', regDate: '2025-11-12', points: 590, archetype: 'loyal', promoBias: 'hunter' },
    { id: 'CU45201', name: 'Nurul Hidayah', site: 'GRESIK', regDate: '2026-01-19', points: 520, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU46110', name: 'Bagus Setiawan', site: 'GAYUNGSARI', regDate: '2026-02-11', points: 430, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU47015', name: 'Ustadz Ahmad Fauzi', site: 'NGAGEL', regDate: '2026-02-18', points: 710, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU48090', name: 'Maya Sari Kartika', site: 'NYAMPLUNGAN', regDate: '2026-03-09', points: 360, archetype: 'loyal', promoBias: 'hunter' },
    { id: 'CU49104', name: 'Taufik Hidayat', site: 'SIDOARJO', regDate: '2026-04-21', points: 280, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU49410', name: 'Ratna Puspita', site: 'MALANG', regDate: '2026-05-14', points: 410, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU49602', name: 'Sulaiman Bahri', site: 'GRESIK', regDate: '2026-06-08', points: 330, archetype: 'loyal', promoBias: 'full' },
    // Q3 Registered Members (Jul, Aug, Sep 2026)
    { id: 'CU49701', name: 'Aisyah Humaira', site: 'NYAMPLUNGAN', regDate: '2026-07-07', points: 420, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU49718', name: 'Bima Pratama', site: 'GAYUNGSARI', regDate: '2026-07-16', points: 310, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU49735', name: 'Citra Kirana', site: 'SIDOARJO', regDate: '2026-07-24', points: 265, archetype: 'loyal', promoBias: 'hunter' },
    { id: 'CU49811', name: 'Dani Saputra', site: 'GAYUNGSARI', regDate: '2026-08-05', points: 380, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU49840', name: 'Eka Wahyuni', site: 'MALANG', regDate: '2026-08-19', points: 295, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU49877', name: 'Faris Naufal', site: 'NGAGEL', regDate: '2026-08-26', points: 190, archetype: 'potential', promoBias: 'full' },
    { id: 'CU49910', name: 'Gita Savitri', site: 'NYAMPLUNGAN', regDate: '2026-09-06', points: 240, archetype: 'loyal', promoBias: 'moderate' },
    { id: 'CU49932', name: 'Hafiz Alamsyah', site: 'GAYUNGSARI', regDate: '2026-09-14', points: 320, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU49955', name: 'Indah Permata', site: 'SIDOARJO', regDate: '2026-09-22', points: 185, archetype: 'potential', promoBias: 'hunter' },
    // Oct 2026 Registered Members
    { id: 'CU50012', name: 'Joko Prasetyo', site: 'NYAMPLUNGAN', regDate: '2026-10-03', points: 390, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU50028', name: 'Karina Azzahra', site: 'GAYUNGSARI', regDate: '2026-10-09', points: 450, archetype: 'champion', promoBias: 'moderate' },
    { id: 'CU50045', name: 'Lukman Hakim', site: 'NGAGEL', regDate: '2026-10-14', points: 270, archetype: 'loyal', promoBias: 'full' },
    { id: 'CU50067', name: 'Mira Kusuma', site: 'SIDOARJO', regDate: '2026-10-21', points: 220, archetype: 'potential', promoBias: 'moderate' },
    { id: 'CU50089', name: 'Nabil Al-Jufri', site: 'MALANG', regDate: '2026-10-25', points: 165, archetype: 'potential', promoBias: 'full' },
    // Nov 2026 Registered Members (Current Month New MBR)
    { id: 'CU50112', name: 'Farhan Alamsyah', site: 'NGAGEL', regDate: '2026-11-02', points: 340, archetype: 'potential', promoBias: 'full' },
    { id: 'CU50245', name: 'Laila Mardiyah', site: 'NYAMPLUNGAN', regDate: '2026-11-04', points: 290, archetype: 'potential', promoBias: 'moderate' },
    { id: 'CU50388', name: 'Ilham Akbar', site: 'GAYUNGSARI', regDate: '2026-11-06', points: 315, archetype: 'potential', promoBias: 'hunter' },
    { id: 'CU50491', name: 'Putri Wulandari', site: 'SIDOARJO', regDate: '2026-11-08', points: 245, archetype: 'potential', promoBias: 'full' },
    { id: 'CU50530', name: 'Rendi Pratama', site: 'MALANG', regDate: '2026-11-11', points: 195, archetype: 'potential', promoBias: 'moderate' },
    { id: 'CU50612', name: 'Salma Azzahra', site: 'NGAGEL', regDate: '2026-11-13', points: 260, archetype: 'potential', promoBias: 'full' },
    { id: 'CU50678', name: 'Tariq Hidayat', site: 'NYAMPLUNGAN', regDate: '2026-11-15', points: 215, archetype: 'potential', promoBias: 'full' },
    { id: 'CU50720', name: 'Umi Kalsum', site: 'GAYUNGSARI', regDate: '2026-11-17', points: 180, archetype: 'potential', promoBias: 'moderate' },
    { id: 'CU50790', name: 'Vina Oktavia', site: 'GRESIK', regDate: '2026-11-18', points: 135, archetype: 'potential', promoBias: 'full' },
    // At Risk (> 60 hari tidak belanja)
    { id: 'CU31002', name: 'Bambang Hermanto', site: 'NGAGEL', regDate: '2025-03-10', points: 620, archetype: 'atrisk', promoBias: 'hunter' },
    { id: 'CU32408', name: 'Yanti Susilowati', site: 'SIDOARJO', regDate: '2025-06-05', points: 490, archetype: 'atrisk', promoBias: 'moderate' },
    { id: 'CU33190', name: 'Hendra Gunawan', site: 'NYAMPLUNGAN', regDate: '2025-08-22', points: 540, archetype: 'atrisk', promoBias: 'hunter' },
    { id: 'CU34221', name: 'Rina Kusuma', site: 'GAYUNGSARI', regDate: '2025-09-30', points: 310, archetype: 'atrisk', promoBias: 'full' },
    { id: 'CU34880', name: 'Dedi Kurniawan', site: 'MALANG', regDate: '2025-11-04', points: 240, archetype: 'atrisk', promoBias: 'moderate' },
    // Dormant (terdaftar, Total Points = 0, belum pernah transaksi)
    { id: 'CU50901', name: 'Arif Budiman', site: 'NGAGEL', regDate: '2026-09-12', points: 0, archetype: 'dormant', promoBias: 'full' },
    { id: 'CU50902', name: 'Fitriani Ningsih', site: 'NYAMPLUNGAN', regDate: '2026-10-04', points: 0, archetype: 'dormant', promoBias: 'full' },
    { id: 'CU50903', name: 'Guntur Prakoso', site: 'SIDOARJO', regDate: '2026-10-19', points: 0, archetype: 'dormant', promoBias: 'full' },
    { id: 'CU50904', name: 'Wulan Dariani', site: 'GAYUNGSARI', regDate: '2026-11-04', points: 0, archetype: 'dormant', promoBias: 'full' },
    { id: 'CU50905', name: 'Zainal Abidin', site: 'GRESIK', regDate: '2026-11-11', points: 0, archetype: 'dormant', promoBias: 'full' },
  ];

  const customers: MemberCustomerRecord[] = memberSeeds.map((m) => ({
    customerId: m.id,
    customerName: m.name,
    site: m.site,
    registerPeriod: m.regDate.slice(0, 7),
    registerDateISO: m.regDate,
    totalPoints: m.points,
  }));

  const invoices: MemberInvoiceLine[] = [];
  const END_ISO = '2026-11-19';
  let seq = 1001;

  const pushOrder = (params: {
    dateISO: string;
    custId: string;
    custName: string;
    site: string;
    itemIndices: number[];
    discountPct: number;
    qtyMult?: number;
  }) => {
    const orderNo = `INV-${params.dateISO.replace(/-/g, '')}-${seq++}`;
    params.itemIndices.forEach((idx) => {
      const cat = catalog[idx % catalog.length];
      const baseQty = (params.qtyMult ?? 1) * (rand() > 0.65 ? 2 : 1);
      const amount = cat.price * baseQty;
      const discount = Math.round(amount * params.discountPct);
      const total = Math.max(0, amount - discount);
      invoices.push({
        dateISO: params.dateISO,
        orderNo,
        customerId: params.custId,
        customerName: params.custName,
        itemCode: cat.code,
        itemName: cat.name,
        itemDivision: cat.div,
        itemDepartment: cat.dept,
        itemFamily: cat.fam,
        itemBrand: cat.brand,
        baseQty,
        amount,
        discount,
        total,
        site: params.site,
      });
    });
  };

  // Multi-month orders from Jan 2026 to Nov 2026 for rich MoM, Q3, and Repeat Rate history
  const activeMonths = [
    { ym: '2026-01', maxDay: 28 },
    { ym: '2026-02', maxDay: 28 },
    { ym: '2026-03', maxDay: 28 },
    { ym: '2026-04', maxDay: 28 },
    { ym: '2026-05', maxDay: 28 },
    { ym: '2026-06', maxDay: 28 },
    { ym: '2026-07', maxDay: 28 },
    { ym: '2026-08', maxDay: 28 },
    { ym: '2026-09', maxDay: 28 },
    { ym: '2026-10', maxDay: 28 },
    { ym: '2026-11', maxDay: 19 },
  ];

  memberSeeds.forEach((m) => {
    if (m.archetype === 'dormant') return;

    const discountPct =
      m.promoBias === 'full' ? (rand() > 0.8 ? 0.01 : 0) : m.promoBias === 'moderate' ? 0.06 : 0.15;

    activeMonths.forEach((mo) => {
      const regYM = m.regDate.slice(0, 7);
      if (mo.ym < regYM) return;

      if (m.archetype === 'atrisk' && (mo.ym === '2026-10' || mo.ym === '2026-11')) {
        return; // At risk stopped buying after Aug/Sep
      }

      // Determine monthly frequency bucket (1x..6x)
      let txCount = 0;
      if (m.archetype === 'champion') {
        txCount = rand() > 0.45 ? 4 + Math.floor(rand() * 3) : 2 + Math.floor(rand() * 2);
      } else if (m.archetype === 'loyal') {
        txCount = rand() > 0.5 ? 2 + Math.floor(rand() * 2) : 1;
      } else if (m.archetype === 'potential') {
        txCount = mo.ym === regYM ? (rand() > 0.38 ? 2 : 1) : 1 + Math.floor(rand() * 2);
      } else if (m.archetype === 'atrisk') {
        txCount = rand() > 0.5 ? 1 : 0;
      }

      // Boost Feb (Ramadan seasonality)
      if (mo.ym === '2026-02' && txCount > 0) txCount += 1;

      const regDay = mo.ym === regYM ? Number(m.regDate.slice(8, 10)) : 1;
      for (let t = 0; t < txCount; t++) {
        const day = Math.min(
          mo.maxDay,
          Math.max(regDay, 1 + Math.floor(rand() * mo.maxDay))
        );
        const dateISO = `${mo.ym}-${String(day).padStart(2, '0')}`;
        const roll = rand();
        const items =
          roll < 0.36
            ? [0, 2]
            : roll < 0.62
              ? [4, 6]
              : roll < 0.8
                ? [1, 3, 8]
                : [Math.floor(rand() * catalog.length), Math.floor(rand() * catalog.length)];

        pushOrder({
          dateISO,
          custId: m.id,
          custName: m.name,
          site: m.site,
          itemIndices: Array.from(new Set(items)),
          discountPct,
          qtyMult: m.archetype === 'champion' ? 2 : 1,
        });
      }
    });
  });

  // Generate NONMEMBER transactions across Jan - Nov 2026 (~40-58% transaction share)
  for (let d = -320; d <= 0; d += 1) {
    const dateISO = addDaysDemo(END_ISO, d);
    if (dateISO < '2026-01-01') continue;
    const txThisDay = d % 2 === 0 ? 2 : 1;
    for (let k = 0; k < txThisDay; k++) {
      const site = sites[(Math.abs(d) + k) % sites.length];
      const idx = Math.floor(rand() * catalog.length);
      const items = rand() > 0.68 ? [idx, (idx + 2) % catalog.length] : [idx];
      pushOrder({
        dateISO,
        custId: 'NONMEMBER',
        custName: 'Nonmember',
        site,
        itemIndices: items,
        discountPct: rand() > 0.78 ? 0.05 : 0,
        qtyMult: 1,
      });
    }
  }

  return { customers, invoices };
}

/* -------------------------------------------------------------------------- */
/* 4 Executive Report Tables (Cont MBR, Growth/OT & Voucher, Frequency, MoM)  */
/* -------------------------------------------------------------------------- */

export interface MemberReportOverrides {
  stdTargetBySite: Record<string, number>;
  dailyNewMemberTargetBySite: Record<string, number>;
  voucherAmountActual: number;
}

const REPORT_OVERRIDES_KEY = 'report_member_exec_overrides_v1';

let memoryMemberOverrides: MemberReportOverrides | null = null;

export async function hydrateMemberReportFromApi(): Promise<void> {
  if (!isDbConnected()) return;
  const res = await apiFetch<{ data?: Partial<MemberReportOverrides> | null }>(
    '/api/reports/config/member_exec_overrides',
    { silent: true }
  );
  if (res.ok && res.data?.data && typeof res.data.data === 'object') {
    const parsed = res.data.data;
    const normalized: MemberReportOverrides = {
      stdTargetBySite: parsed.stdTargetBySite ?? {},
      dailyNewMemberTargetBySite: parsed.dailyNewMemberTargetBySite ?? {},
      voucherAmountActual:
        typeof parsed.voucherAmountActual === 'number' && parsed.voucherAmountActual >= 0
          ? parsed.voucherAmountActual
          : 80000,
    };
    memoryMemberOverrides = normalized;
    try {
      localStorage.setItem(REPORT_OVERRIDES_KEY, JSON.stringify(normalized));
    } catch {}
  }
}

export function loadMemberReportOverrides(): MemberReportOverrides {
  if (memoryMemberOverrides) {
    return memoryMemberOverrides;
  }
  try {
    const raw = localStorage.getItem(REPORT_OVERRIDES_KEY);
    if (!raw) {
      return {
        stdTargetBySite: {},
        dailyNewMemberTargetBySite: {},
        voucherAmountActual: 80000,
      };
    }
    const parsed = JSON.parse(raw) as Partial<MemberReportOverrides>;
    const normalized: MemberReportOverrides = {
      stdTargetBySite: parsed.stdTargetBySite ?? {},
      dailyNewMemberTargetBySite: parsed.dailyNewMemberTargetBySite ?? {},
      voucherAmountActual:
        typeof parsed.voucherAmountActual === 'number' && parsed.voucherAmountActual >= 0
          ? parsed.voucherAmountActual
          : 80000,
    };
    memoryMemberOverrides = normalized;
    return normalized;
  } catch {
    return {
      stdTargetBySite: {},
      dailyNewMemberTargetBySite: {},
      voucherAmountActual: 80000,
    };
  }
}

export function saveMemberReportOverrides(next: MemberReportOverrides): void {
  memoryMemberOverrides = next;
  try {
    localStorage.setItem(REPORT_OVERRIDES_KEY, JSON.stringify(next));
  } catch {}
  if (isDbConnected()) {
    void apiFetch('/api/reports/config/member_exec_overrides', {
      method: 'PUT',
      body: JSON.stringify({ data: next }),
    });
  }
}

export interface ContMbrOutletRow {
  site: string;
  stdTotal: number;
  stdExisting: number;
  stdExistingContPct: number;
  stdNew: number;
  stdNewContPct: number;
  stdNonMbr: number;
  stdNonMbrContPct: number;
  nsTotal: number;
  nsExisting: number;
  nsExistingContPct: number;
  nsNew: number;
  nsNewContPct: number;
  nsNonMbr: number;
  nsNonMbrContPct: number;
}

export interface ContMbrCompOutletRow {
  site: string;
  stdMbrLy: number;
  stdMbrM2: number;
  stdMbrM1: number;
  stdMbrCurr: number;
  nsMbrLy: number;
  nsMbrM2: number;
  nsMbrM1: number;
  nsMbrCurr: number;
}

export interface GrowthNewMemberOutletRow {
  site: string;
  stdTarget: number;
  stdLy: number;
  stdM2: number;
  stdPrev: number;
  stdCurr: number;
  stdGrowthPct: number | null;
  stdLyGrowthPct: number | null;
  stdAchPct: number;
  newMbrLy: number;
  newMbrM2: number;
  newMbrPrev: number;
  newMbrCurr: number;
  newMbrGrowthPct: number | null;
  newMbrLyGrowthPct: number | null;
  dailyTarget: number;
  dailyActual: number;
  dailyAchPct: number;
}

export interface NewMemberVoucherPeriodRow {
  ym: string;
  label: string;
  groupLabel: string;
  rowKind: 'ly' | 'quarter-month' | 'quarter-avg' | 'actual';
  totalNewMbr: number;
  stdNewMbr: number;
  firstTrscCount: number;
  firstTrscApc: number;
  firstTrscContPct: number;
  secondTrscCount: number;
  secondTrscApc: number;
  secondTrscContPct: number;
  apcAll: number;
  nsNewMbr: number;
  spdNewMbr: number;
}

export type FrequencyBucketKey = '1x' | '2x' | '3x' | '4x' | '5x' | '>5x';

export interface FrequencyCohortMonthCell {
  total: number;
  existing: number;
  existingContPct: number;
  newMbr: number;
  newMbrContPct: number;
}

export interface FrequencyCohortRow {
  bucket: FrequencyBucketKey | 'GRAND_TOTAL';
  label: string;
  months: FrequencyCohortMonthCell[];
}

export interface MonthlyRepeatTrendRow {
  ym: string;
  monthLabel: string;
  totalMbrBelanja: number;
  avgFrekuensi: number;
  mbrRepeat: number;
  repeatRatePct: number;
  growthVsPrevPct: number | null;
  growthVsLyPct: number | null;
}

export interface FrequencyMomRow {
  bucket: FrequencyBucketKey | 'GRAND_TOTAL';
  label: string;
  lyCount: number;
  lyContPct: number;
  lyApc: number;
  m2Count: number;
  m2ContPct: number;
  m2Apc: number;
  prevCount: number;
  prevContPct: number;
  prevApc: number;
  currCount: number;
  currContPct: number;
  currApc: number;
  growthPct: number | null;
  lyGrowthPct: number | null;
}

export interface MemberExecutiveTablesResult {
  currMonthYM: string;
  currMonthShortLabel: string;
  prevMonthYM: string;
  prevMonthShortLabel: string;
  prev2MonthYM: string;
  prev2MonthShortLabel: string;
  lyMonthYM: string;
  lyMonthShortLabel: string;
  threeMonthLabels: string[];
  cohortMonthLabels: string[];
  contMbrRows: ContMbrOutletRow[];
  contMbrTotalRow: ContMbrOutletRow;
  contMbrCompRows: ContMbrCompOutletRow[];
  contMbrCompTotalRow: ContMbrCompOutletRow;
  growthOutletRows: GrowthNewMemberOutletRow[];
  growthOutletAvgRow: GrowthNewMemberOutletRow;
  voucherQuarterLabel: string;
  voucherRows: NewMemberVoucherPeriodRow[];
  voucherCostActual: number;
  voucherGrowthSpdPct: number | null;
  voucherNsActual: number;
  voucherCrPct: number;
  frequencyCohortRows: FrequencyCohortRow[];
  monthlyRepeatRows: MonthlyRepeatTrendRow[];
  monthlyRepeatAvgRow: MonthlyRepeatTrendRow;
  frequencyNarrativeBullets: string[];
  frequencyMomRows: FrequencyMomRow[];
}

const MONTH_SHORT_EN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_FULL_ID = [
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
];

function formatShortMonthYY(ym: string): string {
  const [y, m] = ym.split('-').map(Number);
  if (!y || !m) return ym;
  return `${MONTH_SHORT_EN[m - 1] ?? m}-${String(y).slice(-2)}`;
}

function formatFullMonthID(ym: string): string {
  const [, m] = ym.split('-').map(Number);
  if (!m) return ym;
  return MONTH_FULL_ID[m - 1] ?? ym;
}

function shiftMonthKey(ym: string, delta: number): string {
  const [y, m] = ym.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1 + delta, 1));
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}`;
}

function daysInMonthCount(ym: string, maxCapISO?: string): number {
  const [y, m] = ym.split('-').map(Number);
  const fullDays = new Date(Date.UTC(y, m, 0)).getUTCDate();
  if (maxCapISO && maxCapISO.slice(0, 7) === ym) {
    const capDay = Number(maxCapISO.slice(8, 10));
    if (capDay >= 1 && capDay <= fullDays) return capDay;
  }
  return fullDays;
}

function getBucketForFreq(freq: number): FrequencyBucketKey {
  if (freq <= 1) return '1x';
  if (freq === 2) return '2x';
  if (freq === 3) return '3x';
  if (freq === 4) return '4x';
  if (freq === 5) return '5x';
  return '>5x';
}

export function computeMemberExecutiveTables(params: {
  customers: MemberCustomerRecord[];
  invoices: MemberInvoiceLine[];
  siteFilter?: string;
  siteFilters?: string[];
  endDateISO: string;
  overrides: MemberReportOverrides;
}): MemberExecutiveTablesResult {
  const { customers, invoices, siteFilter = 'all', siteFilters, endDateISO, overrides } = params;

  const normalizedSelectedSites =
    siteFilters && siteFilters.length > 0
      ? new Set(siteFilters.map((s) => normalizeMemberSiteName(s).toLowerCase()))
      : siteFilter && siteFilter !== 'all'
        ? new Set([normalizeMemberSiteName(siteFilter).toLowerCase()])
        : null;

  // Determine current reporting month from endDateISO (or latest invoice date)
  const latestInvoiceISO = invoices.reduce((max, x) => (x.dateISO > max ? x.dateISO : max), '');
  const anchorISO = endDateISO || latestInvoiceISO || '2026-11-19';
  const currMonthYM = anchorISO.slice(0, 7);
  const prevMonthYM = shiftMonthKey(currMonthYM, -1);
  const prev2MonthYM = shiftMonthKey(currMonthYM, -2);
  const prev3MonthYM = shiftMonthKey(currMonthYM, -3);
  const lyMonthYM = shiftMonthKey(currMonthYM, -12);

  const currMonthShortLabel = formatShortMonthYY(currMonthYM);
  const prevMonthShortLabel = formatShortMonthYY(prevMonthYM);
  const prev2MonthShortLabel = formatShortMonthYY(prev2MonthYM);
  const lyMonthShortLabel = formatShortMonthYY(lyMonthYM);
  const threeMonthKeys = [prev2MonthYM, prevMonthYM, currMonthYM];
  const threeMonthLabels = threeMonthKeys.map(formatShortMonthYY);
  const cohortMonthKeys = [lyMonthYM, prev2MonthYM, prevMonthYM, currMonthYM];
  const cohortMonthLabels = [
    `${lyMonthShortLabel} (LY)`,
    ...threeMonthLabels,
  ];

  // Scoped sites (deduplicated via normalizeMemberSiteName so "Outlet Ngagel" & "NGAGEL" become 1 "NGAGEL")
  const allSiteSet = new Set<string>();
  customers.forEach((c) => {
    const norm = normalizeMemberSiteName(c.site);
    if (norm) allSiteSet.add(norm);
  });
  invoices.forEach((inv) => {
    const norm = normalizeMemberSiteName(inv.site);
    if (norm) allSiteSet.add(norm);
  });
  const activeSites = Array.from(allSiteSet)
    .filter((s) => !normalizedSelectedSites || normalizedSelectedSites.has(s.toLowerCase()))
    .sort((a, b) => a.localeCompare(b));

  const matchesSite = (site: string) =>
    !normalizedSelectedSites ||
    normalizedSelectedSites.has(normalizeMemberSiteName(site).toLowerCase());

  // Map Customer Register Month by Customer ID
  const customerRegYM = new Map<string, string>();
  customers.forEach((c) => {
    const cid = c.customerId.trim().toUpperCase();
    if (!cid || isNonMemberCustomerId(cid)) return;
    const regYM = (c.registerDateISO || c.registerPeriod || '').slice(0, 7);
    if (regYM) customerRegYM.set(cid, regYM);
  });

  // Group invoices by Site & Month, and by Month & Customer
  interface OrderRec {
    orderKey: string;
    site: string;
    ym: string;
    cidNorm: string;
    isNonMbr: boolean;
    total: number;
  }

  const orderMap = new Map<string, OrderRec>();
  const siteMonthDays = new Map<string, Set<string>>();

  for (let i = 0; i < invoices.length; i++) {
    const line = invoices[i];
    const normLineSite = normalizeMemberSiteName(line.site);
    if (!matchesSite(normLineSite)) continue;
    const ym = line.dateISO.slice(0, 7);
    if (!ym) continue;
    if (line.dateISO > anchorISO) continue;

    const cidNorm = isNonMemberCustomerId(line.customerId)
      ? 'NONMEMBER'
      : line.customerId.trim().toUpperCase();
    const isNonMbr = cidNorm === 'NONMEMBER';
    const orderKey = `${normLineSite}::${line.orderNo}`;

    const smKey = `${normLineSite}::${ym}`;
    let daySet = siteMonthDays.get(smKey);
    if (!daySet) {
      daySet = new Set();
      siteMonthDays.set(smKey, daySet);
    }
    daySet.add(line.dateISO);

    const existing = orderMap.get(orderKey);
    if (existing) {
      existing.total += line.total;
    } else {
      orderMap.set(orderKey, {
        orderKey,
        site: normLineSite,
        ym,
        cidNorm,
        isNonMbr,
        total: line.total,
      });
    }
  }

  const orders = Array.from(orderMap.values());

  // Helper: active days for a site in a month (fallback to calendar days in month)
  const getActiveDaysForSiteMonth = (site: string, ym: string) => {
    const set = siteMonthDays.get(`${site}::${ym}`);
    if (set && set.size > 0) return Math.max(1, set.size);
    return daysInMonthCount(ym, anchorISO);
  };

  /* ------------------------------------------------------------------------ */
  /* REPORT 1: Cont. MBR Terhadap STD & NS                                    */
  /* ------------------------------------------------------------------------ */
  const contMbrRows: ContMbrOutletRow[] = activeSites.map((site) => {
    const activeDays = getActiveDaysForSiteMonth(site, currMonthYM);
    let exOrders = 0;
    let newOrders = 0;
    let nonOrders = 0;
    let exNs = 0;
    let newNs = 0;
    let nonNs = 0;

    orders.forEach((o) => {
      if (o.site !== site || o.ym !== currMonthYM) return;
      if (o.isNonMbr) {
        nonOrders += 1;
        nonNs += o.total;
      } else {
        const regYM = customerRegYM.get(o.cidNorm);
        if (regYM === currMonthYM) {
          newOrders += 1;
          newNs += o.total;
        } else {
          exOrders += 1;
          exNs += o.total;
        }
      }
    });

    const stdExisting = exOrders / activeDays;
    const stdNew = newOrders / activeDays;
    const stdNonMbr = nonOrders / activeDays;
    const stdTotal = stdExisting + stdNew + stdNonMbr;

    const nsTotal = exNs + newNs + nonNs;

    return {
      site,
      stdTotal,
      stdExisting,
      stdExistingContPct: stdTotal > 0 ? (stdExisting / stdTotal) * 100 : 0,
      stdNew,
      stdNewContPct: stdTotal > 0 ? (stdNew / stdTotal) * 100 : 0,
      stdNonMbr,
      stdNonMbrContPct: stdTotal > 0 ? (stdNonMbr / stdTotal) * 100 : 0,
      nsTotal,
      nsExisting: exNs,
      nsExistingContPct: nsTotal > 0 ? (exNs / nsTotal) * 100 : 0,
      nsNew: newNs,
      nsNewContPct: nsTotal > 0 ? (newNs / nsTotal) * 100 : 0,
      nsNonMbr: nonNs,
      nsNonMbrContPct: nsTotal > 0 ? (nonNs / nsTotal) * 100 : 0,
    };
  });

  const siteCount = Math.max(1, contMbrRows.length);
  const sumStdEx = contMbrRows.reduce((s, r) => s + r.stdExisting, 0);
  const sumStdNew = contMbrRows.reduce((s, r) => s + r.stdNew, 0);
  const sumStdNon = contMbrRows.reduce((s, r) => s + r.stdNonMbr, 0);
  const sumStdAll = sumStdEx + sumStdNew + sumStdNon;

  const sumNsEx = contMbrRows.reduce((s, r) => s + r.nsExisting, 0);
  const sumNsNew = contMbrRows.reduce((s, r) => s + r.nsNew, 0);
  const sumNsNon = contMbrRows.reduce((s, r) => s + r.nsNonMbr, 0);
  const sumNsAll = sumNsEx + sumNsNew + sumNsNon;

  const contMbrTotalRow: ContMbrOutletRow = {
    site: 'Total',
    stdTotal: sumStdAll / siteCount,
    stdExisting: sumStdEx / siteCount,
    stdExistingContPct: sumStdAll > 0 ? (sumStdEx / sumStdAll) * 100 : 0,
    stdNew: sumStdNew / siteCount,
    stdNewContPct: sumStdAll > 0 ? (sumStdNew / sumStdAll) * 100 : 0,
    stdNonMbr: sumStdNon / siteCount,
    stdNonMbrContPct: sumStdAll > 0 ? (sumStdNon / sumStdAll) * 100 : 0,
    nsTotal: sumNsAll,
    nsExisting: sumNsEx,
    nsExistingContPct: sumNsAll > 0 ? (sumNsEx / sumNsAll) * 100 : 0,
    nsNew: sumNsNew,
    nsNewContPct: sumNsAll > 0 ? (sumNsNew / sumNsAll) * 100 : 0,
    nsNonMbr: sumNsNon,
    nsNonMbrContPct: sumNsAll > 0 ? (sumNsNon / sumNsAll) * 100 : 0,
  };

  const getSiteMemberStdNs = (site: string, ym: string) => {
    const activeDays = getActiveDaysForSiteMonth(site, ym);
    let mbrOrders = 0;
    let mbrNs = 0;
    orders.forEach((o) => {
      if (o.site !== site || o.ym !== ym || o.isNonMbr) return;
      mbrOrders += 1;
      mbrNs += o.total;
    });
    return { stdMbr: mbrOrders / activeDays, nsMbr: mbrNs };
  };

  const contMbrCompRows: ContMbrCompOutletRow[] = activeSites.map((site) => {
    const ly = getSiteMemberStdNs(site, lyMonthYM);
    const m2 = getSiteMemberStdNs(site, prev2MonthYM);
    const m1 = getSiteMemberStdNs(site, prevMonthYM);
    const curr = getSiteMemberStdNs(site, currMonthYM);
    return {
      site,
      stdMbrLy: ly.stdMbr,
      stdMbrM2: m2.stdMbr,
      stdMbrM1: m1.stdMbr,
      stdMbrCurr: curr.stdMbr,
      nsMbrLy: ly.nsMbr,
      nsMbrM2: m2.nsMbr,
      nsMbrM1: m1.nsMbr,
      nsMbrCurr: curr.nsMbr,
    };
  });

  const contMbrCompTotalRow: ContMbrCompOutletRow = {
    site: 'Total',
    stdMbrLy: contMbrCompRows.reduce((s, r) => s + r.stdMbrLy, 0) / siteCount,
    stdMbrM2: contMbrCompRows.reduce((s, r) => s + r.stdMbrM2, 0) / siteCount,
    stdMbrM1: contMbrCompRows.reduce((s, r) => s + r.stdMbrM1, 0) / siteCount,
    stdMbrCurr: contMbrCompRows.reduce((s, r) => s + r.stdMbrCurr, 0) / siteCount,
    nsMbrLy: contMbrCompRows.reduce((s, r) => s + r.nsMbrLy, 0),
    nsMbrM2: contMbrCompRows.reduce((s, r) => s + r.nsMbrM2, 0),
    nsMbrM1: contMbrCompRows.reduce((s, r) => s + r.nsMbrM1, 0),
    nsMbrCurr: contMbrCompRows.reduce((s, r) => s + r.nsMbrCurr, 0),
  };

  /* ------------------------------------------------------------------------ */
  /* REPORT 2A: Pertumbuhan New Member / OT                                   */
  /* ------------------------------------------------------------------------ */
  const growthOutletRows: GrowthNewMemberOutletRow[] = activeSites.map((site) => {
    const lyDays = getActiveDaysForSiteMonth(site, lyMonthYM);
    const m2Days = getActiveDaysForSiteMonth(site, prev2MonthYM);
    const prevDays = getActiveDaysForSiteMonth(site, prevMonthYM);
    const currDays = getActiveDaysForSiteMonth(site, currMonthYM);

    const lyOrdersCount = orders.filter((o) => o.site === site && o.ym === lyMonthYM).length;
    const m2OrdersCount = orders.filter((o) => o.site === site && o.ym === prev2MonthYM).length;
    const prevOrdersCount = orders.filter((o) => o.site === site && o.ym === prevMonthYM).length;
    const currOrdersCount = orders.filter((o) => o.site === site && o.ym === currMonthYM).length;

    const stdLy = lyOrdersCount / lyDays;
    const stdM2 = m2OrdersCount / m2Days;
    const stdPrev = prevOrdersCount / prevDays;
    const stdCurr = currOrdersCount / currDays;

    const defaultStdTarget = Math.max(5, Math.round(stdCurr * 1.15));
    const stdTarget = overrides.stdTargetBySite[site] ?? defaultStdTarget;
    const stdGrowthPct = stdPrev > 0 ? ((stdCurr - stdPrev) / stdPrev) * 100 : null;
    const stdLyGrowthPct = stdLy > 0 ? ((stdCurr - stdLy) / stdLy) * 100 : null;
    const stdAchPct = stdTarget > 0 ? (stdCurr / stdTarget) * 100 : 0;

    const countNewMbrSite = (ym: string) =>
      customers.filter(
        (c) =>
          normalizeMemberSiteName(c.site) === site &&
          (c.registerDateISO || c.registerPeriod || '').slice(0, 7) === ym
      ).length;

    const newMbrLy = countNewMbrSite(lyMonthYM);
    const newMbrM2 = countNewMbrSite(prev2MonthYM);
    const newMbrPrev = countNewMbrSite(prevMonthYM);
    const newMbrCurr = countNewMbrSite(currMonthYM);
    const newMbrGrowthPct = newMbrPrev > 0 ? ((newMbrCurr - newMbrPrev) / newMbrPrev) * 100 : null;
    const newMbrLyGrowthPct = newMbrLy > 0 ? ((newMbrCurr - newMbrLy) / newMbrLy) * 100 : null;

    const calDaysCurr = daysInMonthCount(currMonthYM, anchorISO);
    const dailyActual = newMbrCurr / Math.max(1, calDaysCurr);
    const defaultDailyTarget = Math.max(1, Math.round(Math.max(dailyActual * 1.25, stdCurr * 0.2)));
    const dailyTarget = overrides.dailyNewMemberTargetBySite[site] ?? defaultDailyTarget;
    const dailyAchPct = dailyTarget > 0 ? (dailyActual / dailyTarget) * 100 : 0;

    return {
      site,
      stdTarget,
      stdLy,
      stdM2,
      stdPrev,
      stdCurr,
      stdGrowthPct,
      stdLyGrowthPct,
      stdAchPct,
      newMbrLy,
      newMbrM2,
      newMbrPrev,
      newMbrCurr,
      newMbrGrowthPct,
      newMbrLyGrowthPct,
      dailyTarget,
      dailyActual,
      dailyAchPct,
    };
  });

  const avgStdTarget =
    growthOutletRows.reduce((s, r) => s + r.stdTarget, 0) / siteCount;
  const avgStdLy =
    growthOutletRows.reduce((s, r) => s + r.stdLy, 0) / siteCount;
  const avgStdM2 =
    growthOutletRows.reduce((s, r) => s + r.stdM2, 0) / siteCount;
  const avgStdPrev =
    growthOutletRows.reduce((s, r) => s + r.stdPrev, 0) / siteCount;
  const avgStdCurr =
    growthOutletRows.reduce((s, r) => s + r.stdCurr, 0) / siteCount;
  const sumNewLy = growthOutletRows.reduce((s, r) => s + r.newMbrLy, 0);
  const sumNewM2 = growthOutletRows.reduce((s, r) => s + r.newMbrM2, 0);
  const sumNewPrev = growthOutletRows.reduce((s, r) => s + r.newMbrPrev, 0);
  const sumNewCurr = growthOutletRows.reduce((s, r) => s + r.newMbrCurr, 0);
  const avgDailyTarget =
    growthOutletRows.reduce((s, r) => s + r.dailyTarget, 0) / siteCount;
  const avgDailyActual =
    growthOutletRows.reduce((s, r) => s + r.dailyActual, 0) / siteCount;

  const growthOutletAvgRow: GrowthNewMemberOutletRow = {
    site: 'Rata-Rata',
    stdTarget: avgStdTarget,
    stdLy: avgStdLy,
    stdM2: avgStdM2,
    stdPrev: avgStdPrev,
    stdCurr: avgStdCurr,
    stdGrowthPct: avgStdPrev > 0 ? ((avgStdCurr - avgStdPrev) / avgStdPrev) * 100 : null,
    stdLyGrowthPct: avgStdLy > 0 ? ((avgStdCurr - avgStdLy) / avgStdLy) * 100 : null,
    stdAchPct: avgStdTarget > 0 ? (avgStdCurr / avgStdTarget) * 100 : 0,
    newMbrLy: sumNewLy,
    newMbrM2: sumNewM2,
    newMbrPrev: sumNewPrev,
    newMbrCurr: sumNewCurr,
    newMbrGrowthPct: sumNewPrev > 0 ? ((sumNewCurr - sumNewPrev) / sumNewPrev) * 100 : null,
    newMbrLyGrowthPct: sumNewLy > 0 ? ((sumNewCurr - sumNewLy) / sumNewLy) * 100 : null,
    dailyTarget: avgDailyTarget,
    dailyActual: avgDailyActual,
    dailyAchPct: avgDailyTarget > 0 ? (avgDailyActual / avgDailyTarget) * 100 : 0,
  };

  /* ------------------------------------------------------------------------ */
  /* REPORT 2B: Pertumbuhan New Member by Voucher                             */
  /* ------------------------------------------------------------------------ */
  const voucherPrevMonths = [prev3MonthYM, prev2MonthYM, prevMonthYM];
  const currMonthNum = Number(currMonthYM.split('-')[1] || 1);
  const prevQNum = Math.max(1, Math.ceil((currMonthNum - 1 || 12) / 3));
  const voucherQuarterLabel = `Q${prevQNum}`;

  const computeVoucherMonthMetrics = (ym: string, groupLabel: string, rowKind: NewMemberVoucherPeriodRow['rowKind']): NewMemberVoucherPeriodRow => {
    const newMembersInMonth = customers.filter(
      (c) => matchesSite(c.site) && (c.registerDateISO || c.registerPeriod || '').slice(0, 7) === ym
    );
    const newMemberIds = new Set(newMembersInMonth.map((c) => c.customerId.trim().toUpperCase()));
    const totalNewMbr = newMembersInMonth.length;
    const calDays = daysInMonthCount(ym, anchorISO);
    const stdNewMbr = totalNewMbr / Math.max(1, calDays);

    // Collect orders for new members registered in month `ym` during `ym`
    const ordersByNewMember = new Map<string, OrderRec[]>();
    orders.forEach((o) => {
      if (o.ym !== ym || o.isNonMbr) return;
      if (!newMemberIds.has(o.cidNorm)) return;
      const list = ordersByNewMember.get(o.cidNorm);
      if (list) list.push(o);
      else ordersByNewMember.set(o.cidNorm, [o]);
    });

    let firstCount = 0;
    let firstNs = 0;
    let secondCount = 0;
    let secondNs = 0;
    let totalNewNs = 0;
    let totalNewOrders = 0;

    ordersByNewMember.forEach((list) => {
      list.sort((a, b) => a.orderKey.localeCompare(b.orderKey));
      list.forEach((ord, idx) => {
        totalNewNs += ord.total;
        totalNewOrders += 1;
        if (idx === 0) {
          firstCount += 1;
          firstNs += ord.total;
        } else {
          secondCount += 1;
          secondNs += ord.total;
        }
      });
    });

    const totalTrscCount = firstCount + secondCount;
    const firstTrscApc = firstCount > 0 ? firstNs / firstCount : 0;
    const secondTrscApc = secondCount > 0 ? secondNs / secondCount : 0;
    const apcAll = totalNewOrders > 0 ? totalNewNs / totalNewOrders : 0;
    const spdNewMbr = totalNewNs / Math.max(1, calDays);

    return {
      ym,
      label: formatShortMonthYY(ym),
      groupLabel,
      rowKind,
      totalNewMbr,
      stdNewMbr,
      firstTrscCount: firstCount,
      firstTrscApc,
      firstTrscContPct: totalTrscCount > 0 ? (firstCount / totalTrscCount) * 100 : 0,
      secondTrscCount: secondCount,
      secondTrscApc,
      secondTrscContPct: totalTrscCount > 0 ? (secondCount / totalTrscCount) * 100 : 0,
      apcAll,
      nsNewMbr: totalNewNs,
      spdNewMbr,
    };
  };

  const prevVoucherRows = voucherPrevMonths.map((ym) =>
    computeVoucherMonthMetrics(ym, voucherQuarterLabel, 'quarter-month')
  );
  const avgDiv = Math.max(1, prevVoucherRows.length);
  const avgFirstCount = prevVoucherRows.reduce((s, r) => s + r.firstTrscCount, 0) / avgDiv;
  const avgSecondCount = prevVoucherRows.reduce((s, r) => s + r.secondTrscCount, 0) / avgDiv;
  const avgSumTrsc = avgFirstCount + avgSecondCount;

  const voucherAvgRow: NewMemberVoucherPeriodRow = {
    ym: 'RATA-RATA',
    label: 'RATA-RATA/ BLN',
    groupLabel: voucherQuarterLabel,
    rowKind: 'quarter-avg',
    totalNewMbr: prevVoucherRows.reduce((s, r) => s + r.totalNewMbr, 0) / avgDiv,
    stdNewMbr: prevVoucherRows.reduce((s, r) => s + r.stdNewMbr, 0) / avgDiv,
    firstTrscCount: avgFirstCount,
    firstTrscApc: prevVoucherRows.reduce((s, r) => s + r.firstTrscApc, 0) / avgDiv,
    firstTrscContPct: avgSumTrsc > 0 ? (avgFirstCount / avgSumTrsc) * 100 : 0,
    secondTrscCount: avgSecondCount,
    secondTrscApc: prevVoucherRows.reduce((s, r) => s + r.secondTrscApc, 0) / avgDiv,
    secondTrscContPct: avgSumTrsc > 0 ? (avgSecondCount / avgSumTrsc) * 100 : 0,
    apcAll: prevVoucherRows.reduce((s, r) => s + r.apcAll, 0) / avgDiv,
    nsNewMbr: prevVoucherRows.reduce((s, r) => s + r.nsNewMbr, 0) / avgDiv,
    spdNewMbr: prevVoucherRows.reduce((s, r) => s + r.spdNewMbr, 0) / avgDiv,
  };

  const voucherLyRow = computeVoucherMonthMetrics(lyMonthYM, 'LY', 'ly');
  const voucherActualRow = computeVoucherMonthMetrics(currMonthYM, 'ACTUAL', 'actual');
  const voucherRows = [voucherLyRow, ...prevVoucherRows, voucherAvgRow, voucherActualRow];
  const voucherCostActual = overrides.voucherAmountActual;
  const voucherNsActual = voucherActualRow.nsNewMbr;
  const voucherGrowthSpdPct =
    voucherAvgRow.spdNewMbr > 0
      ? ((voucherActualRow.spdNewMbr - voucherAvgRow.spdNewMbr) / voucherAvgRow.spdNewMbr) * 100
      : null;
  const voucherCrPct = voucherNsActual > 0 ? (voucherCostActual / voucherNsActual) * 100 : 0;

  /* ------------------------------------------------------------------------ */
  /* REPORT 3 & 4: Frekuensi Belanja/ Bulan, Repeat Trend, Insight & MoM      */
  /* ------------------------------------------------------------------------ */
  // Build Month -> Customer -> { orderCount, totalSpend, isNew }
  const monthCustomerStats = new Map<
    string,
    Map<string, { orderCount: number; totalSpend: number; isNew: boolean }>
  >();

  orders.forEach((o) => {
    if (o.isNonMbr) return;
    let cMap = monthCustomerStats.get(o.ym);
    if (!cMap) {
      cMap = new Map();
      monthCustomerStats.set(o.ym, cMap);
    }
    const existing = cMap.get(o.cidNorm);
    if (existing) {
      existing.orderCount += 1;
      existing.totalSpend += o.total;
    } else {
      const regYM = customerRegYM.get(o.cidNorm);
      cMap.set(o.cidNorm, {
        orderCount: 1,
        totalSpend: o.total,
        isNew: regYM === o.ym,
      });
    }
  });

  const BUCKETS: Array<{ key: FrequencyBucketKey; label: string }> = [
    { key: '1x', label: '1x Belanja' },
    { key: '2x', label: '2x Belanja' },
    { key: '3x', label: '3x Belanja' },
    { key: '4x', label: '4x Belanja' },
    { key: '5x', label: '5x Belanja' },
    { key: '>5x', label: '>5x Belanja' },
  ];

  // Report 3A: 3-Month Cohort
  const bucketCohortForMonth = (ym: string) => {
    const cMap = monthCustomerStats.get(ym);
    const counts: Record<FrequencyBucketKey, { total: number; existing: number; newMbr: number; spend: number; orders: number }> = {
      '1x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
      '2x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
      '3x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
      '4x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
      '5x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
      '>5x': { total: 0, existing: 0, newMbr: 0, spend: 0, orders: 0 },
    };

    cMap?.forEach((st) => {
      const b = getBucketForFreq(st.orderCount);
      counts[b].total += 1;
      counts[b].spend += st.totalSpend;
      counts[b].orders += st.orderCount;
      if (st.isNew) counts[b].newMbr += 1;
      else counts[b].existing += 1;
    });
    return counts;
  };

  const cohortByMonth = cohortMonthKeys.map((ym) => bucketCohortForMonth(ym));

  const frequencyCohortRows: FrequencyCohortRow[] = BUCKETS.map((b) => ({
    bucket: b.key,
    label: b.label,
    months: cohortByMonth.map((mc) => {
      const cell = mc[b.key];
      return {
        total: cell.total,
        existing: cell.existing,
        existingContPct: cell.total > 0 ? (cell.existing / cell.total) * 100 : 0,
        newMbr: cell.newMbr,
        newMbrContPct: cell.total > 0 ? (cell.newMbr / cell.total) * 100 : 0,
      };
    }),
  }));

  frequencyCohortRows.push({
    bucket: 'GRAND_TOTAL',
    label: 'Grand Total',
    months: cohortByMonth.map((mc) => {
      const total = BUCKETS.reduce((s, b) => s + mc[b.key].total, 0);
      const existing = BUCKETS.reduce((s, b) => s + mc[b.key].existing, 0);
      const newMbr = BUCKETS.reduce((s, b) => s + mc[b.key].newMbr, 0);
      return {
        total,
        existing,
        existingContPct: total > 0 ? (existing / total) * 100 : 0,
        newMbr,
        newMbrContPct: total > 0 ? (newMbr / total) * 100 : 0,
      };
    }),
  });

  // Report 3B: Monthly Repeat Trend (all available months up to currMonthYM, max 12 months)
  const sortedAvailableMonths = Array.from(monthCustomerStats.keys())
    .filter((ym) => ym <= currMonthYM)
    .sort((a, b) => a.localeCompare(b))
    .slice(-12);

  const monthlyRepeatRows: MonthlyRepeatTrendRow[] = sortedAvailableMonths.map((ym, idx) => {
    const cMap = monthCustomerStats.get(ym)!;
    const totalMbrBelanja = cMap.size;
    let sumFreq = 0;
    let mbrRepeat = 0;
    cMap.forEach((st) => {
      sumFreq += st.orderCount;
      if (st.orderCount >= 2) mbrRepeat += 1;
    });
    const avgFrekuensi = totalMbrBelanja > 0 ? sumFreq / totalMbrBelanja : 0;
    const repeatRatePct = totalMbrBelanja > 0 ? (mbrRepeat / totalMbrBelanja) * 100 : 0;

    let growthVsPrevPct: number | null = null;
    if (idx > 0) {
      const prevMap = monthCustomerStats.get(sortedAvailableMonths[idx - 1]);
      const prevCount = prevMap ? prevMap.size : 0;
      if (prevCount > 0) {
        growthVsPrevPct = ((totalMbrBelanja - prevCount) / prevCount) * 100;
      }
    }

    const lyKeyForRow = shiftMonthKey(ym, -12);
    const lyMapForRow = monthCustomerStats.get(lyKeyForRow);
    const lyCountForRow = lyMapForRow ? lyMapForRow.size : 0;
    const growthVsLyPct =
      lyCountForRow > 0 ? ((totalMbrBelanja - lyCountForRow) / lyCountForRow) * 100 : null;

    return {
      ym,
      monthLabel: formatFullMonthID(ym),
      totalMbrBelanja,
      avgFrekuensi,
      mbrRepeat,
      repeatRatePct,
      growthVsPrevPct,
      growthVsLyPct,
    };
  });

  const mCount = Math.max(1, monthlyRepeatRows.length);
  const avgTotalMbr = monthlyRepeatRows.reduce((s, r) => s + r.totalMbrBelanja, 0) / mCount;
  const avgRepeatMbr = monthlyRepeatRows.reduce((s, r) => s + r.mbrRepeat, 0) / mCount;
  const avgFreqAll = monthlyRepeatRows.reduce((s, r) => s + r.avgFrekuensi, 0) / mCount;

  const monthlyRepeatAvgRow: MonthlyRepeatTrendRow = {
    ym: 'RATA-RATA',
    monthLabel: 'RATA-RATA',
    totalMbrBelanja: avgTotalMbr,
    avgFrekuensi: avgFreqAll,
    mbrRepeat: avgRepeatMbr,
    repeatRatePct: avgTotalMbr > 0 ? (avgRepeatMbr / avgTotalMbr) * 100 : 0,
    growthVsPrevPct: null,
    growthVsLyPct: null,
  };

  // Report 3C: Auto Narrative Bullets (cohortByMonth indices: 0=LY, 1=M-2, 2=M-1, 3=Curr)
  const lyMonthBucket = cohortByMonth[0];
  const m2MonthBucket = cohortByMonth[1];
  const prevMonthBucket = cohortByMonth[2];
  const currMonthBucket = cohortByMonth[3];
  const currGrandTotal = frequencyCohortRows[frequencyCohortRows.length - 1].months[3].total;
  const oneTimeShare = currGrandTotal > 0 ? (currMonthBucket['1x'].total / currGrandTotal) * 100 : 0;

  let topRepeatBucketLabel = '2x';
  let topRepeatGrowth = 0;
  (['2x', '3x', '4x', '5x', '>5x'] as FrequencyBucketKey[]).forEach((bk) => {
    const p = prevMonthBucket[bk].total;
    const c = currMonthBucket[bk].total;
    if (p > 0) {
      const g = ((c - p) / p) * 100;
      if (g > topRepeatGrowth) {
        topRepeatGrowth = g;
        topRepeatBucketLabel = bk;
      }
    }
  });

  const currRepeatObj = monthlyRepeatRows[monthlyRepeatRows.length - 1];
  const prevRepeatObj = monthlyRepeatRows[monthlyRepeatRows.length - 2];

  const frequencyNarrativeBullets: string[] = [
    oneTimeShare >= 50
      ? `Basis pelanggan masih didominasi oleh One Time Buyer (${oneTimeShare.toFixed(1)}% transaksi member berada pada frekuensi 1x belanja di ${currMonthShortLabel}).`
      : `Pelanggan repeat semakin kuat — porsi One Time Buyer kini turun menjadi ${oneTimeShare.toFixed(1)}% dari total member aktif ${currMonthShortLabel}.`,
    topRepeatGrowth > 0
      ? `Member repeat kategori 2x hingga >5x belanja menunjukkan tren positif, dengan kategori ${topRepeatBucketLabel} belanja tumbuh +${topRepeatGrowth.toFixed(1)}% dibandingkan ${formatFullMonthID(prevMonthYM)}.`
      : `Distribusi frekuensi belanja kategori 2x hingga >5x relatif stabil dibandingkan ${formatFullMonthID(prevMonthYM)}; perlu program trigger repeat order kedua.`,
    prevRepeatObj && currRepeatObj
      ? `Dari sisi loyalitas, jumlah member repeat (≥2x) ${currRepeatObj.mbrRepeat >= prevRepeatObj.mbrRepeat ? 'meningkat' : 'berubah'} dari ${prevRepeatObj.mbrRepeat.toLocaleString('id-ID')} menjadi ${currRepeatObj.mbrRepeat.toLocaleString('id-ID')} member (Repeat Rate ${currRepeatObj.repeatRatePct.toFixed(1)}%).`
      : `Repeat Rate pada ${currMonthShortLabel} tercatat ${currRepeatObj ? currRepeatObj.repeatRatePct.toFixed(1) : '0.0'}% terhadap total member bertransaksi.`,
  ];

  // Report 4: 3-Month + LY Comparison & APC
  const lyTotalMbrMom = BUCKETS.reduce((s, b) => s + lyMonthBucket[b.key].total, 0);
  const m2TotalMbrMom = BUCKETS.reduce((s, b) => s + m2MonthBucket[b.key].total, 0);
  const prevTotalMbrMom = BUCKETS.reduce((s, b) => s + prevMonthBucket[b.key].total, 0);
  const currTotalMbrMom = BUCKETS.reduce((s, b) => s + currMonthBucket[b.key].total, 0);

  const frequencyMomRows: FrequencyMomRow[] = BUCKETS.map((b) => {
    const l = lyMonthBucket[b.key];
    const m2 = m2MonthBucket[b.key];
    const p = prevMonthBucket[b.key];
    const c = currMonthBucket[b.key];
    const lyApc = l.orders > 0 ? l.spend / l.orders : 0;
    const m2Apc = m2.orders > 0 ? m2.spend / m2.orders : 0;
    const prevApc = p.orders > 0 ? p.spend / p.orders : 0;
    const currApc = c.orders > 0 ? c.spend / c.orders : 0;
    const growthPct = p.total > 0 ? ((c.total - p.total) / p.total) * 100 : null;
    const lyGrowthPct = l.total > 0 ? ((c.total - l.total) / l.total) * 100 : null;
    return {
      bucket: b.key,
      label: b.label,
      lyCount: l.total,
      lyContPct: lyTotalMbrMom > 0 ? (l.total / lyTotalMbrMom) * 100 : 0,
      lyApc,
      m2Count: m2.total,
      m2ContPct: m2TotalMbrMom > 0 ? (m2.total / m2TotalMbrMom) * 100 : 0,
      m2Apc,
      prevCount: p.total,
      prevContPct: prevTotalMbrMom > 0 ? (p.total / prevTotalMbrMom) * 100 : 0,
      prevApc,
      currCount: c.total,
      currContPct: currTotalMbrMom > 0 ? (c.total / currTotalMbrMom) * 100 : 0,
      currApc,
      growthPct,
      lyGrowthPct,
    };
  });

  const lySpendAll = BUCKETS.reduce((s, b) => s + lyMonthBucket[b.key].spend, 0);
  const lyOrdersAll = BUCKETS.reduce((s, b) => s + lyMonthBucket[b.key].orders, 0);
  const m2SpendAll = BUCKETS.reduce((s, b) => s + m2MonthBucket[b.key].spend, 0);
  const m2OrdersAll = BUCKETS.reduce((s, b) => s + m2MonthBucket[b.key].orders, 0);
  const prevSpendAll = BUCKETS.reduce((s, b) => s + prevMonthBucket[b.key].spend, 0);
  const prevOrdersAll = BUCKETS.reduce((s, b) => s + prevMonthBucket[b.key].orders, 0);
  const currSpendAll = BUCKETS.reduce((s, b) => s + currMonthBucket[b.key].spend, 0);
  const currOrdersAll = BUCKETS.reduce((s, b) => s + currMonthBucket[b.key].orders, 0);

  frequencyMomRows.push({
    bucket: 'GRAND_TOTAL',
    label: 'GRAND TOTAL',
    lyCount: lyTotalMbrMom,
    lyContPct: lyTotalMbrMom > 0 ? 100 : 0,
    lyApc: lyOrdersAll > 0 ? lySpendAll / lyOrdersAll : 0,
    m2Count: m2TotalMbrMom,
    m2ContPct: m2TotalMbrMom > 0 ? 100 : 0,
    m2Apc: m2OrdersAll > 0 ? m2SpendAll / m2OrdersAll : 0,
    prevCount: prevTotalMbrMom,
    prevContPct: prevTotalMbrMom > 0 ? 100 : 0,
    prevApc: prevOrdersAll > 0 ? prevSpendAll / prevOrdersAll : 0,
    currCount: currTotalMbrMom,
    currContPct: currTotalMbrMom > 0 ? 100 : 0,
    currApc: currOrdersAll > 0 ? currSpendAll / currOrdersAll : 0,
    growthPct:
      prevTotalMbrMom > 0 ? ((currTotalMbrMom - prevTotalMbrMom) / prevTotalMbrMom) * 100 : null,
    lyGrowthPct:
      lyTotalMbrMom > 0 ? ((currTotalMbrMom - lyTotalMbrMom) / lyTotalMbrMom) * 100 : null,
  });

  return {
    currMonthYM,
    currMonthShortLabel,
    prevMonthYM,
    prevMonthShortLabel,
    prev2MonthYM,
    prev2MonthShortLabel,
    lyMonthYM,
    lyMonthShortLabel,
    threeMonthLabels,
    cohortMonthLabels,
    contMbrRows,
    contMbrTotalRow,
    contMbrCompRows,
    contMbrCompTotalRow,
    growthOutletRows,
    growthOutletAvgRow,
    voucherQuarterLabel,
    voucherRows,
    voucherCostActual,
    voucherGrowthSpdPct,
    voucherNsActual,
    voucherCrPct,
    frequencyCohortRows,
    monthlyRepeatRows,
    monthlyRepeatAvgRow,
    frequencyNarrativeBullets,
    frequencyMomRows,
  };
}

