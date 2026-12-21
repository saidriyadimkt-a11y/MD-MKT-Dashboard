import {
  Branch,
  DailySalesPerfRecord,
  HijriCalendarEntry,
  HistoricalStoreBaseline,
  ItemTarget,
  Product,
  ResolvedHierarchy,
  SalesTarget,
  Transaction,
  TransactionItem,
} from '../types/retail';
import {
  GroupGmBudgetMap,
  ROLE_CATEGORY_GROUPS,
  TagProductRule,
  getBudgetForRoleGroup,
  resolveRoleCategoryGroup,
} from '../utils/tagProductRules';
import { readMasterTargetStore } from '../utils/masterTargetStorage';
import { resolveLineNsAndGp, computeWeightedGmPct } from '../utils/gmMetrics';
import {
  buildCanonicalDailyPerfRecords,
  deduplicateTransactions,
  resolvePerfNetSales,
} from '../utils/salesDedup';
import { SalesDetailRow, computeDetailSalesData } from '../utils/salesDetailCalc';
import { resolveMappedLyDate } from '../utils/hijriCalendar';
import {
  KkpPromoRow,
  SimulasiPromoPeriodData,
  computeKkpRowDerived,
  loadPromoPeriodData,
} from '../utils/promoMerchEngine';
import {
  MemberExecutiveTablesResult,
  computeMemberExecutiveTables,
  convertErpStoreToMemberDataset,
  loadMemberReportOverrides,
} from '../utils/memberAnalytics';
import {
  MarketplaceSalesDataset,
  hydrateMarketplaceSalesDatasetFromApi,
  readMarketplaceSalesDataset,
  resolveMarketplaceRecordCosts,
} from '../utils/marketplaceSalesEngine';
import {
  GooglePeriodData,
  loadGooglePeriodData,
  loadMetaPeriodData,
} from '../utils/digitalMarketingEngine';
import {
  CrmComparisonPeriods,
  calcCrmGrowthPct,
  resolveCrmComparisonPeriods,
} from '../utils/crmComparisonHelper';

// ==================== CONSTANTS & STORAGE KEYS ====================

export const PPT_MONTHS_ID = [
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

export const PPT_MONTHS_SHORT = [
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

const LS_BRAND_ASSETS_KEY = 'mdmkt_pptx_brand_assets_v1';
const LS_MARKETING_INPUT_PREFIX = 'mdmkt_pptx_marketing_input_v1_';
const LS_CUSTOM_INSIGHTS_PREFIX = 'mdmkt_pptx_custom_insights_v1_';

export const STANDARD_DEPARTMENTS_11 = [
  'KURMA',
  'ACCESSORIES & RELIGIOUS',
  'SNACK & BISCUIT',
  'BEVERAGES',
  'CONFECTIONERY',
  'PHARMACEUTICAL & HONEY',
  'FRUIT & VEGETABLE',
  'DAIRY, DELI & FROZEN FOOD',
  'FASHION',
  'PERSONAL CARE',
  'OTHER',
] as const;

export const KURMA_VARIANTS_11 = [
  'SUKARI',
  'AJWA',
  'DEGLET',
  'MEDJOUL',
  'MESIR',
  'KHALAS',
  'BAM',
  'LULU',
  'RUTHOB',
  'KHENAIZI',
  'OTHER',
] as const;

export const ACC_RELIGIOUS_CATEGORIES_10 = [
  'HAJJ & UMRAH ACCESSORIES',
  'SAJADAH',
  'KOPIYAH',
  'KAIN SARUNG',
  'HAJJ & UMRAH EQUIPMENT',
  'INCENSE',
  'TASBIH',
  'MUKENA',
  'ACCESSORIES',
  'OTHER',
] as const;

export const MARKETPLACE_DEPTS_7 = [
  'KURMA',
  'BEVERAGES',
  'SNACK & BISCUIT',
  'CONFECTIONERY',
  'PHARMACEUTICAL & HONEY',
  'FRUIT & VEGETABLE',
  'PROMOTION GOODS',
] as const;

export const SAME_STORE_BRANCH_LABELS = [
  'GAYUNGSARI',
  'GRESIK',
  'MALANG',
  'NYAMPLUNGAN',
  'SIDOARJO',
  'SATELIT',
] as const;

export const SPD_BRANCH_LABELS = [
  'NYAMPLUNGAN',
  'GAYUNGSARI',
  'MALANG',
  'SIDOARJO',
  'GRESIK',
  'NGAGEL',
] as const;

export const RANGE_BELANJA_KEYS = ['<100', '100-300', '300-500', '500-1 Jt', '>1 Jt'] as const;
export type RangeBelanjaKey = (typeof RANGE_BELANJA_KEYS)[number];

// ==================== USER-EDITABLE ASSETS & MANUAL MARKETING TYPES ====================

export interface PptBrandAssets {
  verticalShieldLogoDataUrl: string;
  horizontalHeaderLogoDataUrl: string;
  darkPatternBgDataUrl: string;
  lightContentBgDataUrl: string;
  preparedByText: string;
  companyName: string;
  instagramHandle: string;
}

export const DEFAULT_BRAND_ASSETS: PptBrandAssets = {
  verticalShieldLogoDataUrl: '',
  horizontalHeaderLogoDataUrl: '',
  darkPatternBgDataUrl: '',
  lightContentBgDataUrl: '',
  preparedByText: 'PREPARED BY : MD & MARKETING TEAM',
  companyName: 'Lawang Agung',
  instagramHandle: '@lawangagung.pusatkurma',
};

export interface PptInstagramMonthStat {
  monthCode: string; // '01'..'12'
  monthLabel: string;
  reach: number;
  engaged: number;
  impressions: number;
  followers: number;
}

export interface PptFollowUnfollowRow {
  monthLabel: string;
  follow: number;
  unfollow: number;
  netGrowth: number;
}

export interface PptEventItem {
  id: string;
  outlet: string;
  tanggal: string;
  eventName: string;
  struk: number;
  sales: number;
  target: number;
}

export interface PptMarketingManualInput {
  instagramMonthly: PptInstagramMonthStat[];
  instagramChartImageDataUrl: string;
  followUnfollowRows: PptFollowUnfollowRow[];
  instagramFeedImageDataUrl: string;
  events: PptEventItem[];
  targetNsEventTotal: number;
  eventPhotoDataUrls: string[];
}

// ==================== SLIDE DATA STRUCTURES ====================

export interface SalesMetricTriple {
  ns: number;
  gp: number;
  gmPct: number;
}

export interface SalesOverviewScopeRow {
  scope: 'ALL STORE' | 'SAME STORE' | 'NEW STORE';
  mtdLy2: SalesMetricTriple;
  mtdLy1: SalesMetricTriple;
  mtdLm: SalesMetricTriple;
  mtdCm: SalesMetricTriple;
  mtdTarget: SalesMetricTriple;
  grtLmNs: number | null;
  grtLmGp: number | null;
  grtLyNs: number | null;
  grtLyGp: number | null;
  achMtdNs: number | null;
  achMtdGp: number | null;
  ytdLy2: SalesMetricTriple;
  ytdLy1: SalesMetricTriple;
  ytdCy: SalesMetricTriple;
  ytdTarget: SalesMetricTriple;
  achYtdNs: number | null;
  achYtdGp: number | null;
}

export interface SameStorePeriodCol {
  label: string;
  y2024: SalesMetricTriple;
  y2025: SalesMetricTriple;
  y2026: SalesMetricTriple;
  grtLyNs: number | null;
  grtLyGp: number | null;
}

export interface SameStoreBranchPeriodCell {
  label: string;
  y2024Ns: number;
  y2025Ns: number;
  y2026Ns: number;
  grtLyNs: number | null;
}

export interface SameStoreBranchRow {
  branchName: string;
  isTotal?: boolean;
  ly2Ns: number;
  ly1Ns: number;
  lmNs: number;
  cmNs: number;
  targetNs: number;
  grtLm: number | null;
  grtLy: number | null;
  achv: number | null;
  cmGp: number;
  cmGmPct: number;
  /** Exact per-period NS & YoY growth aligned 1:1 with `sameStorePeriods` */
  periods: SameStoreBranchPeriodCell[];
}

export interface DeptPerfRow {
  name: string;
  isTotal?: boolean;
  contNs: number;
  targetNs: number;
  ly2Ns: number;
  ly1Ns: number;
  lmNs: number;
  cmNs: number;
  grtLmNs: number | null;
  grtLyNs: number | null;
  achvNs: number | null;
  ly2Gp: number;
  ly1Gp: number;
  lmGp: number;
  cmGp: number;
  targetGp: number;
  grtLmGp: number | null;
  grtLyGp: number | null;
  achvGp: number | null;
  ly2GmPct: number;
  ly1GmPct: number;
  lmGmPct: number;
  cmGmPct: number;
  targetGmPct: number;
  grtLmGmPct: number | null;
  grtLyGmPct: number | null;
  achvGmPct: number | null;
}

export interface PptActionPlanItem {
  program: string;
  pic: string;
  targetKpi: string;
  timeline: string;
}

export interface PptSectionActionPlan {
  chapterNum: 1 | 2 | 3 | 4 | 5 | 6;
  slideNumber: number;
  bannerTitle: string;
  sectionHeading: string;
  keyFindings: string[];
  conclusion: string;
  actionFocus: string;
  actionBullets: string[];
  actionItems: PptActionPlanItem[];
}

export interface RoleGmPerfRow {
  role: string;
  isTotal?: boolean;
  lmQty: number;
  cmQty: number;
  grtQty: number | null;
  ly1LmNs: number;
  ly1CmNs: number;
  ly1ContLm: number;
  ly1ContCm: number;
  lmNs: number;
  cmNs: number;
  grtNs: number | null;
  contLm: number;
  contCm: number;
  lmGmPct: number;
  cmGmPct: number;
  week1GmPct: number;
  week2GmPct: number;
  week3GmPct: number;
  week4GmPct: number;
  diffGmPp: number;
  budgetGmPct: number;
}

export interface SpdScopeSummaryRow {
  scope: 'SAME STORE' | 'NEW STORE' | 'ALL STORE';
  spdTarget: number;
  spdActual: number;
  spdAcv: number | null;
  stdTarget: number;
  stdActual: number;
  stdAcv: number | null;
  apcTarget: number;
  apcActual: number;
  apcAcv: number | null;
}

export interface SpdBranchHistoryRow {
  branchName: string;
  isTotal?: boolean;
  spdLy2: number;
  spdLy1: number;
  spdLm: number;
  spdCm: number;
  spdGrtLm: number | null;
  spdGrtLy: number | null;
  stdLy2: number;
  stdLy1: number;
  stdLm: number;
  stdCm: number;
  stdGrtLm: number | null;
  stdGrtLy: number | null;
  apcLy2: number;
  apcLy1: number;
  apcLm: number;
  apcCm: number;
  apcGrtLm: number | null;
  apcGrtLy: number | null;
}

export interface HijriRangeRow {
  label: string;
  isTotal?: boolean;
  std2024: number;
  std2025: number;
  std2026: number;
  cont2026: number;
  grt25vs24: number | null;
  grt26vs25: number | null;
}

export interface HijriOutletRangeRow {
  outlet: string;
  isTotal?: boolean;
  buckets: Record<RangeBelanjaKey, number>;
  totalStd: number;
  lyStd: number;
  grtLy: number | null;
}

export interface PromoMechanismSummaryRow {
  mechanism: string;
  isSubtotal?: boolean;
  isGrandTotal?: boolean;
  contPct: number;
  targetNs: number;
  lmNs?: number;
  actualNs: number;
  grtLm?: number | null;
  achNs: number | null;
  targetGp: number;
  actualGp: number;
  gmPct: number;
}

export interface PromoSkuDetailRow {
  sku: string;
  itemName: string;
  mechanism?: string;
  isTotal?: boolean;
  targetQty: number;
  lmQty: number;
  cmQty: number;
  achQty: number | null;
  targetNs: number;
  cmNs: number;
  achNs: number | null;
  cmGp: number;
  gmPct: number;
}

export interface PromoOutletAchRow {
  outlet: string;
  isTotal?: boolean;
  targetQty: number;
  lmQty: number;
  cmQty: number;
  achQty: number | null;
  targetNs: number;
  cmNs: number;
  achNs: number | null;
  cmGp: number;
  gmPct: number;
}

export interface MarketplaceOverviewRow {
  label: string;
  isTotal?: boolean;
  mtdLy2Ns: number;
  mtdLy1Ns: number;
  mtdLmNs: number;
  mtdNs: number;
  mtdTargetNs: number;
  mtdAchNs: number | null;
  mtdLy2Gp: number;
  mtdLy1Gp: number;
  mtdGp: number;
  mtdTargetGp: number;
  mtdAchGp: number | null;
  mtdLy2GmPct: number;
  mtdLy1GmPct: number;
  mtdGmPct: number;
  mtdTargetGmPct: number;
  ytdLy2Ns: number;
  ytdLy1Ns: number;
  ytdNs: number;
  ytdTargetNs: number;
  ytdAchNs: number | null;
  ytdLy2Gp: number;
  ytdLy1Gp: number;
  ytdGp: number;
  ytdTargetGp: number;
  ytdAchGp: number | null;
  ytdLy2GmPct: number;
  ytdLy1GmPct: number;
  ytdGmPct: number;
  ytdTargetGmPct: number;
  mtdTotalFees: number;
  mtdNetSettlement: number;
  mtdFeeRatioPct: number;
  ytdTotalFees: number;
  ytdNetSettlement: number;
  ytdFeeRatioPct: number;
  mtdOrders: number;
  mtdVisitors: number;
  mtdConvRatePct: number;
  grtLmMtdNs: number | null;
  grtLyMtdNs: number | null;
}

export interface MarketplaceQuarterRow {
  channel: string;
  channelId?: 'shopee' | 'tokopedia' | 'tiktok';
  isTotal?: boolean;
  q1Ns: number;
  q2Ns: number;
  q3Ns: number;
  cmNs: number;
  ly1YtdNs: number;
  ytdNs: number;
  ytdGp: number;
  ytdGmPct: number;
  ytdTotalFees: number;
  ytdNetSettlement: number;
  feeRatioPct: number;
  cmOrders: number;
  contPct: number;
  grtLyYtd: number | null;
}

export interface MarketplaceToolsSummary {
  totalCmSales: number;
  shopeeTotal: number;
  shopeeAds: number;
  shopeeLive: number;
  shopeeVideoAff: number;
  shopeeOrganic: number;
  tokopediaTotal: number;
  tokopediaAds: number;
  tokopediaLive: number;
  tokopediaOrganic: number;
  tiktokTotal: number;
  tiktokAds: number;
  tiktokLive: number;
  tiktokVideoAff: number;
  tiktokOrganic: number;
  adminFee: number;
  shippingFee: number;
  promoFee: number;
  adsFee: number;
  otherFee: number;
  totalFees: number;
  netSettlement: number;
  feeRatioPct: number;
}

export interface MarketplaceLiveRow {
  channel: string;
  isTotal?: boolean;
  q2Sales: number;
  q2Live: number;
  q3Sales: number;
  q3Live: number;
  cmSales: number;
  cmLive: number;
  cmVideo: number;
  cmAffiliate: number;
  target40AchPct: number;
}

export interface PptGooglePeriodTotals {
  searchMobile: number;
  searchDesktop: number;
  searchViews: number;
  mapsMobile: number;
  mapsDesktop: number;
  mapsViews: number;
  totalViews: number;
  directionRequests: number;
  callClicks: number;
  websiteClicks: number;
  totalActions: number;
  searchAdsImpr: number;
  searchAdsClicks: number;
  searchAdsCtrPct: number;
  searchAdsSpend: number;
  searchAdsAvgCpc: number;
}

export interface PptGoogleOutletRow {
  outletName: string;
  isTotal?: boolean;
  lyViews: number;
  m2Views: number;
  m1Views: number;
  currViews: number;
  viewsMomPct: number | null;
  viewsLyPct: number | null;
  lyRute: number;
  m2Rute: number;
  m1Rute: number;
  currRute: number;
  ruteMomPct: number | null;
  ruteLyPct: number | null;
  currSearchViews: number;
  currMapsViews: number;
  currCalls: number;
  currWebClicks: number;
}

export interface PptGoogleDigitalMarketingData {
  hasData: boolean;
  periods: CrmComparisonPeriods;
  ly: PptGooglePeriodTotals;
  m2: PptGooglePeriodTotals;
  m1: PptGooglePeriodTotals;
  curr: PptGooglePeriodTotals;
  outlets: PptGoogleOutletRow[];
  topOutletByRute: PptGoogleOutletRow | null;
  topOutletByViews: PptGoogleOutletRow | null;
  weakestOutletByRute: PptGoogleOutletRow | null;
}

export interface MarketplaceDeptRow {
  dept: string;
  isTotal?: boolean;
  contPct: number;
  lmNs: number;
  cmNs: number;
  grtLm: number | null;
  ytdNs: number;
  cmGp: number;
  cmGmPct: number;
}

export interface ShopeeAdsMonthRow {
  label: string;
  isSubtotal?: boolean;
  isGrandTotal?: boolean;
  views: number;
  clicks: number;
  ctrPct: number;
  orders: number;
  convOrderPct: number;
  adsSales: number;
  totalSales: number;
  contPct: number;
  adsCost: number;
  crPct: number;
}

export interface SlideMetadataItem {
  slideNumber: number;
  chapter: string;
  title: string;
  hasInsightBox: boolean;
  sourceType: 'cover-divider' | 'auto-db' | 'hybrid' | 'manual-visual';
  status: 'ready' | 'partial' | 'needs-input';
  summaryHint: string;
}

export interface PptMonthlyReportData {
  year: number;
  month: number; // 1..12
  periodKey: string; // YYYY-MM
  periodLabel: string; // e.g. "November 2026"
  periodLabelUpper: string; // "NOVEMBER 2026"
  lmLabel: string;
  ly1Year: number;
  ly2Year: number;
  generatedAtISO: string;

  // Section 1: Sales Performance (Slides 4-9)
  salesOverview: SalesOverviewScopeRow[];
  sameStorePeriods: SameStorePeriodCol[];
  sameStoreBranches: SameStoreBranchRow[];
  departmentRows: DeptPerfRow[];
  kurmaRows: DeptPerfRow[];
  accReligiousRows: DeptPerfRow[];
  roleGmRows: RoleGmPerfRow[];

  // Section 2: SPD, STD & APC (Slides 11-12)
  spdSummary: SpdScopeSummaryRow[];
  spdBranches: SpdBranchHistoryRow[];
  hijriRangeSummary: HijriRangeRow[];
  hijriOutletRanges: HijriOutletRangeRow[];

  // Section 3: Promo Performance (Slides 14-19)
  promoSummary: PromoMechanismSummaryRow[];
  storeCompItem: PromoSkuDetailRow[];
  storeCompOutlets: PromoOutletAchRow[];
  trafficGenRows: PromoSkuDetailRow[];
  productFocusRows: PromoSkuDetailRow[];
  productHeroRows: PromoSkuDetailRow[];
  potonganHargaSummary: PromoMechanismSummaryRow[];
  bundlingRows: PromoSkuDetailRow[];
  pushApcRows: PromoSkuDetailRow[];

  // Section 4: Member Optimalization (Slides 21-24)
  memberTables: MemberExecutiveTablesResult;

  // Section 5: Marketplace (Slides 26-31)
  mpOverview: MarketplaceOverviewRow[];
  mpChannelQuarters: MarketplaceQuarterRow[];
  mpDeptRows: MarketplaceDeptRow[];
  shopeeAdsRows: ShopeeAdsMonthRow[];
  mpToolsSummary: MarketplaceToolsSummary;
  mpLiveRows: MarketplaceLiveRow[];

  // Section 6: Digital Marketing (Slides 32-36)
  marketingInput: PptMarketingManualInput;
  googleDigitalMarketing: PptGoogleDigitalMarketingData;

  // Auto-Generated Analisa & Action Plan per Divider (All 6 Dividers)
  actionPlans: Record<1 | 2 | 3 | 4 | 5 | 6, PptSectionActionPlan>;

  // Insights & Slide Checklist (37 Slides: Official Format + Google Digital Marketing + Action Plan per Divider)
  autoInsights: Record<number, string>;
  slidesMeta: SlideMetadataItem[];
}

// ==================== STORAGE HELPERS ====================

export function loadPptBrandAssets(): PptBrandAssets {
  try {
    const raw = localStorage.getItem(LS_BRAND_ASSETS_KEY);
    if (!raw) return { ...DEFAULT_BRAND_ASSETS };
    const parsed = JSON.parse(raw) as Partial<PptBrandAssets>;
    return { ...DEFAULT_BRAND_ASSETS, ...parsed };
  } catch {
    return { ...DEFAULT_BRAND_ASSETS };
  }
}

export function savePptBrandAssets(assets: PptBrandAssets): void {
  try {
    localStorage.setItem(LS_BRAND_ASSETS_KEY, JSON.stringify(assets));
  } catch {
    // ignore storage quota errors gracefully
  }
}

export function buildDefaultMarketingInput(year: number, month: number): PptMarketingManualInput {
  const instagramMonthly: PptInstagramMonthStat[] = [];
  for (let m = 1; m <= month; m++) {
    instagramMonthly.push({
      monthCode: String(m).padStart(2, '0'),
      monthLabel: PPT_MONTHS_SHORT[m - 1],
      reach: 0,
      engaged: 0,
      impressions: 0,
      followers: 0,
    });
  }

  const followUnfollowRows: PptFollowUnfollowRow[] = [];
  for (let offset = 2; offset >= 0; offset--) {
    const dt = new Date(Date.UTC(year, month - 1 - offset, 1));
    const mIdx = dt.getUTCMonth();
    const yShort = String(dt.getUTCFullYear()).slice(-2);
    followUnfollowRows.push({
      monthLabel: `${PPT_MONTHS_SHORT[mIdx]} ${yShort}`,
      follow: 0,
      unfollow: 0,
      netGrowth: 0,
    });
  }

  return {
    instagramMonthly,
    instagramChartImageDataUrl: '',
    followUnfollowRows,
    instagramFeedImageDataUrl: '',
    events: [
      {
        id: 'evt-1',
        outlet: 'GAYUNGSARI',
        tanggal: `${String(year)}-${String(month).padStart(2, '0')}-08`,
        eventName: 'Manasik Haji & Umroh Travel Mitra',
        struk: 0,
        sales: 0,
        target: 0,
      },
    ],
    targetNsEventTotal: 0,
    eventPhotoDataUrls: [],
  };
}

export function loadPptMarketingInput(year: number, month: number): PptMarketingManualInput {
  const periodKey = `${year}-${String(month).padStart(2, '0')}`;
  try {
    const raw = localStorage.getItem(`${LS_MARKETING_INPUT_PREFIX}${periodKey}`);
    if (!raw) return buildDefaultMarketingInput(year, month);
    const parsed = JSON.parse(raw) as Partial<PptMarketingManualInput>;
    const def = buildDefaultMarketingInput(year, month);
    return {
      instagramMonthly:
        Array.isArray(parsed.instagramMonthly) && parsed.instagramMonthly.length > 0
          ? parsed.instagramMonthly
          : def.instagramMonthly,
      instagramChartImageDataUrl: parsed.instagramChartImageDataUrl || '',
      followUnfollowRows:
        Array.isArray(parsed.followUnfollowRows) && parsed.followUnfollowRows.length > 0
          ? parsed.followUnfollowRows
          : def.followUnfollowRows,
      instagramFeedImageDataUrl: parsed.instagramFeedImageDataUrl || '',
      events: Array.isArray(parsed.events) ? parsed.events : def.events,
      targetNsEventTotal: Number(parsed.targetNsEventTotal) || 0,
      eventPhotoDataUrls: Array.isArray(parsed.eventPhotoDataUrls) ? parsed.eventPhotoDataUrls : [],
    };
  } catch {
    return buildDefaultMarketingInput(year, month);
  }
}

export function savePptMarketingInput(
  year: number,
  month: number,
  input: PptMarketingManualInput
): void {
  const periodKey = `${year}-${String(month).padStart(2, '0')}`;
  try {
    localStorage.setItem(`${LS_MARKETING_INPUT_PREFIX}${periodKey}`, JSON.stringify(input));
  } catch {
    // ignore quota errors
  }
}

export function loadPptCustomInsights(periodKey: string): Record<number, string> {
  try {
    const raw = localStorage.getItem(`${LS_CUSTOM_INSIGHTS_PREFIX}${periodKey}`);
    if (!raw) return {};
    return JSON.parse(raw) as Record<number, string>;
  } catch {
    return {};
  }
}

export function savePptCustomInsights(periodKey: string, insights: Record<number, string>): void {
  try {
    localStorage.setItem(`${LS_CUSTOM_INSIGHTS_PREFIX}${periodKey}`, JSON.stringify(insights));
  } catch {
    // ignore
  }
}

// ==================== INTERNAL MATH & MAPPING HELPERS ====================

const safeDivPct = (num: number, den: number): number | null => {
  if (!Number.isFinite(den) || Math.abs(den) < 1e-6) return null;
  return (num / den) * 100;
};

const safeGrowthPct = (curr: number, prev: number): number | null => {
  if (!Number.isFinite(prev) || Math.abs(prev) < 1e-6) return null;
  return ((curr - prev) / Math.abs(prev)) * 100;
};

const makeTriple = (ns: number, gp: number): SalesMetricTriple => ({
  ns,
  gp,
  gmPct: computeWeightedGmPct(gp, ns),
});

const fmtJt = (val: number): string => {
  const jt = val / 1_000_000;
  return `Rp ${jt.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} Jt`;
};

const fmtPctTxt = (val: number | null, signed = false): string => {
  if (val === null || !Number.isFinite(val)) return '-';
  const sign = signed && val > 0 ? '+' : '';
  return `${sign}${val.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`;
};

function mapDepartmentBucket(deptRaw: string, subdeptRaw: string, catRaw: string): string {
  const hay = `${deptRaw} ${subdeptRaw} ${catRaw}`.toUpperCase();
  if (hay.includes('KURMA') || hay.includes('DATES')) return 'KURMA';
  if (
    hay.includes('ACCESSOR') ||
    hay.includes('RELIGIOUS') ||
    hay.includes('HAJJ') ||
    hay.includes('UMRAH') ||
    hay.includes('SAJADAH') ||
    hay.includes('TASBIH') ||
    hay.includes('KOPIYAH') ||
    hay.includes('SARUNG') ||
    hay.includes('MUKENA') ||
    hay.includes('INCENSE')
  ) {
    return 'ACCESSORIES & RELIGIOUS';
  }
  if (hay.includes('SNACK') || hay.includes('BISCUIT') || hay.includes('KACANG') || hay.includes('CHIPS')) {
    return 'SNACK & BISCUIT';
  }
  if (hay.includes('BEVERAGE') || hay.includes('MINUMAN') || hay.includes('ZAM') || hay.includes('DRINK') || hay.includes('COFFEE') || hay.includes('TEA')) {
    return 'BEVERAGES';
  }
  if (hay.includes('CONFECTION') || hay.includes('CHOCOL') || hay.includes('CANDY') || hay.includes('COKLAT')) {
    return 'CONFECTIONERY';
  }
  if (hay.includes('PHARMA') || hay.includes('HONEY') || hay.includes('MADU') || hay.includes('HERBAL') || hay.includes('ZAITUN') || hay.includes('HABBAT')) {
    return 'PHARMACEUTICAL & HONEY';
  }
  if (hay.includes('FRUIT') || hay.includes('VEGETABLE') || hay.includes('BUAH') || hay.includes('KISMIS') || hay.includes('TIN')) {
    return 'FRUIT & VEGETABLE';
  }
  if (hay.includes('DAIRY') || hay.includes('DELI') || hay.includes('FROZEN') || hay.includes('MILK') || hay.includes('SUSU')) {
    return 'DAIRY, DELI & FROZEN FOOD';
  }
  if (hay.includes('FASHION') || hay.includes('BAJU') || hay.includes('GAMIS') || hay.includes('KOKO') || hay.includes('HIJAB')) {
    return 'FASHION';
  }
  if (hay.includes('PERSONAL CARE') || hay.includes('COSMETIC') || hay.includes('PARFUM') || hay.includes('SABUN') || hay.includes('FRAGRANCE')) {
    return 'PERSONAL CARE';
  }
  return 'OTHER';
}

function mapKurmaVariant(nameRaw: string, catRaw: string, subcatRaw: string): string | null {
  const hay = `${nameRaw} ${catRaw} ${subcatRaw}`.toUpperCase();
  if (
    !hay.includes('KURMA') &&
    !hay.includes('KRM') &&
    !hay.includes('SUKARI') &&
    !hay.includes('AJWA') &&
    !hay.includes('DEGLET') &&
    !hay.includes('MEDJOUL') &&
    !hay.includes('MEDJOOL') &&
    !hay.includes('KHALAS') &&
    !hay.includes('RUTHOB') &&
    !hay.includes('KHENAIZI') &&
    !hay.includes('DATE')
  ) {
    return null;
  }
  if (hay.includes('SUKARI') || hay.includes('SUKKARI')) return 'SUKARI';
  if (hay.includes('AJWA')) return 'AJWA';
  if (hay.includes('DEGLET') || hay.includes('TUNIS')) return 'DEGLET';
  if (hay.includes('MEDJOUL') || hay.includes('MEDJOOL') || hay.includes('PALEST')) return 'MEDJOUL';
  if (hay.includes('MESIR') || hay.includes('MSR') || hay.includes('EGYPT') || hay.includes('GOLDEN VAL')) return 'MESIR';
  if (hay.includes('KHALAS')) return 'KHALAS';
  if (hay.includes('BAM') || hay.includes('MAZAFATI') || hay.includes('ANGGUR')) return 'BAM';
  if (hay.includes('LULU')) return 'LULU';
  if (hay.includes('RUTHOB') || hay.includes('RUTOB')) return 'RUTHOB';
  if (hay.includes('KHENAIZI') || hay.includes('KHALAS')) return 'KHENAIZI';
  return 'OTHER';
}

function mapAccReligiousCategory(nameRaw: string, deptRaw: string, subdeptRaw: string, catRaw: string): string | null {
  const hay = `${nameRaw} ${deptRaw} ${subdeptRaw} ${catRaw}`.toUpperCase();
  const isAccDept = mapDepartmentBucket(deptRaw, subdeptRaw, catRaw) === 'ACCESSORIES & RELIGIOUS';
  if (!isAccDept) return null;
  if (hay.includes('SAJADAH') || hay.includes('SEJADAH')) return 'SAJADAH';
  if (hay.includes('KOPIYAH') || hay.includes('PECI') || hay.includes('SONGKOK')) return 'KOPIYAH';
  if (hay.includes('SARUNG')) return 'KAIN SARUNG';
  if (hay.includes('TASBIH')) return 'TASBIH';
  if (hay.includes('MUKENA') || hay.includes('MUKENAH')) return 'MUKENA';
  if (hay.includes('INCENSE') || hay.includes('BUKHUR') || hay.includes('DUPA') || hay.includes('BAKHUR')) return 'INCENSE';
  if (hay.includes('EQUIPMENT') || hay.includes('IHRAM') || hay.includes('PERLENGKAPAN')) return 'HAJJ & UMRAH EQUIPMENT';
  if (hay.includes('HAJJ') || hay.includes('UMRAH') || hay.includes('HAJI')) return 'HAJJ & UMRAH ACCESSORIES';
  if (hay.includes('ACCESSOR') || hay.includes('AKSESORIS')) return 'ACCESSORIES';
  return 'OTHER';
}

function mapBranchDisplayName(branch: Branch): string {
  const hay = `${branch.name} ${branch.code}`.toUpperCase();
  if (hay.includes('GAYUNG') || hay.includes('GYS') || hay.includes('JEMURSARI') || hay.includes('JMR')) return 'GAYUNGSARI';
  if (hay.includes('GRESIK') || hay.includes('GRS')) return 'GRESIK';
  if (hay.includes('MALANG') || hay.includes('MLG')) return 'MALANG';
  if (hay.includes('NYAMPLUNG') || hay.includes('NYP') || hay.includes('KEMANG') || hay.includes('KMG')) return 'NYAMPLUNGAN';
  if (hay.includes('SIDOARJO') || hay.includes('SDA') || hay.includes('DAGO') || hay.includes('DGO')) return 'SIDOARJO';
  if (hay.includes('SATELIT') || hay.includes('STL')) return 'SATELIT';
  if (hay.includes('NGAGEL') || hay.includes('NGL')) return 'NGAGEL';
  return branch.name.replace(/^OUTLET\s+/i, '').trim().toUpperCase();
}

function getRangeBelanjaBucket(totalRp: number): RangeBelanjaKey {
  if (totalRp < 100_000) return '<100';
  if (totalRp < 300_000) return '100-300';
  if (totalRp < 500_000) return '300-500';
  if (totalRp < 1_000_000) return '500-1 Jt';
  return '>1 Jt';
}

function mapPromoMechanismBucket(mekRaw: string): string {
  const m = (mekRaw || '').toUpperCase();
  if (m.includes('COMP') || m.includes('ZAM')) return 'Store Comp.';
  if (m.includes('TRAFFIC') || m.includes('GEN')) return 'Traffic Gen.';
  if (m.includes('FOCUS')) return 'Product Focus';
  if (m.includes('HERO')) return 'Product Hero';
  if (m.includes('APC') || m.includes('PUSH')) return 'Push APC';
  if (m.includes('FLUSH') || m.includes('BUNDL') || m.includes('POTONG')) return 'Flush Out';
  return 'Product Focus';
}

// ==================== MAIN COLLECTOR FUNCTION ====================

export interface BuildPptReportParams {
  year: number;
  month: number; // 1..12
  branches: Branch[];
  products: Product[];
  transactions: Transaction[];
  dailyPerfRecords: DailySalesPerfRecord[];
  salesTargets: SalesTarget[];
  itemTargets?: ItemTarget[];
  histBaselines: HistoricalStoreBaseline[];
  loadedTxFromDateISO?: string;
  resolveItemHierarchy: (
    itemCode: string,
    productName?: string,
    fallbackSellPrice?: number,
    txItemHint?: Partial<TransactionItem>,
    dateISO?: string
  ) => ResolvedHierarchy;
  hijriCalendarMap?: Map<string, HijriCalendarEntry>;
  tagRules: TagProductRule[];
  groupBudgets: GroupGmBudgetMap;
  marketingInput: PptMarketingManualInput;
}

export async function buildPptMonthlyReportData(
  params: BuildPptReportParams
): Promise<PptMonthlyReportData> {
  const {
    year,
    month,
    branches,
    products,
    transactions,
    dailyPerfRecords,
    salesTargets,
    itemTargets = [],
    loadedTxFromDateISO,
    resolveItemHierarchy,
    hijriCalendarMap,
    tagRules,
    groupBudgets,
    marketingInput,
  } = params;

  const periodKey = `${year}-${String(month).padStart(2, '0')}`;
  const periodLabel = `${PPT_MONTHS_ID[month - 1]} ${year}`;
  const periodLabelUpper = periodLabel.toUpperCase();
  const ly1Year = year - 1;
  const ly2Year = year - 2;
  const lmDate = new Date(Date.UTC(year, month - 2, 1));
  const lmYear = lmDate.getUTCFullYear();
  const lmMonth = lmDate.getUTCMonth() + 1;
  const lmPeriodKey = `${lmYear}-${String(lmMonth).padStart(2, '0')}`;
  const lmLabel = `${PPT_MONTHS_SHORT[lmMonth - 1]} ${String(lmYear).slice(-2)}`;
  const ly1PeriodKey = `${ly1Year}-${String(month).padStart(2, '0')}`;
  const ly2PeriodKey = `${ly2Year}-${String(month).padStart(2, '0')}`;
  const ly1LmDate = new Date(Date.UTC(ly1Year, month - 2, 1));
  const ly1LmPeriodKey = `${ly1LmDate.getUTCFullYear()}-${String(ly1LmDate.getUTCMonth() + 1).padStart(2, '0')}`;
  const monthCode = String(month).padStart(2, '0');
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
  const endDateISO = `${periodKey}-${String(daysInMonth).padStart(2, '0')}`;

  // Hydrate async sub-datasets (Promo, Marketplace, Meta IG, Google GMB & Search 4-periode)
  const crmCompPeriods = resolveCrmComparisonPeriods(year, month);
  const [
    promoPeriodData,
    mpDatasetRaw,
    metaPeriodData,
    googleCurrRaw,
    googleM1Raw,
    googleM2Raw,
    googleLyRaw,
  ] = await Promise.all([
    loadPromoPeriodData(periodKey).catch(() => null),
    hydrateMarketplaceSalesDatasetFromApi().catch(() => readMarketplaceSalesDataset()),
    loadMetaPeriodData(periodKey).catch(() => null),
    loadGooglePeriodData(crmCompPeriods.currKey).catch(() => null),
    loadGooglePeriodData(crmCompPeriods.m1Key).catch(() => null),
    loadGooglePeriodData(crmCompPeriods.m2Key).catch(() => null),
    loadGooglePeriodData(crmCompPeriods.lyKey).catch(() => null),
  ]);
  const mpDataset: MarketplaceSalesDataset = mpDatasetRaw ?? readMarketplaceSalesDataset();

  // Retail store branches only (exclude Warehouse) — synced strictly with Report Sales Perform
  const storeBranches = branches.filter((b) => b.category !== 'Warehouse');
  const branchById = new Map<string, Branch>();
  const sameStoreIds = new Set<string>();
  const newStoreIds = new Set<string>();
  storeBranches.forEach((b) => {
    branchById.set(b.id, b);
    if (b.storeType === 'New Store') newStoreIds.add(b.id);
    else sameStoreIds.add(b.id);
  });
  const sameStoreBranchesList = storeBranches.filter((b) => sameStoreIds.has(b.id));

  // Master Target Store (for exact monthly & YTD NS/GP/STD/SPD/APC targets — identical to Report Sales Perform)
  const storeTargetData = readMasterTargetStore('store');
  const yearTargetObj = storeTargetData.years?.[String(year)];
  const salesTargetByBranch = new Map<string, SalesTarget>();
  salesTargets.forEach((st) => salesTargetByBranch.set(st.branchId, st));

  const getBranchMonthTarget = (branchId: string, mc: string): { ns: number; gp: number; struk: number; hk: number } => {
    const mNum = Number(mc) || month;
    const mDays = new Date(Date.UTC(year, mNum, 0)).getUTCDate();
    const cell = yearTargetObj?.branches?.[branchId]?.[mc];
    if (cell && (cell.ns > 0 || cell.gp > 0 || cell.struk > 0)) {
      return {
        ns: cell.ns || 0,
        gp: cell.gp || 0,
        struk: cell.struk || 0,
        hk: cell.hk || mDays,
      };
    }
    const st = salesTargetByBranch.get(branchId);
    const mt = st?.monthlyTargets?.[`${year}-${mc}`];
    if (mt && (mt.targetNs > 0 || mt.targetGp > 0)) {
      return {
        ns: mt.targetNs,
        gp: mt.targetGp,
        struk: (st?.dailyStdTarget || 0) * mDays,
        hk: mDays,
      };
    }
    if (st) {
      const ns = (st.dailySpdTarget || 0) * mDays;
      return {
        ns,
        gp: ns * 0.28,
        struk: (st.dailyStdTarget || 0) * mDays,
        hk: mDays,
      };
    }
    return { ns: 0, gp: 0, struk: 0, hk: mDays };
  };

  // ==================== CANONICAL AUTHORITATIVE LEDGER (IDENTICAL TO REPORT SALES PERFORM & DAILY SALES) ====================
  const dedupedTxs = deduplicateTransactions(transactions);
  const canonicalPerfs = buildCanonicalDailyPerfRecords(dailyPerfRecords, dedupedTxs, {
    loadedTxFromDateISO,
  });

  interface PerfAgg {
    ns: number;
    gp: number;
    std: number;
    days: Set<string>;
  }
  const newPerfAgg = (): PerfAgg => ({ ns: 0, gp: 0, std: 0, days: new Set() });

  // Key: `${branchId}|${YYYY-MM}`
  const perfByBranchMonth = new Map<string, PerfAgg>();
  const addPerfToMap = (branchId: string, dateISO: string, ns: number, gp: number, std: number) => {
    const ym = dateISO.slice(0, 7);
    const k = `${branchId}|${ym}`;
    let agg = perfByBranchMonth.get(k);
    if (!agg) {
      agg = newPerfAgg();
      perfByBranchMonth.set(k, agg);
    }
    agg.ns += ns;
    agg.gp += gp;
    agg.std += std;
    if (ns > 0 || std > 0) agg.days.add(dateISO);
  };

  if (canonicalPerfs.length > 0) {
    for (let i = 0; i < canonicalPerfs.length; i++) {
      const rec = canonicalPerfs[i];
      if (!branchById.has(rec.branchId)) continue;
      const ns = resolvePerfNetSales(rec);
      const gp =
        typeof rec.grossProfitActual === 'number' && Number.isFinite(rec.grossProfitActual)
          ? rec.grossProfitActual
          : ns * 0.28;
      const std = Number.isFinite(rec.stdActual) ? rec.stdActual : 0;
      addPerfToMap(rec.branchId, rec.dateISO, ns, gp, std);
    }
  } else {
    for (let i = 0; i < dedupedTxs.length; i++) {
      const tx = dedupedTxs[i];
      if (tx.status === 'Retur' || !branchById.has(tx.branchId)) continue;
      let txNs = 0;
      let txGp = 0;
      for (let j = 0; j < tx.items.length; j++) {
        const it = tx.items[j];
        const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, tx.dateISO);
        const line = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), tx.dateISO);
        txNs += line.ns;
        txGp += line.gp;
      }
      addPerfToMap(tx.branchId, tx.dateISO, txNs || tx.totalDpp || tx.totalAmount / 1.11, txGp, 1);
    }
  }

  const sumScopeForMonths = (scope: 'ALL' | 'SAME' | 'NEW', yms: string[]): { ns: number; gp: number; std: number; hk: number } => {
    let ns = 0;
    let gp = 0;
    let std = 0;
    let hk = 0;
    for (let i = 0; i < storeBranches.length; i++) {
      const b = storeBranches[i];
      if (scope === 'SAME' && !sameStoreIds.has(b.id)) continue;
      if (scope === 'NEW' && !newStoreIds.has(b.id)) continue;
      for (let m = 0; m < yms.length; m++) {
        const agg = perfByBranchMonth.get(`${b.id}|${yms[m]}`);
        if (agg) {
          ns += agg.ns;
          gp += agg.gp;
          std += agg.std;
          hk += agg.days.size;
        }
      }
    }
    return { ns, gp, std, hk };
  };

  const sumScopeTargetForMonths = (scope: 'ALL' | 'SAME' | 'NEW', monthCodes: string[]): { ns: number; gp: number; struk: number; hk: number } => {
    let ns = 0;
    let gp = 0;
    let struk = 0;
    let hk = 0;
    for (let i = 0; i < storeBranches.length; i++) {
      const b = storeBranches[i];
      if (scope === 'SAME' && !sameStoreIds.has(b.id)) continue;
      if (scope === 'NEW' && !newStoreIds.has(b.id)) continue;
      for (let m = 0; m < monthCodes.length; m++) {
        const t = getBranchMonthTarget(b.id, monthCodes[m]);
        ns += t.ns;
        gp += t.gp;
        struk += t.struk;
        hk += t.hk;
      }
    }
    return { ns, gp, struk, hk };
  };

  const ytdMonthCodes = Array.from({ length: month }, (_, idx) => String(idx + 1).padStart(2, '0'));
  const ytdYmsCy = ytdMonthCodes.map((mc) => `${year}-${mc}`);
  const ytdYmsLy1 = ytdMonthCodes.map((mc) => `${ly1Year}-${mc}`);
  const ytdYmsLy2 = ytdMonthCodes.map((mc) => `${ly2Year}-${mc}`);

  // ==================== SLIDE 3: SALES OVERVIEW MTD & YTD (SYNCED WITH REPORT SALES PERFORM) ====================
  const buildOverviewRow = (scopeLabel: 'ALL STORE' | 'SAME STORE' | 'NEW STORE'): SalesOverviewScopeRow => {
    const key = scopeLabel === 'ALL STORE' ? 'ALL' : scopeLabel === 'SAME STORE' ? 'SAME' : 'NEW';
    const mLy2 = sumScopeForMonths(key, [ly2PeriodKey]);
    const mLy1 = sumScopeForMonths(key, [ly1PeriodKey]);
    const mLm = sumScopeForMonths(key, [lmPeriodKey]);
    const mCm = sumScopeForMonths(key, [periodKey]);
    const mTgt = sumScopeTargetForMonths(key, [monthCode]);

    const yLy2 = sumScopeForMonths(key, ytdYmsLy2);
    const yLy1 = sumScopeForMonths(key, ytdYmsLy1);
    const yCy = sumScopeForMonths(key, ytdYmsCy);
    const yTgt = sumScopeTargetForMonths(key, ytdMonthCodes);

    return {
      scope: scopeLabel,
      mtdLy2: makeTriple(mLy2.ns, mLy2.gp),
      mtdLy1: makeTriple(mLy1.ns, mLy1.gp),
      mtdLm: makeTriple(mLm.ns, mLm.gp),
      mtdCm: makeTriple(mCm.ns, mCm.gp),
      mtdTarget: makeTriple(mTgt.ns, mTgt.gp),
      grtLmNs: safeGrowthPct(mCm.ns, mLm.ns),
      grtLmGp: safeGrowthPct(mCm.gp, mLm.gp),
      grtLyNs: safeGrowthPct(mCm.ns, mLy1.ns),
      grtLyGp: safeGrowthPct(mCm.gp, mLy1.gp),
      achMtdNs: safeDivPct(mCm.ns, mTgt.ns),
      achMtdGp: safeDivPct(mCm.gp, mTgt.gp),
      ytdLy2: makeTriple(yLy2.ns, yLy2.gp),
      ytdLy1: makeTriple(yLy1.ns, yLy1.gp),
      ytdCy: makeTriple(yCy.ns, yCy.gp),
      ytdTarget: makeTriple(yTgt.ns, yTgt.gp),
      achYtdNs: safeDivPct(yCy.ns, yTgt.ns),
      achYtdGp: safeDivPct(yCy.gp, yTgt.gp),
    };
  };

  const salesOverview: SalesOverviewScopeRow[] = [
    buildOverviewRow('ALL STORE'),
    buildOverviewRow('SAME STORE'),
    buildOverviewRow('NEW STORE'),
  ];

  // ==================== SLIDE 4: GROWTH EXIST STORE — DYNAMIC QUARTERS & MONTHS ====================
  // Example Nov 2026 -> Q1, Q2, Q3, Okt 26, Nov 26, TOTAL
  // Example Sep 2026 -> Q1, Q2, Q3, Sept 26, TOTAL
  const GROWTH_MONTH_LABELS_ID = [
    'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun',
    'Jul', 'Agu', 'Sept', 'Okt', 'Nov', 'Des',
  ] as const;
  const yyShort = String(year).slice(-2);
  const completedQuarters = Math.floor(month / 3); // 0..4
  const periodDefs: Array<{ label: string; mcs: string[] }> = [];
  for (let q = 1; q <= completedQuarters; q++) {
    const m1 = String((q - 1) * 3 + 1).padStart(2, '0');
    const m2 = String((q - 1) * 3 + 2).padStart(2, '0');
    const m3 = String((q - 1) * 3 + 3).padStart(2, '0');
    periodDefs.push({ label: `Q${q}`, mcs: [m1, m2, m3] });
  }
  if (month % 3 === 0) {
    // End of quarter (Mar, Jun, Sept, Des): include the report month right after its quarter
    periodDefs.push({
      label: `${GROWTH_MONTH_LABELS_ID[month - 1]} ${yyShort}`,
      mcs: [monthCode],
    });
  } else {
    // Mid-quarter (e.g. Nov -> Okt 26, Nov 26)
    const startMonthInQuarter = completedQuarters * 3 + 1;
    for (let m = startMonthInQuarter; m <= month; m++) {
      periodDefs.push({
        label: `${GROWTH_MONTH_LABELS_ID[m - 1]} ${yyShort}`,
        mcs: [String(m).padStart(2, '0')],
      });
    }
  }
  periodDefs.push({ label: 'TOTAL', mcs: ytdMonthCodes });

  const sameStorePeriods: SameStorePeriodCol[] = periodDefs.map((pd) => {
    const r24 = sumScopeForMonths('SAME', pd.mcs.map((mc) => `${ly2Year}-${mc}`));
    const r25 = sumScopeForMonths('SAME', pd.mcs.map((mc) => `${ly1Year}-${mc}`));
    const r26 = sumScopeForMonths('SAME', pd.mcs.map((mc) => `${year}-${mc}`));
    return {
      label: pd.label,
      y2024: makeTriple(r24.ns, r24.gp),
      y2025: makeTriple(r25.ns, r25.gp),
      y2026: makeTriple(r26.ns, r26.gp),
      grtLyNs: safeGrowthPct(r26.ns, r25.ns),
      grtLyGp: safeGrowthPct(r26.gp, r25.gp),
    };
  });

  // Group branches by exact clean branch display name (strictly from real Master Branches)
  const formatReportBranchLabel = (b: Branch): string =>
    b.name.replace(/^(OUTLET|CABANG|TOKO)\s+/i, '').trim().toUpperCase() || b.name.toUpperCase();

  const branchGroups = new Map<string, Branch[]>();
  storeBranches.forEach((b) => {
    const disp = formatReportBranchLabel(b);
    const arr = branchGroups.get(disp) ?? [];
    arr.push(b);
    branchGroups.set(disp, arr);
  });

  const sumBranchListForMonths = (bList: Branch[], yms: string[]): { ns: number; gp: number } => {
    let ns = 0;
    let gp = 0;
    for (let i = 0; i < bList.length; i++) {
      const b = bList[i];
      for (let m = 0; m < yms.length; m++) {
        const a = perfByBranchMonth.get(`${b.id}|${yms[m]}`);
        if (a) {
          ns += a.ns;
          gp += a.gp;
        }
      }
    }
    return { ns, gp };
  };

  const buildBranchPerfRow = (dispName: string, bList: Branch[]): SameStoreBranchRow => {
    let ly2Ns = 0, ly1Ns = 0, lmNs = 0, cmNs = 0, cmGp = 0, targetNs = 0;
    bList.forEach((b) => {
      ly2Ns += perfByBranchMonth.get(`${b.id}|${ly2PeriodKey}`)?.ns || 0;
      ly1Ns += perfByBranchMonth.get(`${b.id}|${ly1PeriodKey}`)?.ns || 0;
      lmNs += perfByBranchMonth.get(`${b.id}|${lmPeriodKey}`)?.ns || 0;
      const cm = perfByBranchMonth.get(`${b.id}|${periodKey}`);
      cmNs += cm?.ns || 0;
      cmGp += cm?.gp || 0;
      targetNs += getBranchMonthTarget(b.id, monthCode).ns;
    });
    const periods: SameStoreBranchPeriodCell[] = periodDefs.map((pd) => {
      const r24 = sumBranchListForMonths(bList, pd.mcs.map((mc) => `${ly2Year}-${mc}`));
      const r25 = sumBranchListForMonths(bList, pd.mcs.map((mc) => `${ly1Year}-${mc}`));
      const r26 = sumBranchListForMonths(bList, pd.mcs.map((mc) => `${year}-${mc}`));
      return {
        label: pd.label,
        y2024Ns: r24.ns,
        y2025Ns: r25.ns,
        y2026Ns: r26.ns,
        grtLyNs: safeGrowthPct(r26.ns, r25.ns),
      };
    });
    return {
      branchName: dispName,
      ly2Ns,
      ly1Ns,
      lmNs,
      cmNs,
      targetNs,
      grtLm: safeGrowthPct(cmNs, lmNs),
      grtLy: safeGrowthPct(cmNs, ly1Ns),
      achv: safeDivPct(cmNs, targetNs),
      cmGp,
      cmGmPct: computeWeightedGmPct(cmGp, cmNs),
      periods,
    };
  };

  // Use exact real Same Store branches from Master Branch (sorted alphabetically / consistent with Report)
  const sameStoreBranchNames = Array.from(
    new Set(sameStoreBranchesList.map(formatReportBranchLabel))
  ).sort((a, b) => a.localeCompare(b, 'id-ID'));

  const sameStoreBranchItems: SameStoreBranchRow[] = sameStoreBranchNames.map((name) =>
    buildBranchPerfRow(
      name,
      (branchGroups.get(name) ?? []).filter((b) => sameStoreIds.has(b.id))
    )
  );

  const ssTotalRow: SameStoreBranchRow = (() => {
    const t = sameStoreBranchItems.reduce(
      (acc, r) => ({
        ly2Ns: acc.ly2Ns + r.ly2Ns,
        ly1Ns: acc.ly1Ns + r.ly1Ns,
        lmNs: acc.lmNs + r.lmNs,
        cmNs: acc.cmNs + r.cmNs,
        targetNs: acc.targetNs + r.targetNs,
        cmGp: acc.cmGp + r.cmGp,
      }),
      { ly2Ns: 0, ly1Ns: 0, lmNs: 0, cmNs: 0, targetNs: 0, cmGp: 0 }
    );
    const periods: SameStoreBranchPeriodCell[] = sameStorePeriods.map((sp) => ({
      label: sp.label,
      y2024Ns: sp.y2024.ns,
      y2025Ns: sp.y2025.ns,
      y2026Ns: sp.y2026.ns,
      grtLyNs: sp.grtLyNs,
    }));
    return {
      branchName: 'SAME STORE',
      isTotal: true,
      ...t,
      grtLm: safeGrowthPct(t.cmNs, t.lmNs),
      grtLy: safeGrowthPct(t.cmNs, t.ly1Ns),
      achv: safeDivPct(t.cmNs, t.targetNs),
      cmGmPct: computeWeightedGmPct(t.cmGp, t.cmNs),
      periods,
    };
  })();
  const sameStoreBranches = [...sameStoreBranchItems, ssTotalRow];

  // ==================== SLIDES 5, 6, 7: DIRECT SYNC FROM REPORT SALES PERFORM (computeDetailSalesData) ====================
  const ssOverview = salesOverview[1];
  const ssAuthTotals = {
    nsLy2: ssOverview.mtdLy2.ns,
    gpLy2: ssOverview.mtdLy2.gp,
    nsLy1: ssOverview.mtdLy1.ns,
    gpLy1: ssOverview.mtdLy1.gp,
    nsCm: ssOverview.mtdCm.ns,
    gpCm: ssOverview.mtdCm.gp,
    nsLm: ssOverview.mtdLm.ns,
    gpLm: ssOverview.mtdLm.gp,
    nsTrgt: ssOverview.mtdTarget.ns,
    gpTrgt: ssOverview.mtdTarget.gp,
  };

  const mapDetailRowToDeptPerfRow = (r: SalesDetailRow, isTotal = false): DeptPerfRow => ({
    name: isTotal ? 'Grand Total' : r.label,
    isTotal,
    contNs: r.contNs,
    targetNs: r.nsTrgt,
    ly2Ns: r.nsLy2,
    ly1Ns: r.nsLy1,
    lmNs: r.nsLm,
    cmNs: r.nsCm,
    grtLmNs: r.nsGrtLm,
    grtLyNs: r.nsGrtLy,
    achvNs: r.nsTrgt > 0 ? r.nsAchv : null,
    ly2Gp: r.gpLy2,
    ly1Gp: r.gpLy1,
    lmGp: r.gpLm,
    cmGp: r.gpCm,
    targetGp: r.gpTrgt,
    grtLmGp: r.gpGrtLm,
    grtLyGp: r.gpGrtLy,
    achvGp: r.gpTrgt > 0 ? r.gpAchv : null,
    ly2GmPct: r.gmLy2,
    ly1GmPct: r.gmLy1,
    lmGmPct: r.gmLm,
    cmGmPct: r.gmCm,
    targetGmPct: r.gmTrgt,
    grtLmGmPct: r.gmGrtLm,
    grtLyGmPct: r.gmGrtLy,
    achvGmPct: r.gmTrgt > 0 ? r.gmAchv : null,
  });

  const compactDetailRows = (rows: SalesDetailRow[], grandTotal: SalesDetailRow, maxItems = 15): DeptPerfRow[] => {
    // Strictly sort descending (besar ke kecil) by %Cont NS, tie-breaking by NS CM then label
    const active = rows
      .filter(
        (r) =>
          Math.abs(r.nsCm) > 1 ||
          Math.abs(r.nsLm) > 1 ||
          Math.abs(r.nsLy1) > 1 ||
          Math.abs(r.nsLy2) > 1 ||
          Math.abs(r.nsTrgt) > 1
      )
      .sort((a, b) => {
        if (Math.abs(b.contNs - a.contNs) > 1e-9) return b.contNs - a.contNs;
        if (Math.abs(b.nsCm - a.nsCm) > 1e-6) return b.nsCm - a.nsCm;
        return a.label.localeCompare(b.label, 'id-ID');
      });

    let kept = active;
    if (active.length > maxItems) {
      const top = active.slice(0, maxItems - 1);
      const rest = active.slice(maxItems - 1);
      const otherAgg = rest.reduce(
        (acc, r) => ({
          nsLy2: acc.nsLy2 + r.nsLy2,
          gpLy2: acc.gpLy2 + r.gpLy2,
          nsLy1: acc.nsLy1 + r.nsLy1,
          gpLy1: acc.gpLy1 + r.gpLy1,
          nsLm: acc.nsLm + r.nsLm,
          gpLm: acc.gpLm + r.gpLm,
          nsCm: acc.nsCm + r.nsCm,
          gpCm: acc.gpCm + r.gpCm,
          nsTrgt: acc.nsTrgt + r.nsTrgt,
          gpTrgt: acc.gpTrgt + r.gpTrgt,
        }),
        { nsLy2: 0, gpLy2: 0, nsLy1: 0, gpLy1: 0, nsLm: 0, gpLm: 0, nsCm: 0, gpCm: 0, nsTrgt: 0, gpTrgt: 0 }
      );
      const gmLy2 = computeWeightedGmPct(otherAgg.gpLy2, otherAgg.nsLy2);
      const gmLy1 = computeWeightedGmPct(otherAgg.gpLy1, otherAgg.nsLy1);
      const gmLm = computeWeightedGmPct(otherAgg.gpLm, otherAgg.nsLm);
      const gmCm = computeWeightedGmPct(otherAgg.gpCm, otherAgg.nsCm);
      const gmTrgt = computeWeightedGmPct(otherAgg.gpTrgt, otherAgg.nsTrgt);
      kept = [
        ...top,
        {
          key: 'OTHER',
          label: 'OTHER',
          qtyLy2: rest.reduce((s, r) => s + r.qtyLy2, 0),
          qtyLy1: rest.reduce((s, r) => s + r.qtyLy1, 0),
          qtyLm: rest.reduce((s, r) => s + r.qtyLm, 0),
          qtyCm: rest.reduce((s, r) => s + r.qtyCm, 0),
          qtyTrgt: rest.reduce((s, r) => s + r.qtyTrgt, 0),
          qtyGrtLm: null,
          qtyGrtLy: null,
          qtyAchv: 0,
          contNs: safeDivPct(otherAgg.nsCm, grandTotal.nsCm) ?? 0,
          nsLy2: otherAgg.nsLy2,
          nsLy1: otherAgg.nsLy1,
          nsLm: otherAgg.nsLm,
          nsCm: otherAgg.nsCm,
          nsTrgt: otherAgg.nsTrgt,
          nsGrtLm: safeGrowthPct(otherAgg.nsCm, otherAgg.nsLm),
          nsGrtLy: safeGrowthPct(otherAgg.nsCm, otherAgg.nsLy1),
          nsAchv: safeDivPct(otherAgg.nsCm, otherAgg.nsTrgt) ?? 0,
          gpLy2: otherAgg.gpLy2,
          gpLy1: otherAgg.gpLy1,
          gpLm: otherAgg.gpLm,
          gpCm: otherAgg.gpCm,
          gpTrgt: otherAgg.gpTrgt,
          gpGrtLm: safeGrowthPct(otherAgg.gpCm, otherAgg.gpLm),
          gpGrtLy: safeGrowthPct(otherAgg.gpCm, otherAgg.gpLy1),
          gpAchv: safeDivPct(otherAgg.gpCm, otherAgg.gpTrgt) ?? 0,
          gmLy2,
          gmLy1,
          gmLm,
          gmCm,
          gmTrgt,
          gmGrtLm: safeGrowthPct(gmCm, gmLm),
          gmGrtLy: safeGrowthPct(gmCm, gmLy1),
          gmAchv: safeDivPct(gmCm, gmTrgt) ?? 0,
        },
      ];
    }
    return [...kept.map((r) => mapDetailRowToDeptPerfRow(r, false)), mapDetailRowToDeptPerfRow(grandTotal, true)];
  };

  // Slide 5: Performance Department Same Store -> EXACT `dept` (Department) rows from Report Sales Perform, sorted descending by %Cont NS
  const deptDetailRes = computeDetailSalesData({
    products,
    transactions: dedupedTxs,
    itemTargets,
    branches: sameStoreBranchesList.length > 0 ? sameStoreBranchesList : storeBranches,
    totalBranchCount: storeBranches.length,
    selectedBranchId: 'all',
    groupBy: 'dept',
    ly2MonthKey: ly2PeriodKey,
    ly1MonthKey: ly1PeriodKey,
    lmMonthKey: lmPeriodKey,
    currMonthKey: periodKey,
    authoritativeTotals: ssAuthTotals,
    resolveItemHierarchy,
    selectedLabels: null,
    sortCol: 'contNs',
    sortDir: 'desc',
  });
  const departmentRows = compactDetailRows(deptDetailRes.rows, deptDetailRes.grandTotal, 15);

  // Slide 6: Performance Cat. Kurma Same Store -> EXACT `subdept` (Subdepartment) rows under Kurma, sorted descending by %Cont NS
  const kurmaDepts = deptDetailRes.hierarchyOptions.dept.filter((d) => /KURMA|DATE/i.test(d));
  const kurmaSubdepts = deptDetailRes.hierarchyOptions.subdept.filter((s) => /KURMA|DATE/i.test(s));
  const kurmaCats = deptDetailRes.hierarchyOptions.category.filter((c) => /KURMA|DATE/i.test(c));
  const kurmaHierarchyFilter =
    kurmaDepts.length > 0
      ? { dept: kurmaDepts, subdept: [], category: [], subcategory: [], item: [] }
      : kurmaSubdepts.length > 0
        ? { dept: [], subdept: kurmaSubdepts, category: [], subcategory: [], item: [] }
        : kurmaCats.length > 0
          ? { dept: [], subdept: [], category: kurmaCats, subcategory: [], item: [] }
          : undefined;

  const kurmaFinalRes = computeDetailSalesData({
    products,
    transactions: dedupedTxs,
    itemTargets,
    branches: sameStoreBranchesList.length > 0 ? sameStoreBranchesList : storeBranches,
    totalBranchCount: storeBranches.length,
    selectedBranchId: 'all',
    groupBy: 'subdept',
    ly2MonthKey: ly2PeriodKey,
    ly1MonthKey: ly1PeriodKey,
    lmMonthKey: lmPeriodKey,
    currMonthKey: periodKey,
    authoritativeTotals: ssAuthTotals,
    hierarchyFilters: kurmaHierarchyFilter,
    resolveItemHierarchy,
    selectedLabels: null,
    sortCol: 'contNs',
    sortDir: 'desc',
  });
  const kurmaRows = compactDetailRows(kurmaFinalRes.rows, kurmaFinalRes.grandTotal, 14);

  // Slide 7: Performance Cat. Accessories Same Store -> EXACT `category` rows under Accessories & Religious department, sorted descending by %Cont NS
  const accDepts = deptDetailRes.hierarchyOptions.dept.filter((d) =>
    /ACCESSOR|RELIGIO|HAJJ|UMRAH|PERLENGKAPAN/i.test(d)
  );
  const accSubdepts = deptDetailRes.hierarchyOptions.subdept.filter((s) =>
    /ACCESSOR|RELIGIO|HAJJ|UMRAH|PERLENGKAPAN/i.test(s)
  );
  const accHierarchyFilter =
    accDepts.length > 0
      ? { dept: accDepts, subdept: [], category: [], subcategory: [], item: [] }
      : accSubdepts.length > 0
        ? { dept: [], subdept: accSubdepts, category: [], subcategory: [], item: [] }
        : undefined;

  const accCatRes = computeDetailSalesData({
    products,
    transactions: dedupedTxs,
    itemTargets,
    branches: sameStoreBranchesList.length > 0 ? sameStoreBranchesList : storeBranches,
    totalBranchCount: storeBranches.length,
    selectedBranchId: 'all',
    groupBy: 'category',
    ly2MonthKey: ly2PeriodKey,
    ly1MonthKey: ly1PeriodKey,
    lmMonthKey: lmPeriodKey,
    currMonthKey: periodKey,
    authoritativeTotals: ssAuthTotals,
    hierarchyFilters: accHierarchyFilter,
    resolveItemHierarchy,
    selectedLabels: null,
    sortCol: 'contNs',
    sortDir: 'desc',
  });
  const accReligiousRows = compactDetailRows(accCatRes.rows, accCatRes.grandTotal, 14);

  // ==================== SLIDE 8 (REPORT GM% ROLE OF GROUP) & SLIDE 14 (HIJRIYAH STD) & PROMO SKU ====================
  interface RoleBucketAccum {
    ly1LmNs: number;
    ly1CmNs: number;
    lmNs: number;
    lmGp: number;
    lmQty: number;
    cmNs: number;
    cmGp: number;
    cmQty: number;
    wNs: [number, number, number, number];
    wGp: [number, number, number, number];
  }
  const emptyRoleBucket = (): RoleBucketAccum => ({
    ly1LmNs: 0,
    ly1CmNs: 0,
    lmNs: 0,
    lmGp: 0,
    lmQty: 0,
    cmNs: 0,
    cmGp: 0,
    cmQty: 0,
    wNs: [0, 0, 0, 0],
    wGp: [0, 0, 0, 0],
  });

  const roleKeysOrder = [...ROLE_CATEGORY_GROUPS, 'LAINNYA'] as const;
  const roleAcc = new Map<string, RoleBucketAccum>();
  roleKeysOrder.forEach((r) => roleAcc.set(r, emptyRoleBucket()));

  // Slide 14 Range Belanja counters (2024 vs 2025 vs 2026 — using Hijriyah mapped LY dates when available)
  const rangeTotal: Record<RangeBelanjaKey, { y24: number; y25: number; y26: number }> = {
    '<100': { y24: 0, y25: 0, y26: 0 },
    '100-300': { y24: 0, y25: 0, y26: 0 },
    '300-500': { y24: 0, y25: 0, y26: 0 },
    '500-1 Jt': { y24: 0, y25: 0, y26: 0 },
    '>1 Jt': { y24: 0, y25: 0, y26: 0 },
  };
  const outletRangeMap = new Map<
    string,
    { buckets: Record<RangeBelanjaKey, number>; totalStd: number; lyStd: number }
  >();
  storeBranches.forEach((b) => {
    const oName = formatReportBranchLabel(b);
    if (!outletRangeMap.has(oName)) {
      outletRangeMap.set(oName, {
        buckets: { '<100': 0, '100-300': 0, '300-500': 0, '500-1 Jt': 0, '>1 Jt': 0 },
        totalStd: 0,
        lyStd: 0,
      });
    }
  });

  // Build Hijriyah-mapped LY1 & LY2 date sets for the selected report month
  const hijriLy1DateSet = new Set<string>();
  const hijriLy2DateSet = new Set<string>();
  if (hijriCalendarMap && hijriCalendarMap.size > 0) {
    for (let d = 1; d <= daysInMonth; d++) {
      const iso = `${periodKey}-${String(d).padStart(2, '0')}`;
      const ly1Iso = resolveMappedLyDate(iso, hijriCalendarMap, 'hijriyah');
      const ly2Iso = resolveMappedLyDate(ly1Iso, hijriCalendarMap, 'hijriyah');
      if (ly1Iso) hijriLy1DateSet.add(ly1Iso);
      if (ly2Iso) hijriLy2DateSet.add(ly2Iso);
    }
  }

  // Track promo SKU actuals in CM & LM from deduplicated transactions
  const txSkuPeriodAcc = new Map<string, { cmQty: number; cmNs: number; cmGp: number; lmQty: number; lmNs: number }>();
  const txSkuOutletAcc = new Map<string, { cmQty: number; cmNs: number; cmGp: number; lmQty: number }>();

  for (let i = 0; i < dedupedTxs.length; i++) {
    const tx = dedupedTxs[i];
    if (tx.status === 'Retur') continue;
    const br = branchById.get(tx.branchId);
    if (!br) continue;
    const ym = tx.dateISO.slice(0, 7);
    const isCm = ym === periodKey;
    const isLm = ym === lmPeriodKey;
    const isLy1 = ym === ly1PeriodKey;
    const isLy1Lm = ym === ly1LmPeriodKey;
    const isLy2 = ym === ly2PeriodKey;
    const isHijriLy1 = hijriLy1DateSet.size > 0 ? hijriLy1DateSet.has(tx.dateISO) : isLy1;
    const isHijriLy2 = hijriLy2DateSet.size > 0 ? hijriLy2DateSet.has(tx.dateISO) : isLy2;

    if (!isCm && !isLm && !isLy1 && !isLy1Lm && !isLy2 && !isHijriLy1 && !isHijriLy2) continue;

    // Range Belanja (Slide 14 — Versi Hijriyah)
    const rk = getRangeBelanjaBucket(tx.totalAmount || tx.totalDpp * 1.11);
    const bDisp = formatReportBranchLabel(br);
    if (isHijriLy2) rangeTotal[rk].y24 += 1;
    if (isHijriLy1) {
      rangeTotal[rk].y25 += 1;
      const oRec = outletRangeMap.get(bDisp);
      if (oRec) oRec.lyStd += 1;
    }
    if (isCm) {
      rangeTotal[rk].y26 += 1;
      let oRec = outletRangeMap.get(bDisp);
      if (!oRec) {
        oRec = {
          buckets: { '<100': 0, '100-300': 0, '300-500': 0, '500-1 Jt': 0, '>1 Jt': 0 },
          totalStd: 0,
          lyStd: 0,
        };
        outletRangeMap.set(bDisp, oRec);
      }
      oRec.buckets[rk] += 1;
      oRec.totalStd += 1;
    }

    if (!isCm && !isLm && !isLy1 && !isLy1Lm) continue;
    const dayNum = Number(tx.dateISO.slice(8, 10)) || 1;
    const weekIdx = Math.min(3, Math.floor((dayNum - 1) / 7)) as 0 | 1 | 2 | 3;

    for (let j = 0; j < tx.items.length; j++) {
      const it = tx.items[j];
      const h = resolveItemHierarchy(it.itemCode, it.productName, it.unitPrice, it, tx.dateISO);
      const { ns, gp, qty } = resolveLineNsAndGp(it, h.costPrice, Boolean(h.hasDailyCost), tx.dateISO);

      // Promo SKU lookup
      const codeKey = (it.itemCode || h.itemCode || '').trim().toUpperCase();
      if (codeKey && (isCm || isLm)) {
        const prevSku = txSkuPeriodAcc.get(codeKey) ?? { cmQty: 0, cmNs: 0, cmGp: 0, lmQty: 0, lmNs: 0 };
        if (isCm) {
          prevSku.cmQty += qty;
          prevSku.cmNs += ns;
          prevSku.cmGp += gp;
        } else {
          prevSku.lmQty += qty;
          prevSku.lmNs += ns;
        }
        txSkuPeriodAcc.set(codeKey, prevSku);

        const coKey = `${codeKey}|${bDisp}`;
        const prevCo = txSkuOutletAcc.get(coKey) ?? { cmQty: 0, cmNs: 0, cmGp: 0, lmQty: 0 };
        if (isCm) {
          prevCo.cmQty += qty;
          prevCo.cmNs += ns;
          prevCo.cmGp += gp;
        } else {
          prevCo.lmQty += qty;
        }
        txSkuOutletAcc.set(coKey, prevCo);
      }

      // Slide 8: Role of Category Group — EXACT same mapping as Report GM% (`reportGmCalc.ts`)
      const resolvedRole = resolveRoleCategoryGroup(it.tag || h.tag, tagRules) || 'LAINNYA';
      const rBucket = roleAcc.get(resolvedRole);
      if (rBucket) {
        if (isLy1Lm) rBucket.ly1LmNs += ns;
        if (isLy1) rBucket.ly1CmNs += ns;
        if (isLm) {
          rBucket.lmNs += ns;
          rBucket.lmGp += gp;
          rBucket.lmQty += qty;
        }
        if (isCm) {
          rBucket.cmNs += ns;
          rBucket.cmGp += gp;
          rBucket.cmQty += qty;
          rBucket.wNs[weekIdx] += ns;
          rBucket.wGp[weekIdx] += gp;
        }
      }
    }
  }

  // Slide 8: Finalize Role GM% Performance (include LAINNYA only if it has actual sales, matching Report GM%)
  const lainnyaBucket = roleAcc.get('LAINNYA')!;
  const hasLainnya =
    Math.abs(lainnyaBucket.cmNs) > 1 ||
    Math.abs(lainnyaBucket.lmNs) > 1 ||
    Math.abs(lainnyaBucket.ly1CmNs) > 1;
  const activeRoleKeys = hasLainnya ? [...ROLE_CATEGORY_GROUPS, 'LAINNYA' as const] : [...ROLE_CATEGORY_GROUPS];

  const roleTotLy1LmNs = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.ly1LmNs || 0), 0);
  const roleTotLy1CmNs = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.ly1CmNs || 0), 0);
  const roleTotLmNs = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.lmNs || 0), 0);
  const roleTotCmNs = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.cmNs || 0), 0);

  const roleGmItems: RoleGmPerfRow[] = activeRoleKeys.map((role) => {
    const a = roleAcc.get(role)!;
    const lmGm = computeWeightedGmPct(a.lmGp, a.lmNs);
    const cmGm = computeWeightedGmPct(a.cmGp, a.cmNs);
    return {
      role,
      lmQty: a.lmQty,
      cmQty: a.cmQty,
      grtQty: safeGrowthPct(a.cmQty, a.lmQty),
      ly1LmNs: a.ly1LmNs,
      ly1CmNs: a.ly1CmNs,
      ly1ContLm: safeDivPct(a.ly1LmNs, roleTotLy1LmNs) ?? 0,
      ly1ContCm: safeDivPct(a.ly1CmNs, roleTotLy1CmNs) ?? 0,
      lmNs: a.lmNs,
      cmNs: a.cmNs,
      grtNs: safeGrowthPct(a.cmNs, a.lmNs),
      contLm: safeDivPct(a.lmNs, roleTotLmNs) ?? 0,
      contCm: safeDivPct(a.cmNs, roleTotCmNs) ?? 0,
      lmGmPct: lmGm,
      cmGmPct: cmGm,
      week1GmPct: computeWeightedGmPct(a.wGp[0], a.wNs[0]),
      week2GmPct: computeWeightedGmPct(a.wGp[1], a.wNs[1]),
      week3GmPct: computeWeightedGmPct(a.wGp[2], a.wNs[2]),
      week4GmPct: computeWeightedGmPct(a.wGp[3], a.wNs[3]),
      diffGmPp: cmGm - lmGm,
      budgetGmPct: getBudgetForRoleGroup(role === 'LAINNYA' ? '' : role, groupBudgets),
    };
  });

  const roleTotLmQty = roleGmItems.reduce((s, r) => s + r.lmQty, 0);
  const roleTotCmQty = roleGmItems.reduce((s, r) => s + r.cmQty, 0);
  const roleTotLmGp = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.lmGp || 0), 0);
  const roleTotCmGp = activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.cmGp || 0), 0);
  const roleTotWNs = [0, 1, 2, 3].map((wi) =>
    activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.wNs[wi] || 0), 0)
  );
  const roleTotWGp = [0, 1, 2, 3].map((wi) =>
    activeRoleKeys.reduce((s, r) => s + (roleAcc.get(r)?.wGp[wi] || 0), 0)
  );
  const roleTotLmGm = computeWeightedGmPct(roleTotLmGp, roleTotLmNs);
  const roleTotCmGm = computeWeightedGmPct(roleTotCmGp, roleTotCmNs);
  const weightedBudgetGm =
    roleTotCmNs > 0
      ? roleGmItems.reduce((s, r) => s + (r.cmNs / roleTotCmNs) * r.budgetGmPct, 0)
      : groupBudgets.LAINNYA ?? 30;

  const roleGmRows: RoleGmPerfRow[] = [
    ...roleGmItems,
    {
      role: 'Grand Total',
      isTotal: true,
      lmQty: roleTotLmQty,
      cmQty: roleTotCmQty,
      grtQty: safeGrowthPct(roleTotCmQty, roleTotLmQty),
      ly1LmNs: roleTotLy1LmNs,
      ly1CmNs: roleTotLy1CmNs,
      ly1ContLm: roleTotLy1LmNs > 0 ? 100 : 0,
      ly1ContCm: roleTotLy1CmNs > 0 ? 100 : 0,
      lmNs: roleTotLmNs,
      cmNs: roleTotCmNs,
      grtNs: safeGrowthPct(roleTotCmNs, roleTotLmNs),
      contLm: roleTotLmNs > 0 ? 100 : 0,
      contCm: roleTotCmNs > 0 ? 100 : 0,
      lmGmPct: roleTotLmGm,
      cmGmPct: roleTotCmGm,
      week1GmPct: computeWeightedGmPct(roleTotWGp[0], roleTotWNs[0]),
      week2GmPct: computeWeightedGmPct(roleTotWGp[1], roleTotWNs[1]),
      week3GmPct: computeWeightedGmPct(roleTotWGp[2], roleTotWNs[2]),
      week4GmPct: computeWeightedGmPct(roleTotWGp[3], roleTotWNs[3]),
      diffGmPp: roleTotCmGm - roleTotLmGm,
      budgetGmPct: weightedBudgetGm,
    },
  ];

  // ==================== SLIDE 13: SPD, STD & APC (SYNCED WITH DAILY SALES REPORT) ====================
  const buildSpdScopeSummary = (scopeLabel: 'SAME STORE' | 'NEW STORE' | 'ALL STORE'): SpdScopeSummaryRow => {
    const key = scopeLabel === 'ALL STORE' ? 'ALL' : scopeLabel === 'SAME STORE' ? 'SAME' : 'NEW';
    const act = sumScopeForMonths(key, [periodKey]);
    const tgt = sumScopeTargetForMonths(key, [monthCode]);
    const actHk = Math.max(1, act.hk || daysInMonth);
    const tgtHk = Math.max(1, tgt.hk || daysInMonth);
    const spdActual = act.ns / actHk;
    const spdTarget = tgt.ns / tgtHk;
    const stdActual = act.std / actHk;
    const stdTarget = tgt.struk / tgtHk;
    const apcActual = act.std > 0 ? act.ns / act.std : 0;
    const apcTarget = tgt.struk > 0 ? tgt.ns / tgt.struk : 0;
    return {
      scope: scopeLabel,
      spdTarget,
      spdActual,
      spdAcv: safeDivPct(spdActual, spdTarget),
      stdTarget,
      stdActual,
      stdAcv: safeDivPct(stdActual, stdTarget),
      apcTarget,
      apcActual,
      apcAcv: safeDivPct(apcActual, apcTarget),
    };
  };

  const spdSummary: SpdScopeSummaryRow[] = [
    buildSpdScopeSummary('SAME STORE'),
    buildSpdScopeSummary('NEW STORE'),
    buildSpdScopeSummary('ALL STORE'),
  ];

  const getBranchPeriodSpdStdApc = (bList: Branch[], ym: string) => {
    let ns = 0, std = 0, hk = 0;
    bList.forEach((b) => {
      const a = perfByBranchMonth.get(`${b.id}|${ym}`);
      if (a) {
        ns += a.ns;
        std += a.std;
        hk += a.days.size;
      }
    });
    const effHk = Math.max(1, hk || daysInMonth);
    return {
      spd: ns / effHk,
      std: std / effHk,
      apc: std > 0 ? ns / std : 0,
    };
  };

  // Strictly real store branches from Master Branch (no fabricated/empty outlets)
  const spdBranchNames = Array.from(
    new Set(storeBranches.map(formatReportBranchLabel))
  ).sort((a, b) => a.localeCompare(b, 'id-ID'));

  const spdBranchItems: SpdBranchHistoryRow[] = spdBranchNames.map((name) => {
    const bList = branchGroups.get(name) ?? [];
    const r24 = getBranchPeriodSpdStdApc(bList, ly2PeriodKey);
    const r25 = getBranchPeriodSpdStdApc(bList, ly1PeriodKey);
    const rLm = getBranchPeriodSpdStdApc(bList, lmPeriodKey);
    const rCm = getBranchPeriodSpdStdApc(bList, periodKey);
    return {
      branchName: name,
      spdLy2: r24.spd,
      spdLy1: r25.spd,
      spdLm: rLm.spd,
      spdCm: rCm.spd,
      spdGrtLm: safeGrowthPct(rCm.spd, rLm.spd),
      spdGrtLy: safeGrowthPct(rCm.spd, r25.spd),
      stdLy2: r24.std,
      stdLy1: r25.std,
      stdLm: rLm.std,
      stdCm: rCm.std,
      stdGrtLm: safeGrowthPct(rCm.std, rLm.std),
      stdGrtLy: safeGrowthPct(rCm.std, r25.std),
      apcLy2: r24.apc,
      apcLy1: r25.apc,
      apcLm: rLm.apc,
      apcCm: rCm.apc,
      apcGrtLm: safeGrowthPct(rCm.apc, rLm.apc),
      apcGrtLy: safeGrowthPct(rCm.apc, r25.apc),
    };
  });

  const allR24 = getBranchPeriodSpdStdApc(storeBranches, ly2PeriodKey);
  const allR25 = getBranchPeriodSpdStdApc(storeBranches, ly1PeriodKey);
  const allRLm = getBranchPeriodSpdStdApc(storeBranches, lmPeriodKey);
  const allRCm = getBranchPeriodSpdStdApc(storeBranches, periodKey);
  const spdBranches: SpdBranchHistoryRow[] = [
    ...spdBranchItems,
    {
      branchName: 'ALL STORE',
      isTotal: true,
      spdLy2: allR24.spd,
      spdLy1: allR25.spd,
      spdLm: allRLm.spd,
      spdCm: allRCm.spd,
      spdGrtLm: safeGrowthPct(allRCm.spd, allRLm.spd),
      spdGrtLy: safeGrowthPct(allRCm.spd, allR25.spd),
      stdLy2: allR24.std,
      stdLy1: allR25.std,
      stdLm: allRLm.std,
      stdCm: allRCm.std,
      stdGrtLm: safeGrowthPct(allRCm.std, allRLm.std),
      stdGrtLy: safeGrowthPct(allRCm.std, allR25.std),
      apcLy2: allR24.apc,
      apcLy1: allR25.apc,
      apcLm: allRLm.apc,
      apcCm: allRCm.apc,
      apcGrtLm: safeGrowthPct(allRCm.apc, allRLm.apc),
      apcGrtLy: safeGrowthPct(allRCm.apc, allR25.apc),
    },
  ];

  // ==================== SLIDE 12: KINERJA STD VERSI HIJRIYAH ====================
  const totStd24 = RANGE_BELANJA_KEYS.reduce((s, k) => s + rangeTotal[k].y24, 0);
  const totStd25 = RANGE_BELANJA_KEYS.reduce((s, k) => s + rangeTotal[k].y25, 0);
  const totStd26 = RANGE_BELANJA_KEYS.reduce((s, k) => s + rangeTotal[k].y26, 0);

  const hijriRangeSummary: HijriRangeRow[] = [
    ...RANGE_BELANJA_KEYS.map((k) => ({
      label: k,
      std2024: rangeTotal[k].y24,
      std2025: rangeTotal[k].y25,
      std2026: rangeTotal[k].y26,
      cont2026: safeDivPct(rangeTotal[k].y26, totStd26) ?? 0,
      grt25vs24: safeGrowthPct(rangeTotal[k].y25, rangeTotal[k].y24),
      grt26vs25: safeGrowthPct(rangeTotal[k].y26, rangeTotal[k].y25),
    })),
    {
      label: 'Grand Total',
      isTotal: true,
      std2024: totStd24,
      std2025: totStd25,
      std2026: totStd26,
      cont2026: totStd26 > 0 ? 100 : 0,
      grt25vs24: safeGrowthPct(totStd25, totStd24),
      grt26vs25: safeGrowthPct(totStd26, totStd25),
    },
  ];

  const hijriOutletRows: HijriOutletRangeRow[] = Array.from(outletRangeMap.entries())
    .slice(0, 7)
    .map(([outlet, rec]) => ({
      outlet,
      buckets: rec.buckets,
      totalStd: rec.totalStd,
      lyStd: rec.lyStd,
      grtLy: safeGrowthPct(rec.totalStd, rec.lyStd),
    }));
  const hijriOutletGrand: HijriOutletRangeRow = {
    outlet: 'Grand Total',
    isTotal: true,
    buckets: {
      '<100': rangeTotal['<100'].y26,
      '100-300': rangeTotal['100-300'].y26,
      '300-500': rangeTotal['300-500'].y26,
      '500-1 Jt': rangeTotal['500-1 Jt'].y26,
      '>1 Jt': rangeTotal['>1 Jt'].y26,
    },
    totalStd: totStd26,
    lyStd: totStd25,
    grtLy: safeGrowthPct(totStd26, totStd25),
  };
  const hijriOutletRanges = [...hijriOutletRows, hijriOutletGrand];

  // ==================== SLIDES 14-19: PROMO PERFORMANCE ====================
  const kkpRows: KkpPromoRow[] = (promoPeriodData as SimulasiPromoPeriodData | null)?.kkpRows ?? [];
  const promoMechanismsOrder = [
    'Store Comp.',
    'Traffic Gen.',
    'Product Focus',
    'Product Hero',
    'Push APC',
    'Flush Out',
  ];

  const mekAcc = new Map<string, { targetNs: number; actualNs: number; targetGp: number; actualGp: number; rows: PromoSkuDetailRow[] }>();
  promoMechanismsOrder.forEach((m) =>
    mekAcc.set(m, { targetNs: 0, actualNs: 0, targetGp: 0, actualGp: 0, rows: [] })
  );

  // Slide 17: Track ONLY exact mechanisms that exist in kkpRows for this report period (no empty template rows!)
  const activeMekMap = new Map<
    string,
    { label: string; targetNs: number; lmNs: number; actualNs: number; targetGp: number; actualGp: number }
  >();

  kkpRows.forEach((row) => {
    const derived = computeKkpRowDerived(row);
    const bucket = mapPromoMechanismBucket(row.mekanisme);
    const targetQty = derived.targetTotal;
    const targetNs = targetQty * derived.dppPromo;
    const targetGp = targetQty * Math.max(0, derived.dppPromo - (row.hpp || 0));

    const codeUpper = (row.itemCode || '').trim().toUpperCase();
    const txStat = txSkuPeriodAcc.get(codeUpper);
    const cmQty = txStat?.cmQty ?? 0;
    const cmNs = txStat?.cmNs ?? 0;
    const cmGp = txStat?.cmGp ?? 0;
    const lmQty = txStat?.lmQty ?? derived.historyTotal;
    const lmNs = txStat?.lmNs ?? derived.historyTotal * derived.dppNormal;

    const bucketEntry = mekAcc.get(bucket)!;
    bucketEntry.targetNs += targetNs;
    bucketEntry.actualNs += cmNs;
    bucketEntry.targetGp += targetGp;
    bucketEntry.actualGp += cmGp;
    bucketEntry.rows.push({
      sku: row.itemCode || '-',
      itemName: row.itemName || '-',
      mechanism: row.mekanisme,
      targetQty,
      lmQty,
      cmQty,
      achQty: safeDivPct(cmQty, targetQty),
      targetNs,
      cmNs,
      achNs: safeDivPct(cmNs, targetNs),
      cmGp,
      gmPct: computeWeightedGmPct(cmGp, cmNs),
    });

    const rawMekLabel = (row.mekanisme || '').trim() || bucket;
    const mekKey = rawMekLabel.toUpperCase();
    const activeEntry = activeMekMap.get(mekKey) ?? {
      label: rawMekLabel,
      targetNs: 0,
      lmNs: 0,
      actualNs: 0,
      targetGp: 0,
      actualGp: 0,
    };
    activeEntry.targetNs += targetNs;
    activeEntry.lmNs += lmNs;
    activeEntry.actualNs += cmNs;
    activeEntry.targetGp += targetGp;
    activeEntry.actualGp += cmGp;
    activeMekMap.set(mekKey, activeEntry);
  });

  const activeMekList = Array.from(activeMekMap.values()).sort(
    (a, b) => b.actualNs - a.actualNs || b.targetNs - a.targetNs || a.label.localeCompare(b.label, 'id-ID')
  );

  const allStoreCm = salesOverview[0].mtdCm;
  const allStoreLm = salesOverview[0].mtdLm;
  const allStoreTgt = salesOverview[0].mtdTarget;
  const totPromoNs = activeMekList.reduce((s, m) => s + m.actualNs, 0);
  const totPromoLmNs = activeMekList.reduce((s, m) => s + m.lmNs, 0);
  const totPromoGp = activeMekList.reduce((s, m) => s + m.actualGp, 0);
  const totPromoTgtNs = activeMekList.reduce((s, m) => s + m.targetNs, 0);
  const totPromoTgtGp = activeMekList.reduce((s, m) => s + m.targetGp, 0);
  const nonPromoNs = Math.max(0, allStoreCm.ns - totPromoNs);
  const nonPromoLmNs = Math.max(0, allStoreLm.ns - totPromoLmNs);
  const nonPromoGp = Math.max(0, allStoreCm.gp - totPromoGp);
  const nonPromoTgtNs = Math.max(0, allStoreTgt.ns - totPromoTgtNs);
  const nonPromoTgtGp = Math.max(0, allStoreTgt.gp - totPromoTgtGp);

  const promoSummary: PromoMechanismSummaryRow[] = [
    ...activeMekList.map((a) => ({
      mechanism: a.label,
      contPct: safeDivPct(a.actualNs, allStoreCm.ns) ?? 0,
      targetNs: a.targetNs,
      lmNs: a.lmNs,
      actualNs: a.actualNs,
      grtLm: safeGrowthPct(a.actualNs, a.lmNs),
      achNs: safeDivPct(a.actualNs, a.targetNs),
      targetGp: a.targetGp,
      actualGp: a.actualGp,
      gmPct: computeWeightedGmPct(a.actualGp, a.actualNs),
    })),
    {
      mechanism: 'TOT PROMO',
      isSubtotal: true,
      contPct: safeDivPct(totPromoNs, allStoreCm.ns) ?? 0,
      targetNs: totPromoTgtNs,
      lmNs: totPromoLmNs,
      actualNs: totPromoNs,
      grtLm: safeGrowthPct(totPromoNs, totPromoLmNs),
      achNs: safeDivPct(totPromoNs, totPromoTgtNs),
      targetGp: totPromoTgtGp,
      actualGp: totPromoGp,
      gmPct: computeWeightedGmPct(totPromoGp, totPromoNs),
    },
    {
      mechanism: 'NON PROMO',
      contPct: safeDivPct(nonPromoNs, allStoreCm.ns) ?? 0,
      targetNs: nonPromoTgtNs,
      lmNs: nonPromoLmNs,
      actualNs: nonPromoNs,
      grtLm: safeGrowthPct(nonPromoNs, nonPromoLmNs),
      achNs: safeDivPct(nonPromoNs, nonPromoTgtNs),
      targetGp: nonPromoTgtGp,
      actualGp: nonPromoGp,
      gmPct: computeWeightedGmPct(nonPromoGp, nonPromoNs),
    },
    {
      mechanism: 'GRAND TOTAL',
      isGrandTotal: true,
      contPct: allStoreCm.ns > 0 ? 100 : 0,
      targetNs: allStoreTgt.ns,
      lmNs: allStoreLm.ns,
      actualNs: allStoreCm.ns,
      grtLm: safeGrowthPct(allStoreCm.ns, allStoreLm.ns),
      achNs: safeDivPct(allStoreCm.ns, allStoreTgt.ns),
      targetGp: allStoreTgt.gp,
      actualGp: allStoreCm.gp,
      gmPct: allStoreCm.gmPct,
    },
  ];

  const withSkuGrandTotal = (rows: PromoSkuDetailRow[], fallbackName?: string, limit = 13): PromoSkuDetailRow[] => {
    const sliced = rows.slice(0, limit);
    if (sliced.length === 0) {
      return [
        {
          sku: '-',
          itemName: fallbackName || 'Belum ada SKU promo terdata pada periode ini',
          targetQty: 0,
          lmQty: 0,
          cmQty: 0,
          achQty: null,
          targetNs: 0,
          cmNs: 0,
          achNs: null,
          cmGp: 0,
          gmPct: 0,
        },
      ];
    }
    const tot = sliced.reduce(
      (a, r) => ({
        targetQty: a.targetQty + r.targetQty,
        lmQty: a.lmQty + r.lmQty,
        cmQty: a.cmQty + r.cmQty,
        targetNs: a.targetNs + r.targetNs,
        cmNs: a.cmNs + r.cmNs,
        cmGp: a.cmGp + r.cmGp,
      }),
      { targetQty: 0, lmQty: 0, cmQty: 0, targetNs: 0, cmNs: 0, cmGp: 0 }
    );
    return [
      ...sliced,
      {
        sku: '',
        itemName: 'Grand Total',
        isTotal: true,
        ...tot,
        achQty: safeDivPct(tot.cmQty, tot.targetQty),
        achNs: safeDivPct(tot.cmNs, tot.targetNs),
        gmPct: computeWeightedGmPct(tot.cmGp, tot.cmNs),
      },
    ];
  };

  // Slide 15: Store Competition (ZAM-ZAM 5 L + Outlet Achievement)
  const zamRowFromKkp = kkpRows.find((r) => (r.itemName || '').toUpperCase().includes('ZAM'));
  const storeCompRaw = mekAcc.get('Store Comp.')!.rows;
  const storeCompItem: PromoSkuDetailRow[] =
    storeCompRaw.length > 0
      ? withSkuGrandTotal(storeCompRaw, 'ZAM-ZAM 5 L', 3)
      : [
          {
            sku: zamRowFromKkp?.itemCode || 'ZAM-5L',
            itemName: zamRowFromKkp?.itemName || 'ZAM-ZAM 5 L',
            targetQty: 0,
            lmQty: 0,
            cmQty: 0,
            achQty: null,
            targetNs: 0,
            cmNs: 0,
            achNs: null,
            cmGp: 0,
            gmPct: 0,
          },
        ];

  const primaryStoreCompSku = (storeCompItem[0]?.sku || '').toUpperCase();
  const storeCompOutletItems: PromoOutletAchRow[] = SPD_BRANCH_LABELS.map((outlet) => {
    const stat = txSkuOutletAcc.get(`${primaryStoreCompSku}|${outlet}`);
    const cmQty = stat?.cmQty ?? 0;
    const cmNs = stat?.cmNs ?? 0;
    const cmGp = stat?.cmGp ?? 0;
    const lmQty = stat?.lmQty ?? 0;
    const targetQty = zamRowFromKkp ? Math.round(computeKkpRowDerived(zamRowFromKkp).targetTotal / 6) : 0;
    const targetNs = zamRowFromKkp ? targetQty * computeKkpRowDerived(zamRowFromKkp).dppPromo : 0;
    return {
      outlet,
      targetQty,
      lmQty,
      cmQty,
      achQty: safeDivPct(cmQty, targetQty),
      targetNs,
      cmNs,
      achNs: safeDivPct(cmNs, targetNs),
      cmGp,
      gmPct: computeWeightedGmPct(cmGp, cmNs),
    };
  });
  const scTot = storeCompOutletItems.reduce(
    (a, r) => ({
      targetQty: a.targetQty + r.targetQty,
      lmQty: a.lmQty + r.lmQty,
      cmQty: a.cmQty + r.cmQty,
      targetNs: a.targetNs + r.targetNs,
      cmNs: a.cmNs + r.cmNs,
      cmGp: a.cmGp + r.cmGp,
    }),
    { targetQty: 0, lmQty: 0, cmQty: 0, targetNs: 0, cmNs: 0, cmGp: 0 }
  );
  const storeCompOutlets: PromoOutletAchRow[] = [
    ...storeCompOutletItems,
    {
      outlet: 'Grand Total',
      isTotal: true,
      ...scTot,
      achQty: safeDivPct(scTot.cmQty, scTot.targetQty),
      achNs: safeDivPct(scTot.cmNs, scTot.targetNs),
      gmPct: computeWeightedGmPct(scTot.cmGp, scTot.cmNs),
    },
  ];

  // Slides 16-19
  const trafficGenRows = withSkuGrandTotal(
    mekAcc.get('Traffic Gen.')!.rows,
    'KRM MSR GOLDEN VALEY 10 GW',
    4
  );
  const productFocusRows = withSkuGrandTotal(mekAcc.get('Product Focus')!.rows, 'Promo Product Focus', 10);
  const productHeroRows = withSkuGrandTotal(mekAcc.get('Product Hero')!.rows, 'Promo Product Hero', 13);
  const flushOutRowsAll = mekAcc.get('Flush Out')!.rows;
  const bundlingRows = withSkuGrandTotal(
    flushOutRowsAll.filter((r) => (r.mechanism || '').toUpperCase().includes('BUNDL')),
    'Promo Bundling',
    10
  );
  const flushOnlyRows = flushOutRowsAll.filter((r) => !(r.mechanism || '').toUpperCase().includes('BUNDL'));
  const sumSkuRows = (arr: PromoSkuDetailRow[]) =>
    arr.reduce(
      (a, r) => ({ tNs: a.tNs + r.targetNs, cNs: a.cNs + r.cmNs, cGp: a.cGp + r.cmGp }),
      { tNs: 0, cNs: 0, cGp: 0 }
    );
  const flSum = sumSkuRows(flushOnlyRows);
  const bdSum = sumSkuRows(bundlingRows.filter((r) => !r.isTotal));
  const phTotNs = flSum.cNs + bdSum.cNs;
  const phTotTNs = flSum.tNs + bdSum.tNs;
  const phTotGp = flSum.cGp + bdSum.cGp;
  const potonganHargaSummary: PromoMechanismSummaryRow[] = [
    {
      mechanism: 'Flush Out',
      contPct: safeDivPct(flSum.cNs, phTotNs) ?? 0,
      targetNs: flSum.tNs,
      actualNs: flSum.cNs,
      achNs: safeDivPct(flSum.cNs, flSum.tNs),
      targetGp: flSum.tNs * 0.2,
      actualGp: flSum.cGp,
      gmPct: computeWeightedGmPct(flSum.cGp, flSum.cNs),
    },
    {
      mechanism: 'Bundling',
      contPct: safeDivPct(bdSum.cNs, phTotNs) ?? 0,
      targetNs: bdSum.tNs,
      actualNs: bdSum.cNs,
      achNs: safeDivPct(bdSum.cNs, bdSum.tNs),
      targetGp: bdSum.tNs * 0.25,
      actualGp: bdSum.cGp,
      gmPct: computeWeightedGmPct(bdSum.cGp, bdSum.cNs),
    },
    {
      mechanism: 'Grand Total',
      isGrandTotal: true,
      contPct: phTotNs > 0 ? 100 : 0,
      targetNs: phTotTNs,
      actualNs: phTotNs,
      achNs: safeDivPct(phTotNs, phTotTNs),
      targetGp: (flSum.tNs * 0.2) + (bdSum.tNs * 0.25),
      actualGp: phTotGp,
      gmPct: computeWeightedGmPct(phTotGp, phTotNs),
    },
  ];
  const pushApcRows = withSkuGrandTotal(mekAcc.get('Push APC')!.rows, 'Promo Push APC', 11);

  // ==================== SLIDES 21-24: MEMBER OPTIMALIZATION ====================
  const erpMemberDataset = convertErpStoreToMemberDataset({
    transactions,
    branches,
    products,
  });
  const memberOverrides = loadMemberReportOverrides();
  const memberTables = computeMemberExecutiveTables({
    customers: erpMemberDataset.customers,
    invoices: erpMemberDataset.invoices,
    endDateISO,
    overrides: memberOverrides,
  });

  // ==================== SLIDES 26-30: MARKETPLACE (100% REAL REPORT MARKETPLACE DATA) ====================
  const mpTargetStore = readMasterTargetStore('marketplace');
  const mpYearTarget = mpTargetStore.years?.[String(year)];
  const sumMpTarget = (mcs: string[]) => {
    let ns = 0, gp = 0;
    if (!mpYearTarget) return { ns, gp };
    Object.values(mpYearTarget.branches ?? {}).forEach((bMap) => {
      mcs.forEach((mc) => {
        ns += bMap?.[mc]?.ns || 0;
        gp += bMap?.[mc]?.gp || 0;
      });
    });
    mcs.forEach((mc) => {
      ns += mpYearTarget.sameStoreExtra?.[mc]?.ns || 0;
      gp += mpYearTarget.sameStoreExtra?.[mc]?.gp || 0;
      ns += mpYearTarget.newStoreExtra?.[mc]?.ns || 0;
      gp += mpYearTarget.newStoreExtra?.[mc]?.gp || 0;
    });
    return { ns, gp };
  };

  type MpChId = 'shopee' | 'tokopedia' | 'tiktok';
  const makeChAcc = () => ({
    mtdNs: 0,
    mtdGp: 0,
    mtdFees: 0,
    mtdSettlement: 0,
    mtdOrders: 0,
    mtdVisitors: 0,
    q1: 0,
    q2: 0,
    q3: 0,
    cm: 0,
    ytdNs: 0,
    ytdGp: 0,
    ytdFees: 0,
    ytdSettlement: 0,
    ly1YtdNs: 0,
    q2Live: 0,
    q3Live: 0,
    cmLive: 0,
    cmVideo: 0,
    cmAffiliate: 0,
    cmAds: 0,
    cmOrganic: 0,
  });

  const mpChStats: Record<MpChId, ReturnType<typeof makeChAcc>> = {
    shopee: makeChAcc(),
    tokopedia: makeChAcc(),
    tiktok: makeChAcc(),
  };

  const mpPeriodTotals = {
    mtdLy2Ns: 0, mtdLy2Gp: 0,
    mtdLy1Ns: 0, mtdLy1Gp: 0,
    mtdLmNs: 0, mtdLmGp: 0,
    ytdLy2Ns: 0, ytdLy2Gp: 0,
    ytdLy1Ns: 0, ytdLy1Gp: 0,
  };

  const mpCmFeesAcc = {
    adminFee: 0,
    shippingFee: 0,
    promoFee: 0,
    adsFee: 0,
    otherFee: 0,
    totalFees: 0,
    netSettlement: 0,
  };

  const shopeeMonthlyAds = new Map<
    string,
    { views: number; clicks: number; orders: number; adsSales: number; totalSales: number; adsCost: number }
  >();

  for (let i = 0; i < mpDataset.dailyRecords.length; i++) {
    const rec = mpDataset.dailyRecords[i];
    const recYear = Number(rec.dateISO.slice(0, 4));
    const recMonth = Number(rec.dateISO.slice(5, 7));
    const recYm = rec.dateISO.slice(0, 7);
    const mc = String(recMonth).padStart(2, '0');
    const netSales = rec.netSales || 0;
    const resolvedCosts = resolveMarketplaceRecordCosts(rec, mpDataset.feeRateConfig);
    const cAdmin = resolvedCosts.adminFee || 0;
    const cShip = resolvedCosts.shippingServiceFee || 0;
    const cPromo = resolvedCosts.promoVoucherFee || 0;
    const cAds = resolvedCosts.adsFee || 0;
    const cOther = resolvedCosts.otherFee || 0;
    const recTotalFees = cAdmin + cShip + cPromo + cAds + cOther;
    const recNetSettlement =
      resolvedCosts.netSettlement > 0
        ? resolvedCosts.netSettlement
        : Math.max(0, netSales - recTotalFees);
    // Estimate GP after marketplace platform fees (using 31% baseline product margin minus ads/promo fee drag or net settlement delta)
    const gpEst = Math.max(0, netSales * 0.31 - (cAds + cPromo));

    const chId: MpChId =
      rec.channel === 'shopee' ? 'shopee' : rec.channel === 'tiktok' ? 'tiktok' : 'tokopedia';

    if (recYear === ly2Year && recMonth <= month) {
      mpPeriodTotals.ytdLy2Ns += netSales;
      mpPeriodTotals.ytdLy2Gp += gpEst;
      if (recMonth === month) {
        mpPeriodTotals.mtdLy2Ns += netSales;
        mpPeriodTotals.mtdLy2Gp += gpEst;
      }
    }
    if (recYear === ly1Year && recMonth <= month) {
      mpPeriodTotals.ytdLy1Ns += netSales;
      mpPeriodTotals.ytdLy1Gp += gpEst;
      mpChStats[chId].ly1YtdNs += netSales;
      if (recMonth === month) {
        mpPeriodTotals.mtdLy1Ns += netSales;
        mpPeriodTotals.mtdLy1Gp += gpEst;
      }
    }
    if (recYm === lmPeriodKey) {
      mpPeriodTotals.mtdLmNs += netSales;
      mpPeriodTotals.mtdLmGp += gpEst;
    }

    if (recYear !== year || recMonth > month) continue;

    const chBucket = mpChStats[chId];
    chBucket.ytdNs += netSales;
    chBucket.ytdGp += gpEst;
    chBucket.ytdFees += recTotalFees;
    chBucket.ytdSettlement += recNetSettlement;

    const sLive = rec.sources?.live || 0;
    const sVideo = rec.sources?.video || 0;
    const sAff = rec.sources?.affiliate || 0;
    const sAds = rec.sources?.ads || 0;
    const sNonOrg = sLive + sVideo + sAff + sAds;
    const sOrg = Math.max(0, netSales - sNonOrg);

    if (recMonth <= 3) chBucket.q1 += netSales;
    else if (recMonth <= 6) {
      chBucket.q2 += netSales;
      chBucket.q2Live += sLive;
    } else if (recMonth <= 9) {
      chBucket.q3 += netSales;
      chBucket.q3Live += sLive;
    }

    if (recMonth === month) {
      chBucket.mtdNs += netSales;
      chBucket.mtdGp += gpEst;
      chBucket.mtdFees += recTotalFees;
      chBucket.mtdSettlement += recNetSettlement;
      chBucket.mtdOrders += rec.paidOrders || 0;
      chBucket.mtdVisitors += rec.visitors || 0;
      chBucket.cm += netSales;
      chBucket.cmLive += sLive;
      chBucket.cmVideo += sVideo;
      chBucket.cmAffiliate += sAff;
      chBucket.cmAds += sAds;
      chBucket.cmOrganic += sOrg;

      mpCmFeesAcc.adminFee += cAdmin;
      mpCmFeesAcc.shippingFee += cShip;
      mpCmFeesAcc.promoFee += cPromo;
      mpCmFeesAcc.adsFee += cAds;
      mpCmFeesAcc.otherFee += cOther;
      mpCmFeesAcc.totalFees += recTotalFees;
      mpCmFeesAcc.netSettlement += recNetSettlement;
    }

    if (rec.channel === 'shopee') {
      const a = shopeeMonthlyAds.get(mc) ?? {
        views: 0,
        clicks: 0,
        orders: 0,
        adsSales: 0,
        totalSales: 0,
        adsCost: 0,
      };
      a.views += rec.productViews || 0;
      a.clicks += rec.productClicks || 0;
      a.orders += rec.paidOrders || 0;
      a.adsSales += sAds;
      a.totalSales += netSales;
      a.adsCost += cAds;
      shopeeMonthlyAds.set(mc, a);
    }
  }

  // Enrich Live/Video/Affiliate from contentRecords when dailyRecords.sources.live is 0 for current period
  if (mpDataset.contentRecords?.length) {
    for (let i = 0; i < mpDataset.contentRecords.length; i++) {
      const cr = mpDataset.contentRecords[i];
      if (cr.periodKey !== periodKey) continue;
      const chId: MpChId =
        cr.channel === 'shopee' ? 'shopee' : cr.channel === 'tiktok' ? 'tiktok' : 'tokopedia';
      if (cr.contentType === 'live' && mpChStats[chId].cmLive === 0) {
        mpChStats[chId].cmLive += cr.revenue || 0;
      } else if (cr.contentType === 'video' && mpChStats[chId].cmVideo === 0) {
        mpChStats[chId].cmVideo += cr.revenue || 0;
      } else if (cr.contentType === 'affiliate' && mpChStats[chId].cmAffiliate === 0) {
        mpChStats[chId].cmAffiliate += cr.revenue || 0;
      }
    }
  }

  const allMpChannels: MpChId[] = ['shopee', 'tokopedia', 'tiktok'];
  const mpTotMtdNs = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdNs, 0);
  const mpTotMtdGp = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdGp, 0);
  const mpTotMtdFees = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdFees, 0);
  const mpTotMtdSettlement = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdSettlement, 0);
  const mpTotMtdOrders = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdOrders, 0);
  const mpTotMtdVisitors = allMpChannels.reduce((s, c) => s + mpChStats[c].mtdVisitors, 0);

  const mpTotYtdNs = allMpChannels.reduce((s, c) => s + mpChStats[c].ytdNs, 0);
  const mpTotYtdGp = allMpChannels.reduce((s, c) => s + mpChStats[c].ytdGp, 0);
  const mpTotYtdFees = allMpChannels.reduce((s, c) => s + mpChStats[c].ytdFees, 0);
  const mpTotYtdSettlement = allMpChannels.reduce((s, c) => s + mpChStats[c].ytdSettlement, 0);

  const mpTgtMtd = sumMpTarget([monthCode]);
  const mpTgtYtd = sumMpTarget(ytdMonthCodes);
  const mpTgtMtdGpEff = mpTgtMtd.gp > 0 ? mpTgtMtd.gp : mpTgtMtd.ns * 0.31;
  const mpTgtYtdGpEff = mpTgtYtd.gp > 0 ? mpTgtYtd.gp : mpTgtYtd.ns * 0.31;

  const mpOverview: MarketplaceOverviewRow[] = [
    {
      label: 'ALL MARKETPLACE',
      isTotal: true,
      mtdLy2Ns: mpPeriodTotals.mtdLy2Ns,
      mtdLy1Ns: mpPeriodTotals.mtdLy1Ns,
      mtdLmNs: mpPeriodTotals.mtdLmNs,
      mtdNs: mpTotMtdNs,
      mtdTargetNs: mpTgtMtd.ns,
      mtdAchNs: safeDivPct(mpTotMtdNs, mpTgtMtd.ns),
      mtdLy2Gp: mpPeriodTotals.mtdLy2Gp,
      mtdLy1Gp: mpPeriodTotals.mtdLy1Gp,
      mtdGp: mpTotMtdGp,
      mtdTargetGp: mpTgtMtdGpEff,
      mtdAchGp: safeDivPct(mpTotMtdGp, mpTgtMtdGpEff),
      mtdLy2GmPct: computeWeightedGmPct(mpPeriodTotals.mtdLy2Gp, mpPeriodTotals.mtdLy2Ns),
      mtdLy1GmPct: computeWeightedGmPct(mpPeriodTotals.mtdLy1Gp, mpPeriodTotals.mtdLy1Ns),
      mtdGmPct: computeWeightedGmPct(mpTotMtdGp, mpTotMtdNs),
      mtdTargetGmPct: mpTgtMtd.ns > 0 ? computeWeightedGmPct(mpTgtMtdGpEff, mpTgtMtd.ns) : 31,
      ytdLy2Ns: mpPeriodTotals.ytdLy2Ns,
      ytdLy1Ns: mpPeriodTotals.ytdLy1Ns,
      ytdNs: mpTotYtdNs,
      ytdTargetNs: mpTgtYtd.ns,
      ytdAchNs: safeDivPct(mpTotYtdNs, mpTgtYtd.ns),
      ytdLy2Gp: mpPeriodTotals.ytdLy2Gp,
      ytdLy1Gp: mpPeriodTotals.ytdLy1Gp,
      ytdGp: mpTotYtdGp,
      ytdTargetGp: mpTgtYtdGpEff,
      ytdAchGp: safeDivPct(mpTotYtdGp, mpTgtYtdGpEff),
      ytdLy2GmPct: computeWeightedGmPct(mpPeriodTotals.ytdLy2Gp, mpPeriodTotals.ytdLy2Ns),
      ytdLy1GmPct: computeWeightedGmPct(mpPeriodTotals.ytdLy1Gp, mpPeriodTotals.ytdLy1Ns),
      ytdGmPct: computeWeightedGmPct(mpTotYtdGp, mpTotYtdNs),
      ytdTargetGmPct: mpTgtYtd.ns > 0 ? computeWeightedGmPct(mpTgtYtdGpEff, mpTgtYtd.ns) : 31,
      mtdTotalFees: mpTotMtdFees,
      mtdNetSettlement: mpTotMtdSettlement,
      mtdFeeRatioPct: mpTotMtdNs > 0 ? (mpTotMtdFees / mpTotMtdNs) * 100 : 0,
      ytdTotalFees: mpTotYtdFees,
      ytdNetSettlement: mpTotYtdSettlement,
      ytdFeeRatioPct: mpTotYtdNs > 0 ? (mpTotYtdFees / mpTotYtdNs) * 100 : 0,
      mtdOrders: mpTotMtdOrders,
      mtdVisitors: mpTotMtdVisitors,
      mtdConvRatePct: mpTotMtdVisitors > 0 ? (mpTotMtdOrders / mpTotMtdVisitors) * 100 : 0,
      grtLmMtdNs: safeGrowthPct(mpTotMtdNs, mpPeriodTotals.mtdLmNs),
      grtLyMtdNs: safeGrowthPct(mpTotMtdNs, mpPeriodTotals.mtdLy1Ns),
    },
  ];

  const buildMpQuarterRow = (chId: MpChId, label: string): MarketplaceQuarterRow => {
    const c = mpChStats[chId];
    return {
      channel: label,
      channelId: chId,
      q1Ns: c.q1,
      q2Ns: c.q2,
      q3Ns: c.q3,
      cmNs: c.cm,
      ly1YtdNs: c.ly1YtdNs,
      ytdNs: c.ytdNs,
      ytdGp: c.ytdGp,
      ytdGmPct: computeWeightedGmPct(c.ytdGp, c.ytdNs),
      ytdTotalFees: c.ytdFees,
      ytdNetSettlement: c.ytdSettlement,
      feeRatioPct: c.ytdNs > 0 ? (c.ytdFees / c.ytdNs) * 100 : 0,
      cmOrders: c.mtdOrders,
      contPct: safeDivPct(c.ytdNs, mpTotYtdNs) ?? 0,
      grtLyYtd: safeGrowthPct(c.ytdNs, c.ly1YtdNs),
    };
  };

  const mpChannelQuarters: MarketplaceQuarterRow[] = [
    buildMpQuarterRow('shopee', 'SHOPEE'),
    buildMpQuarterRow('tokopedia', 'TOKOPEDIA'),
    buildMpQuarterRow('tiktok', 'TIKTOK SHOP'),
    {
      channel: 'Grand Total',
      isTotal: true,
      q1Ns: allMpChannels.reduce((s, c) => s + mpChStats[c].q1, 0),
      q2Ns: allMpChannels.reduce((s, c) => s + mpChStats[c].q2, 0),
      q3Ns: allMpChannels.reduce((s, c) => s + mpChStats[c].q3, 0),
      cmNs: mpTotMtdNs,
      ly1YtdNs: mpPeriodTotals.ytdLy1Ns,
      ytdNs: mpTotYtdNs,
      ytdGp: mpTotYtdGp,
      ytdGmPct: computeWeightedGmPct(mpTotYtdGp, mpTotYtdNs),
      ytdTotalFees: mpTotYtdFees,
      ytdNetSettlement: mpTotYtdSettlement,
      feeRatioPct: mpTotYtdNs > 0 ? (mpTotYtdFees / mpTotYtdNs) * 100 : 0,
      cmOrders: mpTotMtdOrders,
      contPct: mpTotYtdNs > 0 ? 100 : 0,
      grtLyYtd: safeGrowthPct(mpTotYtdNs, mpPeriodTotals.ytdLy1Ns),
    },
  ];

  const mpToolsSummary: MarketplaceToolsSummary = {
    totalCmSales: mpTotMtdNs,
    shopeeTotal: mpChStats.shopee.cm,
    shopeeAds: mpChStats.shopee.cmAds,
    shopeeLive: mpChStats.shopee.cmLive,
    shopeeVideoAff: mpChStats.shopee.cmVideo + mpChStats.shopee.cmAffiliate,
    shopeeOrganic: Math.max(
      0,
      mpChStats.shopee.cm -
        mpChStats.shopee.cmAds -
        mpChStats.shopee.cmLive -
        mpChStats.shopee.cmVideo -
        mpChStats.shopee.cmAffiliate
    ),
    tokopediaTotal: mpChStats.tokopedia.cm,
    tokopediaAds: mpChStats.tokopedia.cmAds,
    tokopediaLive: mpChStats.tokopedia.cmLive,
    tokopediaOrganic: Math.max(
      0,
      mpChStats.tokopedia.cm - mpChStats.tokopedia.cmAds - mpChStats.tokopedia.cmLive
    ),
    tiktokTotal: mpChStats.tiktok.cm,
    tiktokAds: mpChStats.tiktok.cmAds,
    tiktokLive: mpChStats.tiktok.cmLive,
    tiktokVideoAff: mpChStats.tiktok.cmVideo + mpChStats.tiktok.cmAffiliate,
    tiktokOrganic: Math.max(
      0,
      mpChStats.tiktok.cm -
        mpChStats.tiktok.cmAds -
        mpChStats.tiktok.cmLive -
        mpChStats.tiktok.cmVideo -
        mpChStats.tiktok.cmAffiliate
    ),
    adminFee: mpCmFeesAcc.adminFee,
    shippingFee: mpCmFeesAcc.shippingFee,
    promoFee: mpCmFeesAcc.promoFee,
    adsFee: mpCmFeesAcc.adsFee,
    otherFee: mpCmFeesAcc.otherFee,
    totalFees: mpCmFeesAcc.totalFees,
    netSettlement: mpCmFeesAcc.netSettlement,
    feeRatioPct: mpTotMtdNs > 0 ? (mpCmFeesAcc.totalFees / mpTotMtdNs) * 100 : 0,
  };

  const buildMpLiveRow = (chId: MpChId, label: string): MarketplaceLiveRow => {
    const c = mpChStats[chId];
    return {
      channel: label,
      q2Sales: c.q2,
      q2Live: c.q2Live,
      q3Sales: c.q3,
      q3Live: c.q3Live,
      cmSales: c.cm,
      cmLive: c.cmLive,
      cmVideo: c.cmVideo,
      cmAffiliate: c.cmAffiliate,
      target40AchPct: c.cm > 0 ? (c.cmLive / (c.cm * 0.4)) * 100 : 0,
    };
  };

  const mpLiveItems: MarketplaceLiveRow[] = [
    buildMpLiveRow('shopee', 'SHOPEE'),
    buildMpLiveRow('tiktok', 'TIKTOK SHOP'),
    buildMpLiveRow('tokopedia', 'TOKOPEDIA'),
  ];
  const mpLiveGtSales = mpLiveItems.reduce((s, r) => s + r.cmSales, 0);
  const mpLiveGtLive = mpLiveItems.reduce((s, r) => s + r.cmLive, 0);
  const mpLiveRows: MarketplaceLiveRow[] = [
    ...mpLiveItems,
    {
      channel: 'Grand Total',
      isTotal: true,
      q2Sales: mpLiveItems.reduce((s, r) => s + r.q2Sales, 0),
      q2Live: mpLiveItems.reduce((s, r) => s + r.q2Live, 0),
      q3Sales: mpLiveItems.reduce((s, r) => s + r.q3Sales, 0),
      q3Live: mpLiveItems.reduce((s, r) => s + r.q3Live, 0),
      cmSales: mpLiveGtSales,
      cmLive: mpLiveGtLive,
      cmVideo: mpLiveItems.reduce((s, r) => s + r.cmVideo, 0),
      cmAffiliate: mpLiveItems.reduce((s, r) => s + r.cmAffiliate, 0),
      target40AchPct: mpLiveGtSales > 0 ? (mpLiveGtLive / (mpLiveGtSales * 0.4)) * 100 : 0,
    },
  ];

  // Slide 27: Marketplace by 7 Departments
  const mpDeptAcc = new Map<string, { lmNs: number; cmNs: number; ytdNs: number; cmGp: number }>();
  MARKETPLACE_DEPTS_7.forEach((d) => mpDeptAcc.set(d, { lmNs: 0, cmNs: 0, ytdNs: 0, cmGp: 0 }));
  mpDataset.skuRecords.forEach((sr) => {
    const srYear = Number(sr.periodKey.slice(0, 4));
    const srMonth = Number(sr.periodKey.slice(5, 7));
    if (srYear !== year && sr.periodKey !== lmPeriodKey) return;
    const h = resolveItemHierarchy(sr.skuCode, sr.productName);
    let dept = mapDepartmentBucket(h.dept, h.subdept, h.category);
    if (!mpDeptAcc.has(dept)) dept = 'PROMOTION GOODS';
    const dRec = mpDeptAcc.get(dept)!;
    if (sr.periodKey === lmPeriodKey) dRec.lmNs += sr.netSales || 0;
    if (srYear === year && srMonth <= month) {
      dRec.ytdNs += sr.netSales || 0;
      if (srMonth === month) {
        dRec.cmNs += sr.netSales || 0;
        const unitCost = h.costPrice > 0 ? h.costPrice : (sr.netSales / Math.max(1, sr.qtySold)) * 0.72;
        dRec.cmGp += Math.max(0, (sr.netSales || 0) - unitCost * (sr.qtySold || 0));
      }
    }
  });
  const mpDeptTotCm = MARKETPLACE_DEPTS_7.reduce((s, d) => s + (mpDeptAcc.get(d)?.cmNs || 0), 0);
  const mpDeptTotLm = MARKETPLACE_DEPTS_7.reduce((s, d) => s + (mpDeptAcc.get(d)?.lmNs || 0), 0);
  const mpDeptTotYtd = MARKETPLACE_DEPTS_7.reduce((s, d) => s + (mpDeptAcc.get(d)?.ytdNs || 0), 0);
  const mpDeptTotGp = MARKETPLACE_DEPTS_7.reduce((s, d) => s + (mpDeptAcc.get(d)?.cmGp || 0), 0);
  const mpDeptRows: MarketplaceDeptRow[] = [
    ...MARKETPLACE_DEPTS_7.map((d) => {
      const r = mpDeptAcc.get(d)!;
      return {
        dept: d,
        contPct: safeDivPct(r.cmNs, mpDeptTotCm) ?? 0,
        lmNs: r.lmNs,
        cmNs: r.cmNs,
        grtLm: safeGrowthPct(r.cmNs, r.lmNs),
        ytdNs: r.ytdNs,
        cmGp: r.cmGp,
        cmGmPct: computeWeightedGmPct(r.cmGp, r.cmNs),
      };
    }),
    {
      dept: 'Grand Total',
      isTotal: true,
      contPct: mpDeptTotCm > 0 ? 100 : 0,
      lmNs: mpDeptTotLm,
      cmNs: mpDeptTotCm,
      grtLm: safeGrowthPct(mpDeptTotCm, mpDeptTotLm),
      ytdNs: mpDeptTotYtd,
      cmGp: mpDeptTotGp,
      cmGmPct: computeWeightedGmPct(mpDeptTotGp, mpDeptTotCm),
    },
  ];

  // Slide 28: Shopee Ads Monthly + Q1, Q2, Q3, YTD
  const buildAdsRow = (
    label: string,
    mcs: string[],
    opts?: { isSubtotal?: boolean; isGrandTotal?: boolean }
  ): ShopeeAdsMonthRow => {
    let views = 0, clicks = 0, orders = 0, adsSales = 0, totalSales = 0, adsCost = 0;
    mcs.forEach((mc) => {
      const a = shopeeMonthlyAds.get(mc);
      if (a) {
        views += a.views;
        clicks += a.clicks;
        orders += a.orders;
        adsSales += a.adsSales;
        totalSales += a.totalSales;
        adsCost += a.adsCost;
      }
    });
    return {
      label,
      isSubtotal: opts?.isSubtotal,
      isGrandTotal: opts?.isGrandTotal,
      views,
      clicks,
      ctrPct: safeDivPct(clicks, views) ?? 0,
      orders,
      convOrderPct: safeDivPct(orders, clicks) ?? 0,
      adsSales,
      totalSales,
      contPct: safeDivPct(adsSales, totalSales) ?? 0,
      adsCost,
      crPct: safeDivPct(adsCost, adsSales) ?? 0,
    };
  };

  const shopeeAdsRows: ShopeeAdsMonthRow[] = [];
  for (let m = 1; m <= month; m++) {
    const mc = String(m).padStart(2, '0');
    shopeeAdsRows.push(buildAdsRow(PPT_MONTHS_SHORT[m - 1], [mc]));
    if (m === 3) shopeeAdsRows.push(buildAdsRow('Total Q1', ['01', '02', '03'], { isSubtotal: true }));
    if (m === 6) shopeeAdsRows.push(buildAdsRow('Total Q2', ['04', '05', '06'], { isSubtotal: true }));
    if (m === 9) shopeeAdsRows.push(buildAdsRow('Total Q3', ['07', '08', '09'], { isSubtotal: true }));
  }
  shopeeAdsRows.push(buildAdsRow(`TOTAL YTD ${year}`, ytdMonthCodes, { isGrandTotal: true }));

  // ==================== SLIDE 35: DIGITAL MARKETING — GOOGLE (GMB & SEARCH 4-PERIODE) ====================
  const summarizeGooglePeriod = (pd: GooglePeriodData | null) => {
    const totals: PptGooglePeriodTotals = {
      searchMobile: 0,
      searchDesktop: 0,
      searchViews: 0,
      mapsMobile: 0,
      mapsDesktop: 0,
      mapsViews: 0,
      totalViews: 0,
      directionRequests: 0,
      callClicks: 0,
      websiteClicks: 0,
      totalActions: 0,
      searchAdsImpr: 0,
      searchAdsClicks: 0,
      searchAdsCtrPct: 0,
      searchAdsSpend: 0,
      searchAdsAvgCpc: 0,
    };
    const byOutlet = new Map<
      string,
      { searchViews: number; mapsViews: number; totalViews: number; rute: number; calls: number; web: number }
    >();

    if (pd) {
      for (const m of pd.mapsOutlets ?? []) {
        const sMob = m.searchMobileViews || 0;
        const sDesk = m.searchDesktopViews || 0;
        const sAll = m.searchViews || sMob + sDesk;
        const mMob = m.mapsMobileViews || 0;
        const mDesk = m.mapsDesktopViews || 0;
        const mAll = m.mapsViews || mMob + mDesk;
        const totV = sAll + mAll;
        const rute = m.directionRequests || 0;
        const calls = m.callClicks || 0;
        const web = m.websiteClicks || 0;

        totals.searchMobile += sMob;
        totals.searchDesktop += sDesk;
        totals.searchViews += sAll;
        totals.mapsMobile += mMob;
        totals.mapsDesktop += mDesk;
        totals.mapsViews += mAll;
        totals.totalViews += totV;
        totals.directionRequests += rute;
        totals.callClicks += calls;
        totals.websiteClicks += web;

        const key = (m.outletName || 'LAINNYA').trim().toUpperCase();
        const cur = byOutlet.get(key) ?? {
          searchViews: 0,
          mapsViews: 0,
          totalViews: 0,
          rute: 0,
          calls: 0,
          web: 0,
        };
        cur.searchViews += sAll;
        cur.mapsViews += mAll;
        cur.totalViews += totV;
        cur.rute += rute;
        cur.calls += calls;
        cur.web += web;
        byOutlet.set(key, cur);
      }

      for (const s of pd.searchAds ?? []) {
        totals.searchAdsImpr += s.impressions || 0;
        totals.searchAdsClicks += s.clicks || 0;
        totals.searchAdsSpend += s.adSpend || 0;
      }
      totals.totalActions = totals.callClicks + totals.websiteClicks;
      totals.searchAdsCtrPct =
        totals.searchAdsImpr > 0 ? (totals.searchAdsClicks / totals.searchAdsImpr) * 100 : 0;
      totals.searchAdsAvgCpc =
        totals.searchAdsClicks > 0 && totals.searchAdsSpend > 0
          ? Math.round(totals.searchAdsSpend / totals.searchAdsClicks)
          : 0;
    }

    return { totals, byOutlet };
  };

  const gLy = summarizeGooglePeriod(googleLyRaw);
  const gM2 = summarizeGooglePeriod(googleM2Raw);
  const gM1 = summarizeGooglePeriod(googleM1Raw);
  const gCurr = summarizeGooglePeriod(googleCurrRaw);

  const gOutletNames = Array.from(
    new Set([
      ...gCurr.byOutlet.keys(),
      ...gM1.byOutlet.keys(),
      ...gM2.byOutlet.keys(),
      ...gLy.byOutlet.keys(),
    ])
  );

  const gOutletItems: PptGoogleOutletRow[] = gOutletNames
    .map((outletName) => {
      const lyO = gLy.byOutlet.get(outletName);
      const m2O = gM2.byOutlet.get(outletName);
      const m1O = gM1.byOutlet.get(outletName);
      const cO = gCurr.byOutlet.get(outletName);
      const lyViews = lyO?.totalViews ?? 0;
      const m2Views = m2O?.totalViews ?? 0;
      const m1Views = m1O?.totalViews ?? 0;
      const currViews = cO?.totalViews ?? 0;
      const lyRute = lyO?.rute ?? 0;
      const m2Rute = m2O?.rute ?? 0;
      const m1Rute = m1O?.rute ?? 0;
      const currRute = cO?.rute ?? 0;
      return {
        outletName,
        lyViews,
        m2Views,
        m1Views,
        currViews,
        viewsMomPct: calcCrmGrowthPct(currViews, m1Views),
        viewsLyPct: calcCrmGrowthPct(currViews, lyViews),
        lyRute,
        m2Rute,
        m1Rute,
        currRute,
        ruteMomPct: calcCrmGrowthPct(currRute, m1Rute),
        ruteLyPct: calcCrmGrowthPct(currRute, lyRute),
        currSearchViews: cO?.searchViews ?? 0,
        currMapsViews: cO?.mapsViews ?? 0,
        currCalls: cO?.calls ?? 0,
        currWebClicks: cO?.web ?? 0,
      };
    })
    .sort((a, b) => b.currRute - a.currRute || b.currViews - a.currViews);

  const gTotalOutletRow: PptGoogleOutletRow = {
    outletName: 'GRAND TOTAL',
    isTotal: true,
    lyViews: gLy.totals.totalViews,
    m2Views: gM2.totals.totalViews,
    m1Views: gM1.totals.totalViews,
    currViews: gCurr.totals.totalViews,
    viewsMomPct: calcCrmGrowthPct(gCurr.totals.totalViews, gM1.totals.totalViews),
    viewsLyPct: calcCrmGrowthPct(gCurr.totals.totalViews, gLy.totals.totalViews),
    lyRute: gLy.totals.directionRequests,
    m2Rute: gM2.totals.directionRequests,
    m1Rute: gM1.totals.directionRequests,
    currRute: gCurr.totals.directionRequests,
    ruteMomPct: calcCrmGrowthPct(gCurr.totals.directionRequests, gM1.totals.directionRequests),
    ruteLyPct: calcCrmGrowthPct(gCurr.totals.directionRequests, gLy.totals.directionRequests),
    currSearchViews: gCurr.totals.searchViews,
    currMapsViews: gCurr.totals.mapsViews,
    currCalls: gCurr.totals.callClicks,
    currWebClicks: gCurr.totals.websiteClicks,
  };

  const googleDigitalMarketing: PptGoogleDigitalMarketingData = {
    hasData:
      gCurr.totals.totalViews > 0 ||
      gCurr.totals.directionRequests > 0 ||
      gCurr.totals.searchAdsImpr > 0 ||
      gM1.totals.totalViews > 0 ||
      gM2.totals.totalViews > 0,
    periods: crmCompPeriods,
    ly: gLy.totals,
    m2: gM2.totals,
    m1: gM1.totals,
    curr: gCurr.totals,
    outlets: gOutletItems.length > 0 ? [...gOutletItems, gTotalOutletRow] : [],
    topOutletByRute: gOutletItems[0] ?? null,
    topOutletByViews: [...gOutletItems].sort((a, b) => b.currViews - a.currViews)[0] ?? null,
    weakestOutletByRute:
      gOutletItems.length > 1 ? gOutletItems[gOutletItems.length - 1] : null,
  };

  // Auto-enrich Instagram current month from Meta module if manual row is still 0
  const enrichedMarketing: PptMarketingManualInput = {
    ...marketingInput,
    instagramMonthly: marketingInput.instagramMonthly.map((row) => {
      if (row.monthCode === monthCode && row.reach === 0 && metaPeriodData?.records?.length) {
        const igRecs = metaPeriodData.records.filter(
          (r) => r.platform.toLowerCase().includes('ig') || r.platform.toLowerCase().includes('insta')
        );
        if (igRecs.length > 0) {
          const reach = igRecs.reduce((s, r) => s + (r.reach || 0), 0);
          const engaged = igRecs.reduce(
            (s, r) => s + (r.likes || 0) + (r.comments || 0) + (r.shares || 0) + (r.saves || 0),
            0
          );
          const impressions = igRecs.reduce((s, r) => s + (r.impressions || 0), 0);
          return { ...row, reach, engaged, impressions };
        }
      }
      return row;
    }),
  };

  // ==================== AUTO-GENERATED ANALISA & ACTION PLAN PER DIVIDER (6 BAB — VERSI APLIKASI) ====================
  const allOv = salesOverview[0];
  const ssOv = salesOverview[1];
  const nsOv = salesOverview[2];
  const topDept = departmentRows
    .filter((r) => !r.isTotal)
    .sort((a, b) => b.cmNs - a.cmNs)[0];
  const weakDept = departmentRows
    .filter((r) => !r.isTotal && r.targetNs > 0)
    .sort((a, b) => (a.achvNs ?? 999) - (b.achvNs ?? 999))[0];
  const topKurma = kurmaRows
    .filter((r) => !r.isTotal)
    .sort((a, b) => b.cmNs - a.cmNs)[0];
  const topAcc = accReligiousRows
    .filter((r) => !r.isTotal)
    .sort((a, b) => b.cmNs - a.cmNs)[0];
  const topRole = roleGmRows
    .filter((r) => !r.isTotal)
    .sort((a, b) => b.cmNs - a.cmNs)[0];
  const compRole = roleGmRows.find((r) => r.role === 'COMPLEMENTARY');
  const totalRoleRow = roleGmRows[roleGmRows.length - 1];
  const topSpdBranch = spdBranches
    .filter((r) => !r.isTotal)
    .sort((a, b) => b.spdCm - a.spdCm)[0];
  const weakStdOutlet = hijriOutletRanges
    .filter((o) => !o.isTotal)
    .sort((a, b) => (a.grtLy ?? 999) - (b.grtLy ?? 999))[0];
  const bestStdOutlet = hijriOutletRanges
    .filter((o) => !o.isTotal)
    .sort((a, b) => (b.grtLy ?? -999) - (a.grtLy ?? -999))[0];
  const totPromoRow = promoSummary.find((r) => r.mechanism === 'TOT PROMO');
  const bestPromoMech = promoSummary
    .filter((r) => !r.isSubtotal && !r.isGrandTotal && r.actualNs > 0)
    .sort((a, b) => b.actualNs - a.actualNs)[0];
  const mbrNsCont =
    (memberTables.contMbrTotalRow?.nsExistingContPct || 0) +
    (memberTables.contMbrTotalRow?.nsNewContPct || 0);
  const mbrStdCont =
    (memberTables.contMbrTotalRow?.stdExistingContPct || 0) +
    (memberTables.contMbrTotalRow?.stdNewContPct || 0);
  const oneTimeBuyerPct =
    memberTables.frequencyMomRows?.find((r) => r.bucket === '1x')?.currContPct ?? 0;
  const momTotalRow = memberTables.frequencyMomRows?.find((r) => r.bucket === 'GRAND_TOTAL');
  const apcGrowthPct =
    momTotalRow && momTotalRow.prevApc > 0
      ? ((momTotalRow.currApc - momTotalRow.prevApc) / momTotalRow.prevApc) * 100
      : 0;
  const repeatRateAvg = memberTables.monthlyRepeatAvgRow?.repeatRatePct ?? 0;
  const shopeeYtdRow = mpChannelQuarters[0];
  const topedYtdRow = mpChannelQuarters[1];
  const tiktokYtdRow = mpChannelQuarters[2];
  const ytdAdsRow = shopeeAdsRows[shopeeAdsRows.length - 1];
  const mpLiveTotRow = mpLiveRows[mpLiveRows.length - 1];
  const igLatest =
    enrichedMarketing.instagramMonthly.find((r) => r.monthCode === monthCode) ??
    enrichedMarketing.instagramMonthly[enrichedMarketing.instagramMonthly.length - 1];

  const nextMonth1Based = month === 12 ? 1 : month + 1;
  const nextMonthName = PPT_MONTHS_ID[nextMonth1Based - 1];
  const nextMonthShortYY = String(month === 12 ? year + 1 : year).slice(-2);

  const gViewsMom = calcCrmGrowthPct(gCurr.totals.totalViews, gM1.totals.totalViews);
  const gRuteMom = calcCrmGrowthPct(gCurr.totals.directionRequests, gM1.totals.directionRequests);
  const gRuteLy = calcCrmGrowthPct(gCurr.totals.directionRequests, gLy.totals.directionRequests);

  const formatActionPlanText = (ap: PptSectionActionPlan): string =>
    [
      'ANALISA PERFORMA (VERSI APLIKASI)',
      ...ap.keyFindings.map((f) => `• ${f}`),
      '',
      'DIAGNOSA UTAMA',
      ap.conclusion,
      '',
      'ACTION PLAN PRIORITAS',
      ap.actionFocus,
      ...ap.actionItems.map((it) => `• ${it.program} | PIC: ${it.pic} | Target: ${it.targetKpi} (${it.timeline})`),
    ].join('\n');

  const actionPlans: Record<1 | 2 | 3 | 4 | 5 | 6, PptSectionActionPlan> = {
    1: {
      chapterNum: 1,
      slideNumber: 11,
      bannerTitle: 'Sales Performance — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — SALES PERFORMANCE (VERSI APLIKASI)',
      keyFindings: [
        `Net Sales All Store ${periodLabel} tercatat ${fmtJt(allOv.mtdCm.ns)} (Achv ${fmtPctTxt(allOv.achMtdNs)} MTD · YTD ${fmtPctTxt(allOv.achYtdNs)}) dengan GP ${fmtJt(allOv.mtdCm.gp)} (%GM ${fmtPctTxt(allOv.mtdCm.gmPct)}).`,
        `Same Store mencapai ${fmtJt(ssOv.mtdCm.ns)} (Achv ${fmtPctTxt(ssOv.achMtdNs)}, Growth LY ${fmtPctTxt(ssOv.grtLyNs, true)}), sedangkan New Store di ${fmtJt(nsOv.mtdCm.ns)} (Achv ${fmtPctTxt(nsOv.achMtdNs)}).`,
        `Kontributor tertinggi Dept. ${topDept?.name || 'KURMA'} (${fmtPctTxt(topDept?.contNs ?? 0)}), sementara Dept. ${weakDept?.name || 'ACCESSORIES'} perlu recovery (Achv ${fmtPctTxt(weakDept?.achvNs ?? null)}).`,
        `Product Role ${topRole?.role || 'CASH PROFIT'} menyumbang ${fmtPctTxt(topRole?.contCm ?? 0)} NS dengan total %GM ${fmtPctTxt(totalRoleRow?.cmGmPct ?? 0)} vs Budget ${fmtPctTxt(totalRoleRow?.budgetGmPct ?? 0)}.`,
      ],
      conclusion:
        (allOv.achMtdNs ?? 0) >= 95
          ? `Tren penjualan ${periodLabel} terjaga di atas 95% target; fokus bulan ${nextMonthName} adalah menjaga %GM di atas budget (${fmtPctTxt(totalRoleRow?.budgetGmPct ?? 0)}) dan mendorong akselerasi New Store.`
          : `Gap pencapaian Net Sales & GP ${periodLabel} bersumber dari tekanan traffic Same Store dan belum optimalnya bauran kategori Complementary (${fmtPctTxt(compRole?.contCm ?? 0)}) serta Dept. ${weakDept?.name || 'prioritas'}.`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Recovery Sales Exist Store, Akselerasi New Store & Proteksi GM%`,
      actionBullets: [
        `Jaga anti-OOS & display prime-spot top SKU ${topDept?.name || 'KURMA'} (${topKurma?.name || 'AJWA & SUKARI'}) serta re-pricing item margin tipis.`,
        `Tingkatkan porsi penjualan Complementary & Destination (GM% ≥ 32%) lewat flow layout, planogram eye-level, dan paket bundling oleh-oleh.`,
        `Review mingguan produktivitas New Store & evaluasi HPP/AVG cost untuk menutup gap GP terhadap budget.`,
      ],
      actionItems: [
        {
          program: `Anti-OOS & Display Prime-Spot Top SKU ${topDept?.name || 'KURMA'} (${topKurma?.name || 'Ajwa/Sukari'})`,
          pic: 'MD & Store Ops',
          targetKpi: 'Service Level ≥ 98%, Sales +10% MoM',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
        {
          program: `Push Bauran Complementary & Dept. ${weakDept?.name || 'Accessories'} via Bundling & Cross-Display`,
          pic: 'MD Category & VM',
          targetKpi: `GM% ≥ ${fmtPctTxt(totalRoleRow?.budgetGmPct ?? 30)}`,
          timeline: `Minggu 1–2 ${nextMonthName}`,
        },
        {
          program: 'Audit Harga Beli / AVG Cost & Evaluasi Produktivitas New Store Mingguan',
          pic: 'MD & Area Mgr',
          targetKpi: 'Achv NS & GP ≥ 100%',
          timeline: 'Evaluasi Tiap Senin',
        },
      ],
    },
    2: {
      chapterNum: 2,
      slideNumber: 15,
      bannerTitle: 'STD Performance — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — STD & STORE PERFORMANCE (VERSI APLIKASI)',
      keyFindings: [
        `All Store mencatat SPD ${fmtJt(spdSummary[2].spdActual)}/hr (ACV ${fmtPctTxt(spdSummary[2].spdAcv)}), STD ${spdSummary[2].stdActual.toFixed(1)} struk/hr (ACV ${fmtPctTxt(spdSummary[2].stdAcv)}), dan APC Rp ${Math.round(spdSummary[2].apcActual).toLocaleString('id-ID')} (ACV ${fmtPctTxt(spdSummary[2].apcAcv)}).`,
        `Outlet dengan SPD tertinggi: ${topSpdBranch?.branchName || '-'} (${fmtJt(topSpdBranch?.spdCm || 0)}/hr, Growth LM ${fmtPctTxt(topSpdBranch?.spdGrtLm ?? null, true)}).`,
        `STD Kalender Hijriyah mencapai ${totStd26.toLocaleString('id-ID')} struk (Growth vs ${ly1Year}: ${fmtPctTxt(safeGrowthPct(totStd26, totStd25), true)}).`,
        `Pertumbuhan terbaik di ${bestStdOutlet?.outlet || '-'} (${fmtPctTxt(bestStdOutlet?.grtLy ?? null, true)}), sedangkan prioritas recovery di ${weakStdOutlet?.outlet || '-'} (${fmtPctTxt(weakStdOutlet?.grtLy ?? null, true)}).`,
      ],
      conclusion:
        `Daya beli per struk (APC) relatif sehat, namun pemulihan jumlah kunjungan (STD) terutama pada segmen transaksi Rp 100rb–1Jt di ${weakStdOutlet?.outlet || 'outlet prioritas'} menjadi kunci pencapaian target.`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Traffic Recovery Outlet Prioritas & Konversi Basket Size (APC)`,
      actionBullets: [
        `Aktivasi Traffic Generator lokal (GMB, WA Broadcast radius 5km, promo weekend) difokuskan ke ${weakStdOutlet?.outlet || 'outlet turun'}.`,
        `Upselling kasir terstruktur (Push APC) untuk mendorong struk <Rp 100rb naik ke bracket Rp 100rb–300rb.`,
        `Standarisasi greeting, sampling kurma/madu, serta monitoring harian STD per kepala toko.`,
      ],
      actionItems: [
        {
          program: `Aktivasi Traffic Lokal & Promo Weekend Khusus Outlet ${weakStdOutlet?.outlet || 'Prioritas'}`,
          pic: 'Store Mgr & CRM',
          targetKpi: 'STD Growth ≥ +12% MoM',
          timeline: `Tiap Jumat–Minggu ${nextMonthName}`,
        },
        {
          program: 'Program Upselling Kasir & Display Impulse Buy (Geser Bracket <100K → 100–300K)',
          pic: 'Ops & Kasir',
          targetKpi: 'APC Growth ≥ +5% MoM',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
        {
          program: 'Daily STD Tracking & Sampling Produk Unggulan di Jam Prime-Time',
          pic: 'Kepala Toko',
          targetKpi: 'ACV STD ≥ 95%',
          timeline: 'Harian',
        },
      ],
    },
    3: {
      chapterNum: 3,
      slideNumber: 20,
      bannerTitle: 'Promo Performance — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — PROMO PERFORMANCE (VERSI APLIKASI)',
      keyFindings: [
        `Total Sales Promo ${periodLabel} mencapai ${fmtJt(totPromoRow?.actualNs || 0)} (${fmtPctTxt(totPromoRow?.contPct ?? 0)} kontribusi sales, Achv ${fmtPctTxt(totPromoRow?.achNs ?? null)}).`,
        `Kontributor promo terbesar: ${bestPromoMech?.mechanism || 'Product Hero'} sebesar ${fmtJt(bestPromoMech?.actualNs || 0)} (Achv ${fmtPctTxt(bestPromoMech?.achNs ?? null)}).`,
        `Gross Profit Promo tercatat ${fmtJt(totPromoRow?.actualGp || 0)} dengan %GM ${fmtPctTxt(totPromoRow?.gmPct ?? 0)}.`,
        `Evaluasi SKU dengan pencapaian <50% dan pengendalian diskon flush-out diperlukan agar profitabilitas toko tetap terlindungi.`,
      ],
      conclusion:
        `Promo berperan efektif sebagai pendorong traffic & omzet, namun komposisi SKU wajib dijaga seimbang antara penarik traffic (Traffic Gen) dan penopang margin (Product Hero & Push APC).`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Optimasi ROI Promo, Kesiapan Stok Hero & Kontrol Diskon`,
      actionBullets: [
        `Amankan safety stock minimal 14 hari sebelum tayang pada SKU unggulan Product Hero & Product Focus.`,
        `Kombinasikan item flush-out dalam skema bundling dengan item GM% tinggi agar margin gabungan tetap positif.`,
        `Lakukan evaluasi mingguan SKU promo <50% untuk perbaikan display/POSM atau penggantian mekanisme.`,
      ],
      actionItems: [
        {
          program: `Lock Safety Stock 14 Hari SKU Pemenang ${bestPromoMech?.mechanism || 'Product Hero'}`,
          pic: 'MD & Purchasing',
          targetKpi: '0% OOS SKU Promo, Achv ≥ 100%',
          timeline: `H-7 Sebelum ${nextMonthName}`,
        },
        {
          program: 'Skema Bundling Flush-Out + Item Margin Tinggi (Proteksi GM% Promo)',
          pic: 'MD Promo',
          targetKpi: 'GM% Promo ≥ 28%',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
        {
          program: 'Review Mingguan SKU <50% Achv & Audit Eksekusi POSM/Harga di Toko',
          pic: 'MKT & Store Ops',
          targetKpi: 'Konversi SKU <50% naik >75%',
          timeline: 'Tiap Kamis',
        },
      ],
    },
    4: {
      chapterNum: 4,
      slideNumber: 25,
      bannerTitle: 'Member Optimalization — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — MEMBER OPTIMALIZATION (VERSI APLIKASI)',
      keyFindings: [
        `Kontribusi Net Sales Member mencapai ${fmtPctTxt(mbrNsCont)} (kontribusi STD ${fmtPctTxt(mbrStdCont)}), menunjukkan daya beli member jauh di atas Non-Member.`,
        `APC Member bertumbuh ${fmtPctTxt(apcGrowthPct, true)} dibanding bulan lalu dengan Repeat Rate rata-rata ${fmtPctTxt(repeatRateAvg)}.`,
        `Sebanyak ${fmtPctTxt(oneTimeBuyerPct)} member aktif masih berada di segmen 1x belanja (One Time Buyer).`,
        `Porsi transaksi Non-Member masih ${fmtPctTxt(memberTables.contMbrTotalRow?.stdNonMbrContPct ?? 0)} dari total STD — peluang besar konversi pendaftaran member baru di kasir.`,
      ],
      conclusion:
        `Nilai belanja member sangat kuat, tetapi konversi One Time Buyer (1x → ≥2x) dan akuisisi member baru dari transaksi Non-Member menjadi ruang pertumbuhan terbesar CRM.`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Konversi Repeat Purchase (1x → 2x) & Akuisisi Kasir`,
      actionBullets: [
        `Jalankan automasi follow-up WA H+14 & H+25 dengan voucher khusus transaksi ke-2 untuk mengonversi 1x buyer.`,
        `Terapkan KPI wajib penawaran registrasi member di kasir pada outlet dengan kontribusi NS member <50%.`,
        `Segmentasi broadcast WA berbasis riwayat belanja (Kurma / Herbal / Haji-Umroh) & program Point Burning member >500 poin.`,
      ],
      actionItems: [
        {
          program: 'Automasi WA Follow-Up H+14/H+25 + Voucher Transaksi Ke-2 (Konversi 1x Buyer)',
          pic: 'CRM & CS Team',
          targetKpi: 'Repeat Rate naik +5 pp',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
        {
          program: 'Program Akuisisi Member Kasir (Target Transaksi Non-Member >Rp 150K)',
          pic: 'Store Ops & Kasir',
          targetKpi: 'Kontribusi NS Member ≥ 60%',
          timeline: 'Harian',
        },
        {
          program: 'Campaign Point Burning Khusus Member Saldo >500 Poin & Segmentasi WA',
          pic: 'CRM Lead',
          targetKpi: 'Redemption Rate ≥ 20%',
          timeline: `Minggu 2–3 ${nextMonthName}`,
        },
      ],
    },
    5: {
      chapterNum: 5,
      slideNumber: 31,
      bannerTitle: 'Marketplace — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — MARKETPLACE (VERSI APLIKASI)',
      keyFindings: [
        `Net Sales Marketplace MTD ${periodLabel} mencapai ${fmtJt(mpTotMtdNs)} (Achv ${fmtPctTxt(mpOverview[0].mtdAchNs)}, Growth LM ${fmtPctTxt(mpOverview[0].grtLmMtdNs, true)}, Growth LY ${fmtPctTxt(mpOverview[0].grtLyMtdNs, true)}) dan YTD ${fmtJt(mpTotYtdNs)}.`,
        `Kontribusi kanal YTD: Shopee ${fmtPctTxt(shopeeYtdRow.contPct)}, Tokopedia ${fmtPctTxt(topedYtdRow.contPct)}, dan TikTok Shop ${fmtPctTxt(tiktokYtdRow.contPct)} dengan Net Settlement MTD ${fmtJt(mpTotMtdSettlement)} (Rasio Biaya ${fmtPctTxt(mpOverview[0].mtdFeeRatioPct)}).`,
        `Iklan Shopee YTD menghasilkan sales ${fmtJt(ytdAdsRow?.adsSales || 0)} (kontribusi ${fmtPctTxt(ytdAdsRow?.contPct ?? 0)}) dengan Cost Ratio (CR%) di ${fmtPctTxt(ytdAdsRow?.crPct ?? 0)}.`,
        `Penjualan Live MTD tercatat ${fmtJt(mpLiveTotRow?.cmLive || 0)} (Achv Target 40% Live: ${fmtPctTxt(mpLiveTotRow?.target40AchPct ?? 0)}) ditambah Video & Affiliate ${fmtJt((mpLiveTotRow?.cmVideo || 0) + (mpLiveTotRow?.cmAffiliate || 0))}.`,
      ],
      conclusion:
        `Shopee tetap menjadi motor utama omzet online, namun pengendalian rasio biaya platform (${fmtPctTxt(mpOverview[0].mtdFeeRatioPct)}), konsistensi Live Streaming, serta akselerasi Tokopedia & TikTok Shop menjadi kunci profitabilitas bersih (Net Settlement).`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Scale-Up Live & Affiliate, Efisiensi Biaya Platform & Multi-Channel Growth`,
      actionBullets: [
        `Tingkatkan jam tayang Shopee Live & TikTok Live di jam prime-time dengan voucher eksklusif live & flash bundling.`,
        `Optimasi Iklan Shopee ke SKU ROAS tertinggi, pangkas keyword boros, dan pantau Rasio Biaya Platform agar Net Settlement optimal.`,
        `Reaktivasi katalog, harga kompetitif, dan campaign promo bulanan di Tokopedia & TikTok Shop.`,
      ],
      actionItems: [
        {
          program: 'Scale-Up Jadwal Shopee Live & TikTok Live Prime-Time + Flash Bundling Kurma',
          pic: 'MP Host & Ops',
          targetKpi: 'Kontribusi Live ≥ 35–40%',
          timeline: 'Harian (2 Sesi/Hari)',
        },
        {
          program: 'Audit Biaya Platform (Admin/Voucher/Iklan) & Optimasi Keyword ROAS Tertinggi',
          pic: 'MP Performance',
          targetKpi: `CR Iklan < 3% · Rasio Biaya < ${Math.max(10, Math.round(mpOverview[0].mtdFeeRatioPct || 14))}%`,
          timeline: 'Evaluasi Mingguan',
        },
        {
          program: 'Akselerasi Katalog & Program Affiliate TikTok Shop + Campaign Tokopedia',
          pic: 'MP Specialist',
          targetKpi: 'Sales Non-Shopee +20% MoM',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
      ],
    },
    6: {
      chapterNum: 6,
      slideNumber: 36,
      bannerTitle: 'Digital Marketing — Action Plan',
      sectionHeading: 'ANALISA & ACTION PLAN — DIGITAL MARKETING (VERSI APLIKASI)',
      keyFindings: [
        `Instagram ${periodLabel} mencatat Followers ${Math.round(igLatest?.followers || 0).toLocaleString('id-ID')}, Reach ${Math.round(igLatest?.reach || 0).toLocaleString('id-ID')}, dan Account Engaged ${Math.round(igLatest?.engaged || 0).toLocaleString('id-ID')}.`,
        googleDigitalMarketing.hasData
          ? `Google Business Profile (GMB) membukukan ${gCurr.totals.totalViews.toLocaleString('id-ID')} Total Views (MoM ${fmtPctTxt(gViewsMom, true)}) dan ${gCurr.totals.directionRequests.toLocaleString('id-ID')} Permintaan Rute (MoM ${fmtPctTxt(gRuteMom, true)}, LY ${fmtPctTxt(gRuteLy, true)}).`
          : `Kanal Google Business Profile (GMB) siap diintegrasikan langsung dari menu CRM › Digital Marketing › Google untuk memantau Views, Rute, Telepon & Klik Web per outlet.`,
        googleDigitalMarketing.topOutletByRute
          ? `Outlet dengan intent kunjungan tertinggi di Google Maps adalah ${googleDigitalMarketing.topOutletByRute.outletName} (${googleDigitalMarketing.topOutletByRute.currRute.toLocaleString('id-ID')} Rute · ${googleDigitalMarketing.topOutletByRute.currViews.toLocaleString('id-ID')} Views), sementara ${googleDigitalMarketing.weakestOutletByRute?.outletName || 'outlet lain'} perlu optimasi profil & ulasan.`
          : `Interaksi langsung Google Maps (Permintaan Rute, Telepon ${gCurr.totals.callClicks.toLocaleString('id-ID')}, & Situs Web ${gCurr.totals.websiteClicks.toLocaleString('id-ID')}) merupakan penggerak langsung kunjungan toko fisik (STD).`,
        `Pergeseran strategi konten dari foto katalog ke Video Experience & Storytelling (5 Pilar) memperkuat awareness organik dan konversi omnichannel.`,
      ],
      conclusion:
        `Sinergi Social Media (Instagram Reels & Storytelling) dengan Google Business Profile (Local SEO & Permintaan Rute ke 6 Outlet) menjadi jembatan utama mengubah audiens digital menjadi traffic kunjungan toko (STD) dan order marketplace.`,
      actionFocus: `Fokus ${nextMonthName} ${nextMonthShortYY}: Konten 5 Pilar Storytelling + Optimasi Local SEO Google Maps 6 Outlet`,
      actionBullets: [
        `Produksi rutin 3–4 Reels/minggu (Product, Quality, Price, Store, Story) dengan CTA jelas ke Google Maps outlet & link Shopee.`,
        `Optimasi rutin Google Business Profile (post promo mingguan, foto toko terbaru, balas 100% ulasan, & dorong review bintang 5 di ${googleDigitalMarketing.weakestOutletByRute?.outletName || 'seluruh outlet'}).`,
        `Pantau tren 3 bulan & LY untuk Reach, Engagement, GMB Views, dan Permintaan Rute secara mingguan.`,
      ],
      actionItems: [
        {
          program: 'Produksi 3–4 Video Reels/Minggu (5 Pilar Storytelling) dengan CTA Lokasi Toko & Marketplace',
          pic: 'Content & Creative',
          targetKpi: 'Reach & Engagement +20% MoM',
          timeline: `Minggu 1–4 ${nextMonthName}`,
        },
        {
          program: `Optimasi GMB 6 Outlet (Update Promo Mingguan + Program Review Bintang 5 di ${googleDigitalMarketing.weakestOutletByRute?.outletName || 'Outlet Prioritas'})`,
          pic: 'Digital MKT & Store',
          targetKpi: 'Permintaan Rute GMB +15% MoM',
          timeline: 'Tiap Pekan',
        },
        {
          program: 'Integrasi Tracking 3 Bulan & LY (IG, Meta, TikTok, Google GMB & Search) vs STD Toko',
          pic: 'Digital MKT Lead',
          targetKpi: '100% Data Ter-update Tiap Bulan',
          timeline: 'Tgl 1–3 Tiap Bulan',
        },
      ],
    },
  };

  // ==================== AUTO-GENERATED INSIGHTS FOR ALL 37 SLIDES ====================
  const accDeptRow =
    departmentRows.find((r) => !r.isTotal && /ACCESSOR|RELIGIO/i.test(r.name)) ??
    accReligiousRows[accReligiousRows.length - 1];

  const autoInsights: Record<number, string> = {
    3: [
      `• Net Sales ALL bulan ${periodLabel} pencapaian ${fmtPctTxt(allOv.achMtdNs)} dari target, dan YTD pencapaian ${fmtPctTxt(allOv.achYtdNs)}.`,
      `• Gross Profit bulan ${periodLabel} mencapai ${fmtPctTxt(allOv.achMtdGp)} dari target (%GM ${fmtPctTxt(allOv.mtdCm.gmPct)}), dan YTD pencapaian ${fmtPctTxt(allOv.achYtdGp)}.`,
      `• Same Store pencapaian NS ${fmtPctTxt(ssOv.achMtdNs)} (MTD) / ${fmtPctTxt(ssOv.achYtdNs)} (YTD), GP ${fmtPctTxt(ssOv.achMtdGp)} (MTD) / ${fmtPctTxt(ssOv.achYtdGp)} (YTD).`,
      `• New Store pencapaian NS ${fmtPctTxt(nsOv.achMtdNs)} (MTD) / ${fmtPctTxt(nsOv.achYtdNs)} (YTD), GP ${fmtPctTxt(nsOv.achMtdGp)} (MTD) / ${fmtPctTxt(nsOv.achYtdGp)} (YTD).`,
    ].join('\n'),
    5: [
      `• Dept. ${topDept?.name || 'Kurma'} berkontribusi ${fmtPctTxt(topDept?.contNs ?? 0)} dengan pencapaian NS ${fmtPctTxt(topDept?.achvNs ?? null)} dari target, GP ${fmtPctTxt(topDept?.achvGp ?? null)} dan GM% ${fmtPctTxt(topDept?.cmGmPct ?? 0)}.`,
      `• Acc.&Rel.Needs mencetak NS ${fmtJt(accDeptRow?.cmNs || 0)} (Achv ${fmtPctTxt(accDeptRow?.achvNs ?? null)}) dan GM% ${fmtPctTxt(accDeptRow?.cmGmPct ?? 0)} (Growth LY ${fmtPctTxt(accDeptRow?.grtLyGmPct ?? null, true)}).`,
      `• Overall, pencapaian Same Store ${fmtPctTxt(departmentRows[departmentRows.length - 1]?.achvNs ?? null)}, perlu penguatan program penarik traffic agar customer datang dan berbelanja ke toko.`,
    ].join('\n'),
    6: [
      `• Varian unggulan ${topKurma?.name || 'Kurma Ajwa'} menyumbang ${fmtPctTxt(topKurma?.contNs ?? 0)} dari total kategori Kurma (NS ${fmtJt(topKurma?.cmNs || 0)}, Growth LY ${fmtPctTxt(topKurma?.grtLyNs ?? null, true)}).`,
      `• Total penjualan Kategori Kurma Exist Store mencapai ${fmtJt(kurmaRows[kurmaRows.length - 1]?.cmNs || 0)} (Achv ${fmtPctTxt(kurmaRows[kurmaRows.length - 1]?.achvNs ?? null)}) dengan GP ${fmtJt(kurmaRows[kurmaRows.length - 1]?.cmGp || 0)}.`,
      `• Overall %GM Kategori Kurma berada di ${fmtPctTxt(kurmaRows[kurmaRows.length - 1]?.cmGmPct ?? 0)} (Target ${fmtPctTxt(kurmaRows[kurmaRows.length - 1]?.targetGmPct ?? 0)}) — jaga ketersediaan stok & akurasi harga jual/AVG cost.`,
    ].join('\n'),
    7: [
      `• Kategori utama ${topAcc?.name || 'Religious Needs'} menyumbang ${fmtPctTxt(topAcc?.contNs ?? 0)} dengan NS ${fmtJt(topAcc?.cmNs || 0)} (Achv ${fmtPctTxt(topAcc?.achvNs ?? null)}).`,
      `• Dept. Acc & Religious mencatat total NS ${fmtJt(accReligiousRows[accReligiousRows.length - 1]?.cmNs || 0)} dan %GM ${fmtPctTxt(accReligiousRows[accReligiousRows.length - 1]?.cmGmPct ?? 0)} — perlu perhatian khusus pada lini kategori yang mengalami penurunan.`,
    ].join('\n'),
    8: [
      `• Pencapaian GM% berada di ${fmtPctTxt(totalRoleRow?.cmGmPct ?? 0)} vs Budget ${fmtPctTxt(totalRoleRow?.budgetGmPct ?? 0)} (Achv ${fmtPctTxt(safeDivPct(totalRoleRow?.cmGmPct ?? 0, totalRoleRow?.budgetGmPct ?? 0))}), dipengaruhi pergeseran kontribusi NS "Complementary" (${fmtPctTxt(compRole?.contCm ?? 0)}) dan "Image Builder".`,
      `• Fokus perbaikan: kendalikan porsi penjualan item flushout ber-GM kecil dan optimalkan bauran item Complementary & Destination.`,
    ].join('\n'),
    9: `Dari hasil simulasi program ${nextMonthName} ${nextMonthShortYY}, diarahkan untuk meningkatkan kontribusi Complementary dan menjaga pertumbuhan NS Cash Profit dibanding LM maupun LY.`,
    10: [
      `• Program Traffic Generator difokuskan untuk mendatangkan traffic kunjungan ke toko, sedangkan program lainnya berfokus pada item ber-GM% tinggi untuk menaikkan APC dan GM%.`,
      `• Selain program promo, item dengan GM% tinggi akan difokuskan pada flow layout dan display/planogram toko.`,
    ].join('\n'),
    11: formatActionPlanText(actionPlans[1]),
    14: [
      `• STD ${periodLabel} tercatat ${totStd26.toLocaleString('id-ID')} transaksi (Growth vs ${ly1Year}: ${fmtPctTxt(safeGrowthPct(totStd26, totStd25), true)}), dengan perhatian utama pada segmen transaksi Rp 100K–1JT.`,
      `• ${bestStdOutlet?.outlet || 'Gresik'} mencatat performa pertumbuhan terbaik (${fmtPctTxt(bestStdOutlet?.grtLy ?? null, true)}), sementara ${weakStdOutlet?.outlet || 'Nyamplungan'} (${fmtPctTxt(weakStdOutlet?.grtLy ?? null, true)}) menjadi prioritas recovery transaksi.`,
    ].join('\n'),
    15: formatActionPlanText(actionPlans[2]),
    17: [
      `• Secara keseluruhan Sales Promo ${periodLabel} mencapai ${fmtJt(totPromoRow?.actualNs || 0)} atau ${fmtPctTxt(totPromoRow?.achNs ?? null)} dari target, dengan kontribusi ${fmtPctTxt(totPromoRow?.contPct ?? 0)} terhadap total sales.`,
      `• Mekanisme ${bestPromoMech?.mechanism || 'Product Hero'} menjadi kontributor terbesar dengan Sales ${fmtJt(bestPromoMech?.actualNs || 0)} (Achv ${fmtPctTxt(bestPromoMech?.achNs ?? null)}).`,
      `• Dari sisi profit, GP Total Promo mencapai ${fmtJt(totPromoRow?.actualGp || 0)} (%GM ${fmtPctTxt(totPromoRow?.gmPct ?? 0)}).`,
    ].join('\n'),
    18: [
      `• Performa Product Focus mencatat ${fmtJt(productFocusRows[productFocusRows.length - 1]?.cmNs || 0)} (Achv ${fmtPctTxt(productFocusRows[productFocusRows.length - 1]?.achNs ?? null)}), sedangkan Product Hero mencapai ${fmtJt(productHeroRows[productHeroRows.length - 1]?.cmNs || 0)} (Achv ${fmtPctTxt(productHeroRows[productHeroRows.length - 1]?.achNs ?? null)}).`,
      `• Pastikan stok pengaman (safety stock) pada top SKU kontributor utama tetap terjaga dan evaluasi SKU dengan pencapaian di bawah 50%.`,
    ].join('\n'),
    19: [
      `• Promo Bundling (Buy 2 Get 1 Free) mencatat penjualan ${fmtJt(bundlingRows[bundlingRows.length - 1]?.cmNs || 0)} (Achv ${fmtPctTxt(bundlingRows[bundlingRows.length - 1]?.achNs ?? null)}) untuk mempercepat perputaran stok prioritas.`,
      `• Promo Tebus Murah / Push APC membukukan ${fmtJt(pushApcRows[pushApcRows.length - 1]?.cmNs || 0)} dengan kontrol ketat terhadap dampak GP & HPP.`,
    ].join('\n'),
    20: formatActionPlanText(actionPlans[3]),
    22: [
      `• Member telah menjadi kontributor NS sebesar ${fmtPctTxt(mbrNsCont)} (Existing ${fmtPctTxt(memberTables.contMbrTotalRow?.nsExistingContPct ?? 0)}, New ${fmtPctTxt(memberTables.contMbrTotalRow?.nsNewContPct ?? 0)}), sementara kontribusinya terhadap STD sebesar ${fmtPctTxt(mbrStdCont)}.`,
      `• STD Non Member sebesar ${fmtPctTxt(memberTables.contMbrTotalRow?.stdNonMbrContPct ?? 0)} menunjukkan performa akuisisi member di kasir masih perlu diperkuat pada ${periodLabel}.`,
      `• Outlet dengan kontribusi NS member di bawah 50% menjadi prioritas utama aktivasi pendaftaran member baru.`,
    ].join('\n'),
    23: [
      `• Basis pelanggan saat ini masih didominasi oleh One Time Buyer (${fmtPctTxt(oneTimeBuyerPct)}).`,
      `• Rata-rata Repeat Rate bulanan berada di ${fmtPctTxt(repeatRateAvg)} dengan rata-rata frekuensi ${(memberTables.monthlyRepeatAvgRow?.avgFrekuensi || 0).toFixed(1)}x/bulan.`,
    ].join('\n'),
    24: [
      `• Rata-rata nilai belanja per pelanggan (APC) menunjukkan pertumbuhan ${fmtPctTxt(apcGrowthPct, true)} dibanding bulan lalu.`,
      `• Total member yang berbelanja tercatat ${Math.round(momTotalRow?.currCount || 0).toLocaleString('id-ID')} member (${fmtPctTxt(oneTimeBuyerPct)} masih di segmen 1x belanja).`,
    ].join('\n'),
    25: formatActionPlanText(actionPlans[4]),
    27: [
      `• Pencapaian Net Sales Marketplace ${periodLabel} sebesar ${fmtJt(mpTotMtdNs)} (Achv ${fmtPctTxt(mpOverview[0].mtdAchNs)} · Growth LY ${fmtPctTxt(mpOverview[0].grtLyMtdNs, true)}), dengan YTD ${fmtJt(mpTotYtdNs)} (Achv ${fmtPctTxt(mpOverview[0].ytdAchNs)}).`,
      `• Net Settlement YTD tercatat ${fmtJt(mpTotYtdSettlement)} (Total Biaya Platform ${fmtJt(mpTotYtdFees)} · Rasio Biaya ${fmtPctTxt(mpOverview[0].ytdFeeRatioPct)}), dimotori Shopee (${fmtPctTxt(shopeeYtdRow.contPct)}), Tokopedia (${fmtPctTxt(topedYtdRow.contPct)}), dan TikTok Shop (${fmtPctTxt(tiktokYtdRow.contPct)}).`,
    ].join('\n'),
    28: [
      `• Breakdown aktual ${periodLabel}: Shopee ${fmtJt(mpToolsSummary.shopeeTotal)} (Iklan ${fmtJt(mpToolsSummary.shopeeAds)}, Live ${fmtJt(mpToolsSummary.shopeeLive)}, Organik ${fmtJt(mpToolsSummary.shopeeOrganic)}), Tokopedia ${fmtJt(mpToolsSummary.tokopediaTotal)}, TikTok Shop ${fmtJt(mpToolsSummary.tiktokTotal)}.`,
      `• Total Biaya Marketplace ${periodLabel} sebesar ${fmtJt(mpToolsSummary.totalFees)} (${fmtPctTxt(mpToolsSummary.feeRatioPct)} dari NS) sehingga Net Settlement bersih tercatat ${fmtJt(mpToolsSummary.netSettlement)}.`,
    ].join('\n'),
    29: [
      `• Performa Iklan Shopee YTD ${year} membukukan sales iklan sebesar ${fmtJt(ytdAdsRow?.adsSales || 0)} dengan konversi order ${fmtPctTxt(ytdAdsRow?.convOrderPct ?? 0)} dan kontribusi ${fmtPctTxt(ytdAdsRow?.contPct ?? 0)} terhadap total penjualan Shopee.`,
      `• Rasio biaya iklan (CR%) terjaga di ${fmtPctTxt(ytdAdsRow?.crPct ?? 0)} dengan total biaya iklan YTD ${fmtJt(ytdAdsRow?.adsCost || 0)}.`,
    ].join('\n'),
    30: [
      `• Total penjualan Live Streaming ${periodLabel} mencapai ${fmtJt(mpLiveTotRow?.cmLive || 0)} (Pencapaian Target 40% Live: ${fmtPctTxt(mpLiveTotRow?.target40AchPct ?? 0)}), ditambah kanal Video & Affiliate sebesar ${fmtJt((mpLiveTotRow?.cmVideo || 0) + (mpLiveTotRow?.cmAffiliate || 0))}.`,
      `• Akselerasi jadwal live prime-time di Shopee Live & TikTok Live serta perluasan kreator affiliate wajib terus dipantau mingguan.`,
    ].join('\n'),
    31: formatActionPlanText(actionPlans[5]),
    33: [
      `• Reach Instagram ${periodLabel} tercatat ${Math.round(igLatest?.reach || 0).toLocaleString('id-ID')} dengan Account Engaged ${Math.round(igLatest?.engaged || 0).toLocaleString('id-ID')} sehingga perlu penguatan konten video konsisten untuk menjaga awareness.`,
      `• Followers berada di level ${Math.round(igLatest?.followers || 0).toLocaleString('id-ID')} — fokus berikutnya adalah meningkatkan reach sekaligus mengonversi engagement menjadi pertumbuhan followers dan traffic ke profile/store.`,
    ].join('\n'),
    34: [
      'KONDISI SEBELUMNYA',
      'Aktivitas konten Digital Marketing sebelumnya lebih banyak berfokus pada:',
      '• Konten promosi dalam format foto.',
      '• Konten informasi/fakta dalam format foto.',
      '• Fokus pada konsistensi posting dan pertumbuhan followers.',
      '',
      `STRATEGI KONTEN ${nextMonthName.toUpperCase()}`,
      'DARI "INFORMASI" → "EXPERIENCE & STORYTELLING"',
      'Konten video akan lebih banyak menampilkan:',
      'PRODUCT — Mengenalkan produk secara lebih detail, karakteristik, manfaat, dan pilihan produk.',
      'QUALITY — Menunjukkan kualitas produk secara nyata sehingga audience lebih memahami value produk yang ditawarkan.',
      'PRICE — Mengkomunikasikan harga dan value secara lebih menarik dan mudah dipahami.',
      'STORE — Menampilkan kondisi toko, suasana, kelengkapan produk, pelayanan, serta pengalaman customer saat berbelanja.',
      'STORY — Mengemas informasi produk dan toko melalui storytelling yang lebih natural dan menarik untuk ditonton.',
    ].join('\n'),
    35: googleDigitalMarketing.hasData
      ? [
          `• Google Business Profile (GMB) ${periodLabel} meraih ${gCurr.totals.totalViews.toLocaleString('id-ID')} Total Views (Penelusuran ${gCurr.totals.searchViews.toLocaleString('id-ID')} · Maps ${gCurr.totals.mapsViews.toLocaleString('id-ID')}, MoM ${fmtPctTxt(gViewsMom, true)}) dengan ${gCurr.totals.directionRequests.toLocaleString('id-ID')} Permintaan Rute (MoM ${fmtPctTxt(gRuteMom, true)}).`,
          `• Outlet dengan permintaan rute tertinggi: ${googleDigitalMarketing.topOutletByRute?.outletName || '-'} (${(googleDigitalMarketing.topOutletByRute?.currRute || 0).toLocaleString('id-ID')} rute) dan total aksi langsung ${gCurr.totals.totalActions.toLocaleString('id-ID')} (Telepon ${gCurr.totals.callClicks.toLocaleString('id-ID')} · Web ${gCurr.totals.websiteClicks.toLocaleString('id-ID')}).`,
        ].join('\n')
      : `• Belum ada data Google Business Profile (GMB) / Search Ads pada periode ${periodLabel}. Import file performa GMB pada menu CRM › Digital Marketing › Google agar tabel & grafik otomatis terisi.`,
    36: formatActionPlanText(actionPlans[6]),
  };

  // ==================== SLIDE READINESS CHECKLIST (ALL 37 SLIDES) ====================
  const hasSalesData = allOv.mtdCm.ns > 0 || allOv.ytdCy.ns > 0;
  const hasTxDetail = transactions.length > 0;
  const hasPromoData = kkpRows.length > 0;
  const hasMemberData = erpMemberDataset.invoices.length > 0;
  const hasMpData = mpTotYtdNs > 0 || mpTotMtdNs > 0;
  const hasIgData =
    Boolean(enrichedMarketing.instagramChartImageDataUrl) ||
    enrichedMarketing.instagramMonthly.some((r) => r.reach > 0 || r.engaged > 0 || r.followers > 0);
  const hasFeedData = Boolean(enrichedMarketing.instagramFeedImageDataUrl);

  const slidesMeta: SlideMetadataItem[] = [
    { slideNumber: 1, chapter: 'Cover', title: `Cover — MD & Marketing Report ${periodLabel}`, hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Background hitam arabesque, Logo Shield kanan atas & Footer' },
    { slideNumber: 2, chapter: '1. Sales Performance', title: 'Divider 1 — 1.Sales Performance', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 1 aktif putih tebal)' },
    { slideNumber: 3, chapter: '1. Sales Performance', title: `Sales Performance ${periodLabel}`, hasInsightBox: true, sourceType: 'auto-db', status: hasSalesData ? 'ready' : 'partial', summaryHint: `All Store MTD: ${fmtJt(allOv.mtdCm.ns)} (Achv ${fmtPctTxt(allOv.achMtdNs)})` },
    { slideNumber: 4, chapter: '1. Sales Performance', title: 'Growth Exist Store (Q1–Q3, LM, Curr & Total)', hasInsightBox: false, sourceType: 'auto-db', status: hasSalesData ? 'ready' : 'partial', summaryHint: `Same Store YTD: ${fmtJt(ssOv.ytdCy.ns)}` },
    { slideNumber: 5, chapter: '1. Sales Performance', title: 'Performance Department Same Store', hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: `Top Dept: ${topDept?.name || '-'} (${fmtPctTxt(topDept?.contNs ?? 0)})` },
    { slideNumber: 6, chapter: '1. Sales Performance', title: 'Performance Cat. Kurma Same Store', hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: `Top Subdepartment: ${topKurma?.name || '-'}` },
    { slideNumber: 7, chapter: '1. Sales Performance', title: 'Performance Cat. Accessories Same Store', hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: `Top Category: ${topAcc?.name || '-'}` },
    { slideNumber: 8, chapter: '1. Sales Performance', title: 'GM% Performance (Product Role & Mingguan)', hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: `Total %GM: ${fmtPctTxt(totalRoleRow?.cmGmPct ?? 0)}` },
    { slideNumber: 9, chapter: '1. Sales Performance', title: `Program GM% ${nextMonthName} ${nextMonthShortYY} (Role & Program)`, hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: 'Simulasi Role & Program GM% bulan berikutnya' },
    { slideNumber: 10, chapter: '1. Sales Performance', title: `Program GM% ${nextMonthName} ${nextMonthShortYY} (Detail SKU)`, hasInsightBox: true, sourceType: 'auto-db', status: hasPromoData ? 'ready' : 'partial', summaryHint: 'Daftar SKU Traffic Generator, Push APC & Buy 2 Get 1' },
    { slideNumber: 11, chapter: '1. Sales Performance', title: 'Sales Performance — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 1)' },

    { slideNumber: 12, chapter: '2. STD', title: 'Divider 2 — 2.STD', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 2 aktif putih tebal)' },
    { slideNumber: 13, chapter: '2. STD', title: 'Sales Performance Store (SPD, STD & APC)', hasInsightBox: false, sourceType: 'auto-db', status: hasSalesData ? 'ready' : 'partial', summaryHint: `All Store SPD: ${fmtJt(spdSummary[2].spdActual)}/hr` },
    { slideNumber: 14, chapter: '2. STD', title: 'Kinerja STD (Versi Hijriyah)', hasInsightBox: true, sourceType: 'auto-db', status: hasTxDetail ? 'ready' : 'partial', summaryHint: `Total STD: ${totStd26.toLocaleString('id-ID')} struk` },
    { slideNumber: 15, chapter: '2. STD', title: 'STD Performance — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 2)' },

    { slideNumber: 16, chapter: '3. Promo Performance', title: 'Divider 3 — 3.Promo Performance', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 3 aktif putih tebal)' },
    { slideNumber: 17, chapter: '3. Promo Performance', title: 'Promo Performance (Sales Rp & GP)', hasInsightBox: true, sourceType: 'auto-db', status: hasPromoData ? 'ready' : 'partial', summaryHint: `Total Promo: ${fmtJt(totPromoNs)}` },
    { slideNumber: 18, chapter: '3. Promo Performance', title: 'Breakdown Per Promo (Product Focus & Hero)', hasInsightBox: true, sourceType: 'auto-db', status: hasPromoData ? 'ready' : 'partial', summaryHint: 'Split Sales Rp | GP | GM% per SKU' },
    { slideNumber: 19, chapter: '3. Promo Performance', title: 'Breakdown Per Promo (Bundling & Tebus Murah)', hasInsightBox: true, sourceType: 'auto-db', status: hasPromoData ? 'ready' : 'partial', summaryHint: 'Buy 2 Get 1 Free & Tebus Murah / Push APC' },
    { slideNumber: 20, chapter: '3. Promo Performance', title: 'Promo Performance — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 3)' },

    { slideNumber: 21, chapter: '4. Member Optimalization', title: 'Divider 4 — 4.Member Optimalization', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 4 aktif putih tebal)' },
    { slideNumber: 22, chapter: '4. Member Optimalization', title: 'Kontribusi Member to STD & NS', hasInsightBox: true, sourceType: 'auto-db', status: hasMemberData ? 'ready' : 'partial', summaryHint: `Kontribusi NS Member: ${fmtPctTxt(mbrNsCont)}` },
    { slideNumber: 23, chapter: '4. Member Optimalization', title: 'Data Frekuensi Belanja Member', hasInsightBox: true, sourceType: 'auto-db', status: hasMemberData ? 'ready' : 'partial', summaryHint: `Repeat Rate: ${fmtPctTxt(repeatRateAvg)}` },
    { slideNumber: 24, chapter: '4. Member Optimalization', title: 'Target Peningkatan Frekuensi Member', hasInsightBox: true, sourceType: 'auto-db', status: hasMemberData ? 'ready' : 'partial', summaryHint: `APC Growth: ${fmtPctTxt(apcGrowthPct, true)}` },
    { slideNumber: 25, chapter: '4. Member Optimalization', title: 'Member Optimalization — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 4)' },

    { slideNumber: 26, chapter: '5. Marketplace', title: 'Divider 5 — 5.Marketplace', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 5 aktif putih tebal)' },
    { slideNumber: 27, chapter: '5. Marketplace', title: 'Performance Summary (Marketplace MTD, YTD & Fees)', hasInsightBox: true, sourceType: 'auto-db', status: hasMpData ? 'ready' : 'partial', summaryHint: `MTD: ${fmtJt(mpTotMtdNs)} · YTD: ${fmtJt(mpTotYtdNs)} · Settlement: ${fmtJt(mpTotYtdSettlement)}` },
    { slideNumber: 28, chapter: '5. Marketplace', title: 'Marketing Tools & Fees Breakdown (Live Data)', hasInsightBox: true, sourceType: 'auto-db', status: hasMpData ? 'ready' : 'partial', summaryHint: `Shopee ${fmtPctTxt(shopeeYtdRow.contPct)} · Tokopedia ${fmtPctTxt(topedYtdRow.contPct)} · TikTok ${fmtPctTxt(tiktokYtdRow.contPct)}` },
    { slideNumber: 29, chapter: '5. Marketplace', title: 'Marketing Tools Performance (Iklan Shopee)', hasInsightBox: true, sourceType: 'auto-db', status: hasMpData ? 'ready' : 'partial', summaryHint: `CR% YTD: ${fmtPctTxt(ytdAdsRow?.crPct ?? 0)}` },
    { slideNumber: 30, chapter: '5. Marketplace', title: 'Marketing Tools Performance (Live, Video & Affiliate)', hasInsightBox: true, sourceType: 'auto-db', status: hasMpData ? 'ready' : 'partial', summaryHint: `Live MTD: ${fmtJt(mpLiveTotRow?.cmLive || 0)} · Video/Aff: ${fmtJt((mpLiveTotRow?.cmVideo || 0) + (mpLiveTotRow?.cmAffiliate || 0))}` },
    { slideNumber: 31, chapter: '5. Marketplace', title: 'Marketplace — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 5)' },

    { slideNumber: 32, chapter: '6. Digital Marketing', title: 'Divider 6 — 6.Digital Marketing', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Daftar 6 Bab (Bab 6 aktif putih tebal)' },
    { slideNumber: 33, chapter: '6. Digital Marketing', title: `Digital Marketing: Instagram Trend ${periodLabel}`, hasInsightBox: true, sourceType: 'hybrid', status: hasIgData ? 'ready' : 'needs-input', summaryHint: 'Grafik Combo Followers + Reach + Engaged + Tabel Bawah' },
    { slideNumber: 34, chapter: '6. Digital Marketing', title: 'Evaluasi & Strategi Konten Digital Marketing', hasInsightBox: true, sourceType: 'manual-visual', status: hasFeedData ? 'ready' : 'partial', summaryHint: 'Strategi 5 Pilar Konten + Grid Feed Instagram 3×3' },
    { slideNumber: 35, chapter: '6. Digital Marketing', title: `Digital Marketing: Google Business Profile (${periodLabel})`, hasInsightBox: true, sourceType: 'auto-db', status: googleDigitalMarketing.hasData ? 'ready' : 'partial', summaryHint: googleDigitalMarketing.hasData ? `Total Views: ${gCurr.totals.totalViews.toLocaleString('id-ID')} · Rute: ${gCurr.totals.directionRequests.toLocaleString('id-ID')}` : 'Sinkron dari CRM › Digital Marketing › Google' },
    { slideNumber: 36, chapter: '6. Digital Marketing', title: 'Digital Marketing — Action Plan', hasInsightBox: true, sourceType: 'auto-db', status: 'ready', summaryHint: 'Analisa & Action Plan Prioritas Versi Aplikasi (Bab 6)' },

    { slideNumber: 37, chapter: 'Closing', title: 'Closing — TERIMA KASIH', hasInsightBox: false, sourceType: 'cover-divider', status: 'ready', summaryHint: 'Background gelombang emas, Logo Shield kanan atas & Footer' },
  ];

  return {
    year,
    month,
    periodKey,
    periodLabel,
    periodLabelUpper,
    lmLabel,
    ly1Year,
    ly2Year,
    generatedAtISO: new Date().toISOString(),
    salesOverview,
    sameStorePeriods,
    sameStoreBranches,
    departmentRows,
    kurmaRows,
    accReligiousRows,
    roleGmRows,
    spdSummary,
    spdBranches,
    hijriRangeSummary,
    hijriOutletRanges,
    promoSummary,
    storeCompItem,
    storeCompOutlets,
    trafficGenRows,
    productFocusRows,
    productHeroRows,
    potonganHargaSummary,
    bundlingRows,
    pushApcRows,
    memberTables,
    mpOverview,
    mpChannelQuarters,
    mpDeptRows,
    shopeeAdsRows,
    mpToolsSummary,
    mpLiveRows,
    marketingInput: enrichedMarketing,
    googleDigitalMarketing,
    actionPlans,
    autoInsights,
    slidesMeta,
  };
}
