import { apiFetch, isDbConnected } from '../lib/apiClient';
import { idbGet, idbSet } from './indexedDb';
import {
  addDaysUTCISO,
  formatMasehiDisplay,
  masehiToHijri,
  resolveMappedLyDate,
} from './hijriCalendar';
import { HijriCalendarEntry } from '../types/retail';
import { globalLoading } from './globalLoading';

export type MarketplaceChannel = 'shopee' | 'tokopedia' | 'tiktok';
export type MarketplaceChannelFilter = 'all' | MarketplaceChannel;
export type MarketplaceCalendarMode = 'masehi' | 'hijriyah';
export type MarketplaceGranularity = 'daily' | 'weekly' | 'monthly' | 'ytd';
export type MarketplacePeriodPreset = 'mtd' | 'ytd' | 'custom';
export type MarketplaceTrendMode = 'mtm' | 'dtd';
export type MarketplaceOrderStatusMode = 'paid' | 'created';
export type MarketplaceContentType = 'live' | 'video' | 'affiliate';

export const MARKETPLACE_CHANNELS: Array<{
  id: MarketplaceChannel;
  label: string;
  shortLabel: string;
  colorHex: string;
}> = [
  { id: 'shopee', label: 'Shopee', shortLabel: 'Shopee', colorHex: '#EE4D2D' },
  { id: 'tokopedia', label: 'Tokped / TikTok', shortLabel: 'Tokped/TikTok', colorHex: '#10B981' },
];

export function normalizeMarketplaceChannel(ch: MarketplaceChannel): 'shopee' | 'tokopedia' {
  return ch === 'shopee' ? 'shopee' : 'tokopedia';
}

export function formatMarketplaceChannelLabel(ch: MarketplaceChannel | MarketplaceChannelFilter): string {
  if (ch === 'all') return 'Semua Marketplace';
  return ch === 'shopee' ? 'Shopee' : 'Tokped / TikTok';
}

export const MASEHI_MONTH_NAMES_ID = [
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

export const MASEHI_MONTH_SHORT_ID = [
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

export const MASEHI_MONTH_SHORT_EN = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export interface MarketplaceTrafficSources {
  productPage: number;
  live: number;
  video: number;
  affiliate: number;
  ads: number;
  search?: number;
  recommendation?: number;
  shop?: number;
  cart?: number;
}

export interface MarketplaceCostBreakdown {
  adminFee: number;
  shippingServiceFee: number;
  promoVoucherFee: number;
  adsFee: number;
  otherFee: number;
  netSettlement: number;
  hasImportedCosts?: boolean;
}

export interface MarketplaceDailyRecord {
  id: string; // `${channel}::${dateISO}`
  channel: MarketplaceChannel;
  dateISO: string; // YYYY-MM-DD
  grossSales: number; // Pesanan Dibuat
  grossOrders: number;
  netSales: number; // Pesanan Dibayar
  paidOrders: number;
  readySales?: number; // Pesanan Siap Dikirim
  readyOrders?: number;
  visitors: number;
  productClicks: number;
  productViews: number;
  conversionRatePct: number;
  cancelledOrders: number;
  cancelledSales: number;
  returnedOrders: number;
  returnedSales: number;
  buyers: number;
  newBuyers: number;
  existingBuyers: number;
  repeatBuyerRatePct: number;
  sources: MarketplaceTrafficSources;
  costs: MarketplaceCostBreakdown;
  apcOverride?: number;
}

export interface MarketplaceHourlyRecord {
  id: string; // `${channel}::${dateISO}::${hourStr}`
  channel: MarketplaceChannel;
  dateISO: string; // YYYY-MM-DD
  hourStr: string; // "00:00" .. "23:00"
  tcd: number; // Total Pengunjung (Kunjungan)
  std: number; // Total Pembeli (Pesanan Siap Dikirim)
  spd: number; // Penjualan (Pesanan Siap Dikirim) (IDR)
  apc: number; // Penjualan per Pembeli (IDR)
  ordersCreated: number;
  grossSales: number;
  qtyReady: number;
  convPct: number;
  readyToCreatedPct: number;
}

export interface MarketplaceSkuRecord {
  id: string; // `${channel}::${periodKey}::${skuCode}`
  channel: MarketplaceChannel;
  periodKey: string; // YYYY-MM
  dateISO: string; // anchor date YYYY-MM-15 (for Hijri/Masehi matching)
  skuCode: string;
  productName: string;
  status: 'Normal' | 'Diarsipkan';
  grossSales: number;
  netSales: number;
  qtySold: number;
  orders: number;
  views: number;
  clicks: number;
  ctrPct: number;
  conversionRatePct: number;
  avgOrderValue: number;
  buyers: number;
}

export interface MarketplaceContentRecord {
  id: string; // `${channel}::${periodKey}::${contentType}::${title}`
  channel: MarketplaceChannel;
  periodKey: string; // YYYY-MM
  dateISO: string;
  contentType: MarketplaceContentType;
  title: string;
  views: number;
  clicks: number;
  addToCart: number;
  orders: number;
  revenue: number;
}

export interface MarketplaceYearFeeRate {
  adminPct: number; // % Biaya Admin / Komisi dari Net Sales
  shippingPct: number; // % Biaya Layanan / Gratis Ongkir XTRA / Cashback XTRA
  promoPct: number; // % Biaya Promo / Voucher Penjual
  adsPct: number; // % Biaya Iklan (Ads)
  otherPct: number; // % Biaya Transaksi / Lainnya
  orderProcessingFeeRp: number; // Biaya proses tetap per pesanan (mis. Shopee 2026: Rp 1.250/order)
}

export type MarketplaceFeeRateConfig = Partial<
  Record<MarketplaceChannel, Record<string, MarketplaceYearFeeRate>>
>;

export interface MarketplaceSalesDataset {
  version: 1;
  updatedAtISO: string;
  isSampleData?: boolean;
  feeRateConfig?: MarketplaceFeeRateConfig;
  dailyRecords: MarketplaceDailyRecord[];
  skuRecords: MarketplaceSkuRecord[];
  contentRecords: MarketplaceContentRecord[];
  hourlyRecords?: MarketplaceHourlyRecord[];
}

export const LS_MARKETPLACE_SALES_KEY = 'mdmkt_marketplace_sales_report_v1';
export const MARKETPLACE_SALES_API_KEY = 'marketplace_sales_report';
export const MARKETPLACE_SALES_UPDATED_EVENT = 'mdmkt:marketplace-sales-updated';

let memoryDataset: MarketplaceSalesDataset | null = null;

/**
 * Default historical reference fee rates per channel & year (used ONLY when an uploaded file
 * does NOT include an Income Statement / Laporan Penghasilan and has not been manually edited).
 * Reflects significant Indonesia marketplace fee hikes between 2024 -> 2025 -> 2026
 * (higher Admin/Commission %, XTRA Service/Shipping %, Promo/Ads %, and fixed Rp/order processing fee in 2026).
 */
export const DEFAULT_YEARLY_FEE_RATES: Record<
  MarketplaceChannel,
  Record<number, MarketplaceYearFeeRate>
> = {
  shopee: {
    2024: { adminPct: 4.5, shippingPct: 3.0, promoPct: 1.2, adsPct: 1.5, otherPct: 0.4, orderProcessingFeeRp: 0 },
    2025: { adminPct: 5.5, shippingPct: 3.5, promoPct: 1.5, adsPct: 1.8, otherPct: 0.5, orderProcessingFeeRp: 0 },
    2026: { adminPct: 8.5, shippingPct: 5.5, promoPct: 2.5, adsPct: 3.0, otherPct: 1.0, orderProcessingFeeRp: 1250 },
  },
  tokopedia: {
    2024: { adminPct: 3.5, shippingPct: 2.5, promoPct: 1.2, adsPct: 1.5, otherPct: 0.4, orderProcessingFeeRp: 0 },
    2025: { adminPct: 4.8, shippingPct: 3.2, promoPct: 1.5, adsPct: 2.0, otherPct: 0.5, orderProcessingFeeRp: 0 },
    2026: { adminPct: 7.5, shippingPct: 4.8, promoPct: 2.2, adsPct: 2.8, otherPct: 0.8, orderProcessingFeeRp: 1000 },
  },
  tiktok: {
    2024: { adminPct: 4.0, shippingPct: 2.8, promoPct: 1.5, adsPct: 2.0, otherPct: 0.5, orderProcessingFeeRp: 0 },
    2025: { adminPct: 5.5, shippingPct: 3.5, promoPct: 2.0, adsPct: 2.8, otherPct: 0.6, orderProcessingFeeRp: 0 },
    2026: { adminPct: 8.0, shippingPct: 5.0, promoPct: 2.8, adsPct: 3.6, otherPct: 1.0, orderProcessingFeeRp: 1250 },
  },
};

export function getFeeRateForChannelYear(
  channel: MarketplaceChannel,
  year: number,
  customConfig?: MarketplaceFeeRateConfig
): MarketplaceYearFeeRate {
  const customCh = customConfig?.[channel];
  if (customCh) {
    if (customCh[String(year)]) return customCh[String(year)];
  }
  const defaults = DEFAULT_YEARLY_FEE_RATES[channel];
  if (defaults[year]) return defaults[year];
  if (year <= 2024) return defaults[2024];
  if (year === 2025) return defaults[2025];
  return defaults[2026];
}

export function estimateCostsForChannel(
  channel: MarketplaceChannel,
  netSales: number,
  dateISO?: string,
  paidOrders = 0,
  customConfig?: MarketplaceFeeRateConfig
): MarketplaceCostBreakdown {
  const yr = dateISO && /^\d{4}/.test(dateISO) ? Number(dateISO.slice(0, 4)) : 2026;
  const r = getFeeRateForChannelYear(channel, yr, customConfig);
  const adminFee = Math.round((netSales * r.adminPct) / 100);
  const shippingServiceFee = Math.round((netSales * r.shippingPct) / 100);
  const promoVoucherFee = Math.round((netSales * r.promoPct) / 100);
  const adsFee = Math.round((netSales * r.adsPct) / 100);
  const orderProcFee =
    netSales > 0 && paidOrders > 0 && r.orderProcessingFeeRp > 0
      ? Math.round(paidOrders * r.orderProcessingFeeRp)
      : 0;
  const otherFee = Math.round((netSales * r.otherPct) / 100) + orderProcFee;
  const totalFee = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
  return {
    adminFee,
    shippingServiceFee,
    promoVoucherFee,
    adsFee,
    otherFee,
    netSettlement: Math.max(0, Math.round(netSales - totalFee)),
    hasImportedCosts: false,
  };
}

/**
 * Resolves the effective cost breakdown for any MarketplaceDailyRecord:
 * - If `hasImportedCosts === true` (actual Income Statement imported or manually edited), returns exact stored values.
 * - Otherwise, dynamically applies year-aware & channel-aware reference fee rates (never stale flat 17%).
 */
export function resolveMarketplaceRecordCosts(
  rec: MarketplaceDailyRecord,
  customConfig?: MarketplaceFeeRateConfig
): MarketplaceCostBreakdown {
  if (rec.costs?.hasImportedCosts) {
    const tot = totalMarketplaceCost(rec.costs);
    const settle =
      rec.costs.netSettlement > 0 || rec.netSales <= 0
        ? rec.costs.netSettlement
        : Math.max(0, Math.round(rec.netSales - tot));
    return {
      ...rec.costs,
      netSettlement: settle,
      hasImportedCosts: true,
    };
  }
  return estimateCostsForChannel(
    rec.channel,
    rec.netSales || 0,
    rec.dateISO,
    rec.paidOrders || 0,
    customConfig
  );
}

export function totalMarketplaceCost(costs: MarketplaceCostBreakdown): number {
  return (
    (costs.adminFee || 0) +
    (costs.shippingServiceFee || 0) +
    (costs.promoVoucherFee || 0) +
    (costs.adsFee || 0) +
    (costs.otherFee || 0)
  );
}

// ==================== SAMPLE DATASET GENERATOR (2025 + 2026) ====================

function seededRandom(seed: number): () => number {
  let s = seed % 2147483647;
  if (s <= 0) s += 2147483646;
  return () => {
    s = (s * 16807) % 2147483647;
    return (s - 1) / 2147483646;
  };
}

export function generateMarketplaceDemoDataset(): MarketplaceSalesDataset {
  const rand = seededRandom(20261130);
  const dailyRecords: MarketplaceDailyRecord[] = [];
  const skuRecords: MarketplaceSkuRecord[] = [];
  const contentRecords: MarketplaceContentRecord[] = [];

  const channelProfiles: Record<
    MarketplaceChannel,
    {
      baseDailySales: number;
      avgOrder: number;
      convPct: number;
      cancelRate: number;
      returnRate: number;
      sourceMix: { productPage: number; live: number; video: number; affiliate: number; ads: number };
      costMix: { admin: number; shipping: number; promo: number; ads: number; other: number };
    }
  > = {
    shopee: {
      baseDailySales: 18_500_000,
      avgOrder: 168_000,
      convPct: 4.8,
      cancelRate: 0.042,
      returnRate: 0.011,
      sourceMix: { productPage: 0.42, live: 0.16, video: 0.08, affiliate: 0.14, ads: 0.2 },
      costMix: { admin: 0.068, shipping: 0.042, promo: 0.026, ads: 0.034, other: 0.008 },
    },
    tokopedia: {
      baseDailySales: 11_200_000,
      avgOrder: 215_000,
      convPct: 3.9,
      cancelRate: 0.031,
      returnRate: 0.009,
      sourceMix: { productPage: 0.56, live: 0.06, video: 0.04, affiliate: 0.1, ads: 0.24 },
      costMix: { admin: 0.058, shipping: 0.036, promo: 0.021, ads: 0.029, other: 0.006 },
    },
    tiktok: {
      baseDailySales: 13_600_000,
      avgOrder: 145_000,
      convPct: 5.4,
      cancelRate: 0.058,
      returnRate: 0.016,
      sourceMix: { productPage: 0.2, live: 0.34, video: 0.22, affiliate: 0.14, ads: 0.1 },
      costMix: { admin: 0.062, shipping: 0.039, promo: 0.031, ads: 0.041, other: 0.008 },
    },
  };

  // Generate 2 full years of daily records: 2025-01-01 .. 2026-11-30
  const startDt = new Date(Date.UTC(2025, 0, 1));
  const endDt = new Date(Date.UTC(2026, 10, 30));

  const skuCatalog = [
    { code: '2509035', name: 'KURMA AJWA MADINAH PREMIUM 500GR', status: 'Normal' as const, weight: 0.22, price: 145_000 },
    { code: '1704127', name: 'KURMA SUKARI AL-QASSIM 1KG', status: 'Normal' as const, weight: 0.19, price: 112_000 },
    { code: '1704199', name: 'KURMA MEDJOOL PALESTINA JUMBO 500GR', status: 'Normal' as const, weight: 0.14, price: 189_000 },
    { code: '2407305', name: 'MADU YAMAN SIDR ASLI 250GR', status: 'Normal' as const, weight: 0.12, price: 245_000 },
    { code: '2203154', name: 'KACANG ARAB & PISTACHIO ROASTED 500GR', status: 'Normal' as const, weight: 0.1, price: 98_000 },
    { code: '2405142', name: 'AIR ZAM-ZAM ORIGINAL 5 LITER', status: 'Normal' as const, weight: 0.09, price: 325_000 },
    { code: '2407128', name: 'MINYAK ZAITUN EXTRA VIRGIN 250ML', status: 'Normal' as const, weight: 0.08, price: 135_000 },
    { code: '1804116', name: 'PARCEL HAMPERS KURMA & SAJADAH TURKI', status: 'Diarsipkan' as const, weight: 0.06, price: 285_000 },
  ];

  const monthlyChannelSales = new Map<string, { gross: number; net: number; orders: number; views: number; clicks: number; buyers: number; live: number; video: number; affiliate: number }>();

  for (let cur = new Date(startDt); cur <= endDt; cur.setUTCDate(cur.getUTCDate() + 1)) {
    const dateISO = cur.toISOString().slice(0, 10);
    const yr = cur.getUTCFullYear();
    const dow = cur.getUTCDay();
    const dom = cur.getUTCDate();
    const h = masehiToHijri(dateISO);

    // Hijri seasonal lift (Ramadhan, Syawal, Dzulhijjah/Haji) + Payday/Twin-date boost
    let seasonalFactor = 1.0;
    if (h.hijriMonth === 8 && h.hijriDay >= 15) seasonalFactor = 1.35;
    else if (h.hijriMonth === 9) seasonalFactor = 2.15;
    else if (h.hijriMonth === 10 && h.hijriDay <= 10) seasonalFactor = 1.45;
    else if (h.hijriMonth === 12 && h.hijriDay <= 15) seasonalFactor = 1.5;

    const paydayBoost = dom === 25 || dom === 26 || dom === cur.getUTCMonth() + 1 ? 1.28 : 1.0;
    const weekendBoost = dow === 0 || dow === 6 ? 1.14 : 1.0;
    const yoyFactor = yr === 2026 ? 1.18 : 1.0;

    (['shopee', 'tokopedia'] as MarketplaceChannel[]).forEach((ch) => {
      const prof = channelProfiles[ch];
      const chYoy = ch === 'tokopedia' && yr === 2026 ? 1.24 : yoyFactor;
      const noise = 0.84 + rand() * 0.34;
      const baseCombined =
        ch === 'tokopedia'
          ? prof.baseDailySales + channelProfiles.tiktok.baseDailySales
          : prof.baseDailySales;
      const netSales = Math.round(
        baseCombined * seasonalFactor * paydayBoost * weekendBoost * chYoy * noise
      );
      const cancelRatio = prof.cancelRate * (0.8 + rand() * 0.4) * (yr === 2026 ? 0.92 : 1.0);
      const returnRatio = prof.returnRate * (0.8 + rand() * 0.4);
      const cancelledSales = Math.round(netSales * cancelRatio);
      const returnedSales = Math.round(netSales * returnRatio);
      const grossSales = netSales + cancelledSales + returnedSales;

      const avgOrder = Math.round(prof.avgOrder * (0.92 + rand() * 0.16));
      const paidOrders = Math.max(1, Math.round(netSales / avgOrder));
      const cancelledOrders = Math.max(0, Math.round(paidOrders * cancelRatio));
      const returnedOrders = Math.max(0, Math.round(paidOrders * returnRatio));
      const grossOrders = paidOrders + cancelledOrders + returnedOrders;

      const convPct = Number((prof.convPct * (0.88 + rand() * 0.24) * (yr === 2026 ? 1.06 : 1)).toFixed(2));
      const visitors = Math.max(paidOrders * 5, Math.round((paidOrders / Math.max(0.5, convPct)) * 100));
      const productClicks = Math.round(visitors * (1.35 + rand() * 0.45));
      const productViews = Math.round(productClicks * (2.6 + rand() * 0.8));

      const buyers = Math.max(1, Math.round(paidOrders * (0.86 + rand() * 0.1)));
      const repeatRatePct = Number((22 + rand() * 14 + (yr === 2026 ? 2.5 : 0)).toFixed(1));
      const existingBuyers = Math.round((buyers * repeatRatePct) / 100);
      const newBuyers = Math.max(0, buyers - existingBuyers);

      const sProduct = Math.round(netSales * prof.sourceMix.productPage);
      const sLive = Math.round(netSales * prof.sourceMix.live);
      const sVideo = Math.round(netSales * prof.sourceMix.video);
      const sAff = Math.round(netSales * prof.sourceMix.affiliate);
      const sAds = Math.max(0, netSales - sProduct - sLive - sVideo - sAff);

      const yrRate = getFeeRateForChannelYear(ch, yr);
      const adminFee = Math.round((netSales * yrRate.adminPct) / 100);
      const shippingServiceFee = Math.round((netSales * yrRate.shippingPct) / 100);
      const promoVoucherFee = Math.round(((netSales * yrRate.promoPct) / 100) * (0.9 + rand() * 0.2));
      const adsFee = Math.round(((netSales * yrRate.adsPct) / 100) * (0.88 + rand() * 0.24));
      const otherFee =
        Math.round((netSales * yrRate.otherPct) / 100) +
        Math.round(paidOrders * yrRate.orderProcessingFeeRp);
      const totalFee = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
      const netSettlement = Math.max(0, netSales - totalFee);

      dailyRecords.push({
        id: `${ch}::${dateISO}`,
        channel: ch,
        dateISO,
        grossSales,
        grossOrders,
        netSales,
        paidOrders,
        readySales: Math.round(netSales * 0.985),
        readyOrders: Math.max(1, Math.round(paidOrders * 0.985)),
        visitors,
        productClicks,
        productViews,
        conversionRatePct: convPct,
        cancelledOrders,
        cancelledSales,
        returnedOrders,
        returnedSales,
        buyers,
        newBuyers,
        existingBuyers,
        repeatBuyerRatePct: repeatRatePct,
        sources: {
          productPage: sProduct,
          live: sLive,
          video: sVideo,
          affiliate: sAff,
          ads: sAds,
          search: Math.round(sProduct * 0.45),
          recommendation: Math.round(sProduct * 0.28),
          shop: Math.round(sProduct * 0.17),
          cart: Math.round(sProduct * 0.1),
        },
        costs: {
          adminFee,
          shippingServiceFee,
          promoVoucherFee,
          adsFee,
          otherFee,
          netSettlement,
          hasImportedCosts: true,
        },
      });

      const mk = `${ch}::${dateISO.slice(0, 7)}`;
      const prev = monthlyChannelSales.get(mk) ?? {
        gross: 0,
        net: 0,
        orders: 0,
        views: 0,
        clicks: 0,
        buyers: 0,
        live: 0,
        video: 0,
        affiliate: 0,
      };
      prev.gross += grossSales;
      prev.net += netSales;
      prev.orders += paidOrders;
      prev.views += productViews;
      prev.clicks += productClicks;
      prev.buyers += buyers;
      prev.live += sLive;
      prev.video += sVideo;
      prev.affiliate += sAff;
      monthlyChannelSales.set(mk, prev);
    });
  }

  // Generate monthly SKU & Content records matching daily totals
  monthlyChannelSales.forEach((agg, mk) => {
    const [ch, periodKey] = mk.split('::') as [MarketplaceChannel, string];
    const anchorDateISO = `${periodKey}-15`;

    skuCatalog.forEach((sku) => {
      const share = sku.weight * (0.92 + rand() * 0.16);
      const net = Math.round(agg.net * share);
      const gross = Math.round(agg.gross * share);
      const qtySold = Math.max(1, Math.round(net / sku.price));
      const orders = Math.max(1, Math.round(qtySold * 0.78));
      const clicks = Math.max(orders * 6, Math.round(agg.clicks * share));
      const views = Math.max(clicks * 2, Math.round(agg.views * share));
      const ctrPct = views > 0 ? Number(((clicks / views) * 100).toFixed(2)) : 0;
      const convPct = clicks > 0 ? Number(((orders / clicks) * 100).toFixed(2)) : 0;
      skuRecords.push({
        id: `${ch}::${periodKey}::${sku.code}`,
        channel: ch,
        periodKey,
        dateISO: anchorDateISO,
        skuCode: sku.code,
        productName: sku.name,
        status: sku.status,
        grossSales: gross,
        netSales: net,
        qtySold,
        orders,
        views,
        clicks,
        ctrPct,
        conversionRatePct: convPct,
        avgOrderValue: orders > 0 ? Math.round(net / orders) : 0,
        buyers: Math.max(1, Math.round(orders * 0.88)),
      });
    });

    const contentDefs: Array<{ type: MarketplaceContentType; title: string; rev: number }> = [
      { type: 'live', title: `Live Flash Sale ${ch.toUpperCase()}`, rev: agg.live },
      { type: 'video', title: `Short Video Review Produk (${ch.toUpperCase()})`, rev: agg.video },
      { type: 'affiliate', title: `Program Affiliate Creator (${ch.toUpperCase()})`, rev: agg.affiliate },
    ];
    contentDefs.forEach((cd) => {
      const orders = Math.max(1, Math.round(cd.rev / 155_000));
      const addToCart = Math.round(orders * (2.4 + rand() * 0.8));
      const clicks = Math.round(addToCart * (2.8 + rand() * 1.1));
      const views = Math.round(clicks * (5.5 + rand() * 2.5));
      contentRecords.push({
        id: `${ch}::${periodKey}::${cd.type}::${cd.title}`,
        channel: ch,
        periodKey,
        dateISO: anchorDateISO,
        contentType: cd.type,
        title: cd.title,
        views,
        clicks,
        addToCart,
        orders,
        revenue: cd.rev,
      });
    });
  });

  return {
    version: 1,
    updatedAtISO: new Date().toISOString(),
    isSampleData: true,
    dailyRecords,
    skuRecords,
    contentRecords,
  };
}

/**
 * Consolidates legacy separate 'tokopedia' + 'tiktok' records into a single unified
 * 'tokopedia' (Tokped / TikTok) channel on read/hydrate/write without losing any data.
 */
export function consolidateTokpedTiktokDataset(
  ds: MarketplaceSalesDataset
): MarketplaceSalesDataset {
  const hasTiktokDaily = (ds.dailyRecords ?? []).some((r) => r.channel === 'tiktok');
  const hasTiktokSku = (ds.skuRecords ?? []).some((r) => r.channel === 'tiktok');
  const hasTiktokContent = (ds.contentRecords ?? []).some((r) => r.channel === 'tiktok');
  if (!hasTiktokDaily && !hasTiktokSku && !hasTiktokContent) return ds;

  const dailyMap = new Map<string, MarketplaceDailyRecord>();
  for (const raw of ds.dailyRecords ?? []) {
    const ch = normalizeMarketplaceChannel(raw.channel);
    const id = `${ch}::${raw.dateISO}`;
    const prev = dailyMap.get(id);
    if (!prev) {
      dailyMap.set(id, {
        ...raw,
        id,
        channel: ch,
        sources: { ...raw.sources },
        costs: { ...raw.costs },
      });
    } else {
      const mergedOrders = (prev.paidOrders || 0) + (raw.paidOrders || 0);
      const mergedVisitors = (prev.visitors || 0) + (raw.visitors || 0);
      const mergedBuyers = (prev.buyers || 0) + (raw.buyers || 0);
      const mergedExisting = (prev.existingBuyers || 0) + (raw.existingBuyers || 0);
      dailyMap.set(id, {
        ...prev,
        grossSales: (prev.grossSales || 0) + (raw.grossSales || 0),
        grossOrders: (prev.grossOrders || 0) + (raw.grossOrders || 0),
        netSales: (prev.netSales || 0) + (raw.netSales || 0),
        paidOrders: mergedOrders,
        readySales: (prev.readySales || 0) + (raw.readySales || 0),
        readyOrders: (prev.readyOrders || 0) + (raw.readyOrders || 0),
        visitors: mergedVisitors,
        productClicks: (prev.productClicks || 0) + (raw.productClicks || 0),
        productViews: (prev.productViews || 0) + (raw.productViews || 0),
        conversionRatePct:
          mergedVisitors > 0 ? Number(((mergedOrders / mergedVisitors) * 100).toFixed(2)) : prev.conversionRatePct,
        cancelledOrders: (prev.cancelledOrders || 0) + (raw.cancelledOrders || 0),
        cancelledSales: (prev.cancelledSales || 0) + (raw.cancelledSales || 0),
        returnedOrders: (prev.returnedOrders || 0) + (raw.returnedOrders || 0),
        returnedSales: (prev.returnedSales || 0) + (raw.returnedSales || 0),
        buyers: mergedBuyers,
        newBuyers: (prev.newBuyers || 0) + (raw.newBuyers || 0),
        existingBuyers: mergedExisting,
        repeatBuyerRatePct:
          mergedBuyers > 0 ? Number(((mergedExisting / mergedBuyers) * 100).toFixed(2)) : prev.repeatBuyerRatePct,
        sources: {
          productPage: (prev.sources.productPage || 0) + (raw.sources.productPage || 0),
          live: (prev.sources.live || 0) + (raw.sources.live || 0),
          video: (prev.sources.video || 0) + (raw.sources.video || 0),
          affiliate: (prev.sources.affiliate || 0) + (raw.sources.affiliate || 0),
          ads: (prev.sources.ads || 0) + (raw.sources.ads || 0),
          search: (prev.sources.search || 0) + (raw.sources.search || 0),
          recommendation: (prev.sources.recommendation || 0) + (raw.sources.recommendation || 0),
          shop: (prev.sources.shop || 0) + (raw.sources.shop || 0),
          cart: (prev.sources.cart || 0) + (raw.sources.cart || 0),
        },
        costs: {
          adminFee: (prev.costs.adminFee || 0) + (raw.costs.adminFee || 0),
          shippingServiceFee: (prev.costs.shippingServiceFee || 0) + (raw.costs.shippingServiceFee || 0),
          promoVoucherFee: (prev.costs.promoVoucherFee || 0) + (raw.costs.promoVoucherFee || 0),
          adsFee: (prev.costs.adsFee || 0) + (raw.costs.adsFee || 0),
          otherFee: (prev.costs.otherFee || 0) + (raw.costs.otherFee || 0),
          netSettlement: (prev.costs.netSettlement || 0) + (raw.costs.netSettlement || 0),
          hasImportedCosts: Boolean(prev.costs.hasImportedCosts || raw.costs.hasImportedCosts),
        },
      });
    }
  }

  const skuMap = new Map<string, MarketplaceSkuRecord>();
  for (const raw of ds.skuRecords ?? []) {
    const ch = normalizeMarketplaceChannel(raw.channel);
    const id = `${ch}::${raw.periodKey}::${raw.skuCode}`;
    const prev = skuMap.get(id);
    if (!prev) {
      skuMap.set(id, { ...raw, id, channel: ch });
    } else {
      const views = (prev.views || 0) + (raw.views || 0);
      const clicks = (prev.clicks || 0) + (raw.clicks || 0);
      const orders = (prev.orders || 0) + (raw.orders || 0);
      const netSales = (prev.netSales || 0) + (raw.netSales || 0);
      skuMap.set(id, {
        ...prev,
        grossSales: (prev.grossSales || 0) + (raw.grossSales || 0),
        netSales,
        qtySold: (prev.qtySold || 0) + (raw.qtySold || 0),
        orders,
        views,
        clicks,
        ctrPct: views > 0 ? Number(((clicks / views) * 100).toFixed(2)) : prev.ctrPct,
        conversionRatePct: clicks > 0 ? Number(((orders / clicks) * 100).toFixed(2)) : prev.conversionRatePct,
        avgOrderValue: orders > 0 ? Math.round(netSales / orders) : prev.avgOrderValue,
        buyers: (prev.buyers || 0) + (raw.buyers || 0),
      });
    }
  }

  const contentMap = new Map<string, MarketplaceContentRecord>();
  for (const raw of ds.contentRecords ?? []) {
    const ch = normalizeMarketplaceChannel(raw.channel);
    const id = `${ch}::${raw.periodKey}::${raw.contentType}::${raw.title}`;
    const prev = contentMap.get(id);
    if (!prev) {
      contentMap.set(id, { ...raw, id, channel: ch });
    } else {
      contentMap.set(id, {
        ...prev,
        views: (prev.views || 0) + (raw.views || 0),
        clicks: (prev.clicks || 0) + (raw.clicks || 0),
        addToCart: (prev.addToCart || 0) + (raw.addToCart || 0),
        orders: (prev.orders || 0) + (raw.orders || 0),
        revenue: (prev.revenue || 0) + (raw.revenue || 0),
      });
    }
  }

  return {
    ...ds,
    dailyRecords: Array.from(dailyMap.values()).sort((a, b) => a.dateISO.localeCompare(b.dateISO)),
    skuRecords: Array.from(skuMap.values()),
    contentRecords: Array.from(contentMap.values()),
    hourlyRecords: Array.isArray(ds.hourlyRecords) ? ds.hourlyRecords : [],
  };
}

// ==================== PERSISTENCE (LocalStorage + IndexedDB + PostgreSQL) ====================

export function readMarketplaceSalesDataset(): MarketplaceSalesDataset {
  if (memoryDataset) return memoryDataset;
  try {
    const raw = localStorage.getItem(LS_MARKETPLACE_SALES_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as MarketplaceSalesDataset;
      if (parsed && Array.isArray(parsed.dailyRecords) && parsed.dailyRecords.length > 0) {
        memoryDataset = consolidateTokpedTiktokDataset(parsed);
        return memoryDataset;
      }
    }
  } catch {
    // Ignore parse error
  }
  memoryDataset = generateMarketplaceDemoDataset();
  return memoryDataset;
}

export async function writeMarketplaceSalesDataset(
  next: MarketplaceSalesDataset
): Promise<{ ok: boolean; syncedToDb: boolean }> {
  const normalized: MarketplaceSalesDataset = consolidateTokpedTiktokDataset({
    version: 1,
    updatedAtISO: new Date().toISOString(),
    isSampleData: Boolean(next.isSampleData),
    feeRateConfig: next.feeRateConfig,
    dailyRecords: next.dailyRecords ?? [],
    hourlyRecords: next.hourlyRecords ?? [],
    skuRecords: next.skuRecords ?? [],
    contentRecords: next.contentRecords ?? [],
  });
  memoryDataset = normalized;
  await idbSet(LS_MARKETPLACE_SALES_KEY, normalized);
  try {
    localStorage.setItem(LS_MARKETPLACE_SALES_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore localStorage quota overflow on huge datasets (IDB + PG hold full dataset)
  }

  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(MARKETPLACE_SALES_UPDATED_EVENT));
  }

  if (isDbConnected()) {
    const res = await apiFetch(`/api/reports/config/${MARKETPLACE_SALES_API_KEY}`, {
      method: 'PUT',
      body: JSON.stringify({ data: normalized }),
    });
    if (!res.ok) {
      console.warn('[Marketplace Sales] Gagal menyimpan ke PostgreSQL:', res.error || res.status);
    }
    return { ok: true, syncedToDb: res.ok };
  }
  return { ok: true, syncedToDb: false };
}

export async function hydrateMarketplaceSalesDatasetFromApi(): Promise<MarketplaceSalesDataset> {
  const idbVal = await idbGet<MarketplaceSalesDataset>(LS_MARKETPLACE_SALES_KEY);
  if (idbVal && Array.isArray(idbVal.dailyRecords) && idbVal.dailyRecords.length > 0) {
    memoryDataset = consolidateTokpedTiktokDataset(idbVal);
  }

  if (isDbConnected()) {
    const res = await apiFetch<{ data?: MarketplaceSalesDataset | null }>(
      `/api/reports/config/${MARKETPLACE_SALES_API_KEY}`,
      { silent: true }
    );
    if (
      res.ok &&
      res.data?.data &&
      Array.isArray(res.data.data.dailyRecords) &&
      res.data.data.dailyRecords.length > 0
    ) {
      const consolidated = consolidateTokpedTiktokDataset(res.data.data);
      memoryDataset = consolidated;
      await idbSet(LS_MARKETPLACE_SALES_KEY, consolidated);
      try {
        localStorage.setItem(LS_MARKETPLACE_SALES_KEY, JSON.stringify(consolidated));
      } catch {}
      if (typeof window !== 'undefined') {
        window.dispatchEvent(new CustomEvent(MARKETPLACE_SALES_UPDATED_EVENT));
      }
    }
  }
  return readMarketplaceSalesDataset();
}

// ==================== FLEXIBLE NUMBER & DATE PARSERS ====================

export function parseMarketplaceNumber(val: unknown, isPercent = false): number {
  if (val === undefined || val === null) return 0;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return 0;
    if (isPercent && val > 0 && val <= 1) return val * 100;
    return val;
  }
  const raw = String(val)
    .replace(/idr/gi, '')
    .replace(/rp/gi, '')
    .replace(/\u00a0/g, '')
    .trim();
  if (!raw || raw === '-' || raw === '—') return 0;
  const hasPct = raw.includes('%');
  const cleaned = raw.replace(/%/g, '').replace(/\s+/g, '');
  if (!cleaned) return 0;

  // Indonesian thousands separator: "1.250.000" or "1.250.000,50"
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    const n = Number(cleaned.replace(/\./g, '').replace(',', '.'));
    if (!Number.isFinite(n)) return 0;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  // Decimal comma only: "4,85"
  if (/^-?\d+,\d+$/.test(cleaned)) {
    const n = Number(cleaned.replace(',', '.'));
    if (!Number.isFinite(n)) return 0;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  // English thousands: "1,250,000.50"
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    const n = Number(cleaned.replace(/,/g, ''));
    if (!Number.isFinite(n)) return 0;
    return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
  }
  const n = Number(cleaned.replace(/,/g, ''));
  if (!Number.isFinite(n)) return 0;
  return isPercent && !hasPct && n > 0 && n <= 1 ? n * 100 : n;
}

export function parseMarketplaceDateISO(val: unknown): string | null {
  if (val === undefined || val === null) return null;
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === 'number' && Number.isFinite(val) && val > 30000 && val < 70000) {
    const utcMs = Date.UTC(1899, 11, 30) + Math.round(val) * 86_400_000;
    const dt = new Date(utcMs);
    if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
  }
  const raw = String(val).trim();
  if (!raw) return null;
  // Reject range strings like "01-11-2026 - 29-11-2026"
  if (/\d{2}[-/]\d{2}[-/]\d{4}\s*[-–]\s*\d{2}[-/]\d{2}[-/]\d{4}/.test(raw)) return null;

  // YYYY-MM-DD or YYYY/MM/DD (with optional time)
  const isoMatch = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/.exec(raw);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (y >= 2000 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // DD-MM-YYYY or DD/MM/YYYY (Shopee native format!)
  const dmyMatch = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/.exec(raw);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    const y = Number(dmyMatch[3]);
    if (y >= 2000 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // Monthly formats: "YYYY-MM", "Jan 2026", "Mei 2025", "Nov-26"
  const ymMatch = /^(\d{4})[-/](\d{1,2})$/.exec(raw);
  if (ymMatch) {
    const y = Number(ymMatch[1]);
    const m = Number(ymMatch[2]);
    if (y >= 2000 && m >= 1 && m <= 12) {
      return `${y}-${String(m).padStart(2, '0')}-01`;
    }
  }
  const monthNamesMap: Record<string, number> = {
    jan: 1, januari: 1, january: 1,
    feb: 2, februari: 2, february: 2,
    mar: 3, maret: 3, march: 3,
    apr: 4, april: 4,
    mei: 5, may: 5,
    jun: 6, juni: 6, june: 6,
    jul: 7, juli: 7, july: 7,
    agu: 8, ags: 8, agustus: 8, aug: 8, august: 8,
    sep: 9, sept: 9, september: 9,
    okt: 10, oktober: 10, oct: 10, october: 10,
    nov: 11, november: 11,
    des: 12, desember: 12, dec: 12, december: 12,
  };
  const monYrMatch = /^([a-zA-Z]+)[\s\-/]+(\d{2,4})$/.exec(raw);
  if (monYrMatch) {
    const mNum = monthNamesMap[monYrMatch[1].toLowerCase()];
    const rawY = Number(monYrMatch[2]);
    const y = rawY < 100 ? 2000 + rawY : rawY;
    if (mNum && y >= 2000 && y <= 2100) {
      return `${y}-${String(mNum).padStart(2, '0')}-01`;
    }
  }

  return null;
}

function normColHeader(raw: unknown): string {
  return String(raw ?? '')
    .toLowerCase()
    .replace(/[%()\[\]{}\-_./:]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function findHeaderRowIndex(
  rows: unknown[][],
  requiredTokens: string[],
  maxScan = 15
): number {
  const limit = Math.min(rows.length, maxScan);
  for (let r = 0; r < limit; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    const normalized = row.map(normColHeader);
    let matches = 0;
    for (const token of requiredTokens) {
      if (normalized.some((c) => c === token || c.includes(token))) {
        matches++;
      }
    }
    if (matches >= Math.min(2, requiredTokens.length)) {
      return r;
    }
  }
  return -1;
}

function findColIdx(headersNorm: string[], aliases: string[], skipIndices?: Set<number>): number {
  // Exact match first
  for (const alias of aliases) {
    for (let i = 0; i < headersNorm.length; i++) {
      if (skipIndices?.has(i)) continue;
      if (headersNorm[i] === alias) return i;
    }
  }
  // Substring match fallback
  for (const alias of aliases) {
    for (let i = 0; i < headersNorm.length; i++) {
      if (skipIndices?.has(i)) continue;
      if (headersNorm[i] && headersNorm[i].includes(alias)) return i;
    }
  }
  return -1;
}

export interface MarketplaceImportPreview {
  channel: MarketplaceChannel;
  fileName: string;
  detectedSheets: string[];
  dailyRecords: MarketplaceDailyRecord[];
  skuRecords: MarketplaceSkuRecord[];
  contentRecords: MarketplaceContentRecord[];
  hourlyRecords?: MarketplaceHourlyRecord[];
  hasIncomeStatementCosts: boolean;
  dateMinISO: string;
  dateMaxISO: string;
  totalNetSales: number;
  totalGrossSales: number;
  totalOrders: number;
}

function emptyDailyShell(channel: MarketplaceChannel, dateISO: string): MarketplaceDailyRecord {
  return {
    id: `${channel}::${dateISO}`,
    channel,
    dateISO,
    grossSales: 0,
    grossOrders: 0,
    netSales: 0,
    paidOrders: 0,
    visitors: 0,
    productClicks: 0,
    productViews: 0,
    conversionRatePct: 0,
    cancelledOrders: 0,
    cancelledSales: 0,
    returnedOrders: 0,
    returnedSales: 0,
    buyers: 0,
    newBuyers: 0,
    existingBuyers: 0,
    repeatBuyerRatePct: 0,
    sources: {
      productPage: 0,
      live: 0,
      video: 0,
      affiliate: 0,
      ads: 0,
    },
    costs: {
      adminFee: 0,
      shippingServiceFee: 0,
      promoVoucherFee: 0,
      adsFee: 0,
      otherFee: 0,
      netSettlement: 0,
      hasImportedCosts: false,
    },
  };
}

// ==================== 1. AUTO-PARSER SHOPEE (*.shopee-shop-stats.*.xlsx & INCOME) ====================

/**
 * Detects the Shopee Seller Center "Laporan Penghasilan" detailed Order/SKU table header row
 * anywhere in a sheet (works for both multi-sheet .xlsx exports and combined single-sheet .csv files).
 */
function findShopeeIncomeDetailHeaderRow(rows: unknown[][]): number {
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.length < 8) continue;
    const hNorm = row.map(normColHeader);
    const hasOrderNo = hNorm.some(
      (c) => c === 'no pesanan' || c === 'order id' || c === 'order sn'
    );
    if (!hasOrderNo) continue;
    const hasViewOrRelease = hNorm.some(
      (c) =>
        c === 'lihat berdasarkan' ||
        c === 'view by' ||
        c.includes('tanggal dana dilepaskan') ||
        c.includes('waktu dana dilepaskan') ||
        c.includes('payout completed date')
    );
    const hasIncomeMetric = hNorm.some(
      (c) =>
        c === 'total penghasilan' ||
        c === 'harga produk' ||
        c.includes('biaya administrasi') ||
        c.includes('total released amount')
    );
    if (hasViewOrRelease && hasIncomeMetric) {
      return r;
    }
  }
  return -1;
}

/**
 * Fallback parser for summary-only Shopee "Laporan Penghasilan" (Ringkasan Penghasilan) sheet
 * when no order-level detail table exists in the workbook.
 */
function tryParseShopeeIncomeSummaryFallback(
  sheets: Array<{ sheetName: string; rows: unknown[][] }>
): {
  dateISO: string;
  startISO: string;
  endISO: string;
  netSales: number;
  adminFee: number;
  shippingServiceFee: number;
  promoVoucherFee: number;
  adsFee: number;
  otherFee: number;
  netSettlement: number;
  sheetName: string;
} | null {
  for (const sheet of sheets) {
    const rows = sheet.rows;
    if (!Array.isArray(rows) || rows.length < 5) continue;
    let isSummary = false;
    let startISO = '';
    let endISO = '';
    let totalPendapatan = 0;
    let hargaAsliProduk = 0;
    let totalDilepas = 0;
    let adminFee = 0;
    let biayaProses = 0;
    let biayaXtra = 0;
    let biayaLayanan = 0;
    let biayaPromosi = 0;
    let biayaLainnya = 0;
    let pajak = 0;
    let voucherSubsidi = 0;
    let promoOngkirPenjual = 0;
    let totalOngkir = 0;

    const firstNumericAfter = (row: unknown[], startIdx: number): number => {
      for (let c = row.length - 1; c >= startIdx; c--) {
        const raw = String(row[c] ?? '').trim();
        if (!raw || raw === '-' || raw === '—') continue;
        const n = parseMarketplaceNumber(row[c]);
        if (Number.isFinite(n) && (n !== 0 || /^-?0([.,]0+)?$/.test(raw))) return n;
      }
      return 0;
    };

    const scanLimit = Math.min(rows.length, 80);
    for (let r = 0; r < scanLimit; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      const c0 = normColHeader(row[0]);
      const c1 = normColHeader(row[1]);
      if (c0.includes('laporan penghasilan') || c0.includes('ringkasan penghasilan')) {
        isSummary = true;
      }
      if (c0 === 'dari' || c0 === 'from') {
        const d = parseMarketplaceDateISO(row[1]);
        if (d) startISO = d;
      } else if (c0 === 'ke' || c0 === 'to' || c0 === 'sampai') {
        const d = parseMarketplaceDateISO(row[1]);
        if (d) endISO = d;
      }

      if (c0.includes('1 total pendapatan') || c0 === 'total pendapatan') {
        totalPendapatan = firstNumericAfter(row, 1);
      } else if (c1 === 'harga asli produk') {
        hargaAsliProduk = firstNumericAfter(row, 2);
      } else if (c0.includes('voucher subsidi') || c0 === 'voucher & subsidi') {
        const v = firstNumericAfter(row, 1);
        if (v < 0) voucherSubsidi = Math.abs(v);
      } else if (c0 === 'total biaya pengiriman') {
        const v = firstNumericAfter(row, 1);
        if (v < 0) totalOngkir = Math.abs(v);
      } else if (c1 === 'biaya administrasi') {
        adminFee = Math.abs(firstNumericAfter(row, 2));
      } else if (c1 === 'biaya proses pesanan') {
        biayaProses = Math.abs(firstNumericAfter(row, 2));
      } else if (c0 === 'biaya gratis ongkir xtra') {
        biayaXtra = Math.abs(firstNumericAfter(row, 1));
      } else if (c0 === 'biaya layanan') {
        biayaLayanan = Math.abs(firstNumericAfter(row, 1));
      } else if (c0 === 'biaya promosi') {
        biayaPromosi = Math.abs(firstNumericAfter(row, 1));
      } else if (c0 === 'biaya lainnya') {
        biayaLainnya = Math.abs(firstNumericAfter(row, 1));
      } else if (c0 === 'pajak' || c1 === 'pph 22') {
        const v = Math.abs(firstNumericAfter(row, c0 === 'pajak' ? 1 : 2));
        if (v > pajak) pajak = v;
      } else if (c0.includes('3 total yang dilepas') || c0 === 'total yang dilepas') {
        totalDilepas = firstNumericAfter(row, 1);
      } else if (c0 === 'promo gratis ongkir dari penjual') {
        const v = firstNumericAfter(row, 1);
        if (v < 0) promoOngkirPenjual = Math.abs(v);
      }
    }

    const salesVal = totalPendapatan > 0 ? totalPendapatan : hargaAsliProduk;
    const anchorDate = endISO || startISO;
    if (isSummary && anchorDate && (salesVal > 0 || totalDilepas > 0)) {
      return {
        dateISO: anchorDate,
        startISO: startISO || anchorDate,
        endISO: endISO || anchorDate,
        netSales: salesVal,
        adminFee,
        shippingServiceFee: biayaXtra + biayaLayanan + totalOngkir,
        promoVoucherFee: voucherSubsidi + promoOngkirPenjual,
        adsFee: biayaPromosi,
        otherFee: biayaProses + biayaLainnya + pajak,
        netSettlement: totalDilepas,
        sheetName: `${sheet.sheetName} (Ringkasan Penghasilan)`,
      };
    }
  }
  return null;
}

export function parseShopeeExportSheets(
  sheets: Array<{ sheetName: string; rows: unknown[][] }>,
  fileName: string
): MarketplaceImportPreview {
  const dailyMap = new Map<string, MarketplaceDailyRecord>();
  const skuMap = new Map<string, MarketplaceSkuRecord>();
  const contentMap = new Map<string, MarketplaceContentRecord>();
  const hourlyMap = new Map<string, MarketplaceHourlyRecord>();
  const detectedSheets: string[] = [];
  let hasIncomeStatementCosts = false;
  const shopStatsSalesDays = new Set<string>();
  let hasShopStatsSkuSheet = false;

  const ensureDay = (dateISO: string) => {
    let rec = dailyMap.get(dateISO);
    if (!rec) {
      rec = emptyDailyShell('shopee', dateISO);
      dailyMap.set(dateISO, rec);
    }
    return rec;
  };

  // Detect period hint from filename or first found date (fallback current month)
  let anchorDateISO = '';
  const fnDateMatch = /(\d{4})(\d{2})(\d{2})/.exec(fileName);
  if (fnDateMatch) {
    anchorDateISO = `${fnDateMatch[1]}-${fnDateMatch[2]}-${fnDateMatch[3]}`;
  }

  let aggregateSources: MarketplaceTrafficSources | null = null;
  let parsedDetailedIncomeSheet = false;

  for (const sheet of sheets) {
    const sLower = sheet.sheetName.trim().toLowerCase();
    const rows = sheet.rows;
    if (!rows || rows.length < 2) continue;

    // A. Daily stats sheets: "Pesanan Dibuat", "Pesanan Siap Dikirim", "Pesanan Dibayar"
    const isCreatedSheet = sLower.includes('pesanan dibuat') && !sLower.includes('kontribusi');
    const isReadySheet = sLower.includes('siap dikirim') && !sLower.includes('kontribusi');
    const isPaidSheet =
      (sLower.includes('pesanan dibayar') && !sLower.includes('kontribusi')) ||
      sLower.includes('penjualan & biaya') ||
      sLower === 'harian';

    if (isCreatedSheet || isReadySheet || isPaidSheet) {
      const hRowIdx = findHeaderRowIndex(rows, ['tanggal', 'total penjualan', 'total pesanan']);
      if (hRowIdx >= 0) {
        detectedSheets.push(sheet.sheetName);
        const hNorm = rows[hRowIdx].map(normColHeader);
        const idxDate = findColIdx(hNorm, ['tanggal', 'date']);
        const idxSales = findColIdx(hNorm, ['total penjualan idr', 'total penjualan', 'net sales', 'penjualan']);
        const idxGrossSales = findColIdx(hNorm, ['gross sales', 'penjualan dibuat', 'gmv']);
        const idxOrders = findColIdx(hNorm, ['total pesanan', 'pesanan dibayar', 'orders']);
        const idxClicks = findColIdx(hNorm, ['produk diklik', 'klik produk', 'product clicks']);
        const idxViews = findColIdx(hNorm, ['jumlah produk dilihat', 'produk dilihat', 'product views']);
        const idxVisitors = findColIdx(hNorm, ['total pengunjung', 'pengunjung', 'visitors']);
        const idxConv = findColIdx(hNorm, ['tingkat konversi pesanan', 'tingkat konversi', 'conversion']);
        const idxCancelOrd = findColIdx(hNorm, ['pesanan dibatalkan', 'cancelled orders']);
        const idxCancelSales = findColIdx(hNorm, ['penjualan dibatalkan', 'cancelled sales']);
        const idxRetOrd = findColIdx(hNorm, ['pesanan dikembalikan', 'returned orders']);
        const idxRetSales = findColIdx(hNorm, ['penjualan dikembalikan', 'returned sales']);
        const idxBuyers = findColIdx(hNorm, ['pembeli', 'total pembeli']);
        const idxNewBuyers = findColIdx(hNorm, ['total pembeli baru', 'pembeli baru']);
        const idxExistBuyers = findColIdx(hNorm, ['total pembeli saat ini', 'pembeli saat ini', 'pembeli lama']);
        const idxRepeat = findColIdx(hNorm, ['tingkat pembelian berulang', 'repeat']);
        // Optional inline cost columns (e.g., from our template)
        const idxAdmin = findColIdx(hNorm, ['biaya admin', 'biaya administrasi', 'komisi']);
        const idxShip = findColIdx(hNorm, ['biaya ongkir', 'biaya layanan', 'gratis ongkir']);
        const idxPromo = findColIdx(hNorm, ['biaya promo', 'voucher penjual', 'voucher']);
        const idxAds = findColIdx(hNorm, ['biaya iklan', 'iklan']);
        const idxOther = findColIdx(hNorm, ['biaya lainnya', 'other fee']);
        const idxSettle = findColIdx(hNorm, ['net settlement', 'dana cair', 'dana dilepaskan']);

        for (let r = hRowIdx + 1; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          const dateISO = parseMarketplaceDateISO(idxDate >= 0 ? row[idxDate] : row[0]);
          if (!dateISO) continue;
          if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;
          shopStatsSalesDays.add(dateISO);

          const rec = ensureDay(dateISO);
          const salesVal = idxSales >= 0 ? parseMarketplaceNumber(row[idxSales]) : 0;
          const ordersVal = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : 0;

          if (isCreatedSheet) {
            rec.grossSales = salesVal;
            rec.grossOrders = ordersVal;
          } else if (isReadySheet) {
            rec.readySales = salesVal;
            rec.readyOrders = ordersVal;
          } else {
            rec.netSales = salesVal;
            rec.paidOrders = ordersVal;
            if (idxGrossSales >= 0) {
              const gs = parseMarketplaceNumber(row[idxGrossSales]);
              if (gs > 0) rec.grossSales = gs;
            }
          }

          if (idxClicks >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxClicks]));
            if (v > 0 || rec.productClicks === 0) rec.productClicks = v;
          }
          if (idxViews >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxViews]));
            if (v > 0 || rec.productViews === 0) rec.productViews = v;
          }
          if (idxVisitors >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxVisitors]));
            if (v > 0 || rec.visitors === 0) rec.visitors = v;
          }
          if (idxConv >= 0) {
            const v = parseMarketplaceNumber(row[idxConv], true);
            if (v > 0 || rec.conversionRatePct === 0) rec.conversionRatePct = v;
          }
          if (idxCancelOrd >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxCancelOrd]));
            if (v > 0) rec.cancelledOrders = v;
          }
          if (idxCancelSales >= 0) {
            const v = parseMarketplaceNumber(row[idxCancelSales]);
            if (v > 0) rec.cancelledSales = v;
          }
          if (idxRetOrd >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxRetOrd]));
            if (v > 0) rec.returnedOrders = v;
          }
          if (idxRetSales >= 0) {
            const v = parseMarketplaceNumber(row[idxRetSales]);
            if (v > 0) rec.returnedSales = v;
          }
          if (idxBuyers >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxBuyers]));
            if (v > 0) rec.buyers = v;
          }
          if (idxNewBuyers >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxNewBuyers]));
            if (v > 0) rec.newBuyers = v;
          }
          if (idxExistBuyers >= 0) {
            const v = Math.round(parseMarketplaceNumber(row[idxExistBuyers]));
            if (v > 0) rec.existingBuyers = v;
          }
          if (idxRepeat >= 0) {
            const v = parseMarketplaceNumber(row[idxRepeat], true);
            if (v > 0) rec.repeatBuyerRatePct = v;
          }

          if (idxAdmin >= 0 || idxShip >= 0 || idxPromo >= 0 || idxAds >= 0 || idxSettle >= 0) {
            const adminFee = idxAdmin >= 0 ? Math.abs(parseMarketplaceNumber(row[idxAdmin])) : 0;
            const shippingServiceFee = idxShip >= 0 ? Math.abs(parseMarketplaceNumber(row[idxShip])) : 0;
            const promoVoucherFee = idxPromo >= 0 ? Math.abs(parseMarketplaceNumber(row[idxPromo])) : 0;
            const adsFee = idxAds >= 0 ? Math.abs(parseMarketplaceNumber(row[idxAds])) : 0;
            const otherFee = idxOther >= 0 ? Math.abs(parseMarketplaceNumber(row[idxOther])) : 0;
            const settleVal = idxSettle >= 0 ? parseMarketplaceNumber(row[idxSettle]) : 0;
            if (adminFee > 0 || shippingServiceFee > 0 || promoVoucherFee > 0 || adsFee > 0 || settleVal > 0) {
              hasIncomeStatementCosts = true;
              const totFee = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
              rec.costs = {
                adminFee,
                shippingServiceFee,
                promoVoucherFee,
                adsFee,
                otherFee,
                netSettlement: settleVal > 0 ? settleVal : Math.max(0, rec.netSales - totFee),
                hasImportedCosts: true,
              };
            }
          }
        }
      }
      continue;
    }

    // A2. Shopee "Tinjauan Penjualan" (Daily Summary + Hourly 00:00..23:00: SPD, TCD, STD, APC)
    const isTinjauanSheet =
      sLower.includes('tinjauan penjualan') ||
      (rows[0] &&
        rows[0].map(normColHeader).some((h) => h.includes('total pengunjung')) &&
        rows[0].map(normColHeader).some((h) => h.includes('pesanan siap dikirim')));

    if (isTinjauanSheet) {
      detectedSheets.push(`${sheet.sheetName} (Daily & Hourly SPD/TCD/STD/APC)`);
      const parseDmyToken = (raw: unknown): { dateISO: string; hourStr: string } => {
        const s = String(raw ?? '').trim();
        // Match "15-12-2026 01:00"
        const dtMatch = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})\s+(\d{1,2}:\d{2})/.exec(s);
        if (dtMatch) {
          const iso = `${dtMatch[3]}-${dtMatch[2].padStart(2, '0')}-${dtMatch[1].padStart(2, '0')}`;
          const hr = dtMatch[4].padStart(5, '0');
          return { dateISO: iso, hourStr: hr };
        }
        // Match "15-12-2026-15-12-2026" or "15-12-2026"
        const dMatch = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/.exec(s);
        if (dMatch) {
          return {
            dateISO: `${dMatch[3]}-${dMatch[2].padStart(2, '0')}-${dMatch[1].padStart(2, '0')}`,
            hourStr: '',
          };
        }
        const fallback = parseMarketplaceDateISO(raw);
        return { dateISO: fallback ?? '', hourStr: '' };
      };

      // Find summary header & hourly header separately
      let activeColMap: Record<string, number> | null = null;
      const buildColMap = (hdrRow: unknown[]) => {
        const hNorm = hdrRow.map(normColHeader);
        return {
          date: findColIdx(hNorm, ['tanggal', 'date']),
          tcd: findColIdx(hNorm, ['total pengunjung kunjungan', 'total pengunjung']),
          buyersCreated: findColIdx(hNorm, ['total pembeli pesanan dibuat']),
          grossSales: findColIdx(hNorm, ['penjualan pesanan dibuat idr', 'penjualan pesanan dibuat']),
          std: findColIdx(hNorm, ['total pembeli pesanan siap dikirim']),
          spd: findColIdx(hNorm, ['penjualan pesanan siap dikirim idr', 'penjualan pesanan siap dikirim']),
          apc: findColIdx(hNorm, ['penjualan per pembeli']),
          convReady: findColIdx(hNorm, ['tingkat konversi']),
          qtyReady: findColIdx(hNorm, ['produk pesanan siap dikirim']),
          ordersCreated: findColIdx(hNorm, ['jumlah pesanan yang dibuat']),
          readyToCreated: findColIdx(hNorm, ['pesanan siap dikirim dibagi pesanan dibuat']),
        };
      };

      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row) || row.every((c) => String(c ?? '').trim() === '')) continue;
        const c0Norm = normColHeader(row[0]);
        if (c0Norm === 'tanggal' || c0Norm === 'date') {
          activeColMap = buildColMap(row);
          continue;
        }
        if (!activeColMap) continue;

        const { dateISO, hourStr } = parseDmyToken(row[activeColMap.date >= 0 ? activeColMap.date : 0]);
        if (!dateISO) continue;
        if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;

        const tcd = activeColMap.tcd >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.tcd])) : 0;
        const std = activeColMap.std >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.std])) : 0;
        const spd = activeColMap.spd >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.spd])) : 0;
        const apc = activeColMap.apc >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.apc])) : 0;
        const grossSales =
          activeColMap.grossSales >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.grossSales])) : 0;
        const buyersCreated =
          activeColMap.buyersCreated >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.buyersCreated])) : 0;
        const ordersCreated =
          activeColMap.ordersCreated >= 0
            ? Math.round(parseMarketplaceNumber(row[activeColMap.ordersCreated]))
            : buyersCreated;
        const qtyReady =
          activeColMap.qtyReady >= 0 ? Math.round(parseMarketplaceNumber(row[activeColMap.qtyReady])) : 0;
        const convPct =
          activeColMap.convReady >= 0 ? parseMarketplaceNumber(row[activeColMap.convReady], true) : 0;
        const readyToCreatedPct =
          activeColMap.readyToCreated >= 0
            ? parseMarketplaceNumber(row[activeColMap.readyToCreated], true)
            : 0;

        if (hourStr) {
          const hId = `shopee::${dateISO}::${hourStr}`;
          hourlyMap.set(hId, {
            id: hId,
            channel: 'shopee',
            dateISO,
            hourStr,
            tcd,
            std,
            spd,
            apc: apc > 0 ? apc : std > 0 ? Math.round(spd / std) : 0,
            ordersCreated,
            grossSales,
            qtyReady,
            convPct,
            readyToCreatedPct,
          });
        } else {
          shopStatsSalesDays.add(dateISO);
          const rec = ensureDay(dateISO);
          if (tcd > 0) rec.visitors = tcd;
          if (std > 0) {
            rec.readyOrders = std;
            rec.buyers = std;
            if (rec.paidOrders === 0) rec.paidOrders = std;
          }
          if (spd > 0) {
            rec.readySales = spd;
            if (rec.netSales === 0) rec.netSales = spd;
          }
          if (grossSales > 0 && rec.grossSales === 0) rec.grossSales = grossSales;
          if (buyersCreated > 0 && rec.grossOrders === 0) rec.grossOrders = buyersCreated;
          if (apc > 0) rec.apcOverride = apc;
          if (convPct > 0 && rec.conversionRatePct === 0) rec.conversionRatePct = convPct;
        }
      }
      continue;
    }

    // B. Asal Kunjungan / Sumber Kunjungan
    if (sLower.includes('asal kunjungan') || sLower.includes('sumber kunjungan')) {
      detectedSheets.push(sheet.sheetName);
      const src: MarketplaceTrafficSources = {
        productPage: 0,
        live: 0,
        video: 0,
        affiliate: 0,
        ads: 0,
        search: 0,
        recommendation: 0,
        shop: 0,
        cart: 0,
      };
      const hRowIdx = findHeaderRowIndex(rows, ['sumber', 'penjualan']);
      const hNorm = hRowIdx >= 0 ? rows[hRowIdx].map(normColHeader) : [];
      const idxSales = hRowIdx >= 0 ? findColIdx(hNorm, ['penjualan idr', 'penjualan', 'omzet', 'sales']) : -1;

      for (let r = Math.max(0, hRowIdx + 1); r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row)) continue;
        const label = row
          .slice(0, 3)
          .map((x) => String(x ?? '').trim().toLowerCase())
          .join(' ');
        if (!label) continue;
        let val = idxSales >= 0 ? parseMarketplaceNumber(row[idxSales]) : 0;
        if (val <= 0) {
          for (let c = 1; c < row.length; c++) {
            const n = parseMarketplaceNumber(row[c]);
            if (n > val) val = n;
          }
        }
        if (val <= 0) continue;
        if (label.includes('live')) src.live += val;
        else if (label.includes('video')) src.video += val;
        else if (label.includes('affiliate') || label.includes('afiliasi')) src.affiliate += val;
        else if (label.includes('iklan') || label.includes('ads')) src.ads += val;
        else if (label.includes('pencarian') || label.includes('search')) {
          src.search = (src.search ?? 0) + val;
          src.productPage += val;
        } else if (label.includes('rekomendasi') || label.includes('recommend')) {
          src.recommendation = (src.recommendation ?? 0) + val;
          src.productPage += val;
        } else if (label.includes('keranjang') || label.includes('cart')) {
          src.cart = (src.cart ?? 0) + val;
          src.productPage += val;
        } else if (label.includes('halaman produk') || label.includes('toko')) {
          src.shop = (src.shop ?? 0) + val;
          src.productPage += val;
        }
      }
      if (src.productPage + src.live + src.video + src.affiliate + src.ads > 0) {
        aggregateSources = src;
      }
      continue;
    }

    // C. SKU Contribution sheets: "(pesanan dibayar)Kontribusi..." & "(pesanan dibuat)Kontribusi..."
    if (
      (sLower.includes('kontribusi') && (sLower.includes('pesanan') || sLower.includes('produk'))) ||
      sLower.includes('performa sku') ||
      sLower.includes('produk')
    ) {
      const hRowIdx = findHeaderRowIndex(rows, ['kode produk', 'penjualan', 'produk']);
      if (hRowIdx >= 0) {
        detectedSheets.push(sheet.sheetName);
        hasShopStatsSkuSheet = true;
        const hNorm = rows[hRowIdx].map(normColHeader);
        const isPaidSku = !sLower.includes('pesanan dibuat');
        const idxCode = findColIdx(hNorm, ['kode produk', 'sku', 'item code', 'product id']);
        const idxName = findColIdx(hNorm, ['nama produk', 'produk', 'product name']);
        const usedNameIdx = new Set<number>(idxName >= 0 ? [idxName] : []);
        const idxQty = findColIdx(hNorm, ['qty terjual', 'qty', 'jumlah produk terjual', 'produk'], usedNameIdx);
        const idxStatus = findColIdx(hNorm, ['status produk saat ini', 'status produk', 'status']);
        const idxSales = findColIdx(hNorm, ['penjualan idr', 'net sales', 'penjualan', 'sales']);
        const idxViews = findColIdx(hNorm, ['jumlah produk dilihat', 'produk dilihat', 'views']);
        const idxClicks = findColIdx(hNorm, ['produk diklik', 'klik', 'clicks']);
        const idxOrders = findColIdx(hNorm, ['total pesanan', 'pesanan', 'orders']);
        const idxCtr = findColIdx(hNorm, ['persentase klik', 'ctr']);
        const idxConv = findColIdx(hNorm, ['tingkat konversi pesanan', 'tingkat konversi', 'conversion']);
        const idxAov = findColIdx(hNorm, ['penjualan per pesanan', 'aov']);
        const idxBuyers = findColIdx(hNorm, ['total pembeli', 'pembeli', 'buyers']);

        const pAnchor = anchorDateISO || new Date().toISOString().slice(0, 10);
        const periodKey = pAnchor.slice(0, 7);

        for (let r = hRowIdx + 1; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          const code = String(idxCode >= 0 ? row[idxCode] : '').trim();
          const name = String(idxName >= 0 ? row[idxName] : '').trim();
          if (!code && !name) continue;
          const skuCode = code || name.slice(0, 24);
          const salesVal = idxSales >= 0 ? parseMarketplaceNumber(row[idxSales]) : 0;
          const qtyVal = idxQty >= 0 ? Math.round(parseMarketplaceNumber(row[idxQty])) : 0;
          const ordersVal = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : 0;
          if (salesVal <= 0 && qtyVal <= 0 && ordersVal <= 0) continue;

          const statusRaw = String(idxStatus >= 0 ? row[idxStatus] : '').toLowerCase();
          const status: 'Normal' | 'Diarsipkan' =
            statusRaw.includes('arsip') || statusRaw.includes('archiv') || statusRaw.includes('nonaktif')
              ? 'Diarsipkan'
              : 'Normal';

          const key = `shopee::${periodKey}::${skuCode}`;
          const prev = skuMap.get(key);
          const views = idxViews >= 0 ? Math.round(parseMarketplaceNumber(row[idxViews])) : 0;
          const clicks = idxClicks >= 0 ? Math.round(parseMarketplaceNumber(row[idxClicks])) : 0;
          const ctrPct = idxCtr >= 0 ? parseMarketplaceNumber(row[idxCtr], true) : views > 0 ? (clicks / views) * 100 : 0;
          const convPct = idxConv >= 0 ? parseMarketplaceNumber(row[idxConv], true) : clicks > 0 ? (ordersVal / clicks) * 100 : 0;
          const buyers = idxBuyers >= 0 ? Math.round(parseMarketplaceNumber(row[idxBuyers])) : 0;
          const aov = idxAov >= 0 ? parseMarketplaceNumber(row[idxAov]) : ordersVal > 0 ? salesVal / ordersVal : 0;

          if (prev) {
            if (isPaidSku) {
              prev.netSales = salesVal;
              if (qtyVal > 0) prev.qtySold = qtyVal;
              if (ordersVal > 0) prev.orders = ordersVal;
            } else {
              prev.grossSales = salesVal;
            }
            if (views > 0) prev.views = views;
            if (clicks > 0) prev.clicks = clicks;
            if (ctrPct > 0) prev.ctrPct = ctrPct;
            if (convPct > 0) prev.conversionRatePct = convPct;
            if (buyers > 0) prev.buyers = buyers;
          } else {
            skuMap.set(key, {
              id: key,
              channel: 'shopee',
              periodKey,
              dateISO: `${periodKey}-15`,
              skuCode,
              productName: name || skuCode,
              status,
              grossSales: isPaidSku ? salesVal : salesVal,
              netSales: isPaidSku ? salesVal : 0,
              qtySold: qtyVal || ordersVal,
              orders: ordersVal,
              views,
              clicks,
              ctrPct,
              conversionRatePct: convPct,
              avgOrderValue: Math.round(aov),
              buyers,
            });
          }
        }
        continue;
      }
    }

    // D. Content sheets: "Kontribusi Livestream", "Kontribusi Video", "Kontribusi Affiliate"
    if (
      sLower.includes('livestream') ||
      sLower.includes('live') ||
      sLower.includes('video') ||
      sLower.includes('affiliate') ||
      sLower.includes('konten')
    ) {
      const hRowIdx = findHeaderRowIndex(rows, ['penjualan', 'pesanan', 'views', 'dilihat', 'omzet', 'klik']);
      if (hRowIdx >= 0) {
        detectedSheets.push(sheet.sheetName);
        const hNorm = rows[hRowIdx].map(normColHeader);
        const defaultType: MarketplaceContentType = sLower.includes('live')
          ? 'live'
          : sLower.includes('video')
            ? 'video'
            : 'affiliate';
        const idxType = findColIdx(hNorm, ['tipe', 'kanal', 'channel konten', 'type']);
        const idxTitle = findColIdx(hNorm, ['judul', 'nama', 'session', 'creator', 'affiliate', 'konten', 'title']);
        const idxViews = findColIdx(hNorm, ['views', 'penonton', 'dilihat', 'impresi']);
        const idxClicks = findColIdx(hNorm, ['klik', 'clicks', 'produk diklik']);
        const idxAtc = findColIdx(hNorm, ['keranjang', 'add to cart', 'atc']);
        const idxOrders = findColIdx(hNorm, ['pesanan', 'total pesanan', 'orders']);
        const idxRev = findColIdx(hNorm, ['omzet', 'penjualan', 'gmv', 'revenue', 'sales']);

        const pAnchor = anchorDateISO || new Date().toISOString().slice(0, 10);
        const periodKey = pAnchor.slice(0, 7);

        for (let r = hRowIdx + 1; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          const title = String(idxTitle >= 0 ? row[idxTitle] : row[0] ?? '').trim();
          const rev = idxRev >= 0 ? parseMarketplaceNumber(row[idxRev]) : 0;
          const orders = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : 0;
          const views = idxViews >= 0 ? Math.round(parseMarketplaceNumber(row[idxViews])) : 0;
          if (!title && rev <= 0 && orders <= 0) continue;
          if (title.toLowerCase().includes('total')) continue;

          const rawType = String(idxType >= 0 ? row[idxType] : '').toLowerCase();
          const cType: MarketplaceContentType = rawType.includes('live')
            ? 'live'
            : rawType.includes('video')
              ? 'video'
              : rawType.includes('aff')
                ? 'affiliate'
                : defaultType;
          const cleanTitle = title || `${cType.toUpperCase()} #${r}`;
          const key = `shopee::${periodKey}::${cType}::${cleanTitle}`;
          contentMap.set(key, {
            id: key,
            channel: 'shopee',
            periodKey,
            dateISO: `${periodKey}-15`,
            contentType: cType,
            title: cleanTitle,
            views,
            clicks: idxClicks >= 0 ? Math.round(parseMarketplaceNumber(row[idxClicks])) : 0,
            addToCart: idxAtc >= 0 ? Math.round(parseMarketplaceNumber(row[idxAtc])) : 0,
            orders,
            revenue: rev,
          });
        }
        continue;
      }
    }

    // E1. NEW Shopee Seller Center "Laporan Penghasilan" detailed Order + SKU table
    // Detected by header content anywhere in the sheet (works for multi-sheet .xlsx AND single-sheet .csv!)
    const detailedIncomeHeaderIdx = findShopeeIncomeDetailHeaderRow(rows);
    if (detailedIncomeHeaderIdx >= 0) {
      const hNorm = rows[detailedIncomeHeaderIdx].map(normColHeader);
      const idxViewBy = findColIdx(hNorm, ['lihat berdasarkan', 'view by']);
      const idxOrderNo = findColIdx(hNorm, ['no pesanan', 'order id', 'order sn']);
      const idxProductId = findColIdx(hNorm, ['id produk', 'product id', 'kode produk']);
      const idxProductName = findColIdx(hNorm, ['nama produk', 'product name']);
      const idxReleaseDate = findColIdx(hNorm, [
        'tanggal dana dilepaskan',
        'waktu dana dilepaskan',
        'payout completed date',
        'tanggal selesai',
        'waktu pesanan selesai',
      ]);
      const idxOrderDate = findColIdx(hNorm, [
        'waktu pesanan dibuat',
        'tanggal pesanan dibuat',
        'tanggal pesanan',
        'order creation date',
        'tanggal',
        'date',
      ]);
      const idxSettle = findColIdx(hNorm, [
        'total penghasilan',
        'total released amount',
        'dana dilepaskan',
        'net settlement',
        'dana cair',
        'penghasilan bersih',
      ]);
      const idxProductPrice = findColIdx(hNorm, [
        'harga produk',
        'harga asli produk',
        'harga asli',
        'merchandise subtotal',
        'net sales',
        'penjualan',
      ]);
      const idxRefund = findColIdx(hNorm, [
        'jumlah pengembalian dana ke pembeli',
        'pengembalian dana ke pembeli',
        'buyer refund',
      ]);
      const idxBuyerUser = findColIdx(hNorm, ['username pembeli', 'buyer username']);

      // Shipping flow columns (net shipping shortfall only; NEVER count Shopee's Gratis Ongkir subsidy as seller fee)
      const shippingFlowCols = hNorm
        .map((h, i) => ({ h, i }))
        .filter(
          ({ h }) =>
            h === 'ongkir dibayar pembeli' ||
            h === 'ongkos kirim yang dibayarkan ke jasa kirim' ||
            h === 'ongkir yang diteruskan oleh shopee ke jasa kirim' ||
            h === 'potongan ongkos kirim dari jasa kirim' ||
            h === 'diskon ongkir ditanggung jasa kirim' ||
            h === 'gratis ongkir dari shopee' ||
            h === 'ongkos kirim pengembalian barang' ||
            h === 'return to seller fee' ||
            h === 'kembali ke biaya pengiriman pengirim' ||
            h === 'pengembalian biaya kirim'
        )
        .map((x) => x.i);

      // Mutually exclusive fee column buckets matching Shopee's "Ringkasan Penghasilan"
      const usedFeeCols = new Set<number>(shippingFlowCols);
      const pickCols = (pred: (h: string) => boolean): number[] => {
        const res: number[] = [];
        hNorm.forEach((h, i) => {
          if (usedFeeCols.has(i) || !h) return;
          if (pred(h)) {
            usedFeeCols.add(i);
            res.push(i);
          }
        });
        return res;
      };

      const idxAdminCols = pickCols(
        (h) =>
          h.includes('biaya administrasi') ||
          h.includes('biaya admin') ||
          h === 'admin fee' ||
          h === 'commission fee' ||
          (h === 'komisi' && !h.includes('ams') && !h.includes('afiliasi'))
      );
      const idxShipServiceCols = pickCols(
        (h) =>
          h.includes('biaya gratis ongkir xtra') ||
          h.includes('biaya layanan') ||
          h.includes('cashback xtra') ||
          h.includes('biaya program') ||
          h === 'service fee'
      );
      const idxPromoCols = pickCols(
        (h) =>
          h.includes('voucher disponsor oleh penjual') ||
          h.includes('voucher ditanggung penjual') ||
          h.includes('voucher penjual') ||
          h.includes('voucher co fund disponsor oleh penjual') ||
          h.includes('cashback koin disponsori penjual') ||
          h.includes('cashback koin co fund disponsori penjual') ||
          h.includes('koin ditanggung penjual') ||
          h.includes('promo gratis ongkir dari penjual') ||
          h.includes('promo penjual') ||
          h.includes('diskon penjual') ||
          h.includes('biaya promo') ||
          h === 'seller voucher'
      );
      const idxAdsCols = pickCols(
        (h) =>
          h.includes('biaya kampanye') ||
          h.includes('biaya komisi ams') ||
          h.includes('biaya isi saldo otomatis') ||
          h.includes('biaya iklan') ||
          h.includes('biaya ams') ||
          h.includes('ads spend') ||
          h === 'iklan' ||
          h === 'ads'
      );
      const idxOtherCols = pickCols(
        (h) =>
          h.includes('biaya proses pesanan') ||
          h.includes('biaya transaksi') ||
          h.includes('biaya pembayaran') ||
          h === 'premi' ||
          h === 'fbs fee' ||
          h === 'pph 22' ||
          h.startsWith('pph ') ||
          h.includes('biaya lainnya') ||
          h.includes('komisi afiliasi') ||
          h === 'other fee'
      );

      // Determine whether this table has explicit Order-level summary rows alongside Sku rows
      let hasOrderLevelRows = false;
      if (idxViewBy >= 0) {
        for (let r = detailedIncomeHeaderIdx + 1; r < rows.length; r++) {
          const v = String(rows[r]?.[idxViewBy] ?? '').trim().toLowerCase();
          if (v === 'order' || v === 'pesanan') {
            hasOrderLevelRows = true;
            break;
          }
        }
      }

      const orderBuyerMap = new Map<string, string>();
      const dailyOrdersSeen = new Map<string, Set<string>>();
      const dailyBuyersSeen = new Map<string, Set<string>>();
      const incomeSkuAgg = new Map<
        string,
        {
          periodKey: string;
          skuCode: string;
          productName: string;
          grossSales: number;
          netSales: number;
          qtyLines: number;
          orders: Set<string>;
          buyers: Set<string>;
        }
      >();

      const sumFeeOutflow = (row: unknown[], cols: number[]) =>
        cols.reduce((acc, ci) => {
          const v = parseMarketplaceNumber(row[ci]);
          // Fees in Shopee Income are negative numbers (or positive magnitudes in some exports)
          return acc + Math.abs(v);
        }, 0);

      let importedOrderCount = 0;

      for (let r = detailedIncomeHeaderIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row) || row.length < 6) continue;

        const viewBy = idxViewBy >= 0 ? String(row[idxViewBy] ?? '').trim().toLowerCase() : '';
        const isOrderRow =
          !hasOrderLevelRows || viewBy === 'order' || viewBy === 'pesanan' || viewBy === '';
        const isSkuRow = viewBy === 'sku';

        const orderNo = idxOrderNo >= 0 ? String(row[idxOrderNo] ?? '').trim() : '';
        if (!orderNo || orderNo === '-' || orderNo.toLowerCase().includes('no. pesanan')) continue;

        const dateISO =
          parseMarketplaceDateISO(idxReleaseDate >= 0 ? row[idxReleaseDate] : null) ??
          parseMarketplaceDateISO(idxOrderDate >= 0 ? row[idxOrderDate] : null);
        if (!dateISO) continue;
        if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;

        const hargaProduk = idxProductPrice >= 0 ? Math.max(0, parseMarketplaceNumber(row[idxProductPrice])) : 0;
        const refundAmt = idxRefund >= 0 ? Math.abs(parseMarketplaceNumber(row[idxRefund])) : 0;
        const netOrderSales = Math.max(0, hargaProduk - refundAmt);
        const buyerUser = idxBuyerUser >= 0 ? String(row[idxBuyerUser] ?? '').trim() : '';

        if (isOrderRow) {
          if (buyerUser && buyerUser !== '-') {
            orderBuyerMap.set(orderNo, buyerUser);
          }

          const rec = ensureDay(dateISO);
          rec.costs.hasImportedCosts = true;
          hasIncomeStatementCosts = true;
          importedOrderCount++;

          const adminVal = sumFeeOutflow(row, idxAdminCols);
          const xtraServiceVal = sumFeeOutflow(row, idxShipServiceCols);
          const netShipFlow = shippingFlowCols.reduce(
            (acc, ci) => acc + parseMarketplaceNumber(row[ci]),
            0
          );
          const shipShortfall = netShipFlow < 0 ? Math.abs(netShipFlow) : 0;
          const promoVal = sumFeeOutflow(row, idxPromoCols);
          const adsVal = sumFeeOutflow(row, idxAdsCols);
          const otherVal = sumFeeOutflow(row, idxOtherCols);
          const settleVal = idxSettle >= 0 ? parseMarketplaceNumber(row[idxSettle]) : 0;

          rec.costs.adminFee += adminVal;
          rec.costs.shippingServiceFee += xtraServiceVal + shipShortfall;
          rec.costs.promoVoucherFee += promoVal;
          rec.costs.adsFee += adsVal;
          rec.costs.otherFee += otherVal;
          if (idxSettle >= 0) {
            rec.costs.netSettlement += settleVal;
          }

          if (!shopStatsSalesDays.has(dateISO)) {
            rec.grossSales += hargaProduk;
            rec.netSales += netOrderSales;
            if (refundAmt > 0) {
              rec.returnedSales += refundAmt;
              rec.returnedOrders += 1;
            }
            let ordSet = dailyOrdersSeen.get(dateISO);
            if (!ordSet) {
              ordSet = new Set<string>();
              dailyOrdersSeen.set(dateISO, ordSet);
            }
            ordSet.add(orderNo);
            rec.paidOrders = ordSet.size;
            rec.grossOrders = ordSet.size;

            if (buyerUser && buyerUser !== '-') {
              let bSet = dailyBuyersSeen.get(dateISO);
              if (!bSet) {
                bSet = new Set<string>();
                dailyBuyersSeen.set(dateISO, bSet);
              }
              bSet.add(buyerUser);
              rec.buyers = bSet.size;
            }
          }
        }

        if (isSkuRow && !hasShopStatsSkuSheet) {
          const prodId = idxProductId >= 0 ? String(row[idxProductId] ?? '').trim() : '';
          const prodName = idxProductName >= 0 ? String(row[idxProductName] ?? '').trim() : '';
          if ((prodId && prodId !== '-') || (prodName && prodName !== '-')) {
            const skuCode = prodId && prodId !== '-' ? prodId : prodName.slice(0, 24);
            const periodKey = dateISO.slice(0, 7);
            const skuKey = `shopee::${periodKey}::${skuCode}`;
            let agg = incomeSkuAgg.get(skuKey);
            if (!agg) {
              agg = {
                periodKey,
                skuCode,
                productName: prodName && prodName !== '-' ? prodName : skuCode,
                grossSales: 0,
                netSales: 0,
                qtyLines: 0,
                orders: new Set<string>(),
                buyers: new Set<string>(),
              };
              incomeSkuAgg.set(skuKey, agg);
            }
            agg.grossSales += hargaProduk;
            agg.netSales += netOrderSales;
            agg.qtyLines += 1;
            agg.orders.add(orderNo);
            const parentBuyer = orderBuyerMap.get(orderNo) || buyerUser;
            if (parentBuyer && parentBuyer !== '-') agg.buyers.add(parentBuyer);
          }
        }
      }

      if (importedOrderCount > 0) {
        parsedDetailedIncomeSheet = true;
        detectedSheets.push(`${sheet.sheetName} (Laporan Penghasilan: ${importedOrderCount} order)`);

        if (!hasShopStatsSkuSheet && incomeSkuAgg.size > 0) {
          incomeSkuAgg.forEach((agg, skuKey) => {
            if (skuMap.has(skuKey)) return;
            const ordCount = Math.max(1, agg.orders.size);
            skuMap.set(skuKey, {
              id: skuKey,
              channel: 'shopee',
              periodKey: agg.periodKey,
              dateISO: `${agg.periodKey}-15`,
              skuCode: agg.skuCode,
              productName: agg.productName,
              status: 'Normal',
              grossSales: Math.round(agg.grossSales),
              netSales: Math.round(agg.netSales),
              qtySold: Math.max(agg.qtyLines, ordCount),
              orders: ordCount,
              views: 0,
              clicks: 0,
              ctrPct: 0,
              conversionRatePct: 0,
              avgOrderValue: Math.round(agg.netSales / ordCount),
              buyers: Math.max(agg.buyers.size, ordCount),
            });
          });
        }
      }
      continue;
    }

    // E2. Legacy Shopee Income Statement / Laporan Penghasilan (older format without Lihat berdasarkan/No. Pesanan)
    if (
      !sLower.includes('penyesuaian') &&
      !sLower.includes('adjustment') &&
      !sLower.includes('ongkir') &&
      (sLower.includes('income') ||
        sLower.includes('penghasilan') ||
        sLower.includes('settlement') ||
        sLower.includes('keuangan') ||
        sLower.includes('dana') ||
        sLower.includes('biaya') ||
        sLower.includes('fee') ||
        sLower.includes('rincian') ||
        sLower === 'pesanan' ||
        sLower === 'order' ||
        sLower === 'orders')
    ) {
      const hRowIdx = findHeaderRowIndex(
        rows,
        [
          'tanggal',
          'periode',
          'biaya administrasi',
          'biaya admin',
          'dana dilepaskan',
          'total penghasilan',
          'biaya layanan',
          'biaya proses pesanan',
        ],
        25
      );
      if (hRowIdx >= 0) {
        const hNorm = rows[hRowIdx].map(normColHeader);
        const isAdjustmentTable = hNorm.some(
          (h) => h.includes('alasan penyesuaian') || h.includes('tipe penyesuaian') || h.includes('biaya penyesuaian')
        );
        if (isAdjustmentTable) continue;
        const idxDate = findColIdx(hNorm, [
          'tanggal dana dilepaskan',
          'waktu dana dilepaskan',
          'tanggal selesai',
          'waktu pesanan selesai',
          'tanggal pesanan dibuat',
          'tanggal pesanan',
          'tanggal',
          'periode',
          'bulan',
          'date',
        ]);
        const idxAdminCols = hNorm
          .map((h, i) => ({ h, i }))
          .filter(
            ({ h }) =>
              h.includes('biaya administrasi') ||
              h.includes('biaya admin') ||
              h === 'admin fee' ||
              h === 'komisi' ||
              h.includes('commission')
          )
          .map((x) => x.i);
        const idxShipCols = hNorm
          .map((h, i) => ({ h, i }))
          .filter(
            ({ h }) =>
              h.includes('biaya layanan') ||
              h.includes('biaya gratis ongkir xtra') ||
              (h.includes('gratis ongkir') && !h.includes('dari shopee') && !h.includes('promo gratis ongkir')) ||
              h.includes('cashback xtra') ||
              h.includes('biaya program') ||
              h.includes('biaya ongkir') ||
              h.includes('service fee')
          )
          .map((x) => x.i);
        const idxPromoCols = hNorm
          .map((h, i) => ({ h, i }))
          .filter(
            ({ h }) =>
              h.includes('voucher ditanggung penjual') ||
              h.includes('voucher disponsor oleh penjual') ||
              h.includes('voucher penjual') ||
              h.includes('promo penjual') ||
              h.includes('diskon penjual') ||
              h.includes('biaya promo') ||
              h.includes('koin ditanggung penjual') ||
              h.includes('cashback koin disponsori penjual') ||
              h === 'voucher'
          )
          .map((x) => x.i);
        const idxAdsCols = hNorm
          .map((h, i) => ({ h, i }))
          .filter(
            ({ h }) =>
              h.includes('biaya iklan') ||
              h.includes('biaya kampanye') ||
              h.includes('biaya komisi ams') ||
              h.includes('ads spend') ||
              h === 'iklan' ||
              h === 'ads'
          )
          .map((x) => x.i);
        const idxOtherCols = hNorm
          .map((h, i) => ({ h, i }))
          .filter(
            ({ h }) =>
              h.includes('biaya proses pesanan') ||
              h.includes('biaya transaksi') ||
              h.includes('biaya pembayaran') ||
              h.includes('biaya lainnya') ||
              h.includes('biaya ams') ||
              h.includes('komisi afiliasi') ||
              h === 'pph 22' ||
              h.includes('penyesuaian')
          )
          .map((x) => x.i);
        const idxSettle = findColIdx(hNorm, [
          'total penghasilan',
          'dana dilepaskan',
          'net settlement',
          'dana cair',
          'penghasilan bersih',
        ]);
        const idxSales = findColIdx(hNorm, [
          'harga produk',
          'harga asli produk',
          'harga asli',
          'total pembayaran pembeli',
          'total pembayaran',
          'net sales',
          'penjualan',
        ]);

        const hasAnyCostCol =
          idxAdminCols.length > 0 ||
          idxShipCols.length > 0 ||
          idxPromoCols.length > 0 ||
          idxAdsCols.length > 0 ||
          idxOtherCols.length > 0 ||
          idxSettle >= 0;

        if (hasAnyCostCol && idxDate >= 0) {
          detectedSheets.push(sheet.sheetName);
          hasIncomeStatementCosts = true;
          const sumColsAbs = (row: unknown[], cols: number[]) =>
            cols.reduce((acc, ci) => acc + Math.abs(parseMarketplaceNumber(row[ci])), 0);

          for (let r = hRowIdx + 1; r < rows.length; r++) {
            const row = rows[r];
            if (!Array.isArray(row)) continue;
            const dateISO = parseMarketplaceDateISO(row[idxDate]);
            if (!dateISO) continue;
            if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;
            const rec = ensureDay(dateISO);
            rec.costs.hasImportedCosts = true;
            rec.costs.adminFee += sumColsAbs(row, idxAdminCols);
            rec.costs.shippingServiceFee += sumColsAbs(row, idxShipCols);
            rec.costs.promoVoucherFee += sumColsAbs(row, idxPromoCols);
            rec.costs.adsFee += sumColsAbs(row, idxAdsCols);
            rec.costs.otherFee += sumColsAbs(row, idxOtherCols);
            if (idxSettle >= 0) {
              rec.costs.netSettlement += parseMarketplaceNumber(row[idxSettle]);
            }
            if (idxSales >= 0 && !shopStatsSalesDays.has(dateISO)) {
              rec.netSales += parseMarketplaceNumber(row[idxSales]);
            }
          }
        }
      }
    }
  }

  // Fallback: apply "Ringkasan Penghasilan" (Summary sheet) when detailed order rows were not present
  if (!parsedDetailedIncomeSheet && !hasIncomeStatementCosts) {
    const summaryFallback = tryParseShopeeIncomeSummaryFallback(sheets);
    if (summaryFallback) {
      hasIncomeStatementCosts = true;
      detectedSheets.push(summaryFallback.sheetName);
      anchorDateISO = summaryFallback.endISO || summaryFallback.dateISO;

      // Build list of dates between startISO..endISO (capped at 62 days for safety)
      const rangeDates: string[] = [];
      let curIso = summaryFallback.startISO;
      while (curIso <= summaryFallback.endISO && rangeDates.length < 62) {
        rangeDates.push(curIso);
        curIso = addDaysUTCISO(curIso, 1);
      }
      if (rangeDates.length === 0) rangeDates.push(summaryFallback.dateISO);

      const existingInRange = rangeDates
        .map((d) => dailyMap.get(d))
        .filter((r): r is MarketplaceDailyRecord => Boolean(r && r.netSales > 0));

      const distributeInt = (total: number, weights: number[]): number[] => {
        const sumW = weights.reduce((a, b) => a + b, 0);
        if (weights.length === 0) return [];
        if (sumW <= 0) {
          const base = Math.floor(total / weights.length);
          let rem = total - base * weights.length;
          return weights.map(() => {
            const add = rem > 0 ? 1 : 0;
            if (rem > 0) rem -= 1;
            return base + add;
          });
        }
        const raw = weights.map((w) => Math.floor((total * w) / sumW));
        let rem = total - raw.reduce((a, b) => a + b, 0);
        for (let i = 0; i < raw.length && rem > 0; i++) {
          raw[i] += 1;
          rem -= 1;
        }
        return raw;
      };

      const targets =
        existingInRange.length > 0
          ? existingInRange
          : rangeDates.map((d) => ensureDay(d));
      const weights =
        existingInRange.length > 0
          ? existingInRange.map((r) => r.netSales)
          : targets.map(() => 1);

      const dSales =
        existingInRange.length > 0
          ? null
          : distributeInt(summaryFallback.netSales, weights);
      const dAdmin = distributeInt(summaryFallback.adminFee, weights);
      const dShip = distributeInt(summaryFallback.shippingServiceFee, weights);
      const dPromo = distributeInt(summaryFallback.promoVoucherFee, weights);
      const dAds = distributeInt(summaryFallback.adsFee, weights);
      const dOther = distributeInt(summaryFallback.otherFee, weights);
      const dSettle = distributeInt(summaryFallback.netSettlement, weights);

      targets.forEach((rec, idx) => {
        if (dSales) {
          rec.netSales = dSales[idx];
          rec.grossSales = dSales[idx];
        }
        rec.costs = {
          adminFee: dAdmin[idx],
          shippingServiceFee: dShip[idx],
          promoVoucherFee: dPromo[idx],
          adsFee: dAds[idx],
          otherFee: dOther[idx],
          netSettlement: dSettle[idx],
          hasImportedCosts: true,
        };
      });
    }
  }

  // Finalize daily records: reconcile gross/net, distribute aggregate traffic sources, and fill cost estimates if no income sheet
  const dailyList = Array.from(dailyMap.values()).sort((a, b) => a.dateISO.localeCompare(b.dateISO));
  const totalNet = dailyList.reduce((s, d) => s + d.netSales, 0);

  dailyList.forEach((rec) => {
    if (rec.grossSales <= 0 && rec.netSales > 0) {
      rec.grossSales = rec.netSales + rec.cancelledSales + rec.returnedSales;
    }
    if (rec.grossOrders <= 0 && rec.paidOrders > 0) {
      rec.grossOrders = rec.paidOrders + rec.cancelledOrders + rec.returnedOrders;
    }
    if (rec.netSales <= 0 && rec.grossSales > 0) {
      rec.netSales = Math.max(0, rec.grossSales - rec.cancelledSales - rec.returnedSales);
    }
    if (rec.paidOrders <= 0 && rec.grossOrders > 0) {
      rec.paidOrders = Math.max(0, rec.grossOrders - rec.cancelledOrders - rec.returnedOrders);
    }

    if (aggregateSources && totalNet > 0) {
      const share = rec.netSales / totalNet;
      rec.sources = {
        productPage: Math.round(aggregateSources.productPage * share),
        live: Math.round(aggregateSources.live * share),
        video: Math.round(aggregateSources.video * share),
        affiliate: Math.round(aggregateSources.affiliate * share),
        ads: Math.round(aggregateSources.ads * share),
        search: Math.round((aggregateSources.search ?? 0) * share),
        recommendation: Math.round((aggregateSources.recommendation ?? 0) * share),
        shop: Math.round((aggregateSources.shop ?? 0) * share),
        cart: Math.round((aggregateSources.cart ?? 0) * share),
      };
    } else if (
      rec.sources.productPage +
        rec.sources.live +
        rec.sources.video +
        rec.sources.affiliate +
        rec.sources.ads ===
        0 &&
      rec.netSales > 0
    ) {
      rec.sources.productPage = rec.netSales;
    }

    if (!rec.costs.hasImportedCosts) {
      rec.costs = estimateCostsForChannel('shopee', rec.netSales, rec.dateISO, rec.paidOrders);
    } else if (rec.costs.netSettlement <= 0 && rec.netSales > 0) {
      rec.costs.netSettlement = Math.max(0, rec.netSales - totalMarketplaceCost(rec.costs));
    }
  });

  return {
    channel: 'shopee',
    fileName,
    detectedSheets,
    dailyRecords: dailyList,
    skuRecords: Array.from(skuMap.values()),
    contentRecords: Array.from(contentMap.values()),
    hourlyRecords: Array.from(hourlyMap.values()).sort((a, b) => a.id.localeCompare(b.id)),
    hasIncomeStatementCosts,
    dateMinISO: dailyList[0]?.dateISO ?? anchorDateISO,
    dateMaxISO: dailyList[dailyList.length - 1]?.dateISO ?? anchorDateISO,
    totalNetSales: dailyList.reduce((s, d) => s + d.netSales, 0),
    totalGrossSales: dailyList.reduce((s, d) => s + d.grossSales, 0),
    totalOrders: dailyList.reduce((s, d) => s + d.paidOrders, 0),
  };
}

// ==================== 2. AUTO-PARSER TOKOPEDIA & TIKTOK SHOP SELLER CENTER ====================

/**
 * Detects the unified TikTok Shop & Tokopedia Seller Center Order Settlement / Finance export header
 * (e.g. "ID Pesanan/Penyesuaian", "Jenis transaksi", "Waktu pembayaran pesanan",
 * "Jumlah penyelesaian pembayaran", "Total Pendapatan", "Total Biaya", "Biaya komisi platform", ...).
 */
function findTokopediaTikTokSettlementHeaderRow(rows: unknown[][]): number {
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.length < 6) continue;
    const hNorm = row.map(normColHeader);
    const hasOrderId = hNorm.some(
      (c) =>
        c === 'id pesanan penyesuaian' ||
        c === 'order adjustment id' ||
        c === 'id pesanan' ||
        c === 'order id'
    );
    if (!hasOrderId) continue;
    const hasDateCol = hNorm.some(
      (c) =>
        c.includes('waktu pembayaran pesanan') ||
        c.includes('waktu penyelesaian pesanan') ||
        c.includes('waktu pesanan dibuat') ||
        c.includes('order settled time') ||
        c.includes('order created time') ||
        c.includes('settlement time')
    );
    const hasSettlementMetric = hNorm.some(
      (c) =>
        c.includes('jumlah penyelesaian pembayaran') ||
        c.includes('total settlement amount') ||
        c === 'total pendapatan' ||
        c === 'total revenue' ||
        c.includes('biaya komisi platform') ||
        c === 'total biaya'
    );
    if (hasDateCol && hasSettlementMetric) {
      return r;
    }
  }
  return -1;
}

export function parseTokopediaTikTokSheets(
  sheets: Array<{ sheetName: string; rows: unknown[][] }>,
  channel: 'tokopedia' | 'tiktok',
  fileName: string
): MarketplaceImportPreview {
  const dailyMap = new Map<string, MarketplaceDailyRecord>();
  const skuMap = new Map<string, MarketplaceSkuRecord>();
  const contentMap = new Map<string, MarketplaceContentRecord>();
  const hourlyMap = new Map<string, MarketplaceHourlyRecord>();
  const detectedSheets: string[] = [];
  let hasIncomeStatementCosts = false;
  let anchorDateISO = '';
  const dataCompassSalesDays = new Set<string>();

  const ensureDay = (dateISO: string, rowChannel: MarketplaceChannel = channel) => {
    const key = `${rowChannel}::${dateISO}`;
    let rec = dailyMap.get(key);
    if (!rec) {
      rec = emptyDailyShell(rowChannel, dateISO);
      dailyMap.set(key, rec);
    }
    return rec;
  };

  for (const sheet of sheets) {
    const sLower = sheet.sheetName.trim().toLowerCase();
    const rows = sheet.rows;
    if (!rows || rows.length < 2) continue;

    // 0. NEW Unified TikTok Shop & Tokopedia Seller Center Settlement / Finance Export
    const settlementHeaderIdx = findTokopediaTikTokSettlementHeaderRow(rows);
    if (settlementHeaderIdx >= 0) {
      const hNorm = rows[settlementHeaderIdx].map(normColHeader);
      const idxOrderId = findColIdx(hNorm, [
        'id pesanan penyesuaian',
        'order adjustment id',
        'id pesanan',
        'order id',
      ]);
      const idxTxType = findColIdx(hNorm, ['jenis transaksi', 'type', 'transaction type']);
      const idxSettleDate = findColIdx(hNorm, [
        'waktu penyelesaian pesanan',
        'order settled time',
        'settlement time',
      ]);
      const idxPayDate = findColIdx(hNorm, [
        'waktu pembayaran pesanan',
        'waktu pesanan dibuat',
        'order created time',
        'order payment time',
        'tanggal',
        'date',
      ]);
      const idxSettlementAmt = findColIdx(hNorm, [
        'jumlah penyelesaian pembayaran',
        'total settlement amount',
        'net settlement',
      ]);
      const idxTotalRevenue = findColIdx(hNorm, [
        'total pendapatan',
        'total revenue',
        'subtotal setelah diskon penjual',
        'subtotal after seller discounts',
      ]);
      const idxSubtotalBeforeDisc = findColIdx(hNorm, [
        'subtotal sebelum diskon',
        'subtotal before discounts',
        'subtotal sebelum diskon penjual',
      ]);
      const idxRefundAfterDisc = findColIdx(hNorm, [
        'total pengembalian dana setelah diskon',
        'refund subtotal after seller discounts',
      ]);
      const idxTotalBiaya = findColIdx(hNorm, ['total biaya', 'total fees']);
      const idxOrderSource = findColIdx(hNorm, ['sumber pesanan', 'order source']);

      // Net shipping summary column (already equals sum of ALL ongkir sub-columns including Biaya layanan logistik)
      const idxOngkirSummary = findColIdx(hNorm, ['ongkir', 'shipping fee', 'total shipping fee']);
      const ongkirSubCols = hNorm
        .map((h, i) => ({ h, i }))
        .filter(
          ({ h }) =>
            h === 'ongkir yang ditalangi penyedia jasa logistik' ||
            h === 'ongkir penggantian ditanggung pembeli' ||
            h === 'ongkir penukaran ditanggung pembeli' ||
            h === 'ongkir yang ditanggung platform' ||
            h === 'ongkir yang ditanggung pembeli' ||
            h === 'pengembalian ongkir yang dibayar pembeli' ||
            h === 'ongkir pengembalian barang yang ditanggung pembeli' ||
            h === 'subsidi ongkir' ||
            h === 'biaya pengiriman sesuai jarak dari program horison' ||
            h === 'biaya layanan logistik' ||
            h === 'penggantian biaya asuransi' ||
            h === 'actual shipping fee' ||
            h === 'platform shipping fee discount' ||
            h === 'customer shipping fee' ||
            h === 'shipping fee subsidy'
        )
        .map((x) => x.i);

      // Reserve non-fee, summary, and trailing reference columns so they are NEVER double-counted into fee buckets
      const reservedCols = new Set<number>(
        [
          idxOrderId,
          idxTxType,
          idxSettleDate,
          idxPayDate,
          idxSettlementAmt,
          idxTotalRevenue,
          idxSubtotalBeforeDisc,
          idxRefundAfterDisc,
          idxTotalBiaya,
          idxOrderSource,
          idxOngkirSummary,
          ...ongkirSubCols,
        ].filter((i) => i >= 0)
      );
      hNorm.forEach((h, i) => {
        if (
          h === 'mata uang' ||
          h === 'currency' ||
          h === 'subtotal setelah diskon penjual' ||
          h === 'diskon penjual' ||
          h === 'total pengembalian dana sebelum diskon' ||
          h === 'pengembalian dana diskon penjual' ||
          h === 'jumlah penyesuaian' ||
          h === 'id pesanan terkait' ||
          h === 'pembayaran oleh pembeli' ||
          h === 'pengembalian dana pembeli' ||
          h.startsWith('diskon voucher') ||
          h.startsWith('pengembalian dana diskon') ||
          h === 'diskon platform' ||
          h === 'diskon ongkir dari penjual' ||
          h.includes('berat paket') ||
          h === 'detail produk terjual'
        ) {
          reservedCols.add(i);
        }
      });

      const pickCols = (pred: (h: string) => boolean): number[] => {
        const res: number[] = [];
        hNorm.forEach((h, i) => {
          if (reservedCols.has(i) || !h) return;
          if (pred(h)) {
            reservedCols.add(i);
            res.push(i);
          }
        });
        return res;
      };

      const idxAdminCols = pickCols(
        (h) =>
          h.includes('biaya komisi platform') ||
          h === 'komisi dinamis' ||
          h.includes('dynamic commission') ||
          h.includes('platform commission') ||
          h.includes('biaya layanan mall') ||
          h.includes('biaya layanan khusus platform') ||
          h.includes('biaya layanan pre order') ||
          h.includes('biaya layanan program eams') ||
          h.includes('program layanan terkelola')
      );

      const idxShipServiceCols = pickCols(
        (h) =>
          h.includes('biaya layanan program bebas ongkir') ||
          h.includes('biaya layanan program growth xtra') ||
          h.includes('biaya layanan growth xtra') ||
          h.includes('biaya layanan khusus live') ||
          h.includes('biaya dilayani tokopedia') ||
          h.includes('biaya penanganan dilayani tokopedia') ||
          h.includes('ongkir pesanan gagal kirim') ||
          h.includes('ongkir pengembalian barang karena kesalahan pembeli') ||
          h.includes('shipping fee program') ||
          h.includes('sfx')
      );

      const idxPromoCols = pickCols(
        (h) =>
          h.includes('brands crazy deal') ||
          h.includes('flash sale') ||
          h.includes('biaya sumber daya campaign') ||
          h.includes('voucher gmv max') ||
          h.includes('pajak penjualan atas voucher gmv max') ||
          h.includes('campaign resource fee')
      );

      const idxAdsCols = pickCols(
        (h) =>
          h.includes('biaya iklan gmv max') ||
          h.includes('biaya pemasaran autopilot') ||
          h.includes('komisi afiliasi') ||
          h.includes('komisi mitra afiliasi') ||
          h.includes('komisi iklan toko') ||
          h.includes('deposit komisi afiliasi') ||
          h.includes('pengembalian dana komisi afiliasi') ||
          h.includes('komisi mitra tiktok') ||
          h.includes('affiliate commission') ||
          h.includes('gmv max')
      );

      const idxOtherCols = pickCols(
        (h) =>
          h.includes('biaya pemrosesan pesanan') ||
          h === 'biaya pembayaran' ||
          h.includes('credit card installment') ||
          h.includes('handling fee') ||
          h.includes('biaya program paylater') ||
          h.includes('pph pasal 22') ||
          h.startsWith('pph ') ||
          h.includes('biaya layanan penginstalan') ||
          h.includes('biaya asuransi') ||
          h.includes('biaya produk sesuai jarak') ||
          h.includes('order processing fee') ||
          h.includes('payment fee')
      );

      let importedTxCount = 0;
      const countByChannel: Record<string, number> = {};

      const sumSignedCols = (row: unknown[], cols: number[]) =>
        cols.reduce((acc, ci) => acc + parseMarketplaceNumber(row[ci]), 0);

      for (let r = settlementHeaderIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!Array.isArray(row) || row.length < 5) continue;

        const orderId = idxOrderId >= 0 ? String(row[idxOrderId] ?? '').trim() : '';
        if (!orderId || orderId === '-' || orderId.toLowerCase().includes('id pesanan')) continue;

        const dateISO =
          parseMarketplaceDateISO(idxSettleDate >= 0 ? row[idxSettleDate] : null) ??
          parseMarketplaceDateISO(idxPayDate >= 0 ? row[idxPayDate] : null);
        if (!dateISO) continue;
        if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;

        // Always merge Tokopedia & TikTok Shop rows into unified Tokped / TikTok channel ('tokopedia')
        const rowChannel: 'tokopedia' = 'tokopedia';

        const txType = idxTxType >= 0 ? String(row[idxTxType] ?? '').trim().toLowerCase() : 'pesanan';
        const isOrderTx =
          !txType ||
          txType.includes('pesanan') ||
          txType.includes('order') ||
          txType.includes('pengembalian') ||
          txType.includes('refund');

        const revVal = idxTotalRevenue >= 0 ? parseMarketplaceNumber(row[idxTotalRevenue]) : 0;
        const grossVal =
          idxSubtotalBeforeDisc >= 0 ? parseMarketplaceNumber(row[idxSubtotalBeforeDisc]) : revVal;
        const refundVal =
          idxRefundAfterDisc >= 0 ? Math.abs(parseMarketplaceNumber(row[idxRefundAfterDisc])) : 0;
        const settleVal =
          idxSettlementAmt >= 0 ? parseMarketplaceNumber(row[idxSettlementAmt]) : 0;
        const totalBiayaRaw =
          idxTotalBiaya >= 0 ? parseMarketplaceNumber(row[idxTotalBiaya]) : 0;

        const adminSigned = sumSignedCols(row, idxAdminCols);
        const shipSvcSigned = sumSignedCols(row, idxShipServiceCols);
        const ongkirNet =
          idxOngkirSummary >= 0
            ? parseMarketplaceNumber(row[idxOngkirSummary])
            : sumSignedCols(row, ongkirSubCols);
        const promoSigned = sumSignedCols(row, idxPromoCols);
        const adsSigned = sumSignedCols(row, idxAdsCols);
        const otherSigned = sumSignedCols(row, idxOtherCols);

        const adminFee = adminSigned < 0 ? Math.abs(adminSigned) : 0;
        const shippingServiceFee =
          (shipSvcSigned < 0 ? Math.abs(shipSvcSigned) : 0) +
          (ongkirNet < 0 ? Math.abs(ongkirNet) : 0);
        const promoVoucherFee = promoSigned < 0 ? Math.abs(promoSigned) : 0;
        const adsFee = adsSigned < 0 ? Math.abs(adsSigned) : 0;
        let otherFee = otherSigned < 0 ? Math.abs(otherSigned) : 0;

        // Reconcile any newly introduced/unmapped fee column against official Total Biaya
        if (idxTotalBiaya >= 0 && totalBiayaRaw < 0) {
          const officialTotalFee = Math.abs(totalBiayaRaw);
          const mappedSum = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
          const diff = Math.round(officialTotalFee - mappedSum);
          if (diff > 0) {
            otherFee += diff;
          }
        }

        const rec = ensureDay(dateISO, rowChannel);
        rec.costs.hasImportedCosts = true;
        hasIncomeStatementCosts = true;
        importedTxCount++;
        countByChannel[rowChannel] = (countByChannel[rowChannel] ?? 0) + 1;

        rec.costs.adminFee += adminFee;
        rec.costs.shippingServiceFee += shippingServiceFee;
        rec.costs.promoVoucherFee += promoVoucherFee;
        rec.costs.adsFee += adsFee;
        rec.costs.otherFee += otherFee;
        rec.costs.netSettlement += settleVal;

        const compassKey = `${rowChannel}::${dateISO}`;
        if (!dataCompassSalesDays.has(compassKey)) {
          if (revVal > 0) rec.netSales += revVal;
          if (grossVal > 0) rec.grossSales += grossVal;
          else if (revVal > 0) rec.grossSales += revVal;
          if (refundVal > 0) {
            rec.returnedSales += refundVal;
            rec.returnedOrders += 1;
          }
          if (isOrderTx) {
            if (grossVal > 0 || revVal > 0) {
              rec.grossOrders += 1;
            }
            if (revVal > 0) {
              rec.paidOrders += 1;
            }
          }
        }
      }

      if (importedTxCount > 0) {
        detectedSheets.push(
          `${sheet.sheetName} (Settlement: ${importedTxCount.toLocaleString('id-ID')} transaksi Tokped/TikTok)`
        );
        continue;
      }
    }

    // SKU sheet?
    if (sLower.includes('sku') || sLower.includes('produk') || sLower.includes('product')) {
      const hRowIdx = findHeaderRowIndex(rows, ['sku', 'produk', 'product', 'gmv', 'penjualan', 'sales']);
      if (hRowIdx >= 0) {
        detectedSheets.push(sheet.sheetName);
        const hNorm = rows[hRowIdx].map(normColHeader);
        const idxCode = findColIdx(hNorm, ['kode produk', 'sku', 'product id', 'item id']);
        const idxName = findColIdx(hNorm, ['nama produk', 'product name', 'produk']);
        const idxStatus = findColIdx(hNorm, ['status']);
        const idxSales = findColIdx(hNorm, ['net sales', 'settled sales', 'penjualan dibayar', 'gmv', 'penjualan', 'sales']);
        const idxGross = findColIdx(hNorm, ['gross sales', 'gmv', 'penjualan kotor']);
        const idxQty = findColIdx(hNorm, ['qty terjual', 'items sold', 'units sold', 'qty', 'terjual']);
        const idxOrders = findColIdx(hNorm, ['orders', 'total pesanan', 'pesanan']);
        const idxViews = findColIdx(hNorm, ['product views', 'views', 'produk dilihat']);
        const idxClicks = findColIdx(hNorm, ['product clicks', 'clicks', 'produk diklik']);
        const idxConv = findColIdx(hNorm, ['conversion', 'konversi']);
        const idxBuyers = findColIdx(hNorm, ['buyers', 'customers', 'pembeli']);

        const pKey = (anchorDateISO || new Date().toISOString().slice(0, 10)).slice(0, 7);
        for (let r = hRowIdx + 1; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          const code = String(idxCode >= 0 ? row[idxCode] : '').trim();
          const name = String(idxName >= 0 ? row[idxName] : '').trim();
          if (!code && !name) continue;
          const net = idxSales >= 0 ? parseMarketplaceNumber(row[idxSales]) : 0;
          const gross = idxGross >= 0 ? parseMarketplaceNumber(row[idxGross]) : net;
          const qty = idxQty >= 0 ? Math.round(parseMarketplaceNumber(row[idxQty])) : 0;
          const orders = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : qty;
          if (net <= 0 && gross <= 0 && qty <= 0) continue;

          const views = idxViews >= 0 ? Math.round(parseMarketplaceNumber(row[idxViews])) : 0;
          const clicks = idxClicks >= 0 ? Math.round(parseMarketplaceNumber(row[idxClicks])) : 0;
          const statusRaw = String(idxStatus >= 0 ? row[idxStatus] : '').toLowerCase();
          const status: 'Normal' | 'Diarsipkan' =
            statusRaw.includes('arsip') || statusRaw.includes('archiv') || statusRaw.includes('inactive')
              ? 'Diarsipkan'
              : 'Normal';
          const skuCode = code || name.slice(0, 24);
          const key = `${channel}::${pKey}::${skuCode}`;
          skuMap.set(key, {
            id: key,
            channel,
            periodKey: pKey,
            dateISO: `${pKey}-15`,
            skuCode,
            productName: name || skuCode,
            status,
            grossSales: gross || net,
            netSales: net || gross,
            qtySold: qty || orders,
            orders,
            views,
            clicks,
            ctrPct: views > 0 ? Number(((clicks / views) * 100).toFixed(2)) : 0,
            conversionRatePct: idxConv >= 0 ? parseMarketplaceNumber(row[idxConv], true) : clicks > 0 ? Number(((orders / clicks) * 100).toFixed(2)) : 0,
            avgOrderValue: orders > 0 ? Math.round((net || gross) / orders) : 0,
            buyers: idxBuyers >= 0 ? Math.round(parseMarketplaceNumber(row[idxBuyers])) : orders,
          });
        }
        continue;
      }
    }

    // Content / Live / Video / Affiliate sheet?
    if (sLower.includes('konten') || sLower.includes('live') || sLower.includes('video') || sLower.includes('affiliate')) {
      const hRowIdx = findHeaderRowIndex(rows, ['views', 'orders', 'omzet', 'revenue', 'gmv', 'penjualan']);
      if (hRowIdx >= 0) {
        detectedSheets.push(sheet.sheetName);
        const hNorm = rows[hRowIdx].map(normColHeader);
        const idxType = findColIdx(hNorm, ['tipe', 'type', 'kanal', 'channel']);
        const idxTitle = findColIdx(hNorm, ['judul', 'title', 'nama', 'creator', 'session']);
        const idxViews = findColIdx(hNorm, ['views', 'penonton', 'dilihat']);
        const idxClicks = findColIdx(hNorm, ['clicks', 'klik']);
        const idxAtc = findColIdx(hNorm, ['add to cart', 'atc', 'keranjang']);
        const idxOrders = findColIdx(hNorm, ['orders', 'pesanan']);
        const idxRev = findColIdx(hNorm, ['revenue', 'omzet', 'gmv', 'penjualan', 'sales']);
        const pKey = (anchorDateISO || new Date().toISOString().slice(0, 10)).slice(0, 7);

        for (let r = hRowIdx + 1; r < rows.length; r++) {
          const row = rows[r];
          if (!Array.isArray(row)) continue;
          const title = String(idxTitle >= 0 ? row[idxTitle] : row[0] ?? '').trim();
          const rev = idxRev >= 0 ? parseMarketplaceNumber(row[idxRev]) : 0;
          const orders = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : 0;
          if (!title && rev <= 0) continue;
          const rawType = String(idxType >= 0 ? row[idxType] : sLower).toLowerCase();
          const cType: MarketplaceContentType = rawType.includes('live')
            ? 'live'
            : rawType.includes('video')
              ? 'video'
              : 'affiliate';
          const cleanTitle = title || `${cType.toUpperCase()} #${r}`;
          const key = `${channel}::${pKey}::${cType}::${cleanTitle}`;
          contentMap.set(key, {
            id: key,
            channel,
            periodKey: pKey,
            dateISO: `${pKey}-15`,
            contentType: cType,
            title: cleanTitle,
            views: idxViews >= 0 ? Math.round(parseMarketplaceNumber(row[idxViews])) : 0,
            clicks: idxClicks >= 0 ? Math.round(parseMarketplaceNumber(row[idxClicks])) : 0,
            addToCart: idxAtc >= 0 ? Math.round(parseMarketplaceNumber(row[idxAtc])) : 0,
            orders,
            revenue: rev,
          });
        }
        continue;
      }
    }

    // Daily Sales & Finance sheet (Data Compass / Kompas Data)
    const hRowIdx = findHeaderRowIndex(rows, ['date', 'tanggal', 'gmv', 'sales', 'penjualan', 'orders', 'pesanan']);
    if (hRowIdx < 0) continue;

    detectedSheets.push(sheet.sheetName);
    const hNorm = rows[hRowIdx].map(normColHeader);
    const idxDate = findColIdx(hNorm, ['date', 'tanggal', 'order date']);
    const idxGmv = findColIdx(hNorm, ['gmv', 'gross sales', 'penjualan kotor', 'pesanan dibuat']);
    const idxNet = findColIdx(hNorm, ['settled sales', 'paid sales', 'net sales', 'penjualan dibayar', 'total penjualan', 'penjualan']);
    const idxOrders = findColIdx(hNorm, ['total orders', 'paid orders', 'orders', 'total pesanan', 'pesanan']);
    const idxCancelOrd = findColIdx(hNorm, ['cancelled orders', 'canceled orders', 'pesanan dibatalkan']);
    const idxCancelAmt = findColIdx(hNorm, ['cancelled amount', 'cancelled sales', 'penjualan dibatalkan']);
    const idxRetOrd = findColIdx(hNorm, ['returned orders', 'refund orders', 'pesanan dikembalikan']);
    const idxRetAmt = findColIdx(hNorm, ['returned amount', 'refund amount', 'penjualan dikembalikan']);
    const idxVisitors = findColIdx(hNorm, ['visitors', 'pengunjung', 'store visitors']);
    const idxViews = findColIdx(hNorm, ['product views', 'page views', 'produk dilihat']);
    const idxClicks = findColIdx(hNorm, ['product clicks', 'clicks', 'produk diklik']);
    const idxConv = findColIdx(hNorm, ['conversion rate', 'tingkat konversi', 'conversion']);
    const idxCustomers = findColIdx(hNorm, ['customers', 'buyers', 'pembeli']);
    const idxNewBuyers = findColIdx(hNorm, ['new buyers', 'new customers', 'pembeli baru']);
    const idxRepeat = findColIdx(hNorm, ['repeat buyer', 'repeat rate', 'pembelian berulang']);
    // Sources
    const idxLive = findColIdx(hNorm, ['live gmv', 'live sales', 'live']);
    const idxVideo = findColIdx(hNorm, ['video gmv', 'short video', 'video']);
    const idxAff = findColIdx(hNorm, ['affiliate gmv', 'affiliate']);
    const idxCard = findColIdx(hNorm, ['product card', 'halaman produk', 'organic']);
    const idxAdsSales = findColIdx(hNorm, ['ads sales', 'iklan sales', 'penjualan iklan']);
    // Costs & settlement
    const idxAdmin = findColIdx(hNorm, ['platform commission', 'commission', 'biaya admin', 'admin fee', 'komisi']);
    const idxShip = findColIdx(hNorm, ['shipping fee', 'biaya ongkir', 'service fee', 'biaya layanan']);
    const idxPromo = findColIdx(hNorm, ['seller voucher', 'voucher', 'biaya promo', 'promo']);
    const idxAdsFee = findColIdx(hNorm, ['ads spend', 'biaya iklan', 'ad spend']);
    const idxOther = findColIdx(hNorm, ['other fee', 'biaya lainnya']);
    const idxSettle = findColIdx(hNorm, ['net settlement', 'settlement', 'dana cair', 'penghasilan bersih']);

    for (let r = hRowIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      const dateISO = parseMarketplaceDateISO(idxDate >= 0 ? row[idxDate] : row[0]);
      if (!dateISO) continue;
      if (!anchorDateISO || dateISO > anchorDateISO) anchorDateISO = dateISO;
      dataCompassSalesDays.add(`${channel}::${dateISO}`);

      const rec = ensureDay(dateISO, channel);
      const gmvVal = idxGmv >= 0 ? parseMarketplaceNumber(row[idxGmv]) : 0;
      const netVal = idxNet >= 0 ? parseMarketplaceNumber(row[idxNet]) : 0;
      const cancelAmt = idxCancelAmt >= 0 ? parseMarketplaceNumber(row[idxCancelAmt]) : 0;
      const retAmt = idxRetAmt >= 0 ? parseMarketplaceNumber(row[idxRetAmt]) : 0;

      rec.cancelledOrders = idxCancelOrd >= 0 ? Math.round(parseMarketplaceNumber(row[idxCancelOrd])) : rec.cancelledOrders;
      rec.cancelledSales = cancelAmt > 0 ? cancelAmt : rec.cancelledSales;
      rec.returnedOrders = idxRetOrd >= 0 ? Math.round(parseMarketplaceNumber(row[idxRetOrd])) : rec.returnedOrders;
      rec.returnedSales = retAmt > 0 ? retAmt : rec.returnedSales;

      rec.netSales = netVal > 0 ? netVal : Math.max(0, gmvVal - rec.cancelledSales - rec.returnedSales);
      rec.grossSales = gmvVal > 0 ? gmvVal : rec.netSales + rec.cancelledSales + rec.returnedSales;
      const ordVal = idxOrders >= 0 ? Math.round(parseMarketplaceNumber(row[idxOrders])) : 0;
      rec.paidOrders = ordVal > 0 ? ordVal : rec.paidOrders;
      rec.grossOrders = rec.paidOrders + rec.cancelledOrders + rec.returnedOrders;

      if (idxVisitors >= 0) rec.visitors = Math.round(parseMarketplaceNumber(row[idxVisitors]));
      if (idxViews >= 0) rec.productViews = Math.round(parseMarketplaceNumber(row[idxViews]));
      if (idxClicks >= 0) rec.productClicks = Math.round(parseMarketplaceNumber(row[idxClicks]));
      if (idxConv >= 0) rec.conversionRatePct = parseMarketplaceNumber(row[idxConv], true);
      if (idxCustomers >= 0) rec.buyers = Math.round(parseMarketplaceNumber(row[idxCustomers]));
      if (idxNewBuyers >= 0) rec.newBuyers = Math.round(parseMarketplaceNumber(row[idxNewBuyers]));
      if (idxRepeat >= 0) rec.repeatBuyerRatePct = parseMarketplaceNumber(row[idxRepeat], true);

      const sLive = idxLive >= 0 ? parseMarketplaceNumber(row[idxLive]) : 0;
      const sVideo = idxVideo >= 0 ? parseMarketplaceNumber(row[idxVideo]) : 0;
      const sAff = idxAff >= 0 ? parseMarketplaceNumber(row[idxAff]) : 0;
      const sCard = idxCard >= 0 ? parseMarketplaceNumber(row[idxCard]) : 0;
      const sAds = idxAdsSales >= 0 ? parseMarketplaceNumber(row[idxAdsSales]) : 0;
      if (sLive + sVideo + sAff + sCard + sAds > 0) {
        rec.sources = {
          productPage: sCard || Math.max(0, rec.netSales - sLive - sVideo - sAff - sAds),
          live: sLive,
          video: sVideo,
          affiliate: sAff,
          ads: sAds,
        };
      } else if (rec.netSales > 0) {
        rec.sources.productPage = rec.netSales;
      }

      const adminFee = idxAdmin >= 0 ? Math.abs(parseMarketplaceNumber(row[idxAdmin])) : 0;
      const shippingServiceFee = idxShip >= 0 ? Math.abs(parseMarketplaceNumber(row[idxShip])) : 0;
      const promoVoucherFee = idxPromo >= 0 ? Math.abs(parseMarketplaceNumber(row[idxPromo])) : 0;
      const adsFee = idxAdsFee >= 0 ? Math.abs(parseMarketplaceNumber(row[idxAdsFee])) : 0;
      const otherFee = idxOther >= 0 ? Math.abs(parseMarketplaceNumber(row[idxOther])) : 0;
      const settleVal = idxSettle >= 0 ? parseMarketplaceNumber(row[idxSettle]) : 0;

      if (adminFee > 0 || shippingServiceFee > 0 || promoVoucherFee > 0 || adsFee > 0 || settleVal > 0) {
        hasIncomeStatementCosts = true;
        const totFee = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
        rec.costs = {
          adminFee,
          shippingServiceFee,
          promoVoucherFee,
          adsFee,
          otherFee,
          netSettlement: settleVal > 0 ? settleVal : Math.max(0, rec.netSales - totFee),
          hasImportedCosts: true,
        };
      } else if (!rec.costs.hasImportedCosts) {
        rec.costs = estimateCostsForChannel(channel, rec.netSales, rec.dateISO, rec.paidOrders);
      }
    }
  }

  const dailyList = Array.from(dailyMap.values()).sort((a, b) => a.dateISO.localeCompare(b.dateISO));
  dailyList.forEach((rec) => {
    if (
      rec.sources.productPage +
        rec.sources.live +
        rec.sources.video +
        rec.sources.affiliate +
        rec.sources.ads ===
        0 &&
      rec.netSales > 0
    ) {
      rec.sources.productPage = rec.netSales;
    }
    if (!rec.costs.hasImportedCosts) {
      rec.costs = estimateCostsForChannel(channel, rec.netSales, rec.dateISO, rec.paidOrders);
    } else if (rec.costs.netSettlement <= 0 && rec.netSales > 0) {
      rec.costs.netSettlement = Math.max(0, rec.netSales - totalMarketplaceCost(rec.costs));
    }
  });

  return {
    channel,
    fileName,
    detectedSheets,
    dailyRecords: dailyList,
    skuRecords: Array.from(skuMap.values()),
    contentRecords: Array.from(contentMap.values()),
    hasIncomeStatementCosts,
    dateMinISO: dailyList[0]?.dateISO ?? anchorDateISO,
    dateMaxISO: dailyList[dailyList.length - 1]?.dateISO ?? anchorDateISO,
    totalNetSales: dailyList.reduce((s, d) => s + d.netSales, 0),
    totalGrossSales: dailyList.reduce((s, d) => s + d.grossSales, 0),
    totalOrders: dailyList.reduce((s, d) => s + d.paidOrders, 0),
  };
}

export async function parseMarketplaceReportFile(
  file: File,
  channel: MarketplaceChannel
): Promise<MarketplaceImportPreview> {
  return globalLoading.track('Memproses Data...', async (setProgress) => {
    setProgress(20);
    const XLSX = await import('xlsx');
    const buf = await file.arrayBuffer();
    setProgress(55);
    const wb = XLSX.read(buf, { type: 'array', cellDates: false });
    const sheets = wb.SheetNames.map((sheetName) => ({
      sheetName,
      rows: XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheetName], {
        header: 1,
        defval: '',
        raw: true,
      }),
    }));
    setProgress(85);
    const parsed =
      channel === 'shopee'
        ? parseShopeeExportSheets(sheets, file.name)
        : parseTokopediaTikTokSheets(sheets, 'tokopedia', file.name);
    setProgress(98);
    return parsed;
  });
}

// ==================== UPSERT / DEDUPLICATION & DELETE ====================

export function upsertMarketplaceImport(
  existing: MarketplaceSalesDataset,
  incoming: MarketplaceImportPreview
): MarketplaceSalesDataset {
  // If current dataset is sample demo data, replace cleanly with live data on first real upload
  const baseDaily = existing.isSampleData ? [] : existing.dailyRecords;
  const baseSkus = existing.isSampleData ? [] : existing.skuRecords;
  const baseContent = existing.isSampleData ? [] : existing.contentRecords;

  const dailyMap = new Map<string, MarketplaceDailyRecord>();
  baseDaily.forEach((d) => dailyMap.set(d.id, d));

  incoming.dailyRecords.forEach((inc) => {
    const prev = dailyMap.get(inc.id);
    if (!prev) {
      dailyMap.set(inc.id, inc);
      return;
    }
    const prevHasTrafficStats =
      prev.visitors > 0 || prev.productViews > 0 || prev.productClicks > 0;
    const incIsIncomeOnly =
      inc.costs.hasImportedCosts &&
      inc.visitors === 0 &&
      inc.productViews === 0 &&
      inc.productClicks === 0;

    // Smart Upsert Case 1: summary-only Income Statement (no order counts) merged onto existing sales day
    if (inc.costs.hasImportedCosts && inc.paidOrders === 0 && inc.grossOrders === 0 && prev.paidOrders > 0) {
      const totFee = totalMarketplaceCost(inc.costs);
      dailyMap.set(inc.id, {
        ...prev,
        costs: {
          ...inc.costs,
          netSettlement:
            inc.costs.netSettlement > 0
              ? inc.costs.netSettlement
              : Math.max(0, prev.netSales - totFee),
          hasImportedCosts: true,
        },
      });
      return;
    }
    // Smart Upsert Case 2: detailed Settlement / Laporan Penghasilan (has real sales, orders & actual costs,
    // without traffic stats) merged onto existing day that already has traffic stats (visitors/views/clicks):
    // apply the newly imported actual sales, orders & costs while preserving traffic metrics!
    if (incIsIncomeOnly && prevHasTrafficStats) {
      const totFee = totalMarketplaceCost(inc.costs);
      dailyMap.set(inc.id, {
        ...inc,
        visitors: prev.visitors,
        productClicks: prev.productClicks,
        productViews: prev.productViews,
        conversionRatePct: prev.conversionRatePct,
        newBuyers: prev.newBuyers,
        existingBuyers: prev.existingBuyers,
        repeatBuyerRatePct: prev.repeatBuyerRatePct,
        sources:
          prev.sources.live + prev.sources.video + prev.sources.affiliate + prev.sources.ads > 0
            ? prev.sources
            : inc.sources,
        costs: {
          ...inc.costs,
          netSettlement:
            inc.costs.netSettlement > 0
              ? inc.costs.netSettlement
              : Math.max(0, inc.netSales - totFee),
          hasImportedCosts: true,
        },
      });
      return;
    }
    // If incoming is sales stats without costs while prev already has imported real costs, preserve real costs!
    if (!inc.costs.hasImportedCosts && prev.costs.hasImportedCosts) {
      const totFee = totalMarketplaceCost(prev.costs);
      dailyMap.set(inc.id, {
        ...inc,
        costs: {
          ...prev.costs,
          netSettlement:
            prev.costs.netSettlement > 0
              ? prev.costs.netSettlement
              : Math.max(0, inc.netSales - totFee),
        },
      });
      return;
    }
    dailyMap.set(inc.id, inc);
  });

  const skuMap = new Map<string, MarketplaceSkuRecord>();
  baseSkus.forEach((s) => skuMap.set(s.id, s));
  incoming.skuRecords.forEach((s) => {
    const prevSku = skuMap.get(s.id);
    // Preserve richer shop-stats SKU metrics (views/clicks/CTR/conversion) when an Income Statement SKU row arrives
    if (prevSku && (prevSku.views > 0 || prevSku.clicks > 0) && s.views === 0 && s.clicks === 0) {
      return;
    }
    skuMap.set(s.id, s);
  });

  const contentMap = new Map<string, MarketplaceContentRecord>();
  baseContent.forEach((c) => contentMap.set(c.id, c));
  incoming.contentRecords.forEach((c) => contentMap.set(c.id, c));

  const hourlyMap = new Map<string, MarketplaceHourlyRecord>();
  (existing.isSampleData ? [] : existing.hourlyRecords ?? []).forEach((h) => hourlyMap.set(h.id, h));
  (incoming.hourlyRecords ?? []).forEach((h) => hourlyMap.set(h.id, h));

  return {
    version: 1,
    updatedAtISO: new Date().toISOString(),
    isSampleData: false,
    feeRateConfig: existing.feeRateConfig,
    dailyRecords: Array.from(dailyMap.values()).sort((a, b) => a.dateISO.localeCompare(b.dateISO)),
    skuRecords: Array.from(skuMap.values()),
    contentRecords: Array.from(contentMap.values()),
    hourlyRecords: Array.from(hourlyMap.values()).sort((a, b) => a.id.localeCompare(b.id)),
  };
}

/**
 * Saves user-entered ACTUAL fees for a specific channel + month (YYYY-MM).
 * Pro-rates the entered monthly total proportionally across existing daily records in that month
 * (by each day's netSales share) and marks `hasImportedCosts: true` so it overrides any estimate.
 */
export function upsertManualActualPeriodCosts(
  existing: MarketplaceSalesDataset,
  params: {
    channel: MarketplaceChannel;
    periodYM: string; // YYYY-MM
    adminFee: number;
    shippingServiceFee: number;
    promoVoucherFee: number;
    adsFee: number;
    otherFee: number;
  }
): MarketplaceSalesDataset {
  const { channel, periodYM, adminFee, shippingServiceFee, promoVoucherFee, adsFee, otherFee } = params;
  const matching = existing.dailyRecords.filter(
    (d) => d.channel === channel && d.dateISO.slice(0, 7) === periodYM
  );
  const totalNs = matching.reduce((s, d) => s + (d.netSales || 0), 0);

  if (matching.length === 0) {
    // No sales record exists for that month yet — create anchor record on day 01
    const totFee = adminFee + shippingServiceFee + promoVoucherFee + adsFee + otherFee;
    const anchor = emptyDailyShell(channel, `${periodYM}-01`);
    anchor.costs = {
      adminFee: Math.round(adminFee),
      shippingServiceFee: Math.round(shippingServiceFee),
      promoVoucherFee: Math.round(promoVoucherFee),
      adsFee: Math.round(adsFee),
      otherFee: Math.round(otherFee),
      netSettlement: Math.max(0, Math.round(anchor.netSales - totFee)),
      hasImportedCosts: true,
    };
    return {
      ...existing,
      updatedAtISO: new Date().toISOString(),
      dailyRecords: [...existing.dailyRecords, anchor].sort((a, b) =>
        a.dateISO.localeCompare(b.dateISO)
      ),
    };
  }

  let remAdmin = Math.round(adminFee);
  let remShip = Math.round(shippingServiceFee);
  let remPromo = Math.round(promoVoucherFee);
  let remAds = Math.round(adsFee);
  let remOther = Math.round(otherFee);

  const allocMap = new Map<string, MarketplaceCostBreakdown>();
  matching.forEach((rec, idx) => {
    const isLast = idx === matching.length - 1;
    const w = totalNs > 0 ? (rec.netSales || 0) / totalNs : 1 / matching.length;
    const a = isLast ? remAdmin : Math.round(adminFee * w);
    const sh = isLast ? remShip : Math.round(shippingServiceFee * w);
    const pr = isLast ? remPromo : Math.round(promoVoucherFee * w);
    const ad = isLast ? remAds : Math.round(adsFee * w);
    const ot = isLast ? remOther : Math.round(otherFee * w);
    remAdmin -= a;
    remShip -= sh;
    remPromo -= pr;
    remAds -= ad;
    remOther -= ot;
    const tot = a + sh + pr + ad + ot;
    allocMap.set(rec.id, {
      adminFee: Math.max(0, a),
      shippingServiceFee: Math.max(0, sh),
      promoVoucherFee: Math.max(0, pr),
      adsFee: Math.max(0, ad),
      otherFee: Math.max(0, ot),
      netSettlement: Math.max(0, Math.round((rec.netSales || 0) - tot)),
      hasImportedCosts: true,
    });
  });

  return {
    ...existing,
    updatedAtISO: new Date().toISOString(),
    dailyRecords: existing.dailyRecords.map((d) =>
      allocMap.has(d.id) ? { ...d, costs: allocMap.get(d.id)! } : d
    ),
  };
}

export function deleteMarketplaceRecordsByFilter(
  existing: MarketplaceSalesDataset,
  filter: { channel: MarketplaceChannelFilter; startISO: string; endISO: string }
): { nextDataset: MarketplaceSalesDataset; deletedDailyCount: number } {
  const matchCh = (ch: MarketplaceChannel) =>
    filter.channel === 'all' || ch === filter.channel;
  const matchDate = (iso: string) =>
    (!filter.startISO || iso >= filter.startISO) && (!filter.endISO || iso <= filter.endISO);

  const keptDaily = existing.dailyRecords.filter(
    (d) => !(matchCh(d.channel) && matchDate(d.dateISO))
  );
  const deletedDailyCount = existing.dailyRecords.length - keptDaily.length;

  const keptSkus = existing.skuRecords.filter(
    (s) => !(matchCh(s.channel) && matchDate(s.dateISO))
  );
  const keptContent = existing.contentRecords.filter(
    (c) => !(matchCh(c.channel) && matchDate(c.dateISO))
  );

  return {
    deletedDailyCount,
    nextDataset: {
      version: 1,
      updatedAtISO: new Date().toISOString(),
      isSampleData: existing.isSampleData && keptDaily.length > 0,
      feeRateConfig: existing.feeRateConfig,
      dailyRecords: keptDaily,
      skuRecords: keptSkus,
      contentRecords: keptContent,
    },
  };
}

// ==================== ANALYTICS ENGINE (MASEHI & HIJRIYAH + YoY) ====================

export interface KpiComparisonMetric {
  ty: number;
  ly: number;
  yoyPct: number | null;
  lm?: number;
  momPct?: number | null;
}

export interface MarketplaceSalesSummaryRow {
  key: string;
  label: string;
  lyRangeLabel?: string;
  sortKey: string;
  channel: MarketplaceChannel | 'all';
  isActiveMtd?: boolean;
  grossSalesTy: number;
  netSalesTy: number;
  netSalesLy: number;
  salesYoYPct: number | null;
  cancelReturnTy: number;
  cancelReturnLy: number;
  cancelReturnOrdersTy: number;
  ordersTy: number;
  ordersLy: number;
  visitorsTy: number;
  visitorsLy: number;
  clicksTy: number;
  conversionTy: number;
  conversionLy: number;
  aovTy: number;
  aovLy: number;
  repeatRateTy: number;
  repeatRateLy: number;
}

export interface MarketplaceCostRow {
  key: string;
  label: string;
  lyRangeLabel?: string;
  sortKey: string;
  channel: MarketplaceChannel | 'all';
  periodMonthNum?: number; // 1..12 for monthly/ytd editing
  isActiveMtd?: boolean;
  netSalesTy: number;
  netSalesLy: number;
  adminFee: number;
  adminFeeLy: number;
  shippingServiceFee: number;
  shippingServiceFeeLy: number;
  promoVoucherFee: number;
  promoVoucherFeeLy: number;
  adsFee: number;
  adsFeeLy: number;
  otherFee: number;
  otherFeeLy: number;
  totalCostTy: number;
  totalCostLy: number;
  costRatioTy: number;
  costRatioLy: number;
  netSettlementTy: number;
  netSettlementLy: number;
  settlementYoYPct: number | null;
  hasActualCostsTy: boolean;
  hasActualCostsLy: boolean;
}

export interface MarketplaceSkuAnalyticsRow {
  key: string;
  skuCode: string;
  productName: string;
  channel: MarketplaceChannel;
  status: 'Normal' | 'Diarsipkan';
  views: number;
  clicks: number;
  ctrPct: number;
  qtyTy: number;
  qtyLy: number;
  netSalesTy: number;
  netSalesLy: number;
  yoyPct: number | null;
  convTy: number;
  convLy: number;
  sharePct: number;
}

export interface MarketplaceContentAnalyticsRow {
  key: string;
  contentType: MarketplaceContentType;
  channel: MarketplaceChannel;
  title: string;
  views: number;
  clicks: number;
  addToCart: number;
  orders: number;
  revenueTy: number;
  revenueLy: number;
  yoyPct: number | null;
}

export interface MarketplaceTrendPoint {
  key: string;
  label: string;
  shortLabel: string;
  lyRangeLabel?: string;
  shopeeTy: number;
  tokopediaTy: number;
  tiktokTy: number;
  totalTy: number;
  totalLy: number;
  yoyPct: number | null;
}

export interface MarketplaceAnalyticsResult {
  availableYears: number[];
  effectiveYear: number;
  effectiveMonth: number; // 1..12
  effectiveStartISO: string;
  effectiveEndISO: string;
  detailViewMode: 'daily' | 'monthly';
  periodSubtitle: string;
  lyComparisonRangeText: string;
  kpis: {
    sales: KpiComparisonMetric & { netToGrossPct: number };
    netSettlement: KpiComparisonMetric & { settlementRatePct: number };
    totalCost: KpiComparisonMetric & { costRatioPct: number; costRatioLmPct?: number; costRatioLyPct: number };
    cancelReturn: KpiComparisonMetric & { cancelOrdersTy: number; cancelRatePct: number };
    ordersAov: KpiComparisonMetric & { aovTy: number; aovLm?: number; aovLy: number };
    visitorsConv: KpiComparisonMetric & { clicksTy: number; convTy: number; convLm?: number; convLy: number };
  };
  costSourceSummary: {
    actualDaysTy: number;
    estimatedDaysTy: number;
    actualDaysLy: number;
    estimatedDaysLy: number;
  };
  /** Active filter scope totals (MTD in MTD mode, YTD in YTD mode) for KPI & Composition alignment */
  scopeSummary: {
    netSalesTy: number;
    totalCostTy: number;
    netSettlementTy: number;
  };
  trendPoints: MarketplaceTrendPoint[];
  trendPointsMtM: MarketplaceTrendPoint[];
  trendPointsDtD: MarketplaceTrendPoint[];
  trendDtDSubtitle: string;
  trendMtMSubtitle: string;
  sourceBreakdown: Array<{ key: string; label: string; value: number; sharePct: number; colorHex: string }>;
  costBreakdown: Array<{ key: string; label: string; value: number; sharePct: number; colorHex: string }>;
  salesRows: MarketplaceSalesSummaryRow[];
  salesTotal: MarketplaceSalesSummaryRow;
  costRows: MarketplaceCostRow[];
  costTotal: MarketplaceCostRow;
  skuRows: MarketplaceSkuAnalyticsRow[];
  contentRows: MarketplaceContentAnalyticsRow[];
}

function calcYoY(ty: number, ly: number): number | null {
  if (ly <= 0) return ty > 0 ? 100 : null;
  return ((ty - ly) / ly) * 100;
}

interface CalDateParts {
  year: number;
  month: number; // 1..12
  day: number; // 1..31
  week: number; // 1..4
  monthName: string;
  monthShort: string;
}

function getDaysInGregorianMonthUTC(year: number, month1Based: number): number {
  return new Date(Date.UTC(year, month1Based, 0)).getUTCDate();
}

function resolveGregorianParts(dateISO: string, lang: 'id' | 'en'): CalDateParts {
  const [y, m, d] = dateISO.split('-').map(Number);
  const week = d <= 7 ? 1 : d <= 14 ? 2 : d <= 21 ? 3 : 4;
  const shortArr = lang === 'en' ? MASEHI_MONTH_SHORT_EN : MASEHI_MONTH_SHORT_ID;
  return {
    year: y || 2026,
    month: m || 1,
    day: d || 1,
    week,
    monthName: MASEHI_MONTH_NAMES_ID[(m || 1) - 1] ?? String(m),
    monthShort: shortArr[(m || 1) - 1] ?? String(m),
  };
}

const EMPTY_HIJRI_MAP = new Map<string, HijriCalendarEntry>();

function enumerateDateRangeISO(startISO: string, endISO: string, maxDays = 800): string[] {
  if (!startISO || !endISO || startISO > endISO) return [];
  const list: string[] = [];
  let cur = startISO;
  let guard = 0;
  while (cur <= endISO && guard < maxDays) {
    list.push(cur);
    cur = addDaysUTCISO(cur, 1);
    guard++;
  }
  return list;
}

export function computeMarketplaceSalesAnalytics(params: {
  dataset: MarketplaceSalesDataset;
  calendarMode: MarketplaceCalendarMode;
  granularity?: MarketplaceGranularity;
  periodPreset?: MarketplacePeriodPreset;
  startDateISO?: string;
  endDateISO?: string;
  selectedYear?: number;
  selectedMonth?: number; // 1..12
  channelFilter: MarketplaceChannelFilter;
  orderStatusMode: MarketplaceOrderStatusMode;
  language?: 'id' | 'en';
  hijriCalendarMap?: Map<string, HijriCalendarEntry>;
}): MarketplaceAnalyticsResult {
  const {
    dataset,
    calendarMode,
    granularity = 'monthly',
    periodPreset,
    startDateISO,
    endDateISO,
    selectedYear,
    selectedMonth,
    channelFilter,
    orderStatusMode,
    language = 'id',
    hijriCalendarMap,
  } = params;

  const calMap = hijriCalendarMap ?? EMPTY_HIJRI_MAP;
  const isHijriMode = calendarMode === 'hijriyah';
  const shortArr = language === 'en' ? MASEHI_MONTH_SHORT_EN : MASEHI_MONTH_SHORT_ID;

  // TY Calendar Axis is ALWAYS Gregorian (matches Report Sales Perform):
  // - Gregorian mode compares each TY date against the same Gregorian date last year (YYYY-1)
  // - Hijriyah mode converts each TY date to its exact LY comparison date via Master > Kalender (resolveMappedLyDate)
  const yearSet = new Set<number>();
  const channelSet = new Set<MarketplaceChannel>();
  const filteredDaily = dataset.dailyRecords.filter(
    (d) => channelFilter === 'all' || d.channel === channelFilter
  );

  // Build exact-day index & detect single-row monthly aggregate months (count===1 on day 01)
  const exactRecMap = new Map<string, MarketplaceDailyRecord>();
  const monthBucketsCount = new Map<string, MarketplaceDailyRecord[]>();
  let latestDataISO = '';

  filteredDaily.forEach((d) => {
    const cal = resolveGregorianParts(d.dateISO, language);
    yearSet.add(cal.year);
    channelSet.add(d.channel);
    if (!latestDataISO || d.dateISO > latestDataISO) latestDataISO = d.dateISO;
    exactRecMap.set(`${d.channel}::${d.dateISO}`, d);
    const ymKey = `${d.channel}::${d.dateISO.slice(0, 7)}`;
    const arr = monthBucketsCount.get(ymKey);
    if (arr) arr.push(d);
    else monthBucketsCount.set(ymKey, [d]);
  });

  const singleRowMonthlySummaryMap = new Map<string, { rec: MarketplaceDailyRecord; daysInMonth: number }>();
  monthBucketsCount.forEach((arr, ymKey) => {
    if (arr.length === 1 && arr[0].dateISO.endsWith('-01')) {
      const [y, m] = arr[0].dateISO.split('-').map(Number);
      singleRowMonthlySummaryMap.set(ymKey, {
        rec: arr[0],
        daysInMonth: Math.max(1, getDaysInGregorianMonthUTC(y, m)),
      });
    }
  });

  const availableYears = Array.from(yearSet).sort((a, b) => b - a);
  const fallbackYear = selectedYear && availableYears.includes(selectedYear)
    ? selectedYear
    : availableYears[0] ?? 2026;
  const fallbackMonth = Math.min(12, Math.max(1, selectedMonth ?? 11));

  // Resolve effectiveStartISO & effectiveEndISO according to date picker + MTD / YTD / Custom preset
  let effectiveEndISO = endDateISO && /^\d{4}-\d{2}-\d{2}$/.test(endDateISO) ? endDateISO : '';
  if (!effectiveEndISO) {
    if (latestDataISO) {
      const lyY = Number(latestDataISO.slice(0, 4));
      const lyM = Number(latestDataISO.slice(5, 7));
      const lyD = Number(latestDataISO.slice(8, 10));
      const ymStr = `${lyY}-${String(lyM).padStart(2, '0')}`;
      const isSingleRowMonth =
        lyD === 1 &&
        Array.from(channelSet).every(
          (ch) => singleRowMonthlySummaryMap.has(`${ch}::${ymStr}`) || !monthBucketsCount.has(`${ch}::${ymStr}`)
        );
      effectiveEndISO = isSingleRowMonth
        ? `${ymStr}-${String(getDaysInGregorianMonthUTC(lyY, lyM)).padStart(2, '0')}`
        : latestDataISO;
    } else {
      const dLast = getDaysInGregorianMonthUTC(fallbackYear, fallbackMonth);
      effectiveEndISO = `${fallbackYear}-${String(fallbackMonth).padStart(2, '0')}-${String(dLast).padStart(2, '0')}`;
    }
  }

  let effectiveStartISO: string;
  if (periodPreset === 'mtd') {
    effectiveStartISO = `${effectiveEndISO.slice(0, 7)}-01`;
  } else if (periodPreset === 'ytd') {
    effectiveStartISO = `${effectiveEndISO.slice(0, 4)}-01-01`;
  } else if (startDateISO && /^\d{4}-\d{2}-\d{2}$/.test(startDateISO)) {
    effectiveStartISO = startDateISO <= effectiveEndISO ? startDateISO : effectiveEndISO;
  } else if (granularity === 'ytd') {
    effectiveStartISO = `${effectiveEndISO.slice(0, 4)}-01-01`;
  } else if (granularity === 'monthly') {
    effectiveStartISO = `${fallbackYear}-01-01`;
    effectiveEndISO = `${fallbackYear}-12-31`;
  } else {
    effectiveStartISO = `${effectiveEndISO.slice(0, 7)}-01`;
  }

  const effectiveYear = Number(effectiveEndISO.slice(0, 4)) || fallbackYear;
  const effectiveMonth = Number(effectiveEndISO.slice(5, 7)) || fallbackMonth;
  const lyYear = effectiveYear - 1;

  const channelsInScope: MarketplaceChannel[] =
    channelFilter !== 'all'
      ? [channelFilter]
      : (['shopee', 'tokopedia', 'tiktok'] as MarketplaceChannel[]).filter((c) => channelSet.has(c));

  const pickSales = (d: MarketplaceDailyRecord) =>
    orderStatusMode === 'created' ? d.grossSales : d.netSales;
  const pickOrders = (d: MarketplaceDailyRecord) =>
    orderStatusMode === 'created' ? d.grossOrders : d.paidOrders;

  interface WeightedRec {
    rec: MarketplaceDailyRecord;
    weight: number;
  }

  // Resolve LY record slice for a specific (channel, dateISO) — exact daily record or pro-rated 1/daysInMonth if single-row monthly summary
  const resolveSliceForChannelDate = (
    channel: MarketplaceChannel,
    dateISO: string
  ): WeightedRec | null => {
    const ymKey = `${channel}::${dateISO.slice(0, 7)}`;
    const monthlyOnly = singleRowMonthlySummaryMap.get(ymKey);
    if (monthlyOnly) {
      return { rec: monthlyOnly.rec, weight: 1 / monthlyOnly.daysInMonth };
    }
    const exact = exactRecMap.get(`${channel}::${dateISO}`);
    return exact ? { rec: exact, weight: 1 } : null;
  };

  // Resolve TY exact records for a list of TY dates
  const collectTySlicesForChannel = (
    channel: MarketplaceChannel,
    tyDates: string[]
  ): WeightedRec[] => {
    const list: WeightedRec[] = [];
    tyDates.forEach((iso) => {
      const exact = exactRecMap.get(`${channel}::${iso}`);
      if (exact) list.push({ rec: exact, weight: 1 });
    });
    return list;
  };

  // Resolve LY records for a deduplicated list of mapped LY dates (via Master > Kalender when Hijriyah, or YYYY-1 when Gregorian)
  const collectLySlicesForChannel = (
    channel: MarketplaceChannel,
    lyDates: string[]
  ): WeightedRec[] => {
    const list: WeightedRec[] = [];
    lyDates.forEach((lyISO) => {
      const slice = resolveSliceForChannelDate(channel, lyISO);
      if (slice) list.push(slice);
    });
    return list;
  };

  interface PeriodBucketDef {
    key: string;
    label: string;
    shortLabel: string;
    sortKey: string;
    periodMonthNum?: number;
    tyDates: string[];
    lyDates: string[];
    lyRangeLabel: string;
  }

  const buildBucketDef = (
    key: string,
    label: string,
    shortLabel: string,
    sortKey: string,
    tyDates: string[],
    periodMonthNum?: number
  ): PeriodBucketDef => {
    const lySet = new Set<string>();
    tyDates.forEach((d) => {
      lySet.add(resolveMappedLyDate(d, calMap, calendarMode));
    });
    const lyDates = Array.from(lySet).sort();
    const lyStart = lyDates[0];
    const lyEnd = lyDates[lyDates.length - 1];
    const lyRangeLabel =
      lyStart && lyEnd
        ? lyStart === lyEnd
          ? formatMasehiDisplay(lyStart)
          : `${formatMasehiDisplay(lyStart)} – ${formatMasehiDisplay(lyEnd)}`
        : '';
    return { key, label, shortLabel, sortKey, periodMonthNum, tyDates, lyDates, lyRangeLabel };
  };

  // Helper: evaluate a list of PeriodBucketDefs into TrendPoints
  const buildTrendSeriesFromBuckets = (
    defs: PeriodBucketDef[],
    keepEmpty = false
  ): MarketplaceTrendPoint[] => {
    const out: MarketplaceTrendPoint[] = [];
    defs.forEach((b) => {
      let shopeeTy = 0;
      let tokopediaTy = 0;
      let tiktokTy = 0;
      let bucketLyTotal = 0;
      let hasAny = false;

      channelsInScope.forEach((ch) => {
        const tyList = collectTySlicesForChannel(ch, b.tyDates);
        const lyList = collectLySlicesForChannel(ch, b.lyDates);
        if (tyList.length === 0 && lyList.length === 0) return;
        hasAny = true;
        const chTySales = tyList.reduce((s, x) => s + pickSales(x.rec) * x.weight, 0);
        const chLySales = lyList.reduce((s, x) => s + pickSales(x.rec) * x.weight, 0);
        if (ch === 'shopee') shopeeTy += chTySales;
        else if (ch === 'tokopedia') tokopediaTy += chTySales;
        else tiktokTy += chTySales;
        bucketLyTotal += chLySales;
      });

      if (!hasAny && !keepEmpty) return;
      const totalTy = shopeeTy + tokopediaTy + tiktokTy;
      out.push({
        key: b.key,
        label: b.label,
        shortLabel: b.shortLabel,
        lyRangeLabel: b.lyRangeLabel,
        shopeeTy,
        tokopediaTy,
        tiktokTy,
        totalTy,
        totalLy: bucketLyTotal,
        yoyPct: calcYoY(totalTy, bucketLyTotal),
      });
    });
    return out;
  };

  // Helper: enumerate monthly buckets across any [sISO .. eISO]
  const buildMonthlyBucketsForSpan = (sISO: string, eISO: string): PeriodBucketDef[] => {
    const sameYear = sISO.slice(0, 4) === eISO.slice(0, 4);
    const sY = Number(sISO.slice(0, 4));
    const sM = Number(sISO.slice(5, 7));
    const eY = Number(eISO.slice(0, 4));
    const eM = Number(eISO.slice(5, 7));
    const defs: PeriodBucketDef[] = [];
    let cy = sY;
    let cm = sM;
    let guard = 0;
    while ((cy < eY || (cy === eY && cm <= eM)) && guard < 60) {
      const mm = String(cm).padStart(2, '0');
      const ym = `${cy}-${mm}`;
      const monShort = shortArr[cm - 1] ?? mm;
      const daysInMon = getDaysInGregorianMonthUTC(cy, cm);
      const firstIso = `${ym}-01`;
      const lastIso = `${ym}-${String(daysInMon).padStart(2, '0')}`;
      const clampedStart = firstIso < sISO ? sISO : firstIso;
      const clampedEnd = lastIso > eISO ? eISO : lastIso;
      const tyDates = enumerateDateRangeISO(clampedStart, clampedEnd, 31);
      const shortLbl = sameYear ? monShort : `${monShort} '${String(cy).slice(-2)}`;
      defs.push(
        buildBucketDef(`M-${ym}`, `${monShort} ${cy}`, shortLbl, ym, tyDates, cm)
      );
      cm++;
      if (cm > 12) {
        cm = 1;
        cy++;
      }
      guard++;
    }
    return defs;
  };

  // Helper: enumerate daily buckets across [sISO .. eISO]
  const buildDailyBucketsForSpan = (sISO: string, eISO: string): PeriodBucketDef[] => {
    const sameMonth = sISO.slice(0, 7) === eISO.slice(0, 7);
    const dates = enumerateDateRangeISO(sISO, eISO, 65);
    return dates.map((iso) => {
      const mm = Number(iso.slice(5, 7));
      const dd = iso.slice(8, 10);
      const yy = iso.slice(0, 4);
      const monShort = shortArr[mm - 1] ?? String(mm).padStart(2, '0');
      const shortLbl = sameMonth ? `${dd} ${monShort}` : `${dd}/${String(mm).padStart(2, '0')}`;
      return buildBucketDef(`D-${iso}`, `${dd} ${monShort} ${yy}`, shortLbl, iso, [iso], mm);
    });
  };

  // 1) Active Scope Dates (KPI & Composition: strictly [effectiveStartISO .. effectiveEndISO])
  //    & Detail Table Buckets:
  //    - When MTD is selected, bottom tables keep displaying the full YTD monthly rows (Jan..activeMonth),
  //      where ONLY the active MTD month row follows the MTD date filter cutoff (`effectiveEndISO`)!
  const activeDatesList = enumerateDateRangeISO(effectiveStartISO, effectiveEndISO, 800);
  const isSingleMonthRange = effectiveStartISO.slice(0, 7) === effectiveEndISO.slice(0, 7);
  const activeMonthYm = effectiveEndISO.slice(0, 7);
  const isMtdYtdTableMode = periodPreset === 'mtd';
  const hasMultiDayDataInActiveMonth =
    isSingleMonthRange &&
    channelsInScope.some((ch) => (monthBucketsCount.get(`${ch}::${activeMonthYm}`)?.length ?? 0) > 1);

  const detailViewMode: 'daily' | 'monthly' =
    isMtdYtdTableMode
      ? 'monthly'
      : isSingleMonthRange && hasMultiDayDataInActiveMonth
        ? 'daily'
        : 'monthly';

  const tableStartISO = isMtdYtdTableMode ? `${effectiveYear}-01-01` : effectiveStartISO;
  const tableEndISO = effectiveEndISO;
  const bucketDefs: PeriodBucketDef[] =
    detailViewMode === 'daily'
      ? buildDailyBucketsForSpan(tableStartISO, tableEndISO)
      : buildMonthlyBucketsForSpan(tableStartISO, tableEndISO);

  // 2) Dual Trend Chart Series:
  //    - MtM (Per Bulan): If same-year single-month MTD, show Jan..effectiveMonth so MtM always displays month-by-month trend!
  //                       Otherwise show all months in [effectiveStartISO .. effectiveEndISO].
  const mtmStartISO =
    isSingleMonthRange ? `${effectiveYear}-01-01` : effectiveStartISO;
  const mtmEndISO = effectiveEndISO;
  const mtmBucketDefs = buildMonthlyBucketsForSpan(mtmStartISO, mtmEndISO);
  const trendPointsMtM = buildTrendSeriesFromBuckets(mtmBucketDefs, false);

  //    - DtD (Per Tanggal): If active range <= 62 days, show exact [effectiveStartISO .. effectiveEndISO].
  //                         If active range > 62 days (e.g. YTD), show daily dates of effectiveEndISO's month (YYYY-MM-01 .. effectiveEndISO)!
  const dtdStartISO =
    activeDatesList.length <= 62 ? effectiveStartISO : `${effectiveEndISO.slice(0, 7)}-01`;
  const dtdEndISO = effectiveEndISO;
  const dtdBucketDefs = buildDailyBucketsForSpan(dtdStartISO, dtdEndISO);
  const trendPointsDtD = buildTrendSeriesFromBuckets(dtdBucketDefs, true);

  const trendMtMSubtitle = `${formatMasehiDisplay(mtmStartISO)} – ${formatMasehiDisplay(mtmEndISO)}`;
  const trendDtDSubtitle = `${formatMasehiDisplay(dtdStartISO)} – ${formatMasehiDisplay(dtdEndISO)}`;

  // Aggregate KPI sums (dynamically resolves year-aware costs for non-imported records)
  const feeRateConfig = dataset.feeRateConfig;
  const sumMetrics = (list: WeightedRec[]) => {
    let sales = 0;
    let gross = 0;
    let net = 0;
    let settlement = 0;
    let cost = 0;
    let admin = 0;
    let ship = 0;
    let promo = 0;
    let ads = 0;
    let other = 0;
    let actualCostDays = 0;
    let estimatedCostDays = 0;
    let cancelReturnSales = 0;
    let cancelReturnOrders = 0;
    let orders = 0;
    let visitors = 0;
    let clicks = 0;
    let repeatWeighted = 0;
    let buyers = 0;
    const sources = { productPage: 0, live: 0, video: 0, affiliate: 0, ads: 0 };

    list.forEach(({ rec, weight }) => {
      if (weight <= 0) return;
      sales += pickSales(rec) * weight;
      gross += rec.grossSales * weight;
      net += rec.netSales * weight;
      const resolvedCosts = resolveMarketplaceRecordCosts(rec, feeRateConfig);
      if (resolvedCosts.hasImportedCosts) actualCostDays += weight;
      else if ((rec.netSales || 0) > 0) estimatedCostDays += weight;
      const cTot = totalMarketplaceCost(resolvedCosts);
      cost += cTot * weight;
      admin += resolvedCosts.adminFee * weight;
      ship += resolvedCosts.shippingServiceFee * weight;
      promo += resolvedCosts.promoVoucherFee * weight;
      ads += resolvedCosts.adsFee * weight;
      other += resolvedCosts.otherFee * weight;
      settlement += resolvedCosts.netSettlement * weight;
      cancelReturnSales += (rec.cancelledSales + rec.returnedSales) * weight;
      cancelReturnOrders += (rec.cancelledOrders + rec.returnedOrders) * weight;
      orders += pickOrders(rec) * weight;
      visitors += rec.visitors * weight;
      clicks += rec.productClicks * weight;
      const effBuyers = Math.max(1, rec.buyers) * weight;
      repeatWeighted += rec.repeatBuyerRatePct * effBuyers;
      buyers += effBuyers;
      sources.productPage += rec.sources.productPage * weight;
      sources.live += rec.sources.live * weight;
      sources.video += rec.sources.video * weight;
      sources.affiliate += rec.sources.affiliate * weight;
      sources.ads += rec.sources.ads * weight;
    });

    return {
      sales,
      gross,
      net,
      settlement,
      cost,
      admin,
      ship,
      promo,
      ads,
      other,
      actualCostDays: Math.round(actualCostDays),
      estimatedCostDays: Math.round(estimatedCostDays),
      cancelReturnSales,
      cancelReturnOrders: Math.round(cancelReturnOrders),
      orders: Math.round(orders),
      visitors: Math.round(visitors),
      clicks: Math.round(clicks),
      convPct: visitors > 0 ? (orders / visitors) * 100 : 0,
      aov: orders > 0 ? sales / orders : 0,
      repeatPct: buyers > 0 ? repeatWeighted / buyers : 0,
      sources,
    };
  };

  // Build Row Accumulators + Exact Overall Deduplicated TY/LY Totals for [effectiveStartISO .. effectiveEndISO]
  interface RowAcc {
    key: string;
    label: string;
    lyRangeLabel: string;
    sortKey: string;
    channel: MarketplaceChannel;
    periodMonthNum?: number;
    tyList: WeightedRec[];
    lyList: WeightedRec[];
  }
  const rowAccList: RowAcc[] = [];

  bucketDefs.forEach((b) => {
    channelsInScope.forEach((ch) => {
      const tyList = collectTySlicesForChannel(ch, b.tyDates);
      const lyList = collectLySlicesForChannel(ch, b.lyDates);
      if (tyList.length === 0 && lyList.length === 0) return;

      rowAccList.push({
        key: `${b.key}::${ch}`,
        label: b.label,
        lyRangeLabel: b.lyRangeLabel,
        sortKey: `${b.sortKey}::${ch}`,
        channel: ch,
        periodMonthNum: b.periodMonthNum,
        tyList,
        lyList,
      });
    });
  });

  // Strict overall TY & deduplicated LY totals matching [effectiveStartISO .. effectiveEndISO] (KPIs & Composition)
  const allScopeTySlices: WeightedRec[] = [];
  const allScopeLyDateSet = new Set<string>();
  activeDatesList.forEach((d) => {
    allScopeLyDateSet.add(resolveMappedLyDate(d, calMap, calendarMode));
  });
  const allScopeLyDatesSorted = Array.from(allScopeLyDateSet).sort();

  const allScopeLySlices: WeightedRec[] = [];
  channelsInScope.forEach((ch) => {
    allScopeTySlices.push(...collectTySlicesForChannel(ch, activeDatesList));
    allScopeLySlices.push(...collectLySlicesForChannel(ch, allScopeLyDatesSorted));
  });

  // Compute Last Month (LM) comparison slices by shifting [effectiveStartISO .. effectiveEndISO] back 1 month
  const shiftMonthISO = (iso: string, deltaMonths: number): string => {
    const y = Number(iso.slice(0, 4));
    const m = Number(iso.slice(5, 7));
    const d = Number(iso.slice(8, 10));
    if (!Number.isFinite(y) || !Number.isFinite(m) || !Number.isFinite(d)) return iso;
    const totalMonths = y * 12 + (m - 1) + deltaMonths;
    const targetY = Math.floor(totalMonths / 12);
    const targetM = (totalMonths % 12 + 12) % 12 + 1;
    const maxDay = new Date(targetY, targetM, 0).getDate();
    const clampedD = Math.min(d, maxDay);
    return `${String(targetY).padStart(4, '0')}-${String(targetM).padStart(2, '0')}-${String(clampedD).padStart(2, '0')}`;
  };
  const lmStartISO = shiftMonthISO(effectiveStartISO, -1);
  const lmEndISO = shiftMonthISO(effectiveEndISO, -1);
  const lmDatesList = enumerateDateRangeISO(lmStartISO, lmEndISO, 800);
  const allScopeLmSlices: WeightedRec[] = [];
  channelsInScope.forEach((ch) => {
    allScopeLmSlices.push(...collectLySlicesForChannel(ch, lmDatesList));
  });

  const tySum = sumMetrics(allScopeTySlices);
  const lmSum = sumMetrics(allScopeLmSlices);
  const lySum = sumMetrics(allScopeLySlices);

  // Bottom table Grand Total scope: YTD [Jan 1 .. effectiveEndISO] in MTD mode, otherwise matches active scope
  let tableTySum = tySum;
  let tableLySum = lySum;
  if (isMtdYtdTableMode) {
    const tableDatesList = enumerateDateRangeISO(tableStartISO, tableEndISO, 800);
    const tableLyDateSet = new Set<string>();
    tableDatesList.forEach((d) => {
      tableLyDateSet.add(resolveMappedLyDate(d, calMap, calendarMode));
    });
    const tableLyDatesSorted = Array.from(tableLyDateSet).sort();
    const tableTySlices: WeightedRec[] = [];
    const tableLySlices: WeightedRec[] = [];
    channelsInScope.forEach((ch) => {
      tableTySlices.push(...collectTySlicesForChannel(ch, tableDatesList));
      tableLySlices.push(...collectLySlicesForChannel(ch, tableLyDatesSorted));
    });
    tableTySum = sumMetrics(tableTySlices);
    tableLySum = sumMetrics(tableLySlices);
  }

  const sortedAcc = rowAccList.sort((a, b) => a.sortKey.localeCompare(b.sortKey));
  const trendPoints = detailViewMode === 'daily' ? trendPointsDtD : trendPointsMtM;

  const salesRows: MarketplaceSalesSummaryRow[] = sortedAcc.map((acc) => {
    const ty = sumMetrics(acc.tyList);
    const ly = sumMetrics(acc.lyList);
    return {
      key: acc.key,
      label: acc.label,
      lyRangeLabel: acc.lyRangeLabel,
      sortKey: acc.sortKey,
      channel: acc.channel,
      isActiveMtd: isMtdYtdTableMode && acc.key.startsWith(`M-${activeMonthYm}::`),
      grossSalesTy: ty.gross,
      netSalesTy: ty.sales,
      netSalesLy: ly.sales,
      salesYoYPct: calcYoY(ty.sales, ly.sales),
      cancelReturnTy: ty.cancelReturnSales,
      cancelReturnLy: ly.cancelReturnSales,
      cancelReturnOrdersTy: ty.cancelReturnOrders,
      ordersTy: ty.orders,
      ordersLy: ly.orders,
      visitorsTy: ty.visitors,
      visitorsLy: ly.visitors,
      clicksTy: ty.clicks,
      conversionTy: ty.convPct,
      conversionLy: ly.convPct,
      aovTy: ty.aov,
      aovLy: ly.aov,
      repeatRateTy: ty.repeatPct,
      repeatRateLy: ly.repeatPct,
    };
  });

  const salesTotal: MarketplaceSalesSummaryRow = {
    key: 'GRAND_TOTAL',
    label: isMtdYtdTableMode ? 'Grand Total (YTD)' : 'Grand Total',
    sortKey: 'ZZZ',
    channel: 'all',
    grossSalesTy: tableTySum.gross,
    netSalesTy: tableTySum.sales,
    netSalesLy: tableLySum.sales,
    salesYoYPct: calcYoY(tableTySum.sales, tableLySum.sales),
    cancelReturnTy: tableTySum.cancelReturnSales,
    cancelReturnLy: tableLySum.cancelReturnSales,
    cancelReturnOrdersTy: tableTySum.cancelReturnOrders,
    ordersTy: tableTySum.orders,
    ordersLy: tableLySum.orders,
    visitorsTy: tableTySum.visitors,
    visitorsLy: tableLySum.visitors,
    clicksTy: tableTySum.clicks,
    conversionTy: tableTySum.convPct,
    conversionLy: tableLySum.convPct,
    aovTy: tableTySum.aov,
    aovLy: tableLySum.aov,
    repeatRateTy: tableTySum.repeatPct,
    repeatRateLy: tableLySum.repeatPct,
  };

  const costRows: MarketplaceCostRow[] = sortedAcc.map((acc) => {
    const ty = sumMetrics(acc.tyList);
    const ly = sumMetrics(acc.lyList);
    return {
      key: acc.key,
      label: acc.label,
      lyRangeLabel: acc.lyRangeLabel,
      sortKey: acc.sortKey,
      channel: acc.channel,
      periodMonthNum: acc.periodMonthNum,
      isActiveMtd: isMtdYtdTableMode && acc.key.startsWith(`M-${activeMonthYm}::`),
      netSalesTy: ty.net,
      netSalesLy: ly.net,
      adminFee: ty.admin,
      adminFeeLy: ly.admin,
      shippingServiceFee: ty.ship,
      shippingServiceFeeLy: ly.ship,
      promoVoucherFee: ty.promo,
      promoVoucherFeeLy: ly.promo,
      adsFee: ty.ads,
      adsFeeLy: ly.ads,
      otherFee: ty.other,
      otherFeeLy: ly.other,
      totalCostTy: ty.cost,
      totalCostLy: ly.cost,
      costRatioTy: ty.net > 0 ? (ty.cost / ty.net) * 100 : 0,
      costRatioLy: ly.net > 0 ? (ly.cost / ly.net) * 100 : 0,
      netSettlementTy: ty.settlement,
      netSettlementLy: ly.settlement,
      settlementYoYPct: calcYoY(ty.settlement, ly.settlement),
      hasActualCostsTy: ty.actualCostDays > 0 && ty.estimatedCostDays === 0,
      hasActualCostsLy: ly.actualCostDays > 0 && ly.estimatedCostDays === 0,
    };
  });

  const costTotal: MarketplaceCostRow = {
    key: 'GRAND_TOTAL',
    label: isMtdYtdTableMode ? 'Grand Total (YTD)' : 'Grand Total',
    sortKey: 'ZZZ',
    channel: 'all',
    netSalesTy: tableTySum.net,
    netSalesLy: tableLySum.net,
    adminFee: tableTySum.admin,
    adminFeeLy: tableLySum.admin,
    shippingServiceFee: tableTySum.ship,
    shippingServiceFeeLy: tableLySum.ship,
    promoVoucherFee: tableTySum.promo,
    promoVoucherFeeLy: tableLySum.promo,
    adsFee: tableTySum.ads,
    adsFeeLy: tableLySum.ads,
    otherFee: tableTySum.other,
    otherFeeLy: tableLySum.other,
    totalCostTy: tableTySum.cost,
    totalCostLy: tableLySum.cost,
    costRatioTy: tableTySum.net > 0 ? (tableTySum.cost / tableTySum.net) * 100 : 0,
    costRatioLy: tableLySum.net > 0 ? (tableLySum.cost / tableLySum.net) * 100 : 0,
    netSettlementTy: tableTySum.settlement,
    netSettlementLy: tableLySum.settlement,
    settlementYoYPct: calcYoY(tableTySum.settlement, tableLySum.settlement),
    hasActualCostsTy: tableTySum.actualCostDays > 0 && tableTySum.estimatedCostDays === 0,
    hasActualCostsLy: tableLySum.actualCostDays > 0 && tableLySum.estimatedCostDays === 0,
  };

  // Source Breakdown (Chart 2A)
  const totalSources =
    tySum.sources.productPage +
    tySum.sources.ads +
    tySum.sources.live +
    tySum.sources.affiliate +
    tySum.sources.video;
  const sourceBreakdown = [
    { key: 'productPage', label: language === 'en' ? 'Product Page / Organic' : 'Halaman Produk / Organik', value: tySum.sources.productPage, colorHex: '#10B981' },
    { key: 'ads', label: language === 'en' ? 'Marketplace Ads' : 'Iklan Marketplace', value: tySum.sources.ads, colorHex: '#F9A602' },
    { key: 'live', label: 'Live Streaming', value: tySum.sources.live, colorHex: '#EE4D2D' },
    { key: 'affiliate', label: 'Affiliate', value: tySum.sources.affiliate, colorHex: '#D4A017' },
    { key: 'video', label: 'Short Video', value: tySum.sources.video, colorHex: '#0EA5E9' },
  ].map((s) => ({
    ...s,
    sharePct: totalSources > 0 ? (s.value / totalSources) * 100 : 0,
  }));

  // Cost Breakdown (Chart 2B)
  const costBreakdown = [
    { key: 'admin', label: language === 'en' ? 'Admin / Commission' : 'Biaya Admin / Komisi', value: tySum.admin, colorHex: '#EF4444' },
    { key: 'shipping', label: language === 'en' ? 'Shipping / Service' : 'Biaya Ongkir / Layanan', value: tySum.ship, colorHex: '#F59E0B' },
    { key: 'ads', label: language === 'en' ? 'Ads Spend' : 'Biaya Iklan (Ads)', value: tySum.ads, colorHex: '#F9A602' },
    { key: 'promo', label: language === 'en' ? 'Seller Promo / Voucher' : 'Biaya Promo / Voucher', value: tySum.promo, colorHex: '#EC4899' },
    { key: 'other', label: language === 'en' ? 'Other Fees' : 'Biaya Lainnya', value: tySum.other, colorHex: '#64748B' },
  ].map((c) => ({
    ...c,
    sharePct: tySum.cost > 0 ? (c.value / tySum.cost) * 100 : 0,
  }));

  // Build monthly period sets for SKU & Content LY matching (using Master > Kalender in Hijriyah mode!)
  const tyYmSet = new Set<string>();
  const lyYmSet = new Set<string>();
  bucketDefs.forEach((b) => {
    const firstTy = b.tyDates[0];
    if (firstTy) tyYmSet.add(firstTy.slice(0, 7));
    if (isHijriMode) {
      // Map mid-bucket anchor date via Master > Kalender to match monthly SKU/Content LY period
      const midTy = b.tyDates[Math.floor(b.tyDates.length / 2)] ?? firstTy;
      if (midTy) {
        const mappedLy = resolveMappedLyDate(midTy, calMap, 'hijriyah');
        lyYmSet.add(mappedLy.slice(0, 7));
      }
    } else if (firstTy) {
      lyYmSet.add(`${lyYear}-${firstTy.slice(5, 7)}`);
    }
  });

  // Tab 3: SKU Performance TY vs LY
  const skuAgg = new Map<
    string,
    {
      skuCode: string;
      productName: string;
      channel: MarketplaceChannel;
      status: 'Normal' | 'Diarsipkan';
      views: number;
      clicks: number;
      qtyTy: number;
      qtyLy: number;
      salesTy: number;
      salesLy: number;
      ordersTy: number;
      clicksLy: number;
      ordersLy: number;
    }
  >();

  dataset.skuRecords.forEach((s) => {
    if (channelFilter !== 'all' && s.channel !== channelFilter) return;
    const ym = s.dateISO.slice(0, 7);
    const isTy = tyYmSet.has(ym);
    const isLy = lyYmSet.has(ym);
    if (!isTy && !isLy) return;

    const key = `${s.channel}::${s.skuCode}`;
    let cur = skuAgg.get(key);
    if (!cur) {
      cur = {
        skuCode: s.skuCode,
        productName: s.productName,
        channel: s.channel,
        status: s.status,
        views: 0,
        clicks: 0,
        qtyTy: 0,
        qtyLy: 0,
        salesTy: 0,
        salesLy: 0,
        ordersTy: 0,
        clicksLy: 0,
        ordersLy: 0,
      };
      skuAgg.set(key, cur);
    }
    const salesVal = orderStatusMode === 'created' ? s.grossSales : s.netSales;
    if (isTy) {
      cur.views += s.views;
      cur.clicks += s.clicks;
      cur.qtyTy += s.qtySold;
      cur.salesTy += salesVal;
      cur.ordersTy += s.orders;
      cur.status = s.status;
    } else {
      cur.qtyLy += s.qtySold;
      cur.salesLy += salesVal;
      cur.clicksLy += s.clicks;
      cur.ordersLy += s.orders;
    }
  });

  const totalSkuSalesTy = Array.from(skuAgg.values()).reduce((sum, x) => sum + x.salesTy, 0);
  const skuRows: MarketplaceSkuAnalyticsRow[] = Array.from(skuAgg.entries())
    .map(([key, x]) => ({
      key,
      skuCode: x.skuCode,
      productName: x.productName,
      channel: x.channel,
      status: x.status,
      views: x.views,
      clicks: x.clicks,
      ctrPct: x.views > 0 ? (x.clicks / x.views) * 100 : 0,
      qtyTy: x.qtyTy,
      qtyLy: x.qtyLy,
      netSalesTy: x.salesTy,
      netSalesLy: x.salesLy,
      yoyPct: calcYoY(x.salesTy, x.salesLy),
      convTy: x.clicks > 0 ? (x.ordersTy / x.clicks) * 100 : 0,
      convLy: x.clicksLy > 0 ? (x.ordersLy / x.clicksLy) * 100 : 0,
      sharePct: totalSkuSalesTy > 0 ? (x.salesTy / totalSkuSalesTy) * 100 : 0,
    }))
    .sort((a, b) => b.netSalesTy - a.netSalesTy);

  // Tab 4: Live, Video & Affiliate Content Performance TY vs LY
  const contentAgg = new Map<
    string,
    {
      contentType: MarketplaceContentType;
      channel: MarketplaceChannel;
      title: string;
      views: number;
      clicks: number;
      addToCart: number;
      orders: number;
      revTy: number;
      revLy: number;
    }
  >();

  dataset.contentRecords.forEach((c) => {
    if (channelFilter !== 'all' && c.channel !== channelFilter) return;
    const ym = c.dateISO.slice(0, 7);
    const isTy = tyYmSet.has(ym);
    const isLy = lyYmSet.has(ym);
    if (!isTy && !isLy) return;

    const key = `${c.channel}::${c.contentType}::${c.title}`;
    let cur = contentAgg.get(key);
    if (!cur) {
      cur = {
        contentType: c.contentType,
        channel: c.channel,
        title: c.title,
        views: 0,
        clicks: 0,
        addToCart: 0,
        orders: 0,
        revTy: 0,
        revLy: 0,
      };
      contentAgg.set(key, cur);
    }
    if (isTy) {
      cur.views += c.views;
      cur.clicks += c.clicks;
      cur.addToCart += c.addToCart;
      cur.orders += c.orders;
      cur.revTy += c.revenue;
    } else {
      cur.revLy += c.revenue;
    }
  });

  const contentRows: MarketplaceContentAnalyticsRow[] = Array.from(contentAgg.entries())
    .map(([key, x]) => ({
      key,
      contentType: x.contentType,
      channel: x.channel,
      title: x.title,
      views: x.views,
      clicks: x.clicks,
      addToCart: x.addToCart,
      orders: x.orders,
      revenueTy: x.revTy,
      revenueLy: x.revLy,
      yoyPct: calcYoY(x.revTy, x.revLy),
    }))
    .sort((a, b) => b.revenueTy - a.revenueTy);

  const lyTag = isHijriMode ? `LY ${lyYear} (Hijriyah)` : `LY ${lyYear}`;
  const rangeDisp = `${formatMasehiDisplay(effectiveStartISO)} – ${formatMasehiDisplay(effectiveEndISO)}`;
  const presetTag =
    periodPreset === 'mtd'
      ? 'MTD'
      : periodPreset === 'ytd'
        ? 'YTD'
        : isSingleMonthRange
          ? 'MTD'
          : 'Periode';
  const periodSubtitle = `${presetTag}: ${rangeDisp} vs ${lyTag}`;

  const lyStartOverall = allScopeLyDatesSorted[0];
  const lyEndOverall = allScopeLyDatesSorted[allScopeLyDatesSorted.length - 1];
  const lyComparisonRangeText =
    lyStartOverall && lyEndOverall
      ? `${formatMasehiDisplay(lyStartOverall)} – ${formatMasehiDisplay(lyEndOverall)}`
      : '-';

  return {
    availableYears,
    effectiveYear,
    effectiveMonth,
    effectiveStartISO,
    effectiveEndISO,
    detailViewMode,
    periodSubtitle,
    lyComparisonRangeText,
    kpis: {
      sales: {
        ty: tySum.sales,
        lm: lmSum.sales,
        ly: lySum.sales,
        momPct: calcYoY(tySum.sales, lmSum.sales),
        yoyPct: calcYoY(tySum.sales, lySum.sales),
        netToGrossPct: tySum.gross > 0 ? (tySum.net / tySum.gross) * 100 : 0,
      },
      netSettlement: {
        ty: tySum.settlement,
        lm: lmSum.settlement,
        ly: lySum.settlement,
        momPct: calcYoY(tySum.settlement, lmSum.settlement),
        yoyPct: calcYoY(tySum.settlement, lySum.settlement),
        settlementRatePct: tySum.net > 0 ? (tySum.settlement / tySum.net) * 100 : 0,
      },
      totalCost: {
        ty: tySum.cost,
        lm: lmSum.cost,
        ly: lySum.cost,
        momPct: calcYoY(tySum.cost, lmSum.cost),
        yoyPct: calcYoY(tySum.cost, lySum.cost),
        costRatioPct: tySum.net > 0 ? (tySum.cost / tySum.net) * 100 : 0,
        costRatioLmPct: lmSum.net > 0 ? (lmSum.cost / lmSum.net) * 100 : 0,
        costRatioLyPct: lySum.net > 0 ? (lySum.cost / lySum.net) * 100 : 0,
      },
      cancelReturn: {
        ty: tySum.cancelReturnSales,
        lm: lmSum.cancelReturnSales,
        ly: lySum.cancelReturnSales,
        momPct: calcYoY(tySum.cancelReturnSales, lmSum.cancelReturnSales),
        yoyPct: calcYoY(tySum.cancelReturnSales, lySum.cancelReturnSales),
        cancelOrdersTy: tySum.cancelReturnOrders,
        cancelRatePct: tySum.gross > 0 ? (tySum.cancelReturnSales / tySum.gross) * 100 : 0,
      },
      ordersAov: {
        ty: tySum.orders,
        lm: lmSum.orders,
        ly: lySum.orders,
        momPct: calcYoY(tySum.orders, lmSum.orders),
        yoyPct: calcYoY(tySum.orders, lySum.orders),
        aovTy: tySum.aov,
        aovLm: lmSum.aov,
        aovLy: lySum.aov,
      },
      visitorsConv: {
        ty: tySum.visitors,
        lm: lmSum.visitors,
        ly: lySum.visitors,
        momPct: calcYoY(tySum.visitors, lmSum.visitors),
        yoyPct: calcYoY(tySum.visitors, lySum.visitors),
        clicksTy: tySum.clicks,
        convTy: tySum.convPct,
        convLm: lmSum.convPct,
        convLy: lySum.convPct,
      },
    },
    costSourceSummary: {
      actualDaysTy: tableTySum.actualCostDays,
      estimatedDaysTy: tableTySum.estimatedCostDays,
      actualDaysLy: tableLySum.actualCostDays,
      estimatedDaysLy: tableLySum.estimatedCostDays,
    },
    scopeSummary: {
      netSalesTy: tySum.net,
      totalCostTy: tySum.cost,
      netSettlementTy: tySum.settlement,
    },
    trendPoints,
    trendPointsMtM,
    trendPointsDtD,
    trendDtDSubtitle,
    trendMtMSubtitle,
    sourceBreakdown,
    costBreakdown,
    salesRows,
    salesTotal,
    costRows,
    costTotal,
    skuRows,
    contentRows,
  };
}

// ==================== TEMPLATE & FULL REPORT EXCEL EXPORTS ====================

export async function downloadMarketplaceTemplateXLSX(channel: MarketplaceChannel): Promise<void> {
  await globalLoading.track('Memproses Data...', async (setProgress) => {
    setProgress(30);
    const XLSX = await import('xlsx');
    const wb = XLSX.utils.book_new();

    const dailySheet = [
      [
        'Tanggal',
        'Gross Sales',
        'Total Penjualan (IDR)',
        'Total Pesanan',
        'Total Pengunjung',
        'Produk Diklik',
        'Tingkat Konversi Pesanan',
        'Pesanan Dibatalkan',
        'Penjualan Dibatalkan',
        'Pesanan Dikembalikan',
        'Penjualan Dikembalikan',
        'Pembeli',
        'Total Pembeli Baru',
        'Tingkat Pembelian Berulang',
        'Biaya Admin',
        'Biaya Ongkir',
        'Biaya Promo',
        'Biaya Iklan',
        'Biaya Lainnya',
        'Net Settlement',
      ],
      [
        '01-11-2026',
        21_500_000,
        20_200_000,
        125,
        2_600,
        3_900,
        '4,81%',
        5,
        850_000,
        2,
        450_000,
        112,
        74,
        '33,9%',
        1_313_000,
        808_000,
        505_000,
        646_000,
        161_000,
        16_767_000,
      ],
    ];
    const skuSheet = [
      [
        'Kode Produk',
        'Nama Produk',
        'Status Produk Saat Ini',
        'Penjualan (IDR)',
        'Qty Terjual',
        'Total Pesanan',
        'Jumlah Produk Dilihat',
        'Produk Diklik',
        'Persentase Klik',
        'Tingkat Konversi Pesanan',
        'Total Pembeli',
      ],
      ['2509035', 'KURMA AJWA MADINAH 500GR', 'Normal', 6_525_000, 45, 38, 2_450, 520, '21,22%', '7,31%', 35],
    ];
    const chTag = channel === 'shopee' ? 'SHOPEE' : 'TOKPED_TIKTOK';
    const chLabel = channel === 'shopee' ? 'Shopee' : 'Tokped / TikTok';
    const contentSheet = [
      ['Tipe', 'Judul', 'Views', 'Klik', 'Add to Cart', 'Orders', 'Omzet'],
      ['Live', `Live Flash Sale ${chLabel}`, 12_500, 1_420, 380, 96, 14_880_000],
      ['Video', `Short Video Review ${chLabel}`, 28_400, 1_850, 290, 64, 9_920_000],
      ['Affiliate', `Affiliate Creator ${chLabel}`, 19_200, 1_190, 210, 58, 8_990_000],
    ];

    setProgress(70);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(dailySheet), 'Pesanan Dibayar');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(skuSheet), 'Performa SKU');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(contentSheet), 'Konten Live Video');
    XLSX.writeFile(wb, `Template_Marketplace_Sales_${chTag}.xlsx`);
    setProgress(100);
  });
}

export async function exportMarketplaceReportXLSX(
  analytics: MarketplaceAnalyticsResult,
  metaLabel: string
): Promise<void> {
  await globalLoading.track('Memproses Data...', async (setProgress) => {
    setProgress(25);
    const XLSX = await import('xlsx');
    const wb = XLSX.utils.book_new();

    const kpiSheet = [
      ['MARKETPLACE SALES REPORT — TY vs LY'],
      ['Filter Aktif', metaLabel],
      ['Periode', analytics.periodSubtitle],
      [],
      ['Indikator', 'Tahun Berjalan (TY)', 'Tahun Lalu (LY)', 'Growth YoY (%)'],
      ['Net Sales / Pesanan Dibayar (Rp)', Math.round(analytics.kpis.sales.ty), Math.round(analytics.kpis.sales.ly), analytics.kpis.sales.yoyPct !== null ? `${analytics.kpis.sales.yoyPct.toFixed(1)}%` : '-'],
      ['Net Settlement / Dana Cair (Rp)', Math.round(analytics.kpis.netSettlement.ty), Math.round(analytics.kpis.netSettlement.ly), analytics.kpis.netSettlement.yoyPct !== null ? `${analytics.kpis.netSettlement.yoyPct.toFixed(1)}%` : '-'],
      ['Total Biaya Marketplace (Rp)', Math.round(analytics.kpis.totalCost.ty), Math.round(analytics.kpis.totalCost.ly), analytics.kpis.totalCost.yoyPct !== null ? `${analytics.kpis.totalCost.yoyPct.toFixed(1)}%` : '-'],
      ['Batal & Retur (Rp)', Math.round(analytics.kpis.cancelReturn.ty), Math.round(analytics.kpis.cancelReturn.ly), analytics.kpis.cancelReturn.yoyPct !== null ? `${analytics.kpis.cancelReturn.yoyPct.toFixed(1)}%` : '-'],
      ['Total Pesanan', analytics.kpis.ordersAov.ty, analytics.kpis.ordersAov.ly, analytics.kpis.ordersAov.yoyPct !== null ? `${analytics.kpis.ordersAov.yoyPct.toFixed(1)}%` : '-'],
      ['Total Pengunjung', analytics.kpis.visitorsConv.ty, analytics.kpis.visitorsConv.ly, analytics.kpis.visitorsConv.yoyPct !== null ? `${analytics.kpis.visitorsConv.yoyPct.toFixed(1)}%` : '-'],
    ];

    const salesSheet = [
      ['Periode', 'Channel', 'Gross Sales (TY)', 'Net Sales (TY)', 'Net Sales (LY)', 'Growth YoY %', 'Batal & Retur (TY)', 'Batal & Retur (LY)', 'Order (TY)', 'Order (LY)', 'Pengunjung (TY)', 'Pengunjung (LY)', 'Konversi % (TY)', 'AOV (TY)', 'Repeat Buyer % (TY)'],
      ...analytics.salesRows.map((r) => [
        r.label,
        formatMarketplaceChannelLabel(r.channel),
        Math.round(r.grossSalesTy),
        Math.round(r.netSalesTy),
        Math.round(r.netSalesLy),
        r.salesYoYPct !== null ? Number(r.salesYoYPct.toFixed(2)) : 0,
        Math.round(r.cancelReturnTy),
        Math.round(r.cancelReturnLy),
        r.ordersTy,
        r.ordersLy,
        r.visitorsTy,
        r.visitorsLy,
        Number(r.conversionTy.toFixed(2)),
        Math.round(r.aovTy),
        Number(r.repeatRateTy.toFixed(1)),
      ]),
    ];

    const tyYr = analytics.effectiveYear;
    const lyYr = tyYr - 1;
    const costSheet = [
      [
        'Periode',
        'Channel',
        `Net Sales (${lyYr} LY)`,
        `Net Sales (${tyYr})`,
        `Biaya Admin (${lyYr} LY)`,
        `Biaya Admin (${tyYr})`,
        `Biaya Ongkir/Layanan (${lyYr} LY)`,
        `Biaya Ongkir/Layanan (${tyYr})`,
        `Biaya Promo/Voucher (${lyYr} LY)`,
        `Biaya Promo/Voucher (${tyYr})`,
        `Biaya Iklan (${lyYr} LY)`,
        `Biaya Iklan (${tyYr})`,
        `Biaya Lainnya (${lyYr} LY)`,
        `Biaya Lainnya (${tyYr})`,
        `Total Biaya (${lyYr} LY)`,
        `Total Biaya (${tyYr})`,
        `Rasio Biaya % (${lyYr} LY)`,
        `Rasio Biaya % (${tyYr})`,
        `Net Settlement (${lyYr} LY)`,
        `Net Settlement (${tyYr})`,
        'Growth Net Cair YoY %',
      ],
      ...analytics.costRows.map((r) => [
        r.label,
        formatMarketplaceChannelLabel(r.channel),
        Math.round(r.netSalesLy),
        Math.round(r.netSalesTy),
        Math.round(r.adminFeeLy),
        Math.round(r.adminFee),
        Math.round(r.shippingServiceFeeLy),
        Math.round(r.shippingServiceFee),
        Math.round(r.promoVoucherFeeLy),
        Math.round(r.promoVoucherFee),
        Math.round(r.adsFeeLy),
        Math.round(r.adsFee),
        Math.round(r.otherFeeLy),
        Math.round(r.otherFee),
        Math.round(r.totalCostLy),
        Math.round(r.totalCostTy),
        Number(r.costRatioLy.toFixed(2)),
        Number(r.costRatioTy.toFixed(2)),
        Math.round(r.netSettlementLy),
        Math.round(r.netSettlementTy),
        r.settlementYoYPct !== null ? Number(r.settlementYoYPct.toFixed(2)) : 0,
      ]),
    ];

    const skuSheet = [
      ['Kode Produk', 'Nama Produk', 'Channel', 'Status', 'Views', 'Klik', 'CTR %', 'Qty (TY)', 'Qty (LY)', 'Net Sales (TY)', 'Net Sales (LY)', 'Growth YoY %', 'Konversi % (TY)', 'Kontribusi %'],
      ...analytics.skuRows.map((r) => [
        r.skuCode,
        r.productName,
        formatMarketplaceChannelLabel(r.channel),
        r.status,
        r.views,
        r.clicks,
        Number(r.ctrPct.toFixed(2)),
        r.qtyTy,
        r.qtyLy,
        Math.round(r.netSalesTy),
        Math.round(r.netSalesLy),
        r.yoyPct !== null ? Number(r.yoyPct.toFixed(2)) : 0,
        Number(r.convTy.toFixed(2)),
        Number(r.sharePct.toFixed(2)),
      ]),
    ];

    const contentSheet = [
      ['Kanal Konten', 'Channel', 'Judul / Program', 'Views', 'Klik', 'Add to Cart', 'Orders', 'Omzet (TY)', 'Omzet (LY)', 'Growth YoY %'],
      ...analytics.contentRows.map((r) => [
        r.contentType.toUpperCase(),
        formatMarketplaceChannelLabel(r.channel),
        r.title,
        r.views,
        r.clicks,
        r.addToCart,
        r.orders,
        Math.round(r.revenueTy),
        Math.round(r.revenueLy),
        r.yoyPct !== null ? Number(r.yoyPct.toFixed(2)) : 0,
      ]),
    ];

    setProgress(75);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(kpiSheet), 'Ringkasan KPI');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(salesSheet), 'Rekap Penjualan');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(costSheet), 'Biaya & Net Settlement');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(skuSheet), 'Performa SKU');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(contentSheet), 'Live Video Affiliate');
    XLSX.writeFile(wb, `Marketplace_Sales_Report_${new Date().toISOString().slice(0, 10)}.xlsx`);
    setProgress(100);
  });
}
