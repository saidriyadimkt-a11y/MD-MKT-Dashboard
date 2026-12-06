import { idbGet, idbSet } from './indexedDb';
import { apiFetch, isDbConnected } from '../lib/apiClient';
import { globalLoading } from './globalLoading';
import { parseFlexibleNumber } from './promoMerchEngine';

// ==================== SHARED CONSTANTS & TYPES ====================

export const STANDARD_MAPS_OUTLETS = [
  'GAYUNGSARI',
  'NYAMPLUNGAN',
  'MALANG',
  'GRESIK',
  'SIDOARJO',
  'NGAGEL',
] as const;

export type StandardMapsOutlet = (typeof STANDARD_MAPS_OUTLETS)[number];

export type MetaSourceKind = 'organic' | 'paid';
export type MetaPlatform = 'Instagram' | 'Facebook';
export type MetaContentType = 'Reels' | 'Carousel' | 'Photo' | 'Video' | 'Paid Campaign';

export interface MetaRecord {
  id: string;
  source: MetaSourceKind;
  dateISO: string; // YYYY-MM-DD
  platform: MetaPlatform;
  contentType: MetaContentType;
  name: string; // Description/Caption or Campaign name
  adSetName?: string;
  reach: number;
  impressions: number;
  likes: number;
  comments: number;
  shares: number;
  saves: number;
  profileVisits: number;
  follows: number;
  linkClicks: number;
  ctrPct: number;
  cpc: number;
  adSpend: number;
  results: number;
}

export interface MetaPeriodData {
  periodKey: string; // YYYY-MM
  savedAtISO: string;
  isSeedData?: boolean;
  clearedByUser?: boolean;
  records: MetaRecord[];
}

export type TikTokSourceKind = 'organic' | 'paid';

export interface TikTokRecord {
  id: string;
  source: TikTokSourceKind;
  dateISO: string; // YYYY-MM-DD
  title: string; // Video title or Campaign name
  adGroupName?: string;
  videoViews: number;
  sixSecViews: number;
  reach: number;
  likes: number;
  comments: number;
  shares: number;
  saves: number;
  avgWatchTimeSec: number;
  fullVideoWatchedPct: number;
  newFollowers: number;
  clicks: number;
  ctrPct: number;
  cpc: number;
  adSpend: number;
}

export interface TikTokPeriodData {
  periodKey: string;
  savedAtISO: string;
  isSeedData?: boolean;
  clearedByUser?: boolean;
  records: TikTokRecord[];
}

export interface GoogleSearchAdRecord {
  id: string;
  dateISO: string;
  campaign: string;
  keywordGroup: string;
  impressions: number;
  clicks: number;
  ctrPct: number;
  avgCpc: number;
  adSpend: number;
  searchImprSharePct: number;
}

export interface GoogleMapsOutletRecord {
  id: string;
  dateISO: string;
  outletName: string; // Normalized e.g. GAYUNGSARI, NYAMPLUNGAN, MALANG, GRESIK, SIDOARJO, NGAGEL
  storeCode?: string;
  businessName?: string;
  address?: string;
  searchMobileViews?: number;
  searchDesktopViews?: number;
  mapsMobileViews?: number;
  mapsDesktopViews?: number;
  mapsViews: number; // Total Google Maps (Seluler + Desktop)
  searchViews: number; // Total Google Penelusuran (Seluler + Desktop)
  directionRequests: number; // Rute
  callClicks: number; // Panggilan telepon
  websiteClicks: number; // Klik pada situs web
  messages?: number; // Pesan
  bookings?: number; // Reservasi
  foodOrders?: number; // Pemesanan makanan
  foodMenuClicks?: number; // Klik menu makanan
  hotelBookings?: number; // Pemesanan hotel
  rating: number; // 0 when not provided in GMB export
  reviews: number;
  sourcePeriodDays?: number; // e.g. 90 when derived from 90-day GMB export
  rawPeriodTotal?: {
    searchMobileViews: number;
    searchDesktopViews: number;
    mapsMobileViews: number;
    mapsDesktopViews: number;
    mapsViews: number;
    searchViews: number;
    directionRequests: number;
    callClicks: number;
    websiteClicks: number;
    messages: number;
    bookings: number;
    foodOrders: number;
    foodMenuClicks: number;
    hotelBookings: number;
  };
}

export interface GmbImportSourceMeta {
  sourceType: 'gmb-90d' | 'gmb-30d' | 'maps-generic';
  sourcePeriodDays: number;
  distributedPeriodKeys: string[];
  fileName?: string;
  importedAtISO: string;
}

export interface GooglePeriodData {
  periodKey: string;
  savedAtISO: string;
  isSeedData?: boolean;
  clearedByUser?: boolean;
  gmbSourceMeta?: GmbImportSourceMeta;
  searchAds: GoogleSearchAdRecord[];
  mapsOutlets: GoogleMapsOutletRecord[];
}

// ==================== FORMATTERS & HELPERS ====================

export function formatCompactNum(val: number): string {
  const n = Number(val) || 0;
  if (Math.abs(n) >= 1_000_000) {
    return `${(n / 1_000_000).toLocaleString('id-ID', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    })} Jt`;
  }
  if (Math.abs(n) >= 1_000) {
    return `${(n / 1_000).toLocaleString('id-ID', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    })} Rb`;
  }
  return Math.round(n).toLocaleString('id-ID');
}

export function formatIntId(val: number): string {
  return Math.round(Number(val) || 0).toLocaleString('id-ID');
}

export function formatRpId(val: number): string {
  return `Rp ${Math.round(Number(val) || 0).toLocaleString('id-ID')}`;
}

export function formatPctId(val: number, decimals = 2): string {
  return `${(Number(val) || 0).toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  })}%`;
}

export function calcMetaEngagement(r: MetaRecord): number {
  return (r.likes || 0) + (r.comments || 0) + (r.shares || 0) + (r.saves || 0);
}

export function calcMetaErPct(r: MetaRecord): number {
  const denom = r.reach > 0 ? r.reach : r.impressions;
  if (denom <= 0) return 0;
  return (calcMetaEngagement(r) / denom) * 100;
}

export function calcTikTokEngagement(r: TikTokRecord): number {
  return (r.likes || 0) + (r.comments || 0) + (r.shares || 0) + (r.saves || 0);
}

export function calcTikTokErPct(r: TikTokRecord): number {
  const denom = r.videoViews > 0 ? r.videoViews : r.reach;
  if (denom <= 0) return 0;
  return (calcTikTokEngagement(r) / denom) * 100;
}

export function normalizeMapsOutletName(raw: string): string {
  const clean = String(raw || '')
    .replace(/^outlet\s+/i, '')
    .replace(/^cabang\s+/i, '')
    .replace(/^toko\s+/i, '')
    .trim()
    .toUpperCase();
  if (!clean) return '';
  if (clean.includes('GAYUNG') || clean.includes('GYS') || clean.includes('JEMUR')) return 'GAYUNGSARI';
  if (clean.includes('NYAMPLUNG') || clean.includes('NYP') || clean.includes('AMPEL') || clean.includes('SEMAMPIR')) return 'NYAMPLUNGAN';
  if (clean.includes('MALANG') || clean.includes('MLG') || clean.includes('LOWOKWARU') || clean.includes('MOJOLANGU')) return 'MALANG';
  if (clean.includes('GRESIK') || clean.includes('GRS') || clean.includes('KRAMATANDAP') || clean.includes('GAPUROSUKOLILO')) return 'GRESIK';
  if (clean.includes('SIDOARJO') || clean.includes('SDA') || clean.includes('BULUSIDOKARE')) return 'SIDOARJO';
  if (clean.includes('NGAGEL') || clean.includes('NGL')) return 'NGAGEL';
  return clean;
}

export function resolveGmbOutletName(fields: {
  storeCode?: string;
  address?: string;
  businessName?: string;
  label?: string;
}): string {
  const ordered = [
    fields.storeCode || '',
    fields.address || '',
    fields.businessName || '',
    fields.label || '',
  ];
  // First pass: look for any match against the 6 standard outlets across Kode toko, Alamat, Nama bisnis, Label
  for (const text of ordered) {
    if (!text.trim()) continue;
    const norm = normalizeMapsOutletName(text);
    if ((STANDARD_MAPS_OUTLETS as readonly string[]).includes(norm)) {
      return norm;
    }
  }
  // Second pass: combined string check
  const combined = ordered.join(' ');
  const combinedNorm = normalizeMapsOutletName(combined);
  if ((STANDARD_MAPS_OUTLETS as readonly string[]).includes(combinedNorm)) {
    return combinedNorm;
  }
  // Fallback to non-empty storeCode or businessName
  const fallback = String(fields.storeCode || fields.businessName || fields.address || '').trim();
  return normalizeMapsOutletName(fallback) || 'OUTLET LAINNYA';
}

export function shiftPeriodKey(periodKey: string, deltaMonths: number): string {
  const [yStr, mStr] = periodKey.split('-');
  const y = Number(yStr) || new Date().getFullYear();
  const m = (Number(mStr) || 1) - 1;
  const dt = new Date(Date.UTC(y, m + deltaMonths, 1));
  return `${dt.getUTCFullYear()}-${pad2(dt.getUTCMonth() + 1)}`;
}

/**
 * Splits a 90-day integer total across N months (default 3) with exact integer sum preservation:
 * e.g. 100 -> [33, 33, 34] (sum === 100, zero rounding contraction).
 */
export function splitIntExact(total: number, parts: number): number[] {
  const safeParts = Math.max(1, Math.round(parts));
  const safeTotal = Math.round(Number(total) || 0);
  const base = Math.floor(safeTotal / safeParts);
  const rem = safeTotal - base * safeParts;
  const result: number[] = [];
  for (let i = 0; i < safeParts; i++) {
    // Put remainder into the most recent month(s) so totals reconcile 100%
    const extra = i >= safeParts - rem ? 1 : 0;
    result.push(base + extra);
  }
  return result;
}

// ==================== DETERMINISTIC SEED GENERATOR ====================

function seedHash(input: string): number {
  let h = 2166136261;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return Math.abs(h);
}

function makeRng(seedStr: string): () => number {
  let s = seedHash(seedStr) || 1234567;
  return () => {
    s = (Math.imul(1664525, s) + 1013904223) >>> 0;
    return s / 4294967296;
  };
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function getDaysInPeriod(periodKey: string): number {
  const [yStr, mStr] = periodKey.split('-');
  const y = Number(yStr) || 2026;
  const m = Number(mStr) || 11;
  return new Date(y, m, 0).getDate();
}

export function buildDefaultMetaPeriodData(periodKey: string): MetaPeriodData {
  const rng = makeRng(`meta:${periodKey}`);
  const maxDay = Math.min(getDaysInPeriod(periodKey), 28);
  const organicTemplates: Array<{
    platform: MetaPlatform;
    contentType: MetaContentType;
    name: string;
    reachBase: number;
    erBase: number;
  }> = [
    {
      platform: 'Instagram',
      contentType: 'Reels',
      name: 'Reels Unboxing Kurma Sukari & Ajwa Premium Grade A',
      reachBase: 48500,
      erBase: 6.4,
    },
    {
      platform: 'Instagram',
      contentType: 'Carousel',
      name: 'Carousel 5 Tips Membedakan Madu Asli Yaman & Habbatussauda',
      reachBase: 26400,
      erBase: 7.2,
    },
    {
      platform: 'Instagram',
      contentType: 'Reels',
      name: 'POV Belanja Paket Oleh-Oleh Haji & Umroh di Toko Gayungsari',
      reachBase: 61200,
      erBase: 5.9,
    },
    {
      platform: 'Facebook',
      contentType: 'Photo',
      name: 'Katalog Promo Akhir Pekan — Minyak Zaitun & Kacang Arab',
      reachBase: 19800,
      erBase: 4.1,
    },
    {
      platform: 'Instagram',
      contentType: 'Carousel',
      name: 'Panduan Isi Hampers Keluarga & Resep Susu Kurma Sehat',
      reachBase: 31500,
      erBase: 6.8,
    },
    {
      platform: 'Instagram',
      contentType: 'Reels',
      name: 'Behind The Scene Restok Kurma Medjool Fresh di Malang & Sidoarjo',
      reachBase: 52800,
      erBase: 6.1,
    },
    {
      platform: 'Facebook',
      contentType: 'Video',
      name: 'Testimoni Jamaah Umroh: Paket Air Zamzam & Sajadah Travel',
      reachBase: 24300,
      erBase: 4.8,
    },
    {
      platform: 'Instagram',
      contentType: 'Photo',
      name: 'Infografis Manfaat Minyak Zaitun Extra Virgin untuk Keluarga',
      reachBase: 18900,
      erBase: 5.2,
    },
    {
      platform: 'Instagram',
      contentType: 'Reels',
      name: 'Reels Tur Singkat 6 Toko Resmi: Jam Buka & Akses Parkir',
      reachBase: 44100,
      erBase: 5.7,
    },
    {
      platform: 'Facebook',
      contentType: 'Carousel',
      name: 'Rekomendasi Oleh-Oleh Praktis untuk Tamu Pengajian & Walimatussafar',
      reachBase: 22700,
      erBase: 4.6,
    },
    {
      platform: 'Instagram',
      contentType: 'Reels',
      name: 'ASMR Kemas Kurma Ajwa Aliyah & Pistachio Panggang',
      reachBase: 56400,
      erBase: 6.9,
    },
    {
      platform: 'Instagram',
      contentType: 'Photo',
      name: 'Info Promo Serba 7000 & Product Focus Bulan Ini di Semua Toko',
      reachBase: 21500,
      erBase: 4.9,
    },
  ];

  const records: MetaRecord[] = [];

  organicTemplates.forEach((tpl, idx) => {
    const day = Math.min(maxDay, Math.max(1, Math.round(((idx + 1) / organicTemplates.length) * maxDay)));
    const factor = 0.85 + rng() * 0.35;
    const reach = Math.round(tpl.reachBase * factor);
    const impressions = Math.round(reach * (1.22 + rng() * 0.28));
    const totalEng = Math.round((reach * (tpl.erBase * (0.88 + rng() * 0.24))) / 100);
    const likes = Math.round(totalEng * 0.62);
    const saves = Math.round(totalEng * (tpl.contentType === 'Carousel' ? 0.22 : 0.16));
    const shares = Math.round(totalEng * (tpl.contentType === 'Reels' ? 0.16 : 0.11));
    const comments = Math.max(12, totalEng - likes - saves - shares);
    const profileVisits = Math.round(reach * (0.028 + rng() * 0.018));
    const follows = Math.round(profileVisits * (0.16 + rng() * 0.09));

    records.push({
      id: `meta-org-${periodKey}-${idx + 1}`,
      source: 'organic',
      dateISO: `${periodKey}-${pad2(day)}`,
      platform: tpl.platform,
      contentType: tpl.contentType,
      name: tpl.name,
      reach,
      impressions,
      likes,
      comments,
      shares,
      saves,
      profileVisits,
      follows,
      linkClicks: 0,
      ctrPct: 0,
      cpc: 0,
      adSpend: 0,
      results: 0,
    });
  });

  const paidTemplates: Array<{
    platform: MetaPlatform;
    campaign: string;
    adSet: string;
    spendBase: number;
    reachBase: number;
  }> = [
    {
      platform: 'Instagram',
      campaign: 'AWARENESS — Reels Kurma Premium & Oleh-Oleh Haji',
      adSet: 'Surabaya & Sidoarjo · 25-54th',
      spendBase: 3250000,
      reachBase: 118000,
    },
    {
      platform: 'Facebook',
      campaign: 'LOCAL REACH — Kunjungan 6 Toko Resmi Jawa Timur',
      adSet: 'Radius 8km Gayungsari, Ngagel & Gresik',
      spendBase: 2450000,
      reachBase: 94000,
    },
    {
      platform: 'Instagram',
      campaign: 'ENGAGEMENT — Boost Carousel Promo Product Focus',
      adSet: 'Lookalike Followers IG · Malang & Surabaya',
      spendBase: 1950000,
      reachBase: 76500,
    },
    {
      platform: 'Facebook',
      campaign: 'TRAFFIC — Info Katalog & Lokasi Maps Toko Nyamplungan',
      adSet: 'Minat Haji, Umroh & Herbal · 30-60th',
      spendBase: 1750000,
      reachBase: 68200,
    },
  ];

  paidTemplates.forEach((tpl, idx) => {
    const day = Math.min(maxDay, 5 + idx * 6);
    const factor = 0.88 + rng() * 0.25;
    const adSpend = Math.round((tpl.spendBase * factor) / 10000) * 10000;
    const reach = Math.round(tpl.reachBase * factor);
    const impressions = Math.round(reach * (1.35 + rng() * 0.25));
    const linkClicks = Math.round(impressions * (0.014 + rng() * 0.008));
    const ctrPct = impressions > 0 ? (linkClicks / impressions) * 100 : 0;
    const cpc = linkClicks > 0 ? Math.round(adSpend / linkClicks) : 0;
    const likes = Math.round(reach * (0.015 + rng() * 0.008));
    const shares = Math.round(likes * 0.14);
    const saves = Math.round(likes * 0.18);
    const comments = Math.round(likes * 0.09);
    const profileVisits = Math.round(linkClicks * 0.65);
    const follows = Math.round(profileVisits * 0.14);

    records.push({
      id: `meta-paid-${periodKey}-${idx + 1}`,
      source: 'paid',
      dateISO: `${periodKey}-${pad2(day)}`,
      platform: tpl.platform,
      contentType: 'Paid Campaign',
      name: tpl.campaign,
      adSetName: tpl.adSet,
      reach,
      impressions,
      likes,
      comments,
      shares,
      saves,
      profileVisits,
      follows,
      linkClicks,
      ctrPct: Number(ctrPct.toFixed(2)),
      cpc,
      adSpend,
      results: linkClicks,
    });
  });

  records.sort((a, b) => b.dateISO.localeCompare(a.dateISO));

  return {
    periodKey,
    savedAtISO: new Date().toISOString(),
    isSeedData: true,
    records,
  };
}

export function buildDefaultTikTokPeriodData(periodKey: string): TikTokPeriodData {
  const rng = makeRng(`tiktok:${periodKey}`);
  const maxDay = Math.min(getDaysInPeriod(periodKey), 28);

  const organicVideos: Array<{
    title: string;
    viewsBase: number;
    watchSec: number;
    fullPct: number;
  }> = [
    {
      title: 'Unboxing Kurma Sukari Ember 3KG — Lembut & Lumer di Mulut!',
      viewsBase: 142500,
      watchSec: 18.4,
      fullPct: 36.8,
    },
    {
      title: 'Beda Kurma Ajwa Asli Madinah vs Biasa (Cek Tekstur & Seratnya)',
      viewsBase: 118400,
      watchSec: 21.2,
      fullPct: 41.5,
    },
    {
      title: 'Spill Rak Promo Serba 7000 di Toko Ngagel Surabaya',
      viewsBase: 96300,
      watchSec: 15.6,
      fullPct: 33.2,
    },
    {
      title: 'Ide Paket Oleh-Oleh Haji & Umroh Praktis Anti Ribet',
      viewsBase: 88700,
      watchSec: 19.1,
      fullPct: 38.4,
    },
    {
      title: 'A Day in My Life Staff Toko Gayungsari Siapkan Display Promo',
      viewsBase: 74200,
      watchSec: 14.3,
      fullPct: 29.5,
    },
    {
      title: 'Review Jujur Kacang Pistachio, Almond & Kismis Golden',
      viewsBase: 67800,
      watchSec: 16.8,
      fullPct: 31.9,
    },
    {
      title: 'Cara Simpan Kurma Supaya Awet Segar Sampai 6 Bulan',
      viewsBase: 82400,
      watchSec: 20.5,
      fullPct: 42.1,
    },
    {
      title: 'Tour Toko Cabang Malang & Gresik — Parkir Luas & Lengkap',
      viewsBase: 54900,
      watchSec: 13.7,
      fullPct: 27.4,
    },
    {
      title: 'Resep Susu Kurma Almond 3 Bahan untuk Booster Energi',
      viewsBase: 109600,
      watchSec: 22.0,
      fullPct: 44.2,
    },
    {
      title: 'Promo Akhir Pekan Madu Yaman & Minyak Zaitun Extra Virgin',
      viewsBase: 61500,
      watchSec: 14.9,
      fullPct: 30.8,
    },
  ];

  const records: TikTokRecord[] = [];

  organicVideos.forEach((tpl, idx) => {
    const day = Math.min(maxDay, Math.max(1, Math.round(((idx + 1) / organicVideos.length) * maxDay)));
    const factor = 0.85 + rng() * 0.34;
    const videoViews = Math.round(tpl.viewsBase * factor);
    const reach = Math.round(videoViews * (0.82 + rng() * 0.1));
    const sixSecViews = Math.round(videoViews * (0.48 + rng() * 0.16));
    const likes = Math.round(videoViews * (0.052 + rng() * 0.025));
    const comments = Math.round(likes * (0.045 + rng() * 0.025));
    const shares = Math.round(likes * (0.14 + rng() * 0.08));
    const saves = Math.round(likes * (0.18 + rng() * 0.09));
    const avgWatchTimeSec = Number((tpl.watchSec * (0.92 + rng() * 0.16)).toFixed(1));
    const fullVideoWatchedPct = Number((tpl.fullPct * (0.92 + rng() * 0.15)).toFixed(1));
    const newFollowers = Math.round(videoViews * (0.0042 + rng() * 0.0024));

    records.push({
      id: `tt-org-${periodKey}-${idx + 1}`,
      source: 'organic',
      dateISO: `${periodKey}-${pad2(day)}`,
      title: tpl.title,
      videoViews,
      sixSecViews,
      reach,
      likes,
      comments,
      shares,
      saves,
      avgWatchTimeSec,
      fullVideoWatchedPct,
      newFollowers,
      clicks: 0,
      ctrPct: 0,
      cpc: 0,
      adSpend: 0,
    });
  });

  const paidCampaigns = [
    {
      title: 'SPARK ADS — Video Unboxing Kurma Sukari & Ajwa',
      adGroup: 'Jawa Timur · Broad 20-50th',
      viewsBase: 165000,
      spendBase: 2800000,
    },
    {
      title: 'VIDEO VIEWS — Info Lokasi 6 Toko Oleh-Oleh Haji',
      adGroup: 'Surabaya, Sidoarjo, Gresik & Malang',
      viewsBase: 128000,
      spendBase: 2150000,
    },
    {
      title: 'COMMUNITY INTERACTION — Boost Resep Susu Kurma',
      adGroup: 'Food & Healthy Lifestyle Interest',
      viewsBase: 98500,
      spendBase: 1650000,
    },
  ];

  paidCampaigns.forEach((tpl, idx) => {
    const day = Math.min(maxDay, 6 + idx * 8);
    const factor = 0.88 + rng() * 0.26;
    const videoViews = Math.round(tpl.viewsBase * factor);
    const reach = Math.round(videoViews * 0.78);
    const sixSecViews = Math.round(videoViews * (0.42 + rng() * 0.14));
    const adSpend = Math.round((tpl.spendBase * factor) / 10000) * 10000;
    const clicks = Math.round(videoViews * (0.012 + rng() * 0.007));
    const ctrPct = videoViews > 0 ? Number(((clicks / videoViews) * 100).toFixed(2)) : 0;
    const cpc = clicks > 0 ? Math.round(adSpend / clicks) : 0;
    const likes = Math.round(videoViews * 0.032);
    const comments = Math.round(likes * 0.05);
    const shares = Math.round(likes * 0.12);
    const saves = Math.round(likes * 0.15);
    const newFollowers = Math.round(videoViews * 0.0031);

    records.push({
      id: `tt-paid-${periodKey}-${idx + 1}`,
      source: 'paid',
      dateISO: `${periodKey}-${pad2(day)}`,
      title: tpl.title,
      adGroupName: tpl.adGroup,
      videoViews,
      sixSecViews,
      reach,
      likes,
      comments,
      shares,
      saves,
      avgWatchTimeSec: Number((12.4 + rng() * 4.5).toFixed(1)),
      fullVideoWatchedPct: Number((24.5 + rng() * 8.2).toFixed(1)),
      newFollowers,
      clicks,
      ctrPct,
      cpc,
      adSpend,
    });
  });

  records.sort((a, b) => b.dateISO.localeCompare(a.dateISO));

  return {
    periodKey,
    savedAtISO: new Date().toISOString(),
    isSeedData: true,
    records,
  };
}

/**
 * Returns a clean empty Google (Search & Maps / GMB) period container with ZERO sample/seed data
 * to prevent any data contamination or metric contraction.
 */
export function buildDefaultGooglePeriodData(periodKey: string): GooglePeriodData {
  return {
    periodKey,
    savedAtISO: new Date().toISOString(),
    isSeedData: false,
    clearedByUser: false,
    searchAds: [],
    mapsOutlets: [],
  };
}

function isLegacyGoogleSeedId(id: string): boolean {
  return /^(?:gads|gmaps)-\d{4}-\d{2}-\d+-w\d+$/i.test(String(id || '').trim());
}

function sanitizeGooglePeriodData(data: GooglePeriodData | undefined, periodKey: string): GooglePeriodData {
  if (!data || data.isSeedData) {
    return buildDefaultGooglePeriodData(periodKey);
  }
  const cleanSearchAds = (data.searchAds || []).filter((r) => !isLegacyGoogleSeedId(r.id));
  const cleanMapsOutlets = (data.mapsOutlets || []).filter((r) => !isLegacyGoogleSeedId(r.id));
  return {
    ...data,
    periodKey,
    isSeedData: false,
    searchAds: cleanSearchAds,
    mapsOutlets: cleanMapsOutlets,
  };
}

// ==================== PERSISTENCE LAYER (API + INDEXEDDB) ====================

type DmChannelKey = 'meta' | 'tiktok' | 'google';

interface DmChannelStore<T> {
  periods: Record<string, T>;
}

const API_KEY_MAP: Record<DmChannelKey, string> = {
  meta: 'digital_marketing_meta',
  tiktok: 'digital_marketing_tiktok',
  google: 'digital_marketing_google',
};

const IDB_KEY_MAP: Record<DmChannelKey, string> = {
  meta: 'dm_meta_periods_v1',
  tiktok: 'dm_tiktok_periods_v1',
  google: 'dm_google_periods_v1',
};

async function readChannelStore<T>(channel: DmChannelKey): Promise<DmChannelStore<T>> {
  if (isDbConnected()) {
    const res = await apiFetch<{ data: DmChannelStore<T> | null }>(
      `/api/reports/config/${API_KEY_MAP[channel]}`,
      { silent: true }
    );
    if (res.ok && res.data?.data && typeof res.data.data === 'object' && res.data.data.periods) {
      await idbSet(IDB_KEY_MAP[channel], res.data.data);
      return res.data.data;
    }
  }
  const local = await idbGet<DmChannelStore<T>>(IDB_KEY_MAP[channel]);
  if (local && typeof local === 'object' && local.periods) {
    return local;
  }
  return { periods: {} };
}

async function writeChannelStore<T>(channel: DmChannelKey, store: DmChannelStore<T>): Promise<void> {
  await idbSet(IDB_KEY_MAP[channel], store);
  if (isDbConnected()) {
    await apiFetch(`/api/reports/config/${API_KEY_MAP[channel]}`, {
      method: 'PUT',
      body: JSON.stringify({ data: store }),
    });
  }
}

export async function loadMetaPeriodData(periodKey: string): Promise<MetaPeriodData> {
  const store = await readChannelStore<MetaPeriodData>('meta');
  const found = store.periods[periodKey];
  if (found) return found;
  return buildDefaultMetaPeriodData(periodKey);
}

export async function saveMetaPeriodData(data: MetaPeriodData): Promise<void> {
  await globalLoading.track('Menyimpan Data Meta (FB & IG)...', async (setProgress) => {
    setProgress(25);
    const store = await readChannelStore<MetaPeriodData>('meta');
    setProgress(60);
    store.periods[data.periodKey] = {
      ...data,
      savedAtISO: new Date().toISOString(),
    };
    await writeChannelStore('meta', store);
    setProgress(98);
  });
}

export async function deleteMetaPeriodData(periodKey: string): Promise<MetaPeriodData> {
  return globalLoading.track('Menghapus Data Meta Periode...', async (setProgress) => {
    setProgress(30);
    const store = await readChannelStore<MetaPeriodData>('meta');
    const cleared: MetaPeriodData = {
      periodKey,
      savedAtISO: new Date().toISOString(),
      isSeedData: false,
      clearedByUser: true,
      records: [],
    };
    store.periods[periodKey] = cleared;
    setProgress(70);
    await writeChannelStore('meta', store);
    setProgress(98);
    return cleared;
  });
}

export async function loadTikTokPeriodData(periodKey: string): Promise<TikTokPeriodData> {
  const store = await readChannelStore<TikTokPeriodData>('tiktok');
  const found = store.periods[periodKey];
  if (found) return found;
  return buildDefaultTikTokPeriodData(periodKey);
}

export async function saveTikTokPeriodData(data: TikTokPeriodData): Promise<void> {
  await globalLoading.track('Menyimpan Data TikTok...', async (setProgress) => {
    setProgress(25);
    const store = await readChannelStore<TikTokPeriodData>('tiktok');
    setProgress(60);
    store.periods[data.periodKey] = {
      ...data,
      savedAtISO: new Date().toISOString(),
    };
    await writeChannelStore('tiktok', store);
    setProgress(98);
  });
}

export async function deleteTikTokPeriodData(periodKey: string): Promise<TikTokPeriodData> {
  return globalLoading.track('Menghapus Data TikTok Periode...', async (setProgress) => {
    setProgress(30);
    const store = await readChannelStore<TikTokPeriodData>('tiktok');
    const cleared: TikTokPeriodData = {
      periodKey,
      savedAtISO: new Date().toISOString(),
      isSeedData: false,
      clearedByUser: true,
      records: [],
    };
    store.periods[periodKey] = cleared;
    setProgress(70);
    await writeChannelStore('tiktok', store);
    setProgress(98);
    return cleared;
  });
}

export async function loadGooglePeriodData(periodKey: string): Promise<GooglePeriodData> {
  const store = await readChannelStore<GooglePeriodData>('google');
  const found = store.periods[periodKey];
  if (!found) {
    return buildDefaultGooglePeriodData(periodKey);
  }
  const cleaned = sanitizeGooglePeriodData(found, periodKey);
  // Auto-clean legacy seed records if they existed in storage
  const hadLegacySeed =
    Boolean(found.isSeedData) ||
    cleaned.searchAds.length !== (found.searchAds?.length ?? 0) ||
    cleaned.mapsOutlets.length !== (found.mapsOutlets?.length ?? 0);
  if (hadLegacySeed) {
    store.periods[periodKey] = cleaned;
    await writeChannelStore('google', store);
  }
  return cleaned;
}

export async function listGoogleStoredPeriods(): Promise<
  Array<{ periodKey: string; mapsCount: number; searchCount: number; sourcePeriodDays?: number }>
> {
  const store = await readChannelStore<GooglePeriodData>('google');
  const out: Array<{
    periodKey: string;
    mapsCount: number;
    searchCount: number;
    sourcePeriodDays?: number;
  }> = [];
  for (const [k, raw] of Object.entries(store.periods || {})) {
    const clean = sanitizeGooglePeriodData(raw, k);
    if (clean.mapsOutlets.length > 0 || clean.searchAds.length > 0) {
      out.push({
        periodKey: k,
        mapsCount: clean.mapsOutlets.length,
        searchCount: clean.searchAds.length,
        sourcePeriodDays: clean.gmbSourceMeta?.sourcePeriodDays,
      });
    }
  }
  return out.sort((a, b) => a.periodKey.localeCompare(b.periodKey));
}

export async function saveGooglePeriodData(data: GooglePeriodData): Promise<void> {
  await globalLoading.track('Menyimpan Data Google (Search & Maps)...', async (setProgress) => {
    setProgress(25);
    const store = await readChannelStore<GooglePeriodData>('google');
    setProgress(60);
    store.periods[data.periodKey] = sanitizeGooglePeriodData(
      {
        ...data,
        isSeedData: false,
        savedAtISO: new Date().toISOString(),
      },
      data.periodKey
    );
    await writeChannelStore('google', store);
    setProgress(98);
  });
}

export async function saveGoogleMultiPeriodBatch(
  batches: Array<{
    periodKey: string;
    mapsOutlets?: GoogleMapsOutletRecord[];
    searchAds?: GoogleSearchAdRecord[];
    gmbSourceMeta?: GmbImportSourceMeta;
    replaceMaps?: boolean;
    replaceSearch?: boolean;
  }>
): Promise<void> {
  await globalLoading.track('Menyimpan Report Bulanan GMB ke Database...', async (setProgress) => {
    setProgress(20);
    const store = await readChannelStore<GooglePeriodData>('google');
    // Purge any legacy seed entries across all periods so no contraction can occur
    for (const key of Object.keys(store.periods)) {
      const cleaned = sanitizeGooglePeriodData(store.periods[key], key);
      if (cleaned.searchAds.length === 0 && cleaned.mapsOutlets.length === 0) {
        delete store.periods[key];
      } else {
        store.periods[key] = cleaned;
      }
    }
    setProgress(55);
    const nowISO = new Date().toISOString();
    for (const batch of batches) {
      const existing = sanitizeGooglePeriodData(store.periods[batch.periodKey], batch.periodKey);
      const nextMaps =
        batch.mapsOutlets !== undefined
          ? batch.replaceMaps !== false
            ? batch.mapsOutlets
            : [...batch.mapsOutlets, ...existing.mapsOutlets]
          : existing.mapsOutlets;
      const nextSearch =
        batch.searchAds !== undefined
          ? batch.replaceSearch
            ? batch.searchAds
            : [...batch.searchAds, ...existing.searchAds]
          : existing.searchAds;

      store.periods[batch.periodKey] = {
        periodKey: batch.periodKey,
        savedAtISO: nowISO,
        isSeedData: false,
        clearedByUser: false,
        gmbSourceMeta: batch.gmbSourceMeta ?? existing.gmbSourceMeta,
        searchAds: nextSearch,
        mapsOutlets: nextMaps,
      };
    }
    await writeChannelStore('google', store);
    setProgress(98);
  });
}

export async function deleteGooglePeriodData(periodKey: string): Promise<GooglePeriodData> {
  return globalLoading.track('Menghapus Data Google Periode...', async (setProgress) => {
    setProgress(30);
    const store = await readChannelStore<GooglePeriodData>('google');
    const cleared: GooglePeriodData = {
      periodKey,
      savedAtISO: new Date().toISOString(),
      isSeedData: false,
      clearedByUser: true,
      searchAds: [],
      mapsOutlets: [],
    };
    store.periods[periodKey] = cleared;
    setProgress(70);
    await writeChannelStore('google', store);
    setProgress(98);
    return cleared;
  });
}

export async function purgeAllGoogleSeedData(): Promise<void> {
  const store = await readChannelStore<GooglePeriodData>('google');
  let changed = false;
  for (const key of Object.keys(store.periods || {})) {
    const raw = store.periods[key];
    const clean = sanitizeGooglePeriodData(raw, key);
    if (
      raw?.isSeedData ||
      clean.searchAds.length !== (raw?.searchAds?.length ?? 0) ||
      clean.mapsOutlets.length !== (raw?.mapsOutlets?.length ?? 0)
    ) {
      changed = true;
      if (clean.searchAds.length === 0 && clean.mapsOutlets.length === 0) {
        delete store.periods[key];
      } else {
        store.periods[key] = clean;
      }
    }
  }
  if (changed) {
    await writeChannelStore('google', store);
  }
}

// ==================== AUTO-MAPPING RAW PLATFORM IMPORTERS ====================

function normalizeHeader(h: unknown): string {
  return String(h ?? '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function parsePercentVal(raw: unknown): number {
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) return 0;
    // Excel often stores percentage cells as 0.064 for 6.4%
    if (raw > 0 && raw < 1) return Number((raw * 100).toFixed(2));
    return Number(raw.toFixed(2));
  }
  const s = String(raw ?? '').trim();
  if (!s) return 0;
  const hasPct = s.includes('%');
  const cleaned = s.replace(/%/g, '').trim();
  const n = parseFlexibleNumber(cleaned);
  if (!hasPct && n > 0 && n < 1) return Number((n * 100).toFixed(2));
  return Number(n.toFixed(2));
}

function parseDurationSeconds(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? Number(raw.toFixed(1)) : 0;
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return 0;
  const colonMatch = s.match(/^(\d+):(\d+(?:\.\d+)?)$/);
  if (colonMatch) {
    return Number((Number(colonMatch[1]) * 60 + Number(colonMatch[2])).toFixed(1));
  }
  const num = parseFlexibleNumber(s.replace(/s|sec|detik|dtk/g, ''));
  return Number(num.toFixed(1));
}

function parseFlexibleDateISO(raw: unknown, fallbackPeriodKey: string): string {
  if (typeof raw === 'number' && raw > 25000 && raw < 70000) {
    // Excel serial date
    const epoch = new Date(Date.UTC(1899, 11, 30));
    epoch.setUTCDate(epoch.getUTCDate() + Math.floor(raw));
    const y = epoch.getUTCFullYear();
    const m = pad2(epoch.getUTCMonth() + 1);
    const d = pad2(epoch.getUTCDate());
    return `${y}-${m}-${d}`;
  }
  const s = String(raw ?? '').trim();
  if (!s) return `${fallbackPeriodKey}-01`;

  // YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = s.match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return `${isoMatch[1]}-${pad2(Number(isoMatch[2]))}-${pad2(Number(isoMatch[3]))}`;
  }

  // DD/MM/YYYY or MM/DD/YYYY (Meta Business Suite often exports MM/DD/YYYY HH:mm)
  const slashMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    let y = Number(slashMatch[3]);
    if (y < 100) y += 2000;
    let m = a;
    let d = b;
    if (a > 12) {
      d = a;
      m = b;
    } else if (b > 12) {
      m = a;
      d = b;
    }
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // Try native Date parsing (e.g. "Nov 14, 2026" or "14 Nov 2026")
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime()) && parsed.getFullYear() >= 2020) {
    return `${parsed.getFullYear()}-${pad2(parsed.getMonth() + 1)}-${pad2(parsed.getDate())}`;
  }

  return `${fallbackPeriodKey}-01`;
}

async function readWorkbookSheetMatrices(
  file: File
): Promise<Array<{ sheetName: string; rows: Array<Record<string, unknown>>; headers: string[] }>> {
  const XLSX = await import('xlsx');
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', raw: true });
  const results: Array<{ sheetName: string; rows: Array<Record<string, unknown>>; headers: string[] }> = [];

  for (const sheetName of wb.SheetNames) {
    const sheet = wb.Sheets[sheetName];
    if (!sheet) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    if (!matrix || matrix.length === 0) continue;

    // Auto-detect real header row (handles Meta/Google exports that place 1-3 title rows on top)
    let headerIdx = 0;
    let bestScore = -1;
    const scanLimit = Math.min(matrix.length, 10);
    for (let r = 0; r < scanLimit; r++) {
      const row = matrix[r];
      if (!Array.isArray(row)) continue;
      const nonEmptyStrings = row.filter(
        (cell) => typeof cell === 'string' && cell.trim().length > 0
      ).length;
      if (nonEmptyStrings > bestScore && nonEmptyStrings >= 3) {
        bestScore = nonEmptyStrings;
        headerIdx = r;
      }
    }

    const rawHeaders = (matrix[headerIdx] || []).map((c, idx) => {
      const s = String(c ?? '').trim();
      return s || `Col_${idx + 1}`;
    });

    const rows: Array<Record<string, unknown>> = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const line = matrix[r];
      if (!Array.isArray(line)) continue;
      const obj: Record<string, unknown> = {};
      let hasValue = false;
      for (let c = 0; c < rawHeaders.length; c++) {
        const val = line[c] ?? '';
        if (val !== '' && val !== null && val !== undefined) hasValue = true;
        obj[rawHeaders[c]] = val;
      }
      if (hasValue) rows.push(obj);
    }

    if (rows.length > 0) {
      results.push({ sheetName, rows, headers: rawHeaders });
    }
  }

  return results;
}

function pickColValue(row: Record<string, unknown>, aliases: string[]): unknown {
  const entries = Object.entries(row);
  // Exact normalized match first
  for (const alias of aliases) {
    const target = normalizeHeader(alias);
    for (const [k, v] of entries) {
      if (normalizeHeader(k) === target && v !== '' && v !== undefined && v !== null) {
        return v;
      }
    }
  }
  // Substring normalized match fallback
  for (const alias of aliases) {
    const target = normalizeHeader(alias);
    for (const [k, v] of entries) {
      const nk = normalizeHeader(k);
      if (nk.includes(target) && v !== '' && v !== undefined && v !== null) {
        return v;
      }
    }
  }
  return '';
}

function inferMetaContentType(rawType: string, isPaid: boolean): MetaContentType {
  if (isPaid) return 'Paid Campaign';
  const t = rawType.toLowerCase();
  if (t.includes('reel')) return 'Reels';
  if (t.includes('carousel') || t.includes('album') || t.includes('slide')) return 'Carousel';
  if (t.includes('video')) return 'Video';
  return 'Photo';
}

function inferMetaPlatform(rawPlatform: string, rawType: string): MetaPlatform {
  const hay = `${rawPlatform} ${rawType}`.toLowerCase();
  if (hay.includes('facebook') || hay.includes('fb')) return 'Facebook';
  return 'Instagram';
}

export async function parseMetaExportFile(
  file: File,
  periodKey: string
): Promise<{
  records: MetaRecord[];
  organicCount: number;
  paidCount: number;
  detectedLabel: string;
}> {
  return globalLoading.track('Memetakan Export Meta (FB & IG)...', async (setProgress) => {
    setProgress(22);
    const sheets = await readWorkbookSheetMatrices(file);
    setProgress(58);

    const records: MetaRecord[] = [];
    let organicCount = 0;
    let paidCount = 0;

    sheets.forEach((sh, sIdx) => {
      const headerBlob = sh.headers.map(normalizeHeader).join(' | ');
      const sheetLooksPaid =
        headerBlob.includes('campaign name') ||
        headerBlob.includes('ad set') ||
        headerBlob.includes('amount spent') ||
        headerBlob.includes('reporting starts');

      sh.rows.forEach((row, rIdx) => {
        const campaignName = String(
          pickColValue(row, ['Campaign name', 'Nama kampanye', 'Campaign'])
        ).trim();
        const adSetName = String(
          pickColValue(row, ['Ad set name', 'Ad set', 'Nama ad set'])
        ).trim();
        const postDesc = String(
          pickColValue(row, ['Description', 'Caption', 'Title', 'Post caption', 'Nama konten', 'Post ID'])
        ).trim();
        const postId = String(pickColValue(row, ['Post ID', 'ID'])).trim();

        const isPaid =
          sheetLooksPaid ||
          Boolean(campaignName && !postId) ||
          parseFlexibleNumber(pickColValue(row, ['Amount spent (IDR)', 'Amount spent', 'Ad Spend', 'Spend'])) > 0;

        const name = isPaid
          ? campaignName || postDesc || `Meta Campaign #${rIdx + 1}`
          : postDesc || (postId ? `Post ${postId}` : `Konten Meta #${rIdx + 1}`);

        // Skip summary/total rows
        if (/^(total|grand total|jumlah|summary)$/i.test(name.trim())) return;

        const dateRaw = isPaid
          ? pickColValue(row, ['Reporting starts', 'Date', 'Day', 'Tanggal', 'Starts'])
          : pickColValue(row, ['Publish time', 'Date', 'Tanggal', 'Created time']);
        const dateISO = parseFlexibleDateISO(dateRaw, periodKey);

        const rawPlatform = String(
          pickColValue(row, ['Platform', 'Publisher platform', 'Account name', 'Channel'])
        );
        const rawType = String(pickColValue(row, ['Post type', 'Type', 'Tipe', 'Format']));

        const reach = Math.round(parseFlexibleNumber(pickColValue(row, ['Reach', 'Jangkauan'])));
        const impressions = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Impressions', 'Views', 'Tayangan']))
        );
        const likes = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Likes and reactions', 'Reactions', 'Likes', 'Suka']))
        );
        const comments = Math.round(parseFlexibleNumber(pickColValue(row, ['Comments', 'Komentar'])));
        const shares = Math.round(parseFlexibleNumber(pickColValue(row, ['Shares', 'Bagikan'])));
        const saves = Math.round(parseFlexibleNumber(pickColValue(row, ['Saves', 'Simpan'])));
        const profileVisits = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Profile visits', 'Kunjungan profil']))
        );
        const follows = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Follows', 'New follows', 'Followers', 'Pengikut baru']))
        );
        const linkClicks = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Link clicks', 'Clicks (all)', 'Clicks', 'Klik tautan']))
        );
        const adSpend = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Amount spent (IDR)', 'Amount spent', 'Ad spend', 'Spend', 'Cost']))
        );
        const ctrRaw = parsePercentVal(pickColValue(row, ['CTR (link click-through rate)', 'CTR (all)', 'CTR']));
        const ctrPct =
          ctrRaw > 0
            ? ctrRaw
            : impressions > 0 && linkClicks > 0
              ? Number(((linkClicks / impressions) * 100).toFixed(2))
              : 0;
        const cpcRaw = Math.round(
          parseFlexibleNumber(pickColValue(row, ['CPC (cost per link click)', 'CPC (all)', 'CPC']))
        );
        const cpc = cpcRaw > 0 ? cpcRaw : linkClicks > 0 && adSpend > 0 ? Math.round(adSpend / linkClicks) : 0;
        const results = Math.round(parseFlexibleNumber(pickColValue(row, ['Results', 'Hasil'])));

        if (reach === 0 && impressions === 0 && likes === 0 && adSpend === 0 && linkClicks === 0) {
          return;
        }

        if (isPaid) paidCount++;
        else organicCount++;

        records.push({
          id: `meta-imp-${Date.now()}-${sIdx}-${rIdx}`,
          source: isPaid ? 'paid' : 'organic',
          dateISO,
          platform: inferMetaPlatform(rawPlatform, rawType),
          contentType: inferMetaContentType(rawType, isPaid),
          name,
          adSetName: adSetName || undefined,
          reach: reach || Math.round(impressions * 0.78),
          impressions: impressions || Math.round(reach * 1.2),
          likes,
          comments,
          shares,
          saves,
          profileVisits,
          follows,
          linkClicks,
          ctrPct,
          cpc,
          adSpend,
          results,
        });
      });
    });

    setProgress(95);
    const detectedLabel =
      organicCount > 0 && paidCount > 0
        ? `Meta Business Suite (${organicCount}) + Meta Ads Manager (${paidCount})`
        : paidCount > 0
          ? `Meta Ads Manager (${paidCount} baris)`
          : `Meta Business Suite Organic (${organicCount} baris)`;

    return { records, organicCount, paidCount, detectedLabel };
  });
}

export async function parseTikTokExportFile(
  file: File,
  periodKey: string
): Promise<{
  records: TikTokRecord[];
  organicCount: number;
  paidCount: number;
  detectedLabel: string;
}> {
  return globalLoading.track('Memetakan Export TikTok...', async (setProgress) => {
    setProgress(22);
    const sheets = await readWorkbookSheetMatrices(file);
    setProgress(58);

    const records: TikTokRecord[] = [];
    let organicCount = 0;
    let paidCount = 0;

    sheets.forEach((sh, sIdx) => {
      const headerBlob = sh.headers.map(normalizeHeader).join(' | ');
      const sheetLooksPaid =
        headerBlob.includes('campaign name') ||
        headerBlob.includes('ad group') ||
        headerBlob.includes('6 second video views') ||
        headerBlob.includes('click destination');

      sh.rows.forEach((row, rIdx) => {
        const campaignName = String(
          pickColValue(row, ['Campaign name', 'Nama kampanye', 'Campaign'])
        ).trim();
        const adGroupName = String(
          pickColValue(row, ['Ad group name', 'Ad group', 'Nama ad group'])
        ).trim();
        const videoTitle = String(
          pickColValue(row, ['Video title', 'Title', 'Caption', 'Description', 'Judul video', 'Video link'])
        ).trim();

        const adSpend = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Cost', 'Spend', 'Amount spent', 'Ad Spend', 'Biaya']))
        );
        const isPaid = sheetLooksPaid || Boolean(campaignName && !videoTitle) || adSpend > 0;
        const title = isPaid
          ? campaignName || videoTitle || `TikTok Campaign #${rIdx + 1}`
          : videoTitle || `Video TikTok #${rIdx + 1}`;

        if (/^(total|grand total|jumlah|summary)$/i.test(title.trim())) return;

        const dateISO = parseFlexibleDateISO(
          pickColValue(row, ['Post time', 'Create time', 'Date', 'Day', 'Tanggal']),
          periodKey
        );

        const videoViews = Math.round(
          parseFlexibleNumber(
            pickColValue(row, ['Total views', 'Video Views', 'Video views', 'Views', 'Impression', 'Impressions'])
          )
        );
        const sixSecViews = Math.round(
          parseFlexibleNumber(pickColValue(row, ['6-Second Video Views', '6 second video views', 'Video views at 6s']))
        );
        const reachRaw = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Reach', 'Reached audience', 'Unique viewers']))
        );
        const likes = Math.round(parseFlexibleNumber(pickColValue(row, ['Total likes', 'Likes', 'Suka'])));
        const comments = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Total comments', 'Comments', 'Komentar']))
        );
        const shares = Math.round(parseFlexibleNumber(pickColValue(row, ['Total shares', 'Shares', 'Bagikan'])));
        const saves = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Saves', 'Favorites', 'Total saves', 'Simpan']))
        );
        const avgWatchTimeSec = parseDurationSeconds(
          pickColValue(row, ['Average watch time', 'Avg. watch time', 'Avg watch time'])
        );
        const fullVideoWatchedPct = parsePercentVal(
          pickColValue(row, ['Watched full video (%)', 'Watched full video', 'Full video watched rate', 'Full video'])
        );
        const newFollowers = Math.round(
          parseFlexibleNumber(pickColValue(row, ['New followers', 'Followers', 'Follows', 'Pengikut baru']))
        );
        const clicks = Math.round(
          parseFlexibleNumber(pickColValue(row, ['Click (Destination)', 'Clicks (Destination)', 'Clicks', 'Klik']))
        );
        const ctrRaw = parsePercentVal(pickColValue(row, ['CTR (destination)', 'CTR']));
        const ctrPct =
          ctrRaw > 0
            ? ctrRaw
            : videoViews > 0 && clicks > 0
              ? Number(((clicks / videoViews) * 100).toFixed(2))
              : 0;
        const cpcRaw = Math.round(parseFlexibleNumber(pickColValue(row, ['CPC (destination)', 'CPC'])));
        const cpc = cpcRaw > 0 ? cpcRaw : clicks > 0 && adSpend > 0 ? Math.round(adSpend / clicks) : 0;

        if (videoViews === 0 && reachRaw === 0 && likes === 0 && adSpend === 0) return;

        if (isPaid) paidCount++;
        else organicCount++;

        records.push({
          id: `tt-imp-${Date.now()}-${sIdx}-${rIdx}`,
          source: isPaid ? 'paid' : 'organic',
          dateISO,
          title,
          adGroupName: adGroupName || undefined,
          videoViews: videoViews || reachRaw,
          sixSecViews,
          reach: reachRaw || Math.round(videoViews * 0.84),
          likes,
          comments,
          shares,
          saves,
          avgWatchTimeSec,
          fullVideoWatchedPct,
          newFollowers,
          clicks,
          ctrPct,
          cpc,
          adSpend,
        });
      });
    });

    setProgress(95);
    const detectedLabel =
      organicCount > 0 && paidCount > 0
        ? `TikTok Studio (${organicCount}) + TikTok Ads Manager (${paidCount})`
        : paidCount > 0
          ? `TikTok Ads Manager (${paidCount} baris)`
          : `TikTok Studio Organic (${organicCount} baris)`;

    return { records, organicCount, paidCount, detectedLabel };
  });
}

export interface ParsedGoogleExportResult {
  searchAds: GoogleSearchAdRecord[];
  mapsOutlets: GoogleMapsOutletRecord[];
  distributedPeriods: Array<{
    periodKey: string;
    mapsOutlets: GoogleMapsOutletRecord[];
    gmbSourceMeta: GmbImportSourceMeta;
  }>;
  isGmbBulkExport: boolean;
  sourcePeriodDays: number;
  detectedLabel: string;
}

export async function parseGoogleExportFile(
  file: File,
  periodKey: string,
  options?: { gmbDurationDays?: number }
): Promise<ParsedGoogleExportResult> {
  const gmbDurationDays = Math.max(1, Math.round(options?.gmbDurationDays ?? 90));

  return globalLoading.track('Memetakan Export Google (Search & GMB/Maps)...', async (setProgress) => {
    setProgress(22);
    const sheets = await readWorkbookSheetMatrices(file);
    setProgress(55);

    const searchAds: GoogleSearchAdRecord[] = [];
    const mapsOutlets: GoogleMapsOutletRecord[] = [];
    const distributedPeriods: ParsedGoogleExportResult['distributedPeriods'] = [];
    let isGmbBulkExport = false;

    sheets.forEach((sh, sIdx) => {
      const headerBlob = sh.headers.map(normalizeHeader).join(' | ');
      const isIndonesianOrEnglishGmbBulk =
        headerBlob.includes('google penelusuran') ||
        headerBlob.includes('google maps seluler') ||
        headerBlob.includes('google maps desktop') ||
        headerBlob.includes('kode toko') ||
        headerBlob.includes('nama bisnis') ||
        headerBlob.includes('panggilan telepon') ||
        headerBlob.includes('klik pada situs web') ||
        (headerBlob.includes('store code') && headerBlob.includes('business name'));

      const looksLikeMaps =
        isIndonesianOrEnglishGmbBulk ||
        headerBlob.includes('direction') ||
        headerBlob.includes('permintaan rute') ||
        headerBlob.includes('rute') ||
        headerBlob.includes('views on maps') ||
        headerBlob.includes('maps views') ||
        headerBlob.includes('call clicks') ||
        headerBlob.includes('store') ||
        headerBlob.includes('location') ||
        headerBlob.includes('outlet') ||
        headerBlob.includes('toko');

      if (isIndonesianOrEnglishGmbBulk) {
        isGmbBulkExport = true;
      }

      const rawGmbRows: Array<{
        outletName: string;
        storeCode: string;
        businessName: string;
        address: string;
        dateRaw: unknown;
        searchMobileViews: number;
        searchDesktopViews: number;
        mapsMobileViews: number;
        mapsDesktopViews: number;
        searchViews: number;
        mapsViews: number;
        directionRequests: number;
        callClicks: number;
        websiteClicks: number;
        messages: number;
        bookings: number;
        foodOrders: number;
        foodMenuClicks: number;
        hotelBookings: number;
        rating: number;
        reviews: number;
      }> = [];

      sh.rows.forEach((row, rIdx) => {
        if (looksLikeMaps) {
          const storeCode = String(
            pickColValue(row, ['Kode toko', 'Store code', 'Store ID'])
          ).trim();
          const businessName = String(
            pickColValue(row, ['Nama bisnis', 'Business name', 'Nama usaha'])
          ).trim();
          const address = String(
            pickColValue(row, ['Alamat', 'Address', 'Lokasi'])
          ).trim();
          const label = String(pickColValue(row, ['Label', 'Labels'])).trim();
          const genericOutlet = String(
            pickColValue(row, [
              'Store/Location',
              'Store',
              'Location',
              'Toko',
              'Outlet',
              'Nama Outlet',
              'Nama Toko',
            ])
          ).trim();

          // Skip Google's Row 2 Indonesian/English metric description sub-header row
          const rawSearchMobVal = pickColValue(row, [
            'Google Penelusuran - Seluler',
            'Google Penelusuran Seluler',
            'Google Search - Mobile',
            'Search mobile',
          ]);
          const rawMapsMobVal = pickColValue(row, [
            'Google Maps - Seluler',
            'Google Maps Seluler',
            'Google Maps - Mobile',
            'Maps mobile',
          ]);
          const rawDescProbe = `${String(rawSearchMobVal ?? '')} ${String(rawMapsMobVal ?? '')}`.toLowerCase();
          if (
            rawDescProbe.includes('jumlah orang') ||
            rawDescProbe.includes('jumlah interaksi') ||
            rawDescProbe.includes('profil bisnis') ||
            rawDescProbe.includes('number of people')
          ) {
            return;
          }

          const hasIdentity = Boolean(storeCode || businessName || address || genericOutlet);
          if (!hasIdentity) return;

          const probeTitle = (storeCode || genericOutlet || businessName).trim();
          if (/^(total|grand total|jumlah|rata-rata|summary)$/i.test(probeTitle)) return;

          const outletName = resolveGmbOutletName({
            storeCode: storeCode || genericOutlet,
            address,
            businessName,
            label,
          });

          const searchMobileViews = Math.round(parseFlexibleNumber(rawSearchMobVal));
          const searchDesktopViews = Math.round(
            parseFlexibleNumber(
              pickColValue(row, [
                'Google Penelusuran - Desktop',
                'Google Penelusuran Desktop',
                'Google Search - Desktop',
                'Search desktop',
              ])
            )
          );
          const mapsMobileViews = Math.round(parseFlexibleNumber(rawMapsMobVal));
          const mapsDesktopViews = Math.round(
            parseFlexibleNumber(
              pickColValue(row, [
                'Google Maps - Desktop',
                'Google Maps Desktop',
                'Maps desktop',
              ])
            )
          );

          const hasDeviceSplit =
            searchMobileViews > 0 ||
            searchDesktopViews > 0 ||
            mapsMobileViews > 0 ||
            mapsDesktopViews > 0 ||
            isIndonesianOrEnglishGmbBulk;

          const mapsViews = hasDeviceSplit
            ? mapsMobileViews + mapsDesktopViews
            : Math.round(
                parseFlexibleNumber(
                  pickColValue(row, ['Views on Maps', 'Maps views', 'Google Maps views', 'Profile views'])
                )
              );
          const searchViews = hasDeviceSplit
            ? searchMobileViews + searchDesktopViews
            : Math.round(
                parseFlexibleNumber(
                  pickColValue(row, ['Views on Search', 'Search views', 'Google Search views'])
                )
              );
          const directionRequests = Math.round(
            parseFlexibleNumber(
              pickColValue(row, ['Rute', 'Permintaan rute', 'Direction requests', 'Directions', 'Get directions'])
            )
          );
          const callClicks = Math.round(
            parseFlexibleNumber(
              pickColValue(row, ['Panggilan telepon', 'Call clicks', 'Calls', 'Klik telepon', 'Phone calls'])
            )
          );
          const websiteClicks = Math.round(
            parseFlexibleNumber(
              pickColValue(row, ['Klik pada situs web', 'Klik situs web', 'Website clicks', 'Website', 'Klik website'])
            )
          );
          const messages = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Pesan', 'Messages', 'Chat']))
          );
          const bookings = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Reservasi', 'Bookings']))
          );
          const foodOrders = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Pemesanan makanan', 'Food orders']))
          );
          const foodMenuClicks = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Klik menu makanan', 'Food menu clicks']))
          );
          const hotelBookings = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Pemesanan hotel', 'Hotel bookings']))
          );
          const rating = Number(
            parseFlexibleNumber(pickColValue(row, ['Rating', 'Average rating', 'Avg rating'])).toFixed(1)
          );
          const reviews = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Reviews', 'Total reviews', 'Ulasan', 'Review count']))
          );

          if (
            mapsViews === 0 &&
            searchViews === 0 &&
            directionRequests === 0 &&
            callClicks === 0 &&
            websiteClicks === 0 &&
            messages === 0
          ) {
            return;
          }

          rawGmbRows.push({
            outletName,
            storeCode,
            businessName,
            address,
            dateRaw: pickColValue(row, ['Date', 'Day', 'Month', 'Tanggal', 'Period']),
            searchMobileViews,
            searchDesktopViews,
            mapsMobileViews,
            mapsDesktopViews,
            searchViews,
            mapsViews,
            directionRequests,
            callClicks,
            websiteClicks,
            messages,
            bookings,
            foodOrders,
            foodMenuClicks,
            hotelBookings,
            rating: rating > 0 ? Math.min(5, rating) : 0,
            reviews,
          });
        } else {
          const campaign = String(
            pickColValue(row, ['Campaign', 'Campaign name', 'Nama kampanye', 'Ad group'])
          ).trim();
          if (!campaign || /^(total|grand total|jumlah|summary)$/i.test(campaign)) return;

          const keywordGroup = String(
            pickColValue(row, ['Keyword group', 'Ad group', 'Keyword', 'Search keyword', 'Query'])
          ).trim();
          const dateISO = parseFlexibleDateISO(
            pickColValue(row, ['Day/Date', 'Day', 'Date', 'Tanggal']),
            periodKey
          );
          const impressions = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Impressions', 'Impr.', 'Tayangan']))
          );
          const clicks = Math.round(parseFlexibleNumber(pickColValue(row, ['Clicks', 'Klik'])));
          const ctrRaw = parsePercentVal(pickColValue(row, ['CTR']));
          const ctrPct =
            ctrRaw > 0
              ? ctrRaw
              : impressions > 0 && clicks > 0
                ? Number(((clicks / impressions) * 100).toFixed(2))
                : 0;
          const adSpend = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Cost', 'Cost (IDR)', 'Ad Spend', 'Spend', 'Biaya']))
          );
          const avgCpcRaw = Math.round(
            parseFlexibleNumber(pickColValue(row, ['Avg. CPC', 'Avg CPC', 'CPC']))
          );
          const avgCpc = avgCpcRaw > 0 ? avgCpcRaw : clicks > 0 && adSpend > 0 ? Math.round(adSpend / clicks) : 0;
          const searchImprSharePct = parsePercentVal(
            pickColValue(row, ['Search impr. share', 'Search Impr. share', 'Impr. share'])
          );

          if (impressions === 0 && clicks === 0 && adSpend === 0) return;

          searchAds.push({
            id: `gads-imp-${Date.now()}-${sIdx}-${rIdx}`,
            dateISO,
            campaign,
            keywordGroup: keywordGroup || '-',
            impressions,
            clicks,
            ctrPct,
            avgCpc,
            adSpend,
            searchImprSharePct,
          });
        }
      });

      // Convert parsed GMB / Maps rows into Monthly Report periods
      if (rawGmbRows.length > 0) {
        const hasExplicitRowDates = rawGmbRows.some((r) => String(r.dateRaw ?? '').trim().length > 0);
        const shouldAutoSplitMonths = isIndonesianOrEnglishGmbBulk && !hasExplicitRowDates && gmbDurationDays >= 60;
        const monthCount = shouldAutoSplitMonths ? Math.max(2, Math.round(gmbDurationDays / 30)) : 1;

        // Build target monthly keys ending in the selected periodKey (e.g. 90d -> [M-2, M-1, M])
        const targetPeriodKeys: string[] = [];
        for (let offset = -(monthCount - 1); offset <= 0; offset++) {
          targetPeriodKeys.push(shiftPeriodKey(periodKey, offset));
        }

        const sourceMeta: GmbImportSourceMeta = {
          sourceType: shouldAutoSplitMonths
            ? 'gmb-90d'
            : isIndonesianOrEnglishGmbBulk
              ? 'gmb-30d'
              : 'maps-generic',
          sourcePeriodDays: shouldAutoSplitMonths ? gmbDurationDays : 30,
          distributedPeriodKeys: targetPeriodKeys,
          fileName: file.name,
          importedAtISO: new Date().toISOString(),
        };

        const perMonthRecords: GoogleMapsOutletRecord[][] = targetPeriodKeys.map(() => []);

        rawGmbRows.forEach((raw, idx) => {
          const sMobSplit = splitIntExact(raw.searchMobileViews, monthCount);
          const sDeskSplit = splitIntExact(raw.searchDesktopViews, monthCount);
          const mMobSplit = splitIntExact(raw.mapsMobileViews, monthCount);
          const mDeskSplit = splitIntExact(raw.mapsDesktopViews, monthCount);
          const sTotalSplit =
            raw.searchMobileViews > 0 || raw.searchDesktopViews > 0
              ? sMobSplit.map((v, i) => v + sDeskSplit[i])
              : splitIntExact(raw.searchViews, monthCount);
          const mTotalSplit =
            raw.mapsMobileViews > 0 || raw.mapsDesktopViews > 0
              ? mMobSplit.map((v, i) => v + mDeskSplit[i])
              : splitIntExact(raw.mapsViews, monthCount);
          const dirSplit = splitIntExact(raw.directionRequests, monthCount);
          const callSplit = splitIntExact(raw.callClicks, monthCount);
          const webSplit = splitIntExact(raw.websiteClicks, monthCount);
          const msgSplit = splitIntExact(raw.messages, monthCount);
          const bookSplit = splitIntExact(raw.bookings, monthCount);
          const foodOrdSplit = splitIntExact(raw.foodOrders, monthCount);
          const foodMenuSplit = splitIntExact(raw.foodMenuClicks, monthCount);
          const hotelSplit = splitIntExact(raw.hotelBookings, monthCount);

          const rawPeriodTotal = shouldAutoSplitMonths
            ? {
                searchMobileViews: raw.searchMobileViews,
                searchDesktopViews: raw.searchDesktopViews,
                mapsMobileViews: raw.mapsMobileViews,
                mapsDesktopViews: raw.mapsDesktopViews,
                mapsViews: raw.mapsViews,
                searchViews: raw.searchViews,
                directionRequests: raw.directionRequests,
                callClicks: raw.callClicks,
                websiteClicks: raw.websiteClicks,
                messages: raw.messages,
                bookings: raw.bookings,
                foodOrders: raw.foodOrders,
                foodMenuClicks: raw.foodMenuClicks,
                hotelBookings: raw.hotelBookings,
              }
            : undefined;

          targetPeriodKeys.forEach((pKey, mIdx) => {
            const dateISO = hasExplicitRowDates
              ? parseFlexibleDateISO(raw.dateRaw, pKey)
              : `${pKey}-${pad2(getDaysInPeriod(pKey))}`;

            perMonthRecords[mIdx].push({
              id: `gmb-${pKey}-${raw.outletName}-${sIdx}-${idx}`,
              dateISO,
              outletName: raw.outletName,
              storeCode: raw.storeCode || undefined,
              businessName: raw.businessName || undefined,
              address: raw.address || undefined,
              searchMobileViews: sMobSplit[mIdx],
              searchDesktopViews: sDeskSplit[mIdx],
              mapsMobileViews: mMobSplit[mIdx],
              mapsDesktopViews: mDeskSplit[mIdx],
              searchViews: sTotalSplit[mIdx],
              mapsViews: mTotalSplit[mIdx],
              directionRequests: dirSplit[mIdx],
              callClicks: callSplit[mIdx],
              websiteClicks: webSplit[mIdx],
              messages: msgSplit[mIdx],
              bookings: bookSplit[mIdx],
              foodOrders: foodOrdSplit[mIdx],
              foodMenuClicks: foodMenuSplit[mIdx],
              hotelBookings: hotelSplit[mIdx],
              rating: raw.rating,
              reviews: raw.reviews,
              sourcePeriodDays: shouldAutoSplitMonths ? gmbDurationDays : 30,
              rawPeriodTotal,
            });
          });
        });

        targetPeriodKeys.forEach((pKey, mIdx) => {
          distributedPeriods.push({
            periodKey: pKey,
            mapsOutlets: perMonthRecords[mIdx],
            gmbSourceMeta: sourceMeta,
          });
        });

        // Active period's monthly records
        const activeRecords = perMonthRecords[perMonthRecords.length - 1] ?? [];
        mapsOutlets.push(...activeRecords);
      }
    });

    setProgress(95);
    const detectedLabel =
      distributedPeriods.length > 1
        ? `GMB 90 Hari (${mapsOutlets.length} Toko → otomatis dibagi ke ${distributedPeriods.length} Report Bulanan: ${distributedPeriods.map((p) => p.periodKey).join(', ')})`
        : searchAds.length > 0 && mapsOutlets.length > 0
          ? `Google Ads (${searchAds.length}) + Google Business Profile / Maps (${mapsOutlets.length} toko)`
          : mapsOutlets.length > 0
            ? `Google Business Profile / GMB (${mapsOutlets.length} toko)`
            : `Google Ads Search Campaigns (${searchAds.length} baris)`;

    return {
      searchAds,
      mapsOutlets,
      distributedPeriods,
      isGmbBulkExport,
      sourcePeriodDays: distributedPeriods.length > 1 ? gmbDurationDays : 30,
      detectedLabel,
    };
  });
}
