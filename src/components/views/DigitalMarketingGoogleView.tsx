import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpDown,
  Calendar,
  ChevronDown,
  Download,
  Eye,
  Filter,
  Globe,
  Info,
  MapPin,
  MousePointerClick,
  Navigation,
  PhoneCall,
  Save,
  Search,
  Trash2,
  Upload,
  Wallet,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  CrmComparisonMetricRow,
  CrmGrowthCell,
  CrmKpiDeltaStrip,
  CrmPeriodComparisonTable,
} from '../common/CrmPeriodComparisonTable';
import {
  calcCrmGrowthPct,
  resolveCrmComparisonPeriods,
} from '../../utils/crmComparisonHelper';
import { globalLoading } from '../../utils/globalLoading';
import {
  MONTHS_ID,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
} from '../../utils/promoMerchEngine';
import {
  GooglePeriodData,
  GoogleSearchAdRecord,
  STANDARD_MAPS_OUTLETS,
  buildDefaultGooglePeriodData,
  deleteGooglePeriodData,
  formatCompactNum,
  formatIntId,
  formatPctId,
  formatRpId,
  listGoogleStoredPeriods,
  loadGooglePeriodData,
  parseGoogleExportFile,
  purgeAllGoogleSeedData,
  saveGoogleMultiPeriodBatch,
  saveGooglePeriodData,
} from '../../utils/digitalMarketingEngine';
import {
  DualAxisTrendChart,
  DualTrendPoint,
  HorizontalRankBarChart,
  RankBarItem,
} from '../charts/DigitalMarketingCharts';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';

const YEAR_OPTIONS = [2024, 2025, 2026, 2027];
const PAGE_SIZE_OPTIONS = [10, 25, 50];

type SubTab = 'all' | 'maps' | 'search';
type MapsMetricMode = 'directionRequests' | 'totalViews' | 'mapsViews' | 'searchViews' | 'actions';
type GmbDisplayMode = 'monthly' | 'raw90d';
type SearchSortKey = 'campaign' | 'impressions' | 'clicks' | 'ctrPct' | 'avgCpc' | 'adSpend';
type MapsSortKey =
  | 'outletName'
  | 'searchViews'
  | 'mapsViews'
  | 'totalViews'
  | 'directionRequests'
  | 'callClicks'
  | 'websiteClicks';

interface AggregatedMapsOutletRow {
  outletName: string;
  address: string;
  searchMobileViews: number;
  searchDesktopViews: number;
  searchViews: number;
  mapsMobileViews: number;
  mapsDesktopViews: number;
  mapsViews: number;
  totalViews: number;
  directionRequests: number;
  callClicks: number;
  websiteClicks: number;
  otherInteractions: number;
  rating: number;
  reviews: number;
}

function getDefaultYearMonth(): { year: number; month: number } {
  const now = new Date();
  const y = now.getFullYear();
  return {
    year: YEAR_OPTIONS.includes(y) ? y : 2026,
    month: now.getMonth() + 1,
  };
}

export const DigitalMarketingGoogleView: React.FC = () => {
  const { pushToast } = useRetailStore();
  const defaults = useMemo(() => getDefaultYearMonth(), []);
  const [selectedYear, setSelectedYear] = useState<number>(defaults.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(defaults.month);
  const [subTab, setSubTab] = useState<SubTab>('all');

  // Standardized ExcelFilterPopover multi-select state for Toko
  const [selectedTokos, setSelectedTokos] = useState<string[]>([]);
  const [tokoPopoverOpen, setTokoPopoverOpen] = useState<boolean>(false);
  const [searchQuery, setSearchQuery] = useState<string>('');

  // GMB 90-day import & display mode
  const [importDurationDays, setImportDurationDays] = useState<90 | 30>(90);
  const [gmbDisplayMode, setGmbDisplayMode] = useState<GmbDisplayMode>('monthly');
  const [gmbTableViewMode, setGmbTableViewMode] = useState<'compare' | 'detail'>('compare');
  const [mapsChartMetric, setMapsChartMetric] = useState<MapsMetricMode>('directionRequests');
  const [storedPeriods, setStoredPeriods] = useState<
    Array<{ periodKey: string; mapsCount: number; searchCount: number; sourcePeriodDays?: number }>
  >([]);

  // Search Ads table sort & pagination
  const [searchSortKey, setSearchSortKey] = useState<SearchSortKey>('clicks');
  const [searchSortDir, setSearchSortDir] = useState<'asc' | 'desc'>('desc');
  const [searchPage, setSearchPage] = useState<number>(1);
  const [searchPageSize, setSearchPageSize] = useState<number>(10);

  // Maps/GMB table sort & pagination
  const [mapsSortKey, setMapsSortKey] = useState<MapsSortKey>('directionRequests');
  const [mapsSortDir, setMapsSortDir] = useState<'asc' | 'desc'>('desc');
  const [mapsPage, setMapsPage] = useState<number>(1);
  const [mapsPageSize, setMapsPageSize] = useState<number>(10);

  const [confirmClear, setConfirmClear] = useState<boolean>(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const tokoBtnRef = useRef<HTMLButtonElement | null>(null);

  const periodKey = useMemo(
    () => formatPeriodKey(selectedYear, selectedMonth),
    [selectedYear, selectedMonth]
  );

  const comparisonPeriods = useMemo(
    () => resolveCrmComparisonPeriods(selectedYear, selectedMonth),
    [selectedYear, selectedMonth]
  );

  const [periodData, setPeriodData] = useState<GooglePeriodData>(() =>
    buildDefaultGooglePeriodData(periodKey)
  );
  const [comparePeriodsData, setComparePeriodsData] = useState<{
    ly: GooglePeriodData;
    m2: GooglePeriodData;
    m1: GooglePeriodData;
  }>(() => ({
    ly: buildDefaultGooglePeriodData(comparisonPeriods.lyKey),
    m2: buildDefaultGooglePeriodData(comparisonPeriods.m2Key),
    m1: buildDefaultGooglePeriodData(comparisonPeriods.m1Key),
  }));

  const refreshStoredPeriods = useCallback(async () => {
    const list = await listGoogleStoredPeriods();
    setStoredPeriods(list);
  }, []);

  const loadPeriod = useCallback(
    async (targetKey: string) => {
      const [yStr, mStr] = targetKey.split('-');
      const cp = resolveCrmComparisonPeriods(Number(yStr) || selectedYear, Number(mStr) || selectedMonth);
      const result = await globalLoading.track('Memuat Data Google (GMB & Search)...', async (setProgress) => {
        setProgress(20);
        await purgeAllGoogleSeedData();
        setProgress(45);
        const [curr, m1, m2, ly] = await Promise.all([
          loadGooglePeriodData(targetKey),
          loadGooglePeriodData(cp.m1Key),
          loadGooglePeriodData(cp.m2Key),
          loadGooglePeriodData(cp.lyKey),
        ]);
        setProgress(95);
        return { curr, m1, m2, ly };
      });
      setPeriodData(result.curr);
      setComparePeriodsData({ ly: result.ly, m2: result.m2, m1: result.m1 });
      setGmbDisplayMode('monthly');
      setSearchPage(1);
      setMapsPage(1);
      setConfirmClear(false);
      await refreshStoredPeriods();
    },
    [refreshStoredPeriods, selectedYear, selectedMonth]
  );

  useEffect(() => {
    void loadPeriod(periodKey);
  }, [periodKey, loadPeriod]);

  // Whether current period has raw 90-day GMB backup totals
  const hasRaw90DayTotals = useMemo(
    () => periodData.mapsOutlets.some((r) => Boolean(r.rawPeriodTotal)),
    [periodData.mapsOutlets]
  );

  const isViewingRaw90d = gmbDisplayMode === 'raw90d' && hasRaw90DayTotals;

  // Distinct Toko list for ExcelFilterPopover
  const tokoFilterOptions: ExcelFilterOption[] = useMemo(() => {
    const set = new Set<string>(STANDARD_MAPS_OUTLETS);
    for (const r of periodData.mapsOutlets) {
      if (r.outletName) set.add(r.outletName);
    }
    return Array.from(set).map((t) => ({ value: t, label: t }));
  }, [periodData.mapsOutlets]);

  // Filtered Search Ads
  const filteredSearchAds = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return periodData.searchAds.filter((r) => {
      if (selectedTokos.length > 0) {
        const hayToko = `${r.campaign} ${r.keywordGroup}`.toUpperCase();
        const mentionsAnyStore = STANDARD_MAPS_OUTLETS.some((s) => hayToko.includes(s));
        if (mentionsAnyStore && !selectedTokos.some((t) => hayToko.includes(t))) return false;
      }
      if (q) {
        const hay = `${r.campaign} ${r.keywordGroup} ${r.dateISO}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [periodData.searchAds, selectedTokos, searchQuery]);

  // Filtered Maps / GMB raw records
  const filteredMapsRaw = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return periodData.mapsOutlets.filter((r) => {
      if (selectedTokos.length > 0 && !selectedTokos.includes(r.outletName)) return false;
      if (q) {
        const hay = `${r.outletName} ${r.address || ''} ${r.businessName || ''} ${r.storeCode || ''} ${r.dateISO}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [periodData.mapsOutlets, selectedTokos, searchQuery]);

  // Aggregated GMB / Maps per Toko (supports Monthly auto-split OR raw 90-day inspection)
  const aggregatedMapsByToko: AggregatedMapsOutletRow[] = useMemo(() => {
    const map = new Map<
      string,
      AggregatedMapsOutletRow & { ratingSum: number; ratingCount: number }
    >();

    for (const r of filteredMapsRaw) {
      const src = isViewingRaw90d && r.rawPeriodTotal ? r.rawPeriodTotal : null;
      const searchMob = src ? src.searchMobileViews : r.searchMobileViews ?? 0;
      const searchDesk = src ? src.searchDesktopViews : r.searchDesktopViews ?? 0;
      const searchTotal = src ? src.searchViews : r.searchViews;
      const mapsMob = src ? src.mapsMobileViews : r.mapsMobileViews ?? 0;
      const mapsDesk = src ? src.mapsDesktopViews : r.mapsDesktopViews ?? 0;
      const mapsTotal = src ? src.mapsViews : r.mapsViews;
      const dirs = src ? src.directionRequests : r.directionRequests;
      const calls = src ? src.callClicks : r.callClicks;
      const web = src ? src.websiteClicks : r.websiteClicks;
      const others = src
        ? src.messages + src.bookings + src.foodOrders + src.foodMenuClicks + src.hotelBookings
        : (r.messages ?? 0) +
          (r.bookings ?? 0) +
          (r.foodOrders ?? 0) +
          (r.foodMenuClicks ?? 0) +
          (r.hotelBookings ?? 0);

      const cur = map.get(r.outletName) ?? {
        outletName: r.outletName,
        address: r.address || '',
        searchMobileViews: 0,
        searchDesktopViews: 0,
        searchViews: 0,
        mapsMobileViews: 0,
        mapsDesktopViews: 0,
        mapsViews: 0,
        totalViews: 0,
        directionRequests: 0,
        callClicks: 0,
        websiteClicks: 0,
        otherInteractions: 0,
        rating: 0,
        reviews: 0,
        ratingSum: 0,
        ratingCount: 0,
      };
      if (!cur.address && r.address) cur.address = r.address;
      cur.searchMobileViews += searchMob;
      cur.searchDesktopViews += searchDesk;
      cur.searchViews += searchTotal;
      cur.mapsMobileViews += mapsMob;
      cur.mapsDesktopViews += mapsDesk;
      cur.mapsViews += mapsTotal;
      cur.totalViews += searchTotal + mapsTotal;
      cur.directionRequests += dirs;
      cur.callClicks += calls;
      cur.websiteClicks += web;
      cur.otherInteractions += others;
      if (r.rating > 0) {
        cur.ratingSum += r.rating;
        cur.ratingCount += 1;
      }
      if (r.reviews > cur.reviews) {
        cur.reviews = r.reviews;
      }
      map.set(r.outletName, cur);
    }

    return Array.from(map.values()).map((v) => ({
      outletName: v.outletName,
      address: v.address,
      searchMobileViews: v.searchMobileViews,
      searchDesktopViews: v.searchDesktopViews,
      searchViews: v.searchViews,
      mapsMobileViews: v.mapsMobileViews,
      mapsDesktopViews: v.mapsDesktopViews,
      mapsViews: v.mapsViews,
      totalViews: v.totalViews,
      directionRequests: v.directionRequests,
      callClicks: v.callClicks,
      websiteClicks: v.websiteClicks,
      otherInteractions: v.otherInteractions,
      rating: v.ratingCount > 0 ? Number((v.ratingSum / v.ratingCount).toFixed(1)) : 0,
      reviews: v.reviews,
    }));
  }, [filteredMapsRaw, isViewingRaw90d]);

  // Helper to aggregate any comparison period's Google data with active Toko & Search filters
  const summarizeGooglePeriod = useCallback(
    (pdata: GooglePeriodData) => {
      const q = searchQuery.trim().toLowerCase();
      const byToko = new Map<
        string,
        {
          searchMobileViews: number;
          searchDesktopViews: number;
          searchViews: number;
          mapsMobileViews: number;
          mapsDesktopViews: number;
          mapsViews: number;
          totalViews: number;
          directionRequests: number;
          callClicks: number;
          websiteClicks: number;
          otherInteractions: number;
        }
      >();
      let gmbSearchMobile = 0;
      let gmbSearchDesktop = 0;
      let gmbSearchViews = 0;
      let gmbMapsMobile = 0;
      let gmbMapsDesktop = 0;
      let gmbMapsViews = 0;
      let directionRequests = 0;
      let callClicks = 0;
      let websiteClicks = 0;
      let otherInteractions = 0;

      for (const r of pdata.mapsOutlets) {
        if (selectedTokos.length > 0 && !selectedTokos.includes(r.outletName)) continue;
        if (q) {
          const hay = `${r.outletName} ${r.address || ''} ${r.businessName || ''} ${r.storeCode || ''} ${r.dateISO}`.toLowerCase();
          if (!hay.includes(q)) continue;
        }
        const sMob = r.searchMobileViews ?? 0;
        const sDesk = r.searchDesktopViews ?? 0;
        const sTot = r.searchViews || 0;
        const mMob = r.mapsMobileViews ?? 0;
        const mDesk = r.mapsDesktopViews ?? 0;
        const mTot = r.mapsViews || 0;
        const dirs = r.directionRequests || 0;
        const calls = r.callClicks || 0;
        const web = r.websiteClicks || 0;
        const oth =
          (r.messages ?? 0) +
          (r.bookings ?? 0) +
          (r.foodOrders ?? 0) +
          (r.foodMenuClicks ?? 0) +
          (r.hotelBookings ?? 0);

        const cur = byToko.get(r.outletName) ?? {
          searchMobileViews: 0,
          searchDesktopViews: 0,
          searchViews: 0,
          mapsMobileViews: 0,
          mapsDesktopViews: 0,
          mapsViews: 0,
          totalViews: 0,
          directionRequests: 0,
          callClicks: 0,
          websiteClicks: 0,
          otherInteractions: 0,
        };
        cur.searchMobileViews += sMob;
        cur.searchDesktopViews += sDesk;
        cur.searchViews += sTot;
        cur.mapsMobileViews += mMob;
        cur.mapsDesktopViews += mDesk;
        cur.mapsViews += mTot;
        cur.totalViews += sTot + mTot;
        cur.directionRequests += dirs;
        cur.callClicks += calls;
        cur.websiteClicks += web;
        cur.otherInteractions += oth;
        byToko.set(r.outletName, cur);

        gmbSearchMobile += sMob;
        gmbSearchDesktop += sDesk;
        gmbSearchViews += sTot;
        gmbMapsMobile += mMob;
        gmbMapsDesktop += mDesk;
        gmbMapsViews += mTot;
        directionRequests += dirs;
        callClicks += calls;
        websiteClicks += web;
        otherInteractions += oth;
      }

      const byCampaign = new Map<
        string,
        { impressions: number; clicks: number; adSpend: number; ctrPct: number; avgCpc: number }
      >();
      let searchImpr = 0;
      let searchClicks = 0;
      let adSpend = 0;
      for (const r of pdata.searchAds) {
        if (selectedTokos.length > 0) {
          const hayToko = `${r.campaign} ${r.keywordGroup}`.toUpperCase();
          const mentionsAnyStore = STANDARD_MAPS_OUTLETS.some((s) => hayToko.includes(s));
          if (mentionsAnyStore && !selectedTokos.some((t) => hayToko.includes(t))) continue;
        }
        if (q) {
          const hay = `${r.campaign} ${r.keywordGroup} ${r.dateISO}`.toLowerCase();
          if (!hay.includes(q)) continue;
        }
        searchImpr += r.impressions;
        searchClicks += r.clicks;
        adSpend += r.adSpend;
        const cKey = `${r.campaign}||${r.keywordGroup}`.toLowerCase();
        const cCur = byCampaign.get(cKey) ?? {
          impressions: 0,
          clicks: 0,
          adSpend: 0,
          ctrPct: 0,
          avgCpc: 0,
        };
        cCur.impressions += r.impressions;
        cCur.clicks += r.clicks;
        cCur.adSpend += r.adSpend;
        cCur.ctrPct = cCur.impressions > 0 ? (cCur.clicks / cCur.impressions) * 100 : 0;
        cCur.avgCpc = cCur.clicks > 0 ? Math.round(cCur.adSpend / cCur.clicks) : 0;
        byCampaign.set(cKey, cCur);
      }

      return {
        byToko,
        byCampaign,
        totals: {
          gmbSearchMobile,
          gmbSearchDesktop,
          gmbSearchViews,
          gmbMapsMobile,
          gmbMapsDesktop,
          gmbMapsViews,
          totalGmbViews: gmbSearchViews + gmbMapsViews,
          directionRequests,
          callClicks,
          websiteClicks,
          otherInteractions,
          searchImpr,
          searchClicks,
          adSpend,
          ctrPct: searchImpr > 0 ? (searchClicks / searchImpr) * 100 : 0,
          avgCpc: searchClicks > 0 && adSpend > 0 ? Math.round(adSpend / searchClicks) : 0,
        },
      };
    },
    [selectedTokos, searchQuery]
  );

  const compLySummary = useMemo(
    () => summarizeGooglePeriod(comparePeriodsData.ly),
    [summarizeGooglePeriod, comparePeriodsData.ly]
  );
  const compM2Summary = useMemo(
    () => summarizeGooglePeriod(comparePeriodsData.m2),
    [summarizeGooglePeriod, comparePeriodsData.m2]
  );
  const compM1Summary = useMemo(
    () => summarizeGooglePeriod(comparePeriodsData.m1),
    [summarizeGooglePeriod, comparePeriodsData.m1]
  );

  // Grand Totals for GMB & Search Ads
  const kpis = useMemo(() => {
    let searchClicks = 0;
    let searchImpr = 0;
    let adSpend = 0;

    for (const r of filteredSearchAds) {
      searchClicks += r.clicks;
      searchImpr += r.impressions;
      adSpend += r.adSpend;
    }

    let gmbSearchMobile = 0;
    let gmbSearchDesktop = 0;
    let gmbSearchViews = 0;
    let gmbMapsMobile = 0;
    let gmbMapsDesktop = 0;
    let gmbMapsViews = 0;
    let directionRequests = 0;
    let callClicks = 0;
    let websiteClicks = 0;
    let otherInteractions = 0;

    for (const r of aggregatedMapsByToko) {
      gmbSearchMobile += r.searchMobileViews;
      gmbSearchDesktop += r.searchDesktopViews;
      gmbSearchViews += r.searchViews;
      gmbMapsMobile += r.mapsMobileViews;
      gmbMapsDesktop += r.mapsDesktopViews;
      gmbMapsViews += r.mapsViews;
      directionRequests += r.directionRequests;
      callClicks += r.callClicks;
      websiteClicks += r.websiteClicks;
      otherInteractions += r.otherInteractions;
    }

    const ctrPct = searchImpr > 0 ? (searchClicks / searchImpr) * 100 : 0;
    const avgCpc = searchClicks > 0 && adSpend > 0 ? Math.round(adSpend / searchClicks) : 0;

    return {
      searchClicks,
      searchImpr,
      ctrPct,
      avgCpc,
      adSpend,
      gmbSearchMobile,
      gmbSearchDesktop,
      gmbSearchViews,
      gmbMapsMobile,
      gmbMapsDesktop,
      gmbMapsViews,
      totalGmbViews: gmbSearchViews + gmbMapsViews,
      directionRequests,
      callClicks,
      websiteClicks,
      otherInteractions,
    };
  }, [filteredSearchAds, aggregatedMapsByToko]);

  // Chart 1: Comparison per Toko (Google Penelusuran vs Google Maps Views, OR Search Clicks vs Rute when Search Ads exist)
  const chart1Data: {
    title: string;
    subtitle: string;
    primaryLabel: string;
    secondaryLabel: string;
    points: DualTrendPoint[];
  } = useMemo(() => {
    if (filteredSearchAds.length > 0) {
      const map = new Map<string, { clicks: number; directions: number }>();
      for (const r of filteredSearchAds) {
        const k = r.dateISO.slice(0, 10);
        const cur = map.get(k) ?? { clicks: 0, directions: 0 };
        cur.clicks += r.clicks;
        map.set(k, cur);
      }
      for (const r of filteredMapsRaw) {
        const k = r.dateISO.slice(0, 10);
        const cur = map.get(k) ?? { clicks: 0, directions: 0 };
        cur.directions += r.directionRequests;
        map.set(k, cur);
      }
      return {
        title: 'Tren Search Clicks vs. Permintaan Rute Maps',
        subtitle: 'Hubungan trafik pencarian Google Ads terhadap permintaan arah ke Toko di Google Maps',
        primaryLabel: 'Search Clicks',
        secondaryLabel: 'Permintaan Rute Maps',
        points: Array.from(map.entries())
          .sort(([a], [b]) => a.localeCompare(b))
          .map(([dateISO, v]) => ({
            label: `${dateISO.slice(8, 10)}/${dateISO.slice(5, 7)}`,
            primary: v.clicks,
            secondary: v.directions,
          })),
      };
    }

    // GMB-only mode: compare Google Penelusuran vs Google Maps Views across the 6 stores
    const sorted = [...aggregatedMapsByToko].sort((a, b) => b.totalViews - a.totalViews);
    return {
      title: `Perbandingan Views Google Penelusuran vs. Google Maps (${isViewingRaw90d ? '90 Hari' : 'Bulanan'})`,
      subtitle: 'Distribusi jangkauan pencarian (Seluler + Desktop) dan tampilan lokasi Maps di setiap toko',
      primaryLabel: 'Google Penelusuran',
      secondaryLabel: 'Google Maps',
      points: sorted.map((row) => ({
        label: row.outletName,
        primary: row.searchViews,
        secondary: row.mapsViews,
      })),
    };
  }, [filteredSearchAds, filteredMapsRaw, aggregatedMapsByToko, isViewingRaw90d]);

  // Chart 2: Ranking Per Toko
  const tokoComparisonItems: RankBarItem[] = useMemo(() => {
    const list = [...aggregatedMapsByToko];
    const getVal = (row: AggregatedMapsOutletRow) => {
      if (mapsChartMetric === 'totalViews') return row.totalViews;
      if (mapsChartMetric === 'mapsViews') return row.mapsViews;
      if (mapsChartMetric === 'searchViews') return row.searchViews;
      if (mapsChartMetric === 'actions') return row.callClicks + row.websiteClicks;
      return row.directionRequests;
    };

    return list
      .sort((a, b) => getVal(b) - getVal(a))
      .map((row) => {
        const val = getVal(row);
        const valueText =
          mapsChartMetric === 'totalViews' ||
          mapsChartMetric === 'mapsViews' ||
          mapsChartMetric === 'searchViews'
            ? `${formatIntId(val)} Views`
            : mapsChartMetric === 'actions'
              ? `${formatIntId(val)} Klik`
              : `${formatIntId(val)} Rute`;
        const subText =
          mapsChartMetric === 'directionRequests'
            ? `Total Views ${formatCompactNum(row.totalViews)} · Telp ${formatIntId(row.callClicks)} · Web ${formatIntId(row.websiteClicks)}`
            : `Rute ${formatIntId(row.directionRequests)} · Telp ${formatIntId(row.callClicks)} · Web ${formatIntId(row.websiteClicks)}`;
        return {
          label: row.outletName,
          value: val,
          valueText,
          subText,
        };
      });
  }, [aggregatedMapsByToko, mapsChartMetric]);

  // Sorted & Paginated Search Ads
  const sortedSearchAds = useMemo(() => {
    const arr = [...filteredSearchAds];
    const dir = searchSortDir === 'asc' ? 1 : -1;
    arr.sort((a, b) => {
      if (searchSortKey === 'campaign') return a.campaign.localeCompare(b.campaign) * dir;
      return ((a[searchSortKey] as number) - (b[searchSortKey] as number)) * dir;
    });
    return arr;
  }, [filteredSearchAds, searchSortKey, searchSortDir]);

  const searchTotalPages = Math.max(1, Math.ceil(sortedSearchAds.length / searchPageSize));
  const safeSearchPage = Math.min(searchPage, searchTotalPages);
  const paginatedSearchAds = useMemo(() => {
    const start = (safeSearchPage - 1) * searchPageSize;
    return sortedSearchAds.slice(start, start + searchPageSize);
  }, [sortedSearchAds, safeSearchPage, searchPageSize]);

  // Sorted & Paginated GMB / Maps per Toko
  const sortedMapsRows = useMemo(() => {
    const arr = [...aggregatedMapsByToko];
    const dir = mapsSortDir === 'asc' ? 1 : -1;
    arr.sort((a, b) => {
      if (mapsSortKey === 'outletName') return a.outletName.localeCompare(b.outletName) * dir;
      return ((a[mapsSortKey] as number) - (b[mapsSortKey] as number)) * dir;
    });
    return arr;
  }, [aggregatedMapsByToko, mapsSortKey, mapsSortDir]);

  const mapsTotalPages = Math.max(1, Math.ceil(sortedMapsRows.length / mapsPageSize));
  const safeMapsPage = Math.min(mapsPage, mapsTotalPages);
  const paginatedMapsRows = useMemo(() => {
    const start = (safeMapsPage - 1) * mapsPageSize;
    return sortedMapsRows.slice(start, start + mapsPageSize);
  }, [sortedMapsRows, safeMapsPage, mapsPageSize]);

  const toggleSearchSort = (key: SearchSortKey) => {
    if (searchSortKey === key) setSearchSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSearchSortKey(key);
      setSearchSortDir('desc');
    }
    setSearchPage(1);
  };

  const toggleMapsSort = (key: MapsSortKey) => {
    if (mapsSortKey === key) setMapsSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setMapsSortKey(key);
      setMapsSortDir('desc');
    }
    setMapsPage(1);
  };

  // Import Handler (supports 90-day GMB bulk export -> auto 3-month Monthly Report, 30-day GMB, and Google Search Ads)
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const parsed = await parseGoogleExportFile(file, periodKey, {
        gmbDurationDays: importDurationDays,
      });
      if (parsed.searchAds.length === 0 && parsed.mapsOutlets.length === 0) {
        pushToast('Tidak ditemukan baris Google Business Profile (GMB) atau Google Ads yang valid.', 'warning');
        return;
      }

      if (parsed.distributedPeriods.length > 0) {
        const batches = parsed.distributedPeriods.map((dp) => ({
          periodKey: dp.periodKey,
          mapsOutlets: dp.mapsOutlets,
          gmbSourceMeta: dp.gmbSourceMeta,
          replaceMaps: true,
          searchAds: dp.periodKey === periodKey && parsed.searchAds.length > 0 ? parsed.searchAds : undefined,
        }));
        await saveGoogleMultiPeriodBatch(batches);
      } else {
        const nextData: GooglePeriodData = {
          periodKey,
          savedAtISO: new Date().toISOString(),
          isSeedData: false,
          clearedByUser: false,
          searchAds:
            parsed.searchAds.length > 0
              ? [...parsed.searchAds, ...periodData.searchAds]
              : periodData.searchAds,
          mapsOutlets:
            parsed.mapsOutlets.length > 0 ? parsed.mapsOutlets : periodData.mapsOutlets,
        };
        await saveGooglePeriodData(nextData);
      }

      const reloaded = await loadGooglePeriodData(periodKey);
      setPeriodData(reloaded);
      setGmbDisplayMode('monthly');
      setSearchPage(1);
      setMapsPage(1);
      await refreshStoredPeriods();
      pushToast(`Berhasil import ${parsed.detectedLabel}`, 'success');
    } catch (err) {
      pushToast(
        err instanceof Error
          ? `Gagal import file GMB/Google: ${err.message}`
          : 'Gagal membaca file GMB/Google.',
        'warning'
      );
    }
  };

  const handleSave = async () => {
    const nextData: GooglePeriodData = {
      ...periodData,
      isSeedData: false,
      savedAtISO: new Date().toISOString(),
    };
    await saveGooglePeriodData(nextData);
    setPeriodData(nextData);
    await refreshStoredPeriods();
    pushToast(`Data Google (GMB & Search) periode ${formatPeriodLabel(periodKey)} berhasil disimpan.`, 'success');
  };

  const handleDeletePeriod = async () => {
    const cleared = await deleteGooglePeriodData(periodKey);
    setPeriodData(cleared);
    setConfirmClear(false);
    setSearchPage(1);
    setMapsPage(1);
    await refreshStoredPeriods();
    pushToast(`Data Google periode ${formatPeriodLabel(periodKey)} telah dihapus bersih.`, 'info');
  };

  const handleJumpToPeriod = (targetKey: string) => {
    const [yStr, mStr] = targetKey.split('-');
    const y = Number(yStr);
    const m = Number(mStr);
    if (y >= 2020 && m >= 1 && m <= 12) {
      setSelectedYear(y);
      setSelectedMonth(m);
    }
  };

  const handleExportExcel = async () => {
    const modeLabel = isViewingRaw90d ? '90_Hari' : 'Bulanan';
    const mapsRows = sortedMapsRows.map((r) => ({
      Toko: r.outletName,
      Alamat: r.address || '-',
      'Google Penelusuran - Seluler': r.searchMobileViews,
      'Google Penelusuran - Desktop': r.searchDesktopViews,
      'Total Penelusuran': r.searchViews,
      'Google Maps - Seluler': r.mapsMobileViews,
      'Google Maps - Desktop': r.mapsDesktopViews,
      'Total Maps Views': r.mapsViews,
      'Total Views GMB': r.totalViews,
      'Permintaan Rute': r.directionRequests,
      'Panggilan Telepon': r.callClicks,
      'Klik Situs Web': r.websiteClicks,
      'Pesan & Interaksi Lain': r.otherInteractions,
    }));

    const sheets: Array<{ name: string; rows: Record<string, string | number>[] }> = [
      { name: `GMB per Toko (${modeLabel})`, rows: mapsRows },
    ];

    if (sortedSearchAds.length > 0) {
      sheets.push({
        name: 'Google Search Ads',
        rows: sortedSearchAds.map((r) => ({
          Tanggal: r.dateISO,
          'Nama Kampanye': r.campaign,
          'Keyword Group': r.keywordGroup,
          Impressions: r.impressions,
          Clicks: r.clicks,
          'CTR (%)': r.ctrPct,
          'Avg. CPC (Rp)': r.avgCpc,
          'Ad Spend (Rp)': r.adSpend,
          'Search Impr. Share (%)': r.searchImprSharePct,
        })),
      });
    }

    await exportWorkbookXLSX(`Report_GMB_Google_${periodKey}_${modeLabel}.xlsx`, sheets);
    pushToast(`Laporan GMB/Google ${formatPeriodLabel(periodKey)} berhasil diexport ke Excel.`, 'success');
  };

  const showSearchTable = (subTab === 'all' || subTab === 'search') && sortedSearchAds.length > 0;
  const showMapsTable = subTab === 'all' || subTab === 'maps';
  const isEmptyAll = periodData.searchAds.length === 0 && periodData.mapsOutlets.length === 0;

  const tokoPillLabel =
    selectedTokos.length === 0
      ? 'Toko: Semua'
      : selectedTokos.length === 1
        ? `Toko: ${selectedTokos[0]}`
        : `Toko (${selectedTokos.length})`;

  return (
    <div className="space-y-5">
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        onChange={handleFileImport}
        className="hidden"
      />

      {/* Clean Single-Row Header & Action Toolbar */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-[#5C4E0E] dark:text-white whitespace-nowrap">
          Digital Marketing — Google
        </h1>

        <div className="flex flex-wrap items-center justify-end gap-2">
          {/* Periode (Bulan, Tahun) */}
          <div className="inline-flex items-center h-9 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 overflow-hidden divide-x divide-[#E8E2CC] dark:divide-slate-700">
            <select
              aria-label="Pilih Bulan"
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(Number(e.target.value))}
              className="h-full px-3 bg-transparent text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 focus:outline-none cursor-pointer [&>option]:text-slate-900"
            >
              {MONTHS_ID.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
            <select
              aria-label="Pilih Tahun"
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
              className="h-full px-2.5 bg-transparent text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 focus:outline-none cursor-pointer [&>option]:text-slate-900"
            >
              {YEAR_OPTIONS.map((y) => (
                <option key={y} value={y}>
                  {y}
                </option>
              ))}
            </select>
          </div>

          {/* Simpan */}
          <button
            type="button"
            disabled={isEmptyAll}
            onClick={() => void handleSave()}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 disabled:opacity-50 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Save className="w-3.5 h-3.5" />
            <span>Simpan</span>
          </button>

          {/* Import */}
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            title={`Import file CSV/Excel GMB (${importDurationDays === 90 ? 'Mode 90 Hari → otomatis dibagi 3 bulan' : 'Mode 30 Hari → 1 bulan'})`}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors cursor-pointer shadow-xs"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Import</span>
          </button>

          {/* Ekspor */}
          <button
            type="button"
            disabled={isEmptyAll}
            onClick={() => void handleExportExcel()}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 disabled:opacity-50 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Ekspor</span>
          </button>

          <TableRefreshButton className="h-9" />

          {!isEmptyAll &&
            (!confirmClear ? (
              <button
                type="button"
                onClick={() => setConfirmClear(true)}
                title="Hapus Data Periode Ini"
                aria-label="Hapus Data Periode Ini"
                className="inline-flex items-center justify-center w-9 h-9 rounded-xl bg-white dark:bg-slate-900 border border-rose-200 dark:border-rose-900/60 hover:bg-rose-50 dark:hover:bg-rose-950/40 text-rose-600 dark:text-rose-400 transition-colors cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            ) : (
              <div className="inline-flex items-center gap-1.5 h-9 px-2.5 rounded-xl bg-rose-50 dark:bg-rose-950/60 border border-rose-300 dark:border-rose-800 text-xs">
                <span className="font-semibold text-rose-700 dark:text-rose-300">Hapus?</span>
                <button
                  type="button"
                  onClick={() => void handleDeletePeriod()}
                  className="px-2 py-0.5 rounded-md bg-rose-600 text-white font-semibold cursor-pointer"
                >
                  Ya
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmClear(false)}
                  className="px-2 py-0.5 rounded-md bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 font-semibold cursor-pointer"
                >
                  Batal
                </button>
              </div>
            ))}
        </div>
      </div>

      {/* Stored Monthly Periods Quick-Jump Strip + 90-Day Source Banner */}
      {(storedPeriods.length > 0 || hasRaw90DayTotals) && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-2.5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            <span className="inline-flex items-center gap-1.5 font-semibold text-[#5C4E0E] dark:text-slate-200 mr-1">
              <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400" />
              <span>Bulan Tersimpan:</span>
            </span>
            {storedPeriods.map((sp) => {
              const active = sp.periodKey === periodKey;
              return (
                <button
                  key={sp.periodKey}
                  type="button"
                  onClick={() => handleJumpToPeriod(sp.periodKey)}
                  className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                    active
                      ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                      : 'bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EDE4C7] dark:hover:bg-slate-700'
                  }`}
                >
                  {formatPeriodLabel(sp.periodKey)} ({sp.mapsCount})
                </button>
              );
            })}
          </div>

          {hasRaw90DayTotals && (
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1 text-[11px] text-[#7A6A22] dark:text-slate-400">
                <Info className="w-3.5 h-3.5 text-[#F9A602]" />
                <span>Tampilan:</span>
              </span>
              <div className="inline-flex rounded-xl bg-[#FDF9EC] dark:bg-slate-800 p-0.5 border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold">
                <button
                  type="button"
                  onClick={() => setGmbDisplayMode('monthly')}
                  className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                    gmbDisplayMode === 'monthly'
                      ? 'bg-[#F9A602] text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300'
                  }`}
                >
                  Bulanan (÷3)
                </button>
                <button
                  type="button"
                  onClick={() => setGmbDisplayMode('raw90d')}
                  className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                    gmbDisplayMode === 'raw90d'
                      ? 'bg-[#F9A602] text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300'
                  }`}
                >
                  Total 90 Hari
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Compact Sub-tabs, GMB Import Mode & Search Bar */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-3 py-2 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="inline-flex rounded-xl bg-[#FDF9EC] dark:bg-slate-800/80 p-0.5 border border-[#E8E2CC] dark:border-slate-700">
            {(
              [
                { id: 'all', label: 'Semua' },
                { id: 'maps', label: 'Google Business Profile (GMB)' },
                { id: 'search', label: 'Google Search Ads' },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setSubTab(tab.id)}
                className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                  subTab === tab.id
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          <div className="inline-flex items-center gap-1.5 text-[11px]">
            <span className="text-slate-500 dark:text-slate-400 font-medium">Format File GMB:</span>
            <div className="inline-flex rounded-xl bg-[#FDF9EC] dark:bg-slate-800/80 p-0.5 border border-[#E8E2CC] dark:border-slate-700 font-semibold">
              <button
                type="button"
                onClick={() => setImportDurationDays(90)}
                className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                  importDurationDays === 90
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                    : 'text-[#7A6A22] dark:text-slate-300'
                }`}
                title="File GMB 90 Hari otomatis dibagi rata ke 3 report bulanan"
              >
                90 Hari (÷3 Bln)
              </button>
              <button
                type="button"
                onClick={() => setImportDurationDays(30)}
                className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                  importDurationDays === 30
                    ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                    : 'text-[#7A6A22] dark:text-slate-300'
                }`}
                title="File GMB 30 Hari langsung disimpan sebagai 1 bulan penuh"
              >
                30 Hari (1 Bln)
              </button>
            </div>
          </div>
        </div>

        <div className="relative w-full lg:w-64">
          <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => {
              setSearchQuery(e.target.value);
              setSearchPage(1);
              setMapsPage(1);
            }}
            placeholder="Cari toko, alamat, atau kampanye..."
            className="w-full h-8 pl-8 pr-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-indigo-500/40"
          />
        </div>
      </div>

      {/* 6 Primary KPI Cards — Real GMB Metrics + MoM & LY Growth */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Google Penelusuran</span>
            <Search className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.gmbSearchViews)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            Seluler {formatIntId(kpis.gmbSearchMobile)} · Desk {formatIntId(kpis.gmbSearchDesktop)}
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.gmbSearchViews}
            m1={compM1Summary.totals.gmbSearchViews}
            ly={compLySummary.totals.gmbSearchViews}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Google Maps Views</span>
            <MapPin className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.gmbMapsViews)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            Seluler {formatIntId(kpis.gmbMapsMobile)} · Desk {formatIntId(kpis.gmbMapsDesktop)}
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.gmbMapsViews}
            m1={compM1Summary.totals.gmbMapsViews}
            ly={compLySummary.totals.gmbMapsViews}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Views GMB</span>
            <Eye className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.totalGmbViews)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {isViewingRaw90d ? 'Akumulasi 90 Hari' : `Report Bulanan (${formatPeriodLabel(periodKey)})`}
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.totalGmbViews}
            m1={compM1Summary.totals.totalGmbViews}
            ly={compLySummary.totals.totalGmbViews}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        {/* Highlighted KPI: Permintaan Rute */}
        <div className="bg-[#FAF5E4] dark:bg-indigo-950/35 rounded-2xl border border-[#DDD5B8] dark:border-indigo-500/35 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-indigo-300">
            <span>Permintaan Rute</span>
            <Navigation className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.directionRequests)}
          </div>
          <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-300">
            Indikator kunjungan 6 toko
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.directionRequests}
            m1={compM1Summary.totals.directionRequests}
            ly={compLySummary.totals.directionRequests}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Panggilan Telepon</span>
            <PhoneCall className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.callClicks)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            Interaksi tombol telepon
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.callClicks}
            m1={compM1Summary.totals.callClicks}
            ly={compLySummary.totals.callClicks}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Klik Situs Web</span>
            <Globe className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.websiteClicks)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            Pesan/Lainnya: {formatIntId(kpis.otherInteractions)}
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.websiteClicks}
            m1={compM1Summary.totals.websiteClicks}
            ly={compLySummary.totals.websiteClicks}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>
      </div>

      {/* Optional Google Search Ads Summary Strip (only shown if Search Ads were imported) */}
      {kpis.searchClicks > 0 && (
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between">
            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                Google Ads — Search Clicks
              </div>
              <div className="text-lg font-bold font-mono-num text-slate-900 dark:text-white mt-0.5">
                {formatIntId(kpis.searchClicks)}
              </div>
            </div>
            <MousePointerClick className="w-5 h-5 text-[#7A6A22] dark:text-indigo-400" />
          </div>
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between">
            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                Impressions &amp; CTR
              </div>
              <div className="text-lg font-bold font-mono-num text-slate-900 dark:text-white mt-0.5">
                {formatCompactNum(kpis.searchImpr)} · CTR {formatPctId(kpis.ctrPct, 2)}
              </div>
            </div>
            <Eye className="w-5 h-5 text-[#7A6A22] dark:text-indigo-400" />
          </div>
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 flex items-center justify-between">
            <div>
              <div className="text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                Ad Spend &amp; Avg. CPC
              </div>
              <div className="text-lg font-bold font-mono-num text-slate-900 dark:text-white mt-0.5">
                {formatRpId(kpis.adSpend)} (CPC {formatRpId(kpis.avgCpc)})
              </div>
            </div>
            <Wallet className="w-5 h-5 text-[#7A6A22] dark:text-indigo-400" />
          </div>
        </div>
      )}

      {/* Clean Empty State — ZERO Sample Data */}
      {isEmptyAll && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-10 text-center space-y-3">
          <div className="w-12 h-12 mx-auto rounded-2xl bg-[#FAF5E4] dark:bg-slate-800 flex items-center justify-center text-[#7A6A22] dark:text-indigo-400">
            <MapPin className="w-6 h-6" />
          </div>
          <p className="text-sm font-bold text-[#5C4E0E] dark:text-slate-100">
            Belum ada data Google Business Profile (GMB) untuk periode {formatPeriodLabel(periodKey)}.
          </p>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 max-w-xl mx-auto leading-relaxed">
            Seluruh data contoh/simulasi telah dibersihkan agar tidak terjadi kontraksi data. Silakan import file{' '}
            <strong>CSV/Excel export asli Google Business Profile (GMB)</strong> 6 toko (periode 90 hari atau 30 hari) —
            sistem otomatis mengenali 6 toko (Ngagel, Malang, Nyamplungan, Gresik, Sidoarjo, Gayungsari) dan menyusun{' '}
            <strong>Report Bulanan</strong> secara otomatis.
          </p>
          <div className="flex flex-wrap items-center justify-center gap-2 pt-2">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold cursor-pointer shadow-xs"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>Import File GMB (.csv / .xlsx)</span>
            </button>
          </div>
        </div>
      )}

      {/* 2 Charts */}
      {!isEmptyAll && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
          <div className="lg:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                {chart1Data.title}
              </h2>
              <p className="text-xs text-[#7A6A22] dark:text-slate-400">{chart1Data.subtitle}</p>
            </div>
            <DualAxisTrendChart
              data={chart1Data.points}
              primaryLabel={chart1Data.primaryLabel}
              secondaryLabel={chart1Data.secondaryLabel}
              primaryColor="#7A6A22"
              secondaryColor="#F9A602"
            />
          </div>

          <div className="lg:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3.5">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div>
                <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  Performa GMB per Toko
                </h2>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400">
                  Perbandingan {aggregatedMapsByToko.length} Toko fisik ({isViewingRaw90d ? '90 Hari' : 'Bulanan'})
                </p>
              </div>
              <div className="inline-flex rounded-lg bg-[#FDF9EC] dark:bg-slate-800 p-0.5 border border-[#E8E2CC] dark:border-slate-700 text-[10.5px] font-semibold">
                {(
                  [
                    { id: 'directionRequests', label: 'Rute' },
                    { id: 'totalViews', label: 'Total Views' },
                    { id: 'mapsViews', label: 'Maps' },
                    { id: 'searchViews', label: 'Search' },
                    { id: 'actions', label: 'Telp/Web' },
                  ] as const
                ).map((m) => (
                  <button
                    key={m.id}
                    type="button"
                    onClick={() => setMapsChartMetric(m.id)}
                    className={`px-2 py-1 rounded-md transition-colors cursor-pointer ${
                      mapsChartMetric === m.id
                        ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                        : 'text-[#7A6A22] dark:text-slate-300'
                    }`}
                  >
                    {m.label}
                  </button>
                ))}
              </div>
            </div>
            <HorizontalRankBarChart items={tokoComparisonItems} />
          </div>
        </div>
      )}

      {/* Ringkasan Pertumbuhan 3 Bulan & LY — Google (GMB & Search Ads) */}
      {!isEmptyAll && (() => {
        const googleSummaryRows: CrmComparisonMetricRow[] = [
          {
            id: 'gmb-search',
            label: 'Google Penelusuran (Total Search)',
            subLabel: 'Seluler + Desktop',
            format: 'int',
            ly: compLySummary.totals.gmbSearchViews,
            m2: compM2Summary.totals.gmbSearchViews,
            m1: compM1Summary.totals.gmbSearchViews,
            curr: kpis.gmbSearchViews,
          },
          {
            id: 'gmb-maps',
            label: 'Google Maps Views (Total Maps)',
            subLabel: 'Seluler + Desktop',
            format: 'int',
            ly: compLySummary.totals.gmbMapsViews,
            m2: compM2Summary.totals.gmbMapsViews,
            m1: compM1Summary.totals.gmbMapsViews,
            curr: kpis.gmbMapsViews,
          },
          {
            id: 'gmb-total-views',
            label: 'Total Views GMB',
            subLabel: 'Search + Maps',
            format: 'int',
            ly: compLySummary.totals.totalGmbViews,
            m2: compM2Summary.totals.totalGmbViews,
            m1: compM1Summary.totals.totalGmbViews,
            curr: kpis.totalGmbViews,
            highlight: true,
          },
          {
            id: 'gmb-rute',
            label: 'Permintaan Rute (Directions)',
            subLabel: 'Indikator kunjungan fisik toko',
            format: 'int',
            ly: compLySummary.totals.directionRequests,
            m2: compM2Summary.totals.directionRequests,
            m1: compM1Summary.totals.directionRequests,
            curr: kpis.directionRequests,
            highlight: true,
          },
          {
            id: 'gmb-telp',
            label: 'Panggilan Telepon',
            format: 'int',
            ly: compLySummary.totals.callClicks,
            m2: compM2Summary.totals.callClicks,
            m1: compM1Summary.totals.callClicks,
            curr: kpis.callClicks,
          },
          {
            id: 'gmb-web',
            label: 'Klik Situs Web',
            format: 'int',
            ly: compLySummary.totals.websiteClicks,
            m2: compM2Summary.totals.websiteClicks,
            m1: compM1Summary.totals.websiteClicks,
            curr: kpis.websiteClicks,
          },
          ...(kpis.searchImpr > 0 ||
          compM1Summary.totals.searchImpr > 0 ||
          compM2Summary.totals.searchImpr > 0 ||
          compLySummary.totals.searchImpr > 0
            ? [
                {
                  id: 'ads-impr',
                  label: 'Google Search Ads — Impressions',
                  format: 'int' as const,
                  ly: compLySummary.totals.searchImpr,
                  m2: compM2Summary.totals.searchImpr,
                  m1: compM1Summary.totals.searchImpr,
                  curr: kpis.searchImpr,
                },
                {
                  id: 'ads-clicks',
                  label: 'Google Search Ads — Clicks',
                  format: 'int' as const,
                  ly: compLySummary.totals.searchClicks,
                  m2: compM2Summary.totals.searchClicks,
                  m1: compM1Summary.totals.searchClicks,
                  curr: kpis.searchClicks,
                },
                {
                  id: 'ads-spend',
                  label: 'Google Search Ads — Ad Spend',
                  format: 'idr' as const,
                  ly: compLySummary.totals.adSpend,
                  m2: compM2Summary.totals.adSpend,
                  m1: compM1Summary.totals.adSpend,
                  curr: kpis.adSpend,
                  inverseColor: true,
                },
              ]
            : []),
        ];
        return (
          <CrmPeriodComparisonTable
            title="Perbandingan Tren 3 Bulan & LY — Google (GMB & Search)"
            periods={comparisonPeriods}
            rows={googleSummaryRows}
            onRefresh={() => loadPeriod(periodKey)}
          />
        );
      })()}

      {/* Table 1: Performa Google Business Profile (GMB) per Toko */}
      {!isEmptyAll && showMapsTable && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/70 dark:bg-slate-900 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Report Google Business Profile (GMB) per Toko —{' '}
                {isViewingRaw90d ? 'Total 90 Hari Asli' : `Bulanan (${formatPeriodLabel(periodKey)})`}
              </h2>
              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                {gmbTableViewMode === 'compare'
                  ? `Pembanding 3 bulan (${comparisonPeriods.m2Label} → ${comparisonPeriods.m1Label} → ${comparisonPeriods.currLabel}) & ${comparisonPeriods.lyLabel} per toko`
                  : 'Breakdown Google Penelusuran (Seluler & Desktop), Google Maps (Seluler & Desktop), Permintaan Rute, Panggilan Telepon & Klik Situs Web'}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex rounded-xl bg-white dark:bg-slate-800 p-0.5 border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold">
                <button
                  type="button"
                  onClick={() => setGmbTableViewMode('compare')}
                  className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                    gmbTableViewMode === 'compare'
                      ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300'
                  }`}
                >
                  Pembanding 3 Bln &amp; LY
                </button>
                <button
                  type="button"
                  onClick={() => setGmbTableViewMode('detail')}
                  className={`px-2.5 py-1 rounded-lg transition-colors cursor-pointer ${
                    gmbTableViewMode === 'detail'
                      ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300'
                  }`}
                >
                  Detail Seluler &amp; Desk
                </button>
              </div>
              <span className="text-xs font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-300">
                {formatIntId(sortedMapsRows.length)} Toko
              </span>
              <TableRefreshButton size="xs" onRefresh={() => loadPeriod(periodKey)} />
            </div>
          </div>

          {/* Mandatory Standardized Excel Filter Bar Above Table Header */}
          <div className="px-4 py-2.5 bg-slate-50 dark:bg-slate-800/70 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
              <Filter className="w-3 h-3 text-[#F9A602]" />
              <span>Filter:</span>
            </span>

            <div className="relative">
              <button
                ref={tokoBtnRef}
                type="button"
                onClick={() => setTokoPopoverOpen((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  selectedTokos.length > 0 || tokoPopoverOpen
                    ? 'border-[#F9A602] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300 font-semibold'
                    : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                }`}
              >
                <span>{tokoPillLabel}</span>
                <ChevronDown
                  className={`w-3.5 h-3.5 opacity-70 transition-transform ${
                    tokoPopoverOpen ? 'rotate-180' : ''
                  }`}
                />
              </button>

              {tokoPopoverOpen && (
                <ExcelFilterPopover
                  options={tokoFilterOptions}
                  selectedValues={selectedTokos}
                  emptyMeansAll
                  ignoreOutsideRef={tokoBtnRef}
                  onApply={(nextValues, isAll) => {
                    setSelectedTokos(isAll ? [] : nextValues);
                    setMapsPage(1);
                    setSearchPage(1);
                    setTokoPopoverOpen(false);
                  }}
                  onCancel={() => setTokoPopoverOpen(false)}
                />
              )}
            </div>

            {selectedTokos.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setSelectedTokos([]);
                  setMapsPage(1);
                  setSearchPage(1);
                }}
                className="inline-flex items-center gap-1 ml-1 text-xs font-semibold text-[#F9A602] dark:text-indigo-400 hover:underline cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
                <span>Reset Filter</span>
              </button>
            )}
          </div>

          <div className="overflow-x-auto">
            {gmbTableViewMode === 'compare' ? (() => {
              const gmbMetricGroups: Array<{
                key: 'searchViews' | 'mapsViews' | 'totalViews' | 'directionRequests' | 'callClicks' | 'websiteClicks';
                label: string;
                totalKey: keyof typeof compLySummary.totals;
              }> = [
                { key: 'searchViews', label: 'Google Penelusuran', totalKey: 'gmbSearchViews' },
                { key: 'mapsViews', label: 'Google Maps Views', totalKey: 'gmbMapsViews' },
                { key: 'totalViews', label: 'Total Views GMB', totalKey: 'totalGmbViews' },
                { key: 'directionRequests', label: 'Permintaan Rute', totalKey: 'directionRequests' },
                { key: 'callClicks', label: 'Panggilan Telepon', totalKey: 'callClicks' },
                { key: 'websiteClicks', label: 'Klik Situs Web', totalKey: 'websiteClicks' },
              ];
              return (
                <table className="w-full text-xs border-separate border-spacing-0">
                  <thead>
                    <tr className="bg-[#DDD5B8]/65 dark:bg-slate-800/95">
                      <th
                        rowSpan={2}
                        onClick={() => toggleMapsSort('outletName')}
                        className="sticky left-0 z-20 bg-[#E7DFC5] dark:bg-slate-800 px-3.5 py-2 text-left text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap select-none cursor-pointer min-w-[170px] shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]"
                      >
                        <span className="inline-flex items-center gap-1">
                          Toko
                          <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'outletName' ? 'opacity-100' : 'opacity-40'}`} />
                        </span>
                      </th>
                      {gmbMetricGroups.map((grp) => (
                        <th
                          key={grp.key}
                          colSpan={6}
                          onClick={() => toggleMapsSort(grp.key)}
                          className="px-2.5 py-1.5 text-center text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap select-none cursor-pointer"
                        >
                          <span className="inline-flex items-center justify-center gap-1">
                            {grp.label}
                            <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === grp.key ? 'opacity-100' : 'opacity-40'}`} />
                          </span>
                        </th>
                      ))}
                    </tr>
                    <tr className="bg-[#EFE8CE] dark:bg-slate-800/80 text-[10.5px]">
                      {gmbMetricGroups.map((grp) => (
                        <React.Fragment key={`${grp.key}-sub`}>
                          <th className="px-2 py-1.5 text-right font-semibold text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#DED5B8]/70 dark:border-slate-700/70 whitespace-nowrap">
                            {comparisonPeriods.lyLabel}
                          </th>
                          <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                            {comparisonPeriods.m2Label}
                          </th>
                          <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                            {comparisonPeriods.m1Label}
                          </th>
                          <th className="px-2 py-1.5 text-right font-bold text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/80 dark:bg-[#F9A602]/10 border-b border-r border-[#DED5B8] dark:border-slate-700/70 whitespace-nowrap">
                            {comparisonPeriods.currLabel}
                          </th>
                          <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                            Grt MoM
                          </th>
                          <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap">
                            Grt LY
                          </th>
                        </React.Fragment>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {paginatedMapsRows.map((row) => {
                      const lyRow = compLySummary.byToko.get(row.outletName);
                      const m2Row = compM2Summary.byToko.get(row.outletName);
                      const m1Row = compM1Summary.byToko.get(row.outletName);
                      return (
                        <tr
                          key={row.outletName}
                          className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FDF9EC] dark:group-hover:bg-slate-800/80 px-3.5 py-2 border-b border-r border-[#E8E2CC] dark:border-slate-700/80 shadow-[2px_0_5px_-2px_rgba(0,0,0,0.06)]">
                            <div className="font-bold text-slate-900 dark:text-white whitespace-nowrap">
                              {row.outletName}
                            </div>
                            {row.address && (
                              <div className="text-[10px] text-slate-500 dark:text-slate-400 truncate max-w-[180px]" title={row.address}>
                                {row.address}
                              </div>
                            )}
                          </td>
                          {gmbMetricGroups.map((grp) => {
                            const lyVal = lyRow ? lyRow[grp.key] : 0;
                            const m2Val = m2Row ? m2Row[grp.key] : 0;
                            const m1Val = m1Row ? m1Row[grp.key] : 0;
                            const currVal = row[grp.key];
                            return (
                              <React.Fragment key={`${row.outletName}-${grp.key}`}>
                                <td className="px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#F0E9D6] dark:border-slate-800/70 whitespace-nowrap">
                                  {formatIntId(lyVal)}
                                </td>
                                <td className="px-2 py-2 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                                  {formatIntId(m2Val)}
                                </td>
                                <td className="px-2 py-2 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                                  {formatIntId(m1Val)}
                                </td>
                                <td className="px-2 py-2 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/40 dark:bg-[#F9A602]/5 border-b border-r border-[#EFE9D4] dark:border-slate-800/70 whitespace-nowrap">
                                  {formatIntId(currVal)}
                                </td>
                                <td className="px-2 py-2 text-right border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                                  <CrmGrowthCell value={calcCrmGrowthPct(currVal, m1Val)} compact />
                                </td>
                                <td className="px-2 py-2 text-right border-b border-r border-[#E8E2CC] dark:border-slate-700/80 whitespace-nowrap">
                                  <CrmGrowthCell value={calcCrmGrowthPct(currVal, lyVal)} compact />
                                </td>
                              </React.Fragment>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                  {sortedMapsRows.length > 0 && (
                    <tfoot>
                      <tr className="bg-[#FAF5E4] dark:bg-slate-800/95 font-bold text-slate-900 dark:text-white">
                        <td className="sticky left-0 z-20 bg-[#FAF5E4] dark:bg-slate-800 px-3.5 py-2.5 border-t-2 border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap shadow-[2px_0_5px_-2px_rgba(0,0,0,0.08)]">
                          GRAND TOTAL ({sortedMapsRows.length} Toko)
                        </td>
                        {gmbMetricGroups.map((grp) => {
                          const lyTot = Number(compLySummary.totals[grp.totalKey] ?? 0);
                          const m2Tot = Number(compM2Summary.totals[grp.totalKey] ?? 0);
                          const m1Tot = Number(compM1Summary.totals[grp.totalKey] ?? 0);
                          const currTot = Number((kpis as Record<string, number>)[grp.totalKey] ?? 0);
                          return (
                            <React.Fragment key={`tot-${grp.key}`}>
                              <td className="px-2 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#7A6A22] dark:text-slate-400 border-t-2 border-r border-[#DED5B8] dark:border-slate-700/70 whitespace-nowrap">
                                {formatIntId(lyTot)}
                              </td>
                              <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#DED5B8]/60 dark:border-slate-700/60 whitespace-nowrap">
                                {formatIntId(m2Tot)}
                              </td>
                              <td className="px-2 py-2.5 text-right font-mono-num tabular-nums border-t-2 border-r border-[#DED5B8]/60 dark:border-slate-700/60 whitespace-nowrap">
                                {formatIntId(m1Tot)}
                              </td>
                              <td className="px-2 py-2.5 text-right font-mono-num tabular-nums text-slate-900 dark:text-[#F9A602] border-t-2 border-r border-[#DED5B8] dark:border-slate-700/70 whitespace-nowrap">
                                {formatIntId(currTot)}
                              </td>
                              <td className="px-2 py-2.5 text-right border-t-2 border-r border-[#DED5B8]/60 dark:border-slate-700/60 whitespace-nowrap">
                                <CrmGrowthCell value={calcCrmGrowthPct(currTot, m1Tot)} compact />
                              </td>
                              <td className="px-2 py-2.5 text-right border-t-2 border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap">
                                <CrmGrowthCell value={calcCrmGrowthPct(currTot, lyTot)} compact />
                              </td>
                            </React.Fragment>
                          );
                        })}
                      </tr>
                    </tfoot>
                  )}
                </table>
              );
            })() : (
            <table className="w-full text-xs border-collapse">
              <thead className="bg-[#DDD5B8]/55 dark:bg-slate-800/80 border-b border-[#E8E2CC] dark:border-slate-800">
                <tr>
                  <th
                    onClick={() => toggleMapsSort('outletName')}
                    className="px-3.5 py-2.5 text-left text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center gap-1">
                      Toko
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'outletName' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Search Seluler
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Search Desk
                  </th>
                  <th
                    onClick={() => toggleMapsSort('searchViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Search
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'searchViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Maps Seluler
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Maps Desk
                  </th>
                  <th
                    onClick={() => toggleMapsSort('mapsViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Maps
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'mapsViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('totalViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Views
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'totalViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('directionRequests')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Rute
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'directionRequests' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('callClicks')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Telepon
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'callClicks' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('websiteClicks')}
                    className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Situs Web
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'websiteClicks' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F0E9D6] dark:divide-slate-800/80">
                {paginatedMapsRows.map((row) => (
                  <tr
                    key={row.outletName}
                    className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors"
                  >
                    <td className="px-3.5 py-2.5 min-w-[180px]">
                      <div className="font-bold text-slate-900 dark:text-white whitespace-nowrap">
                        {row.outletName}
                      </div>
                      {row.address && (
                        <div className="text-[10.5px] text-slate-500 dark:text-slate-400 truncate max-w-[230px]" title={row.address}>
                          {row.address}
                        </div>
                      )}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300">
                      {formatIntId(row.searchMobileViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300">
                      {formatIntId(row.searchDesktopViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-slate-900 dark:text-slate-100">
                      {formatIntId(row.searchViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300">
                      {formatIntId(row.mapsMobileViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300">
                      {formatIntId(row.mapsDesktopViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-slate-900 dark:text-slate-100">
                      {formatIntId(row.mapsViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-white">
                      {formatIntId(row.totalViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-indigo-300">
                      {formatIntId(row.directionRequests)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-900 dark:text-slate-200">
                      {formatIntId(row.callClicks)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-900 dark:text-slate-200">
                      {formatIntId(row.websiteClicks)}
                    </td>
                  </tr>
                ))}
              </tbody>
              {sortedMapsRows.length > 0 && (
                <tfoot>
                  <tr className="bg-[#FAF5E4] dark:bg-slate-800/90 border-t-2 border-[#DDD5B8] dark:border-slate-700 font-bold text-slate-900 dark:text-white">
                    <td className="px-3.5 py-2.5 whitespace-nowrap">
                      GRAND TOTAL ({sortedMapsRows.length} Toko)
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbSearchMobile)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbSearchDesktop)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbSearchViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbMapsMobile)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbMapsDesktop)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.gmbMapsViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.totalGmbViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.directionRequests)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.callClicks)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums">
                      {formatIntId(kpis.websiteClicks)}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
            )}
          </div>

          <div className="px-4 py-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs text-[#7A6A22] dark:text-slate-400">
            <div className="flex items-center gap-2">
              <span>
                Menampilkan{' '}
                <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                  {sortedMapsRows.length === 0 ? 0 : (safeMapsPage - 1) * mapsPageSize + 1}–
                  {Math.min(safeMapsPage * mapsPageSize, sortedMapsRows.length)}
                </strong>{' '}
                dari{' '}
                <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                  {formatIntId(sortedMapsRows.length)}
                </strong>{' '}
                Toko
              </span>
              <select
                aria-label="Baris per halaman Maps"
                value={mapsPageSize}
                onChange={(e) => {
                  setMapsPageSize(Number(e.target.value));
                  setMapsPage(1);
                }}
                className="h-7 px-2 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                {PAGE_SIZE_OPTIONS.map((sz) => (
                  <option key={sz} value={sz}>
                    {sz} baris
                  </option>
                ))}
              </select>
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                disabled={safeMapsPage <= 1}
                onClick={() => setMapsPage((p) => Math.max(1, p - 1))}
                className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
              >
                Prev
              </button>
              <span className="px-2 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                {safeMapsPage} / {mapsTotalPages}
              </span>
              <button
                type="button"
                disabled={safeMapsPage >= mapsTotalPages}
                onClick={() => setMapsPage((p) => Math.min(mapsTotalPages, p + 1))}
                className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
              >
                Next
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Table 2: Google Search Ads (only displayed when real Google Search Ads data is imported) */}
      {!isEmptyAll && showSearchTable && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/70 dark:bg-slate-900 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Tabel Google Search Ads ({formatIntId(sortedSearchAds.length)} baris)
              </h2>
              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                Auto-mapping dari export Google Ads Search Campaigns · Metrik Impressions, Clicks, CTR, CPC &amp; Ad Spend
              </p>
            </div>
            <TableRefreshButton size="xs" onRefresh={() => loadPeriod(periodKey)} />
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs border-separate border-spacing-0">
              <thead>
                <tr className="bg-[#DDD5B8]/65 dark:bg-slate-800/95">
                  <th
                    rowSpan={2}
                    onClick={() => toggleSearchSort('campaign')}
                    className="sticky left-0 z-20 bg-[#E7DFC5] dark:bg-slate-800 px-3.5 py-2 text-left text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap select-none cursor-pointer min-w-[230px]"
                  >
                    <span className="inline-flex items-center gap-1">
                      Nama Kampanye / Keyword Group
                      <ArrowUpDown className={`w-3 h-3 ${searchSortKey === 'campaign' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  {(
                    [
                      { key: 'impressions', label: 'Impressions' },
                      { key: 'clicks', label: 'Clicks' },
                      { key: 'ctrPct', label: 'CTR (%)' },
                      { key: 'avgCpc', label: 'Avg. CPC (Rp)' },
                      { key: 'adSpend', label: 'Ad Spend (Rp)' },
                    ] as const
                  ).map((col) => (
                    <th
                      key={col.key}
                      colSpan={6}
                      onClick={() => toggleSearchSort(col.key)}
                      className="px-2.5 py-1.5 text-center text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-100 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap select-none cursor-pointer"
                    >
                      <span className="inline-flex items-center justify-center gap-1">
                        {col.label}
                        <ArrowUpDown className={`w-3 h-3 ${searchSortKey === col.key ? 'opacity-100' : 'opacity-40'}`} />
                      </span>
                    </th>
                  ))}
                </tr>
                <tr className="bg-[#EFE8CE] dark:bg-slate-800/80 text-[10.5px]">
                  {[0, 1, 2, 3, 4].map((gi) => (
                    <React.Fragment key={`sa-sub-${gi}`}>
                      <th className="px-2 py-1.5 text-right font-semibold text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#DED5B8]/70 dark:border-slate-700/70 whitespace-nowrap">
                        {comparisonPeriods.lyLabel}
                      </th>
                      <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                        {comparisonPeriods.m2Label}
                      </th>
                      <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                        {comparisonPeriods.m1Label}
                      </th>
                      <th className="px-2 py-1.5 text-right font-bold text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/80 dark:bg-[#F9A602]/10 border-b border-r border-[#DED5B8] dark:border-slate-700/70 whitespace-nowrap">
                        {comparisonPeriods.currLabel}
                      </th>
                      <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#DED5B8]/50 dark:border-slate-700/50 whitespace-nowrap">
                        Grt MoM
                      </th>
                      <th className="px-2 py-1.5 text-right font-semibold text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#C9BE98] dark:border-slate-700 whitespace-nowrap">
                        Grt LY
                      </th>
                    </React.Fragment>
                  ))}
                </tr>
              </thead>
              <tbody>
                {paginatedSearchAds.map((r: GoogleSearchAdRecord) => {
                  const cKey = `${r.campaign}||${r.keywordGroup}`.toLowerCase();
                  const lyC = compLySummary.byCampaign.get(cKey);
                  const m2C = compM2Summary.byCampaign.get(cKey);
                  const m1C = compM1Summary.byCampaign.get(cKey);
                  const groups: Array<{
                    k: string;
                    ly: number;
                    m2: number;
                    m1: number;
                    curr: number;
                    fmt: (v: number) => string;
                    inv?: boolean;
                  }> = [
                    { k: 'impr', ly: lyC?.impressions ?? 0, m2: m2C?.impressions ?? 0, m1: m1C?.impressions ?? 0, curr: r.impressions, fmt: formatIntId },
                    { k: 'clk', ly: lyC?.clicks ?? 0, m2: m2C?.clicks ?? 0, m1: m1C?.clicks ?? 0, curr: r.clicks, fmt: formatIntId },
                    { k: 'ctr', ly: lyC?.ctrPct ?? 0, m2: m2C?.ctrPct ?? 0, m1: m1C?.ctrPct ?? 0, curr: r.ctrPct, fmt: (v) => formatPctId(v, 2) },
                    { k: 'cpc', ly: lyC?.avgCpc ?? 0, m2: m2C?.avgCpc ?? 0, m1: m1C?.avgCpc ?? 0, curr: r.avgCpc, fmt: formatRpId, inv: true },
                    { k: 'spd', ly: lyC?.adSpend ?? 0, m2: m2C?.adSpend ?? 0, m1: m1C?.adSpend ?? 0, curr: r.adSpend, fmt: formatRpId, inv: true },
                  ];
                  return (
                    <tr
                      key={r.id}
                      className="group hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FDF9EC] dark:group-hover:bg-slate-800/80 px-3.5 py-2 border-b border-r border-[#E8E2CC] dark:border-slate-700/80 min-w-[230px]">
                        <div className="font-semibold text-slate-900 dark:text-slate-100">
                          {r.campaign}
                        </div>
                        <div className="text-[10.5px] text-slate-500 dark:text-slate-400">
                          {r.keywordGroup} · {r.dateISO}
                        </div>
                      </td>
                      {groups.map((g) => (
                        <React.Fragment key={`${r.id}-${g.k}`}>
                          <td className="px-2 py-2 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#F0E9D6] dark:border-slate-800/70 whitespace-nowrap">
                            {g.fmt(g.ly)}
                          </td>
                          <td className="px-2 py-2 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                            {g.fmt(g.m2)}
                          </td>
                          <td className="px-2 py-2 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                            {g.fmt(g.m1)}
                          </td>
                          <td className="px-2 py-2 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/40 dark:bg-[#F9A602]/5 border-b border-r border-[#EFE9D4] dark:border-slate-800/70 whitespace-nowrap">
                            {g.fmt(g.curr)}
                          </td>
                          <td className="px-2 py-2 text-right border-b border-r border-[#F5F0E0] dark:border-slate-800/50 whitespace-nowrap">
                            <CrmGrowthCell value={calcCrmGrowthPct(g.curr, g.m1)} inverseColor={g.inv} compact />
                          </td>
                          <td className="px-2 py-2 text-right border-b border-r border-[#E8E2CC] dark:border-slate-700/80 whitespace-nowrap">
                            <CrmGrowthCell value={calcCrmGrowthPct(g.curr, g.ly)} inverseColor={g.inv} compact />
                          </td>
                        </React.Fragment>
                      ))}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="px-4 py-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs text-[#7A6A22] dark:text-slate-400">
            <div className="flex items-center gap-2">
              <span>
                Menampilkan{' '}
                <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                  {sortedSearchAds.length === 0 ? 0 : (safeSearchPage - 1) * searchPageSize + 1}–
                  {Math.min(safeSearchPage * searchPageSize, sortedSearchAds.length)}
                </strong>{' '}
                dari{' '}
                <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                  {formatIntId(sortedSearchAds.length)}
                </strong>
              </span>
              <select
                aria-label="Baris per halaman Search Ads"
                value={searchPageSize}
                onChange={(e) => {
                  setSearchPageSize(Number(e.target.value));
                  setSearchPage(1);
                }}
                className="h-7 px-2 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                {PAGE_SIZE_OPTIONS.map((sz) => (
                  <option key={sz} value={sz}>
                    {sz} baris
                  </option>
                ))}
              </select>
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                disabled={safeSearchPage <= 1}
                onClick={() => setSearchPage((p) => Math.max(1, p - 1))}
                className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
              >
                Prev
              </button>
              <span className="px-2 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                {safeSearchPage} / {searchTotalPages}
              </span>
              <button
                type="button"
                disabled={safeSearchPage >= searchTotalPages}
                onClick={() => setSearchPage((p) => Math.min(searchTotalPages, p + 1))}
                className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
              >
                Next
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
