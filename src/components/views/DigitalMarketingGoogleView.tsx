import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpDown,
  Calendar,
  ChevronDown,
  Eye,
  FileDown,
  Filter,
  Globe,
  Loader2,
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
  CrmComparisonPeriods,
  calcCrmGrowthPct,
  resolveCrmComparisonPeriods,
} from '../../utils/crmComparisonHelper';
import { globalLoading } from '../../utils/globalLoading';
import { formatPeriodKey, formatPeriodLabel } from '../../utils/promoMerchEngine';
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
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import { exportVisibleViewToPdf } from '../../utils/visualPdfExport';

const YEAR_OPTIONS = [2024, 2025, 2026, 2027];
const PAGE_SIZE_OPTIONS = [10, 25, 50];
const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

type SubTab = 'all' | 'maps' | 'search';
type MapsMetricMode = 'directionRequests' | 'totalViews' | 'mapsViews' | 'searchViews' | 'actions';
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

function getMonthBoundsISO(year: number, month1Based: number): { startISO: string; endISO: string } {
  const mm = String(month1Based).padStart(2, '0');
  const lastDay = new Date(Date.UTC(year, month1Based, 0)).getUTCDate();
  return {
    startISO: `${year}-${mm}-01`,
    endISO: `${year}-${mm}-${String(lastDay).padStart(2, '0')}`,
  };
}

function enumeratePeriodKeysInRange(startISO: string, endISO: string): string[] {
  const [sISO, eISO] = startISO <= endISO ? [startISO, endISO] : [endISO, startISO];
  const sY = Number(sISO.slice(0, 4));
  const sM = Number(sISO.slice(5, 7));
  const eY = Number(eISO.slice(0, 4));
  const eM = Number(eISO.slice(5, 7));
  if (!sY || !sM || !eY || !eM) return [];
  const keys: string[] = [];
  let cy = sY;
  let cm = sM;
  let guard = 0;
  while ((cy < eY || (cy === eY && cm <= eM)) && guard < 48) {
    keys.push(formatPeriodKey(cy, cm));
    cm += 1;
    if (cm > 12) {
      cm = 1;
      cy += 1;
    }
    guard += 1;
  }
  return keys;
}

function shiftPeriodKeyByYears(key: string, deltaYears: number): string {
  const [yStr, mStr] = key.split('-');
  const y = Number(yStr) || 2026;
  const m = Number(mStr) || 1;
  return formatPeriodKey(y + deltaYears, m);
}

function formatShortPeriodKey(key: string): string {
  const [yStr, mStr] = key.split('-');
  const mIdx = (Number(mStr) || 1) - 1;
  const mon = SHORT_MONTHS[mIdx] ?? mStr;
  return `${mon} ${String(yStr).slice(-2)}`;
}

function mergeGooglePeriodDatasets(list: GooglePeriodData[], labelKey: string): GooglePeriodData {
  if (list.length === 0) return buildDefaultGooglePeriodData(labelKey);
  if (list.length === 1) return list[0];
  return {
    periodKey: labelKey,
    savedAtISO: list[list.length - 1].savedAtISO,
    isSeedData: list.every((d) => d.isSeedData),
    clearedByUser: list.every((d) => Boolean(d.clearedByUser)),
    searchAds: list.flatMap((d) => d.searchAds),
    mapsOutlets: list.flatMap((d) => d.mapsOutlets),
  };
}

export const DigitalMarketingGoogleView: React.FC = () => {
  const { pushToast } = useRetailStore();
  const defaults = useMemo(() => getDefaultYearMonth(), []);
  const initialBounds = useMemo(
    () => getMonthBoundsISO(defaults.year, defaults.month),
    [defaults.year, defaults.month]
  );
  const initialPeriodKey = useMemo(
    () => formatPeriodKey(defaults.year, defaults.month),
    [defaults.year, defaults.month]
  );

  // Calendar Range + Multi-Select Saved Periods (synchronized)
  const [rangeStartISO, setRangeStartISO] = useState<string>(initialBounds.startISO);
  const [rangeEndISO, setRangeEndISO] = useState<string>(initialBounds.endISO);
  const [selectedPeriodKeys, setSelectedPeriodKeys] = useState<string[]>([initialPeriodKey]);
  const [subTab, setSubTab] = useState<SubTab>('all');

  // Standardized ExcelFilterPopover states: Toko & Bulan Tersimpan
  const [selectedTokos, setSelectedTokos] = useState<string[]>([]);
  const [tokoPopoverOpen, setTokoPopoverOpen] = useState<boolean>(false);
  const [storedPeriodsOpen, setStoredPeriodsOpen] = useState<boolean>(false);
  const [searchQuery, setSearchQuery] = useState<string>('');

  const [gmbTableViewMode, setGmbTableViewMode] = useState<'compare' | 'detail'>('compare');
  const [mapsChartMetric, setMapsChartMetric] = useState<MapsMetricMode>('directionRequests');
  const [isExportingPdf, setIsExportingPdf] = useState<boolean>(false);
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
  const storedPeriodsBtnRef = useRef<HTMLButtonElement | null>(null);
  const reportContainerRef = useRef<HTMLDivElement | null>(null);

  const normalizedPeriodKeys = useMemo(() => {
    const clean = Array.from(new Set(selectedPeriodKeys.filter((k) => /^\d{4}-\d{2}$/.test(k)))).sort();
    return clean.length > 0 ? clean : [initialPeriodKey];
  }, [selectedPeriodKeys, initialPeriodKey]);

  const primaryPeriodKey = normalizedPeriodKeys[normalizedPeriodKeys.length - 1];
  const isMultiPeriod = normalizedPeriodKeys.length > 1;

  const anchorYear = Number(primaryPeriodKey.slice(0, 4)) || defaults.year;
  const anchorMonth = Number(primaryPeriodKey.slice(5, 7)) || defaults.month;

  const activePeriodLabel = useMemo(() => {
    if (!isMultiPeriod) return formatPeriodLabel(primaryPeriodKey);
    const firstShort = formatShortPeriodKey(normalizedPeriodKeys[0]);
    const lastShort = formatShortPeriodKey(primaryPeriodKey);
    return `${normalizedPeriodKeys.length} Periode (${firstShort}–${lastShort})`;
  }, [isMultiPeriod, normalizedPeriodKeys, primaryPeriodKey]);

  const comparisonPeriods = useMemo<CrmComparisonPeriods>(() => {
    const base = resolveCrmComparisonPeriods(anchorYear, anchorMonth);
    if (!isMultiPeriod) return base;
    const firstShort = formatShortPeriodKey(normalizedPeriodKeys[0]);
    const lastShort = formatShortPeriodKey(primaryPeriodKey);
    const firstLyShort = formatShortPeriodKey(shiftPeriodKeyByYears(normalizedPeriodKeys[0], -1));
    const lastLyShort = formatShortPeriodKey(shiftPeriodKeyByYears(primaryPeriodKey, -1));
    return {
      ...base,
      currLabel: `${normalizedPeriodKeys.length} Bln (${firstShort}–${lastShort})`,
      lyLabel: `${normalizedPeriodKeys.length} Bln LY (${firstLyShort}–${lastLyShort})`,
    };
  }, [anchorYear, anchorMonth, isMultiPeriod, normalizedPeriodKeys, primaryPeriodKey]);

  const [periodData, setPeriodData] = useState<GooglePeriodData>(() =>
    buildDefaultGooglePeriodData(primaryPeriodKey)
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

  const loadPeriods = useCallback(
    async (keys: string[]) => {
      const sortedKeys = Array.from(new Set(keys.filter((k) => /^\d{4}-\d{2}$/.test(k)))).sort();
      const targetKeys = sortedKeys.length > 0 ? sortedKeys : [initialPeriodKey];
      const latestKey = targetKeys[targetKeys.length - 1];
      const [yStr, mStr] = latestKey.split('-');
      const cp = resolveCrmComparisonPeriods(Number(yStr) || defaults.year, Number(mStr) || defaults.month);
      const lyKeys = targetKeys.map((k) => shiftPeriodKeyByYears(k, -1));

      const result = await globalLoading.track('Memuat Data Google (GMB & Search)...', async (setProgress) => {
        setProgress(20);
        await purgeAllGoogleSeedData();
        setProgress(45);
        const [currList, lyList, m1, m2] = await Promise.all([
          Promise.all(targetKeys.map((k) => loadGooglePeriodData(k))),
          Promise.all(lyKeys.map((k) => loadGooglePeriodData(k))),
          loadGooglePeriodData(cp.m1Key),
          loadGooglePeriodData(cp.m2Key),
        ]);
        setProgress(95);
        return {
          curr: mergeGooglePeriodDatasets(currList, latestKey),
          ly: mergeGooglePeriodDatasets(lyList, cp.lyKey),
          m1,
          m2,
        };
      }, { background: true });

      setPeriodData(result.curr);
      setComparePeriodsData({ ly: result.ly, m2: result.m2, m1: result.m1 });
      setSearchPage(1);
      setMapsPage(1);
      setConfirmClear(false);
      await refreshStoredPeriods();
    },
    [refreshStoredPeriods, defaults.year, defaults.month, initialPeriodKey]
  );

  const periodKeysSignature = normalizedPeriodKeys.join(',');
  useEffect(() => {
    void loadPeriods(periodKeysSignature.split(','));
  }, [periodKeysSignature, loadPeriods]);

  // Distinct Toko list for ExcelFilterPopover
  const tokoFilterOptions: ExcelFilterOption[] = useMemo(() => {
    const set = new Set<string>(STANDARD_MAPS_OUTLETS);
    for (const r of periodData.mapsOutlets) {
      if (r.outletName) set.add(r.outletName);
    }
    return Array.from(set).map((t) => ({ value: t, label: t }));
  }, [periodData.mapsOutlets]);

  // Stored Monthly Periods options for ExcelFilterPopover (single multi-select button)
  const storedPeriodOptions: ExcelFilterOption[] = useMemo(() => {
    const map = new Map<string, ExcelFilterOption>();
    for (const sp of storedPeriods) {
      map.set(sp.periodKey, {
        value: sp.periodKey,
        label: formatPeriodLabel(sp.periodKey),
        rightText: `${sp.mapsCount} toko`,
        searchText: `${sp.periodKey} ${formatPeriodLabel(sp.periodKey)} ${formatShortPeriodKey(sp.periodKey)}`,
      });
    }
    // Ensure currently selected period keys remain selectable even if newly added
    for (const k of normalizedPeriodKeys) {
      if (!map.has(k)) {
        map.set(k, {
          value: k,
          label: formatPeriodLabel(k),
          rightText: '0 toko',
          searchText: `${k} ${formatPeriodLabel(k)}`,
        });
      }
    }
    return Array.from(map.values()).sort((a, b) => b.value.localeCompare(a.value));
  }, [storedPeriods, normalizedPeriodKeys]);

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

  // Aggregated GMB / Maps per Toko (clean Monthly figures summed across selected period(s))
  const aggregatedMapsByToko: AggregatedMapsOutletRow[] = useMemo(() => {
    const map = new Map<
      string,
      AggregatedMapsOutletRow & { ratingSum: number; ratingCount: number }
    >();

    for (const r of filteredMapsRaw) {
      const searchMob = r.searchMobileViews ?? 0;
      const searchDesk = r.searchDesktopViews ?? 0;
      const searchTotal = r.searchViews;
      const mapsMob = r.mapsMobileViews ?? 0;
      const mapsDesk = r.mapsDesktopViews ?? 0;
      const mapsTotal = r.mapsViews;
      const dirs = r.directionRequests;
      const calls = r.callClicks;
      const web = r.websiteClicks;
      const others =
        (r.messages ?? 0) +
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
  }, [filteredMapsRaw]);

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

  // Chart 1: Comparison per Toko (Google Penelusuran LY vs TY side-by-side bars + Google Maps LY & TY lines)
  const chart1Data: {
    title: string;
    subtitle: string;
    primaryLabel: string;
    primaryLyLabel: string;
    secondaryLabel: string;
    secondaryLyLabel: string;
    showLyComparison: boolean;
    points: DualTrendPoint[];
  } = useMemo(() => {
    if (filteredSearchAds.length > 0 && subTab === 'search') {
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
        primaryLabel: 'Search Clicks (TY)',
        primaryLyLabel: 'Search Clicks (LY)',
        secondaryLabel: 'Permintaan Rute Maps (TY)',
        secondaryLyLabel: 'Permintaan Rute Maps (LY)',
        showLyComparison: false,
        points: Array.from(map.entries())
          .sort(([a], [b]) => a.localeCompare(b))
          .map(([dateISO, v]) => ({
            label: `${dateISO.slice(8, 10)}/${dateISO.slice(5, 7)}`,
            primary: v.clicks,
            secondary: v.directions,
          })),
      };
    }

    // Compare Google Penelusuran (LY left bar, TY right bar) + Google Maps Views (LY dashed line & TY solid line)
    const allOutletNames = new Set<string>(aggregatedMapsByToko.map((r) => r.outletName));
    for (const lyOutlet of compLySummary.byToko.keys()) {
      allOutletNames.add(lyOutlet);
    }
    const tyMap = new Map(aggregatedMapsByToko.map((r) => [r.outletName, r]));
    const combined = Array.from(allOutletNames)
      .map((outletName) => {
        const ty = tyMap.get(outletName);
        const ly = compLySummary.byToko.get(outletName);
        return {
          outletName,
          searchTy: ty?.searchViews ?? 0,
          searchLy: ly?.searchViews ?? 0,
          mapsTy: ty?.mapsViews ?? 0,
          mapsLy: ly?.mapsViews ?? 0,
          totalSort: (ty?.totalViews ?? 0) || (ly?.totalViews ?? 0),
        };
      })
      .sort((a, b) => b.totalSort - a.totalSort);

    return {
      title: `Perbandingan Views Google Penelusuran vs. Google Maps (${isMultiPeriod ? `${normalizedPeriodKeys.length} Periode` : 'Bulanan'})`,
      subtitle: `Actual (${comparisonPeriods.currLabel}) vs. LY (${comparisonPeriods.lyLabel}) · Blok kiri–kanan (LY, TY) & garis Google Maps`,
      primaryLabel: `Penelusuran TY (${comparisonPeriods.currLabel})`,
      primaryLyLabel: `Penelusuran LY (${comparisonPeriods.lyLabel})`,
      secondaryLabel: 'Maps TY',
      secondaryLyLabel: 'Maps LY',
      showLyComparison: true,
      points: combined.map((row) => ({
        label: row.outletName,
        primary: row.searchTy,
        primaryLy: row.searchLy,
        secondary: row.mapsTy,
        secondaryLy: row.mapsLy,
      })),
    };
  }, [
    filteredSearchAds,
    filteredMapsRaw,
    aggregatedMapsByToko,
    compLySummary.byToko,
    subTab,
    isMultiPeriod,
    normalizedPeriodKeys.length,
    comparisonPeriods.currLabel,
    comparisonPeriods.lyLabel,
  ]);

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
      const parsed = await parseGoogleExportFile(file, primaryPeriodKey, {
        gmbDurationDays: 90,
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
          searchAds: dp.periodKey === primaryPeriodKey && parsed.searchAds.length > 0 ? parsed.searchAds : undefined,
        }));
        await saveGoogleMultiPeriodBatch(batches);
      } else {
        const existingPrimary = await loadGooglePeriodData(primaryPeriodKey);
        const nextData: GooglePeriodData = {
          periodKey: primaryPeriodKey,
          savedAtISO: new Date().toISOString(),
          isSeedData: false,
          clearedByUser: false,
          searchAds:
            parsed.searchAds.length > 0
              ? [...parsed.searchAds, ...existingPrimary.searchAds]
              : existingPrimary.searchAds,
          mapsOutlets:
            parsed.mapsOutlets.length > 0 ? parsed.mapsOutlets : existingPrimary.mapsOutlets,
        };
        await saveGooglePeriodData(nextData);
      }

      await loadPeriods(normalizedPeriodKeys);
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
    if (isMultiPeriod) {
      pushToast('Mode multi-periode bersifat gabungan otomatis dari data tersimpan. Pilih 1 bulan untuk menyimpan perubahan.', 'info');
      return;
    }
    const nextData: GooglePeriodData = {
      ...periodData,
      periodKey: primaryPeriodKey,
      isSeedData: false,
      savedAtISO: new Date().toISOString(),
    };
    await saveGooglePeriodData(nextData);
    setPeriodData(nextData);
    await refreshStoredPeriods();
    pushToast(`Data Google (GMB & Search) periode ${formatPeriodLabel(primaryPeriodKey)} berhasil disimpan.`, 'success');
  };

  const handleDeletePeriod = async () => {
    for (const k of normalizedPeriodKeys) {
      await deleteGooglePeriodData(k);
    }
    setConfirmClear(false);
    await loadPeriods(normalizedPeriodKeys);
    pushToast(`Data Google periode ${activePeriodLabel} telah dihapus bersih.`, 'info');
  };

  const handleCalendarRangeChange = (startISO: string, endISO: string) => {
    setRangeStartISO(startISO);
    setRangeEndISO(endISO);
    const keys = enumeratePeriodKeysInRange(startISO, endISO);
    if (keys.length > 0) {
      setSelectedPeriodKeys(keys);
    }
  };

  const handleApplyStoredPeriods = (nextValues: string[], isAll: boolean) => {
    const chosen =
      nextValues.length > 0
        ? nextValues
        : isAll
          ? storedPeriodOptions.map((o) => o.value)
          : [primaryPeriodKey];
    const sorted = Array.from(new Set(chosen.filter((k) => /^\d{4}-\d{2}$/.test(k)))).sort();
    const finalKeys = sorted.length > 0 ? sorted : [primaryPeriodKey];
    setSelectedPeriodKeys(finalKeys);

    const firstKey = finalKeys[0];
    const lastKey = finalKeys[finalKeys.length - 1];
    const [y1, m1] = firstKey.split('-').map(Number);
    const [y2, m2] = lastKey.split('-').map(Number);
    if (y1 && m1 && y2 && m2) {
      setRangeStartISO(getMonthBoundsISO(y1, m1).startISO);
      setRangeEndISO(getMonthBoundsISO(y2, m2).endISO);
    }
    setStoredPeriodsOpen(false);
  };

  const handleExportPdf = async () => {
    if (!reportContainerRef.current || isExportingPdf) return;
    setIsExportingPdf(true);
    try {
      const slug =
        normalizedPeriodKeys.length === 1
          ? primaryPeriodKey
          : `${normalizedPeriodKeys[0]}_sd_${primaryPeriodKey}`;
      await exportVisibleViewToPdf({
        element: reportContainerRef.current,
        fileName: `Report_Digital_Marketing_Google_${slug}.pdf`,
        title: 'Digital Marketing — Google',
        subtitle: `Periode: ${activePeriodLabel}`,
        orientation: 'landscape',
      });
      pushToast(`Laporan PDF (${activePeriodLabel}) berhasil diekspor sesuai tampilan aktif.`, 'success');
    } catch (err) {
      pushToast(
        err instanceof Error
          ? `Gagal ekspor PDF: ${err.message}`
          : 'Gagal membuat file PDF dari tampilan saat ini.',
        'warning'
      );
    } finally {
      setIsExportingPdf(false);
    }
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

  const storedPeriodsPillLabel =
    normalizedPeriodKeys.length === 1
      ? `Bulan Tersimpan: ${formatShortPeriodKey(primaryPeriodKey)}`
      : `Bulan Tersimpan (${normalizedPeriodKeys.length})`;

  return (
    <div ref={reportContainerRef} className="space-y-5">
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        onChange={handleFileImport}
        className="hidden"
        data-pdf-exclude="true"
      />

      {/* Clean Single-Row Header & Action Toolbar */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <h1 className="font-display text-xl sm:text-2xl font-bold tracking-tight text-[#5C4E0E] dark:text-white whitespace-nowrap">
            Digital Marketing — Google
          </h1>
          <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-[#FAF5E4] dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 border border-[#E8E2CC] dark:border-slate-700">
            {activePeriodLabel}
          </span>
        </div>

        <div className="flex flex-wrap items-center justify-end gap-2" data-pdf-exclude="true">
          {/* Simpan */}
          <button
            type="button"
            disabled={isEmptyAll || isMultiPeriod}
            onClick={() => void handleSave()}
            title={isMultiPeriod ? 'Pilih 1 bulan untuk menyimpan data periode' : 'Simpan data periode aktif'}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 disabled:opacity-50 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Save className="w-3.5 h-3.5" />
            <span>Simpan</span>
          </button>

          {/* Import */}
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            title="Import file CSV/Excel Google Business Profile (GMB) atau Google Search Ads"
            className="inline-flex items-center gap-1.5 h-9 px-3.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white text-xs font-semibold transition-colors cursor-pointer shadow-xs"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Import</span>
          </button>

          {/* Ekspor PDF (sesuai tampilan jendela aktif) */}
          <button
            type="button"
            disabled={isEmptyAll || isExportingPdf}
            onClick={() => void handleExportPdf()}
            title="Ekspor tampilan halaman saat ini ke PDF"
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 disabled:opacity-50 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            {isExportingPdf ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <FileDown className="w-3.5 h-3.5" />
            )}
            <span>{isExportingPdf ? 'Mengekspor...' : 'Ekspor PDF'}</span>
          </button>

          <TableRefreshButton className="h-9" onRefresh={() => loadPeriods(normalizedPeriodKeys)} />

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

      {/* Compact Sub-tabs, Single Multi-Select Bulan Tersimpan, Calendar Periode & Search Bar */}
      <div
        className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 px-3 py-2 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5"
        data-pdf-exclude="true"
      >
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-xl bg-[#FAF8F2] dark:bg-slate-800/80 p-0.5 border border-[#EFE9D4] dark:border-slate-700">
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

          {/* 1 Tombol Pilihan Bulan Tersimpan (Multi-Periode) */}
          <div className="relative flex items-center gap-1.5">
            <button
              ref={storedPeriodsBtnRef}
              type="button"
              onClick={() => setStoredPeriodsOpen((v) => !v)}
              className={`inline-flex items-center gap-1.5 h-8 px-3 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                isMultiPeriod || storedPeriodsOpen
                  ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                  : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
              }`}
            >
              <Calendar className="w-3.5 h-3.5 shrink-0" />
              <span>{storedPeriodsPillLabel}</span>
              <ChevronDown
                className={`w-3.5 h-3.5 opacity-70 transition-transform ${
                  storedPeriodsOpen ? 'rotate-180' : ''
                }`}
              />
            </button>

            {storedPeriodsOpen && (
              <ExcelFilterPopover
                options={storedPeriodOptions}
                selectedValues={normalizedPeriodKeys}
                emptyMeansAll={false}
                ignoreOutsideRef={storedPeriodsBtnRef}
                onApply={handleApplyStoredPeriods}
                onCancel={() => setStoredPeriodsOpen(false)}
              />
            )}

            {isMultiPeriod && (
              <button
                type="button"
                onClick={() => handleApplyStoredPeriods([primaryPeriodKey], false)}
                className="inline-flex items-center gap-1 text-xs font-semibold text-[#5E5CE6] dark:text-indigo-400 hover:underline cursor-pointer"
                title="Kembali ke 1 bulan terakhir"
              >
                <X className="w-3.5 h-3.5" />
                <span>Reset</span>
              </button>
            )}
          </div>

          {/* Pilihan Periode Kalender (di samping kanan tombol Bulan Tersimpan) */}
          <SingleCalendarRangePicker
            startDate={rangeStartISO}
            endDate={rangeEndISO}
            onChangeRange={handleCalendarRangeChange}
            align="left"
            buttonClassName="inline-flex items-center gap-1.5 h-8 px-3 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          />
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
            className="w-full h-8 pl-8 pr-3 rounded-xl bg-[#FAF8F2] dark:bg-slate-800 border border-[#EFE9D4] dark:border-slate-700 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-indigo-500/40"
          />
        </div>
      </div>

      {/* 6 Primary KPI Cards — Real GMB Metrics + MoM & LY Growth */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 space-y-1.5">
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

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 space-y-1.5">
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

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Views GMB</span>
            <Eye className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-slate-900 dark:text-white">
            {formatIntId(kpis.totalGmbViews)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {isMultiPeriod ? `Akumulasi ${activePeriodLabel}` : `Report Bulanan (${activePeriodLabel})`}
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
            Indikator kunjungan {aggregatedMapsByToko.length || 6} toko
          </div>
          <CrmKpiDeltaStrip
            curr={kpis.directionRequests}
            m1={compM1Summary.totals.directionRequests}
            ly={compLySummary.totals.directionRequests}
            m1Label={comparisonPeriods.m1Label}
            lyLabel={comparisonPeriods.lyLabel}
          />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 space-y-1.5">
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

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 space-y-1.5">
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
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 flex items-center justify-between">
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
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 flex items-center justify-between">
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
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-4 flex items-center justify-between">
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
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-10 text-center space-y-3">
          <div className="w-12 h-12 mx-auto rounded-2xl bg-[#FAF5E4] dark:bg-slate-800 flex items-center justify-center text-[#7A6A22] dark:text-indigo-400">
            <MapPin className="w-6 h-6" />
          </div>
          <p className="text-sm font-bold text-[#5C4E0E] dark:text-slate-100">
            Belum ada data Google Business Profile (GMB) untuk periode {activePeriodLabel}.
          </p>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 max-w-xl mx-auto leading-relaxed">
            Seluruh data contoh/simulasi telah dibersihkan agar tidak terjadi kontraksi data. Silakan import file{' '}
            <strong>CSV/Excel export asli Google Business Profile (GMB)</strong> 6 toko —
            sistem otomatis mengenali 6 toko (Ngagel, Malang, Nyamplungan, Gresik, Sidoarjo, Gayungsari) dan menyusun{' '}
            <strong>Report Bulanan</strong> secara otomatis.
          </p>
          <div className="flex flex-wrap items-center justify-center gap-2 pt-2" data-pdf-exclude="true">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white text-xs font-semibold cursor-pointer shadow-xs"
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
          <div className="lg:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-5 space-y-3">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                {chart1Data.title}
              </h2>
              <p className="text-xs text-[#7A6A22] dark:text-slate-400">{chart1Data.subtitle}</p>
            </div>
            <DualAxisTrendChart
              data={chart1Data.points}
              primaryLabel={chart1Data.primaryLabel}
              primaryLyLabel={chart1Data.primaryLyLabel}
              secondaryLabel={chart1Data.secondaryLabel}
              secondaryLyLabel={chart1Data.secondaryLyLabel}
              showLyComparison={chart1Data.showLyComparison}
              primaryColor="#9A852A"
              primaryLyColor="#64748B"
              secondaryColor="#F9A602"
              secondaryLyColor="#38BDF8"
            />
          </div>

          <div className="lg:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800 p-5 space-y-3.5">
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div>
                <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  Performa GMB per Toko
                </h2>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400">
                  Perbandingan {aggregatedMapsByToko.length} Toko fisik ({activePeriodLabel})
                </p>
              </div>
              <div
                className="inline-flex rounded-lg bg-[#FAF8F2] dark:bg-slate-800 p-0.5 border border-[#EFE9D4] dark:border-slate-700 text-[10.5px] font-semibold"
                data-pdf-exclude="true"
              >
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
            onRefresh={() => loadPeriods(normalizedPeriodKeys)}
          />
        );
      })()}

      {/* Table 1: Performa Google Business Profile (GMB) per Toko */}
      {!isEmptyAll && showMapsTable && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800/80 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 border-b border-[#EFE9D4]/80 dark:border-slate-800/80 bg-white dark:bg-slate-900 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Report Google Business Profile (GMB) per Toko — {activePeriodLabel}
              </h2>
              <p className="text-[11px] text-[#7A6A22]/85 dark:text-slate-400">
                {gmbTableViewMode === 'compare'
                  ? `Pembanding 3 bulan (${comparisonPeriods.m2Label} → ${comparisonPeriods.m1Label} → ${comparisonPeriods.currLabel}) & ${comparisonPeriods.lyLabel} per toko`
                  : 'Breakdown Google Penelusuran (Seluler & Desktop), Google Maps (Seluler & Desktop), Permintaan Rute, Panggilan Telepon & Klik Situs Web'}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2" data-pdf-exclude="true">
              <div className="inline-flex rounded-xl bg-[#FAF8F2] dark:bg-slate-800 p-0.5 border border-[#EFE9D4] dark:border-slate-700 text-[11px] font-semibold">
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
              <TableRefreshButton size="xs" onRefresh={() => loadPeriods(normalizedPeriodKeys)} />
            </div>
          </div>

          {/* Mandatory Standardized Excel Filter Bar Above Table Header */}
          <div
            className="px-4 py-2 bg-[#FAF8F2]/60 dark:bg-slate-900/70 border-b border-[#EFE9D4]/80 dark:border-slate-800/80 flex flex-wrap items-center gap-2"
            data-pdf-exclude="true"
          >
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-0.5">
              <Filter className="w-3 h-3 text-[#5E5CE6]" />
              <span>Filter:</span>
            </span>

            <div className="relative">
              <button
                ref={tokoBtnRef}
                type="button"
                onClick={() => setTokoPopoverOpen((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  selectedTokos.length > 0 || tokoPopoverOpen
                    ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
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
                className="inline-flex items-center gap-1 ml-1 text-xs font-semibold text-[#5E5CE6] dark:text-indigo-400 hover:underline cursor-pointer"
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
                    <tr className="bg-[#FAF8F2]/90 dark:bg-slate-800/50">
                      <th
                        rowSpan={2}
                        onClick={() => toggleMapsSort('outletName')}
                        className="sticky left-0 z-20 bg-[#FAF8F2] dark:bg-slate-900 px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap select-none cursor-pointer min-w-[165px]"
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
                          className="px-2.5 py-2 text-center text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap select-none cursor-pointer"
                        >
                          <span className="inline-flex items-center justify-center gap-1">
                            {grp.label}
                            <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === grp.key ? 'opacity-100' : 'opacity-40'}`} />
                          </span>
                        </th>
                      ))}
                    </tr>
                    <tr className="bg-[#FDFBF5] dark:bg-slate-900/60 text-[10.5px]">
                      {gmbMetricGroups.map((grp) => (
                        <React.Fragment key={`${grp.key}-sub`}>
                          <th className="px-2.5 py-2 text-right font-medium text-[#7A6A22]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                            {comparisonPeriods.lyLabel}
                          </th>
                          <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                            {comparisonPeriods.m2Label}
                          </th>
                          <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                            {comparisonPeriods.m1Label}
                          </th>
                          <th className="px-2.5 py-2 text-right font-semibold text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/50 dark:bg-[#F9A602]/10 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                            {comparisonPeriods.currLabel}
                          </th>
                          <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                            Grt MoM
                          </th>
                          <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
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
                          className="group hover:bg-[#FAF8F2]/70 dark:hover:bg-slate-800/30 transition-colors"
                        >
                          <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FAF8F2] dark:group-hover:bg-slate-800/70 px-3.5 py-2.5 border-b border-r border-[#F3EEE0] dark:border-slate-800/80">
                            <div className="font-semibold text-slate-900 dark:text-white whitespace-nowrap">
                              {row.outletName}
                            </div>
                            {row.address && (
                              <div className="text-[10px] text-slate-400 dark:text-slate-500 truncate max-w-[175px]" title={row.address}>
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
                                <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                                  {formatIntId(lyVal)}
                                </td>
                                <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                                  {formatIntId(m2Val)}
                                </td>
                                <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                                  {formatIntId(m1Val)}
                                </td>
                                <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums font-semibold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/30 dark:bg-[#F9A602]/5 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                                  {formatIntId(currVal)}
                                </td>
                                <td className="px-2.5 py-2.5 text-right border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                                  <CrmGrowthCell value={calcCrmGrowthPct(currVal, m1Val)} compact />
                                </td>
                                <td className="px-2.5 py-2.5 text-right border-b border-r border-[#EFE9D4] dark:border-slate-800/80 whitespace-nowrap">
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
                      <tr className="bg-[#FAF8F2] dark:bg-slate-800/60 font-semibold text-slate-900 dark:text-white">
                        <td className="sticky left-0 z-20 bg-[#FAF8F2] dark:bg-slate-800 px-3.5 py-2.5 border-t border-r border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                          GRAND TOTAL ({sortedMapsRows.length} Toko)
                        </td>
                        {gmbMetricGroups.map((grp) => {
                          const lyTot = Number(compLySummary.totals[grp.totalKey] ?? 0);
                          const m2Tot = Number(compM2Summary.totals[grp.totalKey] ?? 0);
                          const m1Tot = Number(compM1Summary.totals[grp.totalKey] ?? 0);
                          const currTot = Number((kpis as Record<string, number>)[grp.totalKey] ?? 0);
                          return (
                            <React.Fragment key={`tot-${grp.key}`}>
                              <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums font-medium text-[#7A6A22] dark:text-slate-400 border-t border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                                {formatIntId(lyTot)}
                              </td>
                              <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums border-t border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                                {formatIntId(m2Tot)}
                              </td>
                              <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums border-t border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                                {formatIntId(m1Tot)}
                              </td>
                              <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-[#F9A602] border-t border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                                {formatIntId(currTot)}
                              </td>
                              <td className="px-2.5 py-2.5 text-right border-t border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
                                <CrmGrowthCell value={calcCrmGrowthPct(currTot, m1Tot)} compact />
                              </td>
                              <td className="px-2.5 py-2.5 text-right border-t border-r border-[#DDD5B8] dark:border-slate-700 whitespace-nowrap">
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
              <thead className="bg-[#FAF8F2]/90 dark:bg-slate-800/50 border-b border-[#EFE9D4] dark:border-slate-800">
                <tr>
                  <th
                    onClick={() => toggleMapsSort('outletName')}
                    className="px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center gap-1">
                      Toko
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'outletName' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Search Seluler
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Search Desk
                  </th>
                  <th
                    onClick={() => toggleMapsSort('searchViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Search
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'searchViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Maps Seluler
                  </th>
                  <th className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                    Maps Desk
                  </th>
                  <th
                    onClick={() => toggleMapsSort('mapsViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Maps
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'mapsViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('totalViews')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Total Views
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'totalViews' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('directionRequests')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Rute
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'directionRequests' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('callClicks')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Telepon
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'callClicks' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                  <th
                    onClick={() => toggleMapsSort('websiteClicks')}
                    className="px-3 py-2.5 text-right text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer"
                  >
                    <span className="inline-flex items-center justify-end gap-1">
                      Situs Web
                      <ArrowUpDown className={`w-3 h-3 ${mapsSortKey === 'websiteClicks' ? 'opacity-100' : 'opacity-40'}`} />
                    </span>
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#F3EEE0] dark:divide-slate-800/70">
                {paginatedMapsRows.map((row) => (
                  <tr
                    key={row.outletName}
                    className="hover:bg-[#FAF8F2]/70 dark:hover:bg-slate-800/30 transition-colors"
                  >
                    <td className="px-3.5 py-2.5 min-w-[175px]">
                      <div className="font-semibold text-slate-900 dark:text-white whitespace-nowrap">
                        {row.outletName}
                      </div>
                      {row.address && (
                        <div className="text-[10.5px] text-slate-400 dark:text-slate-500 truncate max-w-[230px]" title={row.address}>
                          {row.address}
                        </div>
                      )}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300">
                      {formatIntId(row.searchMobileViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300">
                      {formatIntId(row.searchDesktopViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-slate-900 dark:text-slate-100">
                      {formatIntId(row.searchViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300">
                      {formatIntId(row.mapsMobileViews)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300">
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
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-800 dark:text-slate-200">
                      {formatIntId(row.callClicks)}
                    </td>
                    <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-800 dark:text-slate-200">
                      {formatIntId(row.websiteClicks)}
                    </td>
                  </tr>
                ))}
              </tbody>
              {sortedMapsRows.length > 0 && (
                <tfoot>
                  <tr className="bg-[#FAF8F2] dark:bg-slate-800/60 border-t border-[#DDD5B8] dark:border-slate-700 font-semibold text-slate-900 dark:text-white">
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

          <div
            className="px-4 py-2.5 border-t border-[#EFE9D4]/80 dark:border-slate-800/80 flex flex-wrap items-center justify-between gap-3 text-xs text-[#7A6A22] dark:text-slate-400"
            data-pdf-exclude="true"
          >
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
                className="h-7 px-2 rounded-lg bg-[#FAF8F2] dark:bg-slate-800 border border-[#EFE9D4] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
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
                className="px-2.5 py-1 rounded-lg border border-[#EFE9D4] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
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
                className="px-2.5 py-1 rounded-lg border border-[#EFE9D4] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
              >
                Next
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Table 2: Google Search Ads (only displayed when real Google Search Ads data is imported) */}
      {!isEmptyAll && showSearchTable && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#EFE9D4] dark:border-slate-800/80 shadow-xs overflow-hidden">
          <div className="px-5 py-3.5 border-b border-[#EFE9D4]/80 dark:border-slate-800/80 bg-white dark:bg-slate-900 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Tabel Google Search Ads ({formatIntId(sortedSearchAds.length)} baris)
              </h2>
              <p className="text-[11px] text-[#7A6A22]/85 dark:text-slate-400">
                Auto-mapping dari export Google Ads Search Campaigns · Metrik Impressions, Clicks, CTR, CPC &amp; Ad Spend
              </p>
            </div>
            <div data-pdf-exclude="true">
              <TableRefreshButton size="xs" onRefresh={() => loadPeriods(normalizedPeriodKeys)} />
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs border-separate border-spacing-0">
              <thead>
                <tr className="bg-[#FAF8F2]/90 dark:bg-slate-800/50">
                  <th
                    rowSpan={2}
                    onClick={() => toggleSearchSort('campaign')}
                    className="sticky left-0 z-20 bg-[#FAF8F2] dark:bg-slate-900 px-3.5 py-2.5 text-left text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap select-none cursor-pointer min-w-[220px]"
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
                      className="px-2.5 py-2 text-center text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap select-none cursor-pointer"
                    >
                      <span className="inline-flex items-center justify-center gap-1">
                        {col.label}
                        <ArrowUpDown className={`w-3 h-3 ${searchSortKey === col.key ? 'opacity-100' : 'opacity-40'}`} />
                      </span>
                    </th>
                  ))}
                </tr>
                <tr className="bg-[#FDFBF5] dark:bg-slate-900/60 text-[10.5px]">
                  {[0, 1, 2, 3, 4].map((gi) => (
                    <React.Fragment key={`sa-sub-${gi}`}>
                      <th className="px-2.5 py-2 text-right font-medium text-[#7A6A22]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {comparisonPeriods.lyLabel}
                      </th>
                      <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {comparisonPeriods.m2Label}
                      </th>
                      <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {comparisonPeriods.m1Label}
                      </th>
                      <th className="px-2.5 py-2 text-right font-semibold text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/50 dark:bg-[#F9A602]/10 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        {comparisonPeriods.currLabel}
                      </th>
                      <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                        Grt MoM
                      </th>
                      <th className="px-2.5 py-2 text-right font-medium text-[#5C4E0E]/85 dark:text-slate-400 border-b border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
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
                      className="group hover:bg-[#FAF8F2]/70 dark:hover:bg-slate-800/30 transition-colors"
                    >
                      <td className="sticky left-0 z-10 bg-white dark:bg-slate-900 group-hover:bg-[#FAF8F2] dark:group-hover:bg-slate-800/70 px-3.5 py-2.5 border-b border-r border-[#F3EEE0] dark:border-slate-800/80 min-w-[220px]">
                        <div className="font-semibold text-slate-900 dark:text-slate-100">
                          {r.campaign}
                        </div>
                        <div className="text-[10.5px] text-slate-400 dark:text-slate-500">
                          {r.keywordGroup} · {r.dateISO}
                        </div>
                      </td>
                      {groups.map((g) => (
                        <React.Fragment key={`${r.id}-${g.k}`}>
                          <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                            {g.fmt(g.ly)}
                          </td>
                          <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                            {g.fmt(g.m2)}
                          </td>
                          <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                            {g.fmt(g.m1)}
                          </td>
                          <td className="px-2.5 py-2.5 text-right font-mono-num tabular-nums font-semibold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/30 dark:bg-[#F9A602]/5 border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                            {g.fmt(g.curr)}
                          </td>
                          <td className="px-2.5 py-2.5 text-right border-b border-[#F3EEE0] dark:border-slate-800/60 whitespace-nowrap">
                            <CrmGrowthCell value={calcCrmGrowthPct(g.curr, g.m1)} inverseColor={g.inv} compact />
                          </td>
                          <td className="px-2.5 py-2.5 text-right border-b border-r border-[#EFE9D4] dark:border-slate-800/80 whitespace-nowrap">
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

          <div
            className="px-4 py-2.5 border-t border-[#EFE9D4]/80 dark:border-slate-800/80 flex flex-wrap items-center justify-between gap-3 text-xs text-[#7A6A22] dark:text-slate-400"
            data-pdf-exclude="true"
          >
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
                className="h-7 px-2 rounded-lg bg-[#FAF8F2] dark:bg-slate-800 border border-[#EFE9D4] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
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
                className="px-2.5 py-1 rounded-lg border border-[#EFE9D4] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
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
                className="px-2.5 py-1 rounded-lg border border-[#EFE9D4] dark:border-slate-700 disabled:opacity-40 font-semibold cursor-pointer disabled:cursor-not-allowed"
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
