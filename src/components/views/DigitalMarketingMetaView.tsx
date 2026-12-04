import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpDown,
  Bookmark,
  Download,
  Eye,
  Heart,
  Layers,
  RotateCcw,
  Save,
  Search,
  Trash2,
  TrendingUp,
  Upload,
  UserPlus,
  Wallet,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  CrmComparisonMetricRow,
  CrmKpiDeltaStrip,
  CrmPeriodComparisonTable,
} from '../common/CrmPeriodComparisonTable';
import { resolveCrmComparisonPeriods } from '../../utils/crmComparisonHelper';
import { globalLoading } from '../../utils/globalLoading';
import {
  MONTHS_ID,
  exportWorkbookXLSX,
  formatPeriodKey,
  formatPeriodLabel,
} from '../../utils/promoMerchEngine';
import {
  MetaContentType,
  MetaPeriodData,
  MetaPlatform,
  MetaRecord,
  buildDefaultMetaPeriodData,
  calcMetaEngagement,
  calcMetaErPct,
  deleteMetaPeriodData,
  formatCompactNum,
  formatIntId,
  formatPctId,
  formatRpId,
  loadMetaPeriodData,
  parseMetaExportFile,
  saveMetaPeriodData,
} from '../../utils/digitalMarketingEngine';
import {
  DualAxisTrendChart,
  DualTrendPoint,
  HorizontalRankBarChart,
  RankBarItem,
} from '../charts/DigitalMarketingCharts';

const YEAR_OPTIONS = [2024, 2025, 2026, 2027];
const PAGE_SIZE_OPTIONS = [10, 25, 50];

type SubTab = 'all' | 'organic' | 'paid';
type PlatformFilter = 'all' | MetaPlatform;
type SortKey =
  | 'dateISO'
  | 'platform'
  | 'name'
  | 'reach'
  | 'impressions'
  | 'likes'
  | 'comments'
  | 'shares'
  | 'saves'
  | 'erPct'
  | 'profileVisits'
  | 'adSpend';

function getDefaultYearMonth(): { year: number; month: number } {
  const now = new Date();
  const y = now.getFullYear();
  return {
    year: YEAR_OPTIONS.includes(y) ? y : 2026,
    month: now.getMonth() + 1,
  };
}

export const DigitalMarketingMetaView: React.FC = () => {
  const { pushToast } = useRetailStore();
  const defaults = useMemo(() => getDefaultYearMonth(), []);
  const [selectedYear, setSelectedYear] = useState<number>(defaults.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(defaults.month);
  const [subTab, setSubTab] = useState<SubTab>('all');
  const [platformFilter, setPlatformFilter] = useState<PlatformFilter>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [sortKey, setSortKey] = useState<SortKey>('dateISO');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [page, setPage] = useState<number>(1);
  const [pageSize, setPageSize] = useState<number>(10);
  const [confirmClear, setConfirmClear] = useState<boolean>(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const periodKey = useMemo(
    () => formatPeriodKey(selectedYear, selectedMonth),
    [selectedYear, selectedMonth]
  );

  const comparisonPeriods = useMemo(
    () => resolveCrmComparisonPeriods(selectedYear, selectedMonth),
    [selectedYear, selectedMonth]
  );

  const [periodData, setPeriodData] = useState<MetaPeriodData>(() =>
    buildDefaultMetaPeriodData(periodKey)
  );
  const [comparePeriodsData, setComparePeriodsData] = useState<{
    ly: MetaPeriodData;
    m2: MetaPeriodData;
    m1: MetaPeriodData;
  }>(() => ({
    ly: buildDefaultMetaPeriodData(comparisonPeriods.lyKey),
    m2: buildDefaultMetaPeriodData(comparisonPeriods.m2Key),
    m1: buildDefaultMetaPeriodData(comparisonPeriods.m1Key),
  }));

  const loadPeriod = useCallback(async (targetKey: string) => {
    const [yStr, mStr] = targetKey.split('-');
    const cp = resolveCrmComparisonPeriods(Number(yStr) || selectedYear, Number(mStr) || selectedMonth);
    const res = await globalLoading.track('Memuat Data Meta (FB & IG)...', async (setProgress) => {
      setProgress(25);
      const [curr, m1, m2, ly] = await Promise.all([
        loadMetaPeriodData(targetKey),
        loadMetaPeriodData(cp.m1Key),
        loadMetaPeriodData(cp.m2Key),
        loadMetaPeriodData(cp.lyKey),
      ]);
      setProgress(95);
      return { curr, m1, m2, ly };
    });
    setPeriodData(res.curr);
    setComparePeriodsData({ ly: res.ly, m2: res.m2, m1: res.m1 });
    setPage(1);
    setConfirmClear(false);
  }, [selectedYear, selectedMonth]);

  useEffect(() => {
    void loadPeriod(periodKey);
  }, [periodKey, loadPeriod]);

  // Filtered records
  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return periodData.records.filter((r) => {
      if (subTab !== 'all' && r.source !== subTab) return false;
      if (platformFilter !== 'all' && r.platform !== platformFilter) return false;
      if (q) {
        const hay = `${r.name} ${r.platform} ${r.contentType} ${r.adSetName || ''} ${r.dateISO}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [periodData.records, subTab, platformFilter, searchQuery]);

  // KPIs (STRICTLY NON-SALES: Reach, Impressions, Engagement + Saves/Shares, ER%, Profile Visits & Follows, Ad Spend)
  const kpis = useMemo(() => {
    let reach = 0;
    let impressions = 0;
    let likes = 0;
    let comments = 0;
    let shares = 0;
    let saves = 0;
    let profileVisits = 0;
    let follows = 0;
    let linkClicks = 0;
    let adSpend = 0;

    for (const r of filteredRecords) {
      reach += r.reach;
      impressions += r.impressions;
      likes += r.likes;
      comments += r.comments;
      shares += r.shares;
      saves += r.saves;
      profileVisits += r.profileVisits;
      follows += r.follows;
      linkClicks += r.linkClicks;
      adSpend += r.adSpend;
    }

    const totalEngagement = likes + comments + shares + saves;
    const avgErPct = reach > 0 ? (totalEngagement / reach) * 100 : 0;
    const avgCpc = linkClicks > 0 && adSpend > 0 ? Math.round(adSpend / linkClicks) : 0;

    return {
      reach,
      impressions,
      totalEngagement,
      saves,
      shares,
      avgErPct,
      profileVisits,
      follows,
      linkClicks,
      adSpend,
      avgCpc,
    };
  }, [filteredRecords]);

  const summarizeMetaPeriod = useCallback(
    (pdata: MetaPeriodData) => {
      const q = searchQuery.trim().toLowerCase();
      let reach = 0;
      let impressions = 0;
      let likes = 0;
      let comments = 0;
      let shares = 0;
      let saves = 0;
      let profileVisits = 0;
      let follows = 0;
      let linkClicks = 0;
      let adSpend = 0;
      for (const r of pdata.records) {
        if (subTab !== 'all' && r.source !== subTab) continue;
        if (platformFilter !== 'all' && r.platform !== platformFilter) continue;
        if (q) {
          const hay = `${r.name} ${r.platform} ${r.contentType} ${r.adSetName || ''} ${r.dateISO}`.toLowerCase();
          if (!hay.includes(q)) continue;
        }
        reach += r.reach;
        impressions += r.impressions;
        likes += r.likes;
        comments += r.comments;
        shares += r.shares;
        saves += r.saves;
        profileVisits += r.profileVisits;
        follows += r.follows;
        linkClicks += r.linkClicks;
        adSpend += r.adSpend;
      }
      const totalEngagement = likes + comments + shares + saves;
      const avgErPct = reach > 0 ? (totalEngagement / reach) * 100 : 0;
      const avgCpc = linkClicks > 0 && adSpend > 0 ? Math.round(adSpend / linkClicks) : 0;
      return {
        reach,
        impressions,
        totalEngagement,
        avgErPct,
        profileVisits,
        follows,
        linkClicks,
        adSpend,
        avgCpc,
      };
    },
    [subTab, platformFilter, searchQuery]
  );

  const compMetaLy = useMemo(
    () => summarizeMetaPeriod(comparePeriodsData.ly),
    [summarizeMetaPeriod, comparePeriodsData.ly]
  );
  const compMetaM2 = useMemo(
    () => summarizeMetaPeriod(comparePeriodsData.m2),
    [summarizeMetaPeriod, comparePeriodsData.m2]
  );
  const compMetaM1 = useMemo(
    () => summarizeMetaPeriod(comparePeriodsData.m1),
    [summarizeMetaPeriod, comparePeriodsData.m1]
  );

  // Chart 1: Reach vs. Engagement Trend
  const trendData: DualTrendPoint[] = useMemo(() => {
    const byDate = new Map<string, { reach: number; engagement: number }>();
    for (const r of filteredRecords) {
      const k = r.dateISO.slice(0, 10);
      const cur = byDate.get(k) ?? { reach: 0, engagement: 0 };
      cur.reach += r.reach;
      cur.engagement += calcMetaEngagement(r);
      byDate.set(k, cur);
    }
    return Array.from(byDate.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([dateISO, v]) => ({
        label: dateISO.slice(8, 10) + '/' + dateISO.slice(5, 7),
        primary: v.reach,
        secondary: v.engagement,
      }));
  }, [filteredRecords]);

  // Chart 2: Format Comparison (Reels vs Carousel vs Photo / Video / Paid Campaign)
  const formatComparison: RankBarItem[] = useMemo(() => {
    const map = new Map<MetaContentType, { count: number; reach: number; engagement: number }>();
    const baseTypes: MetaContentType[] = ['Reels', 'Carousel', 'Photo'];
    baseTypes.forEach((t) => map.set(t, { count: 0, reach: 0, engagement: 0 }));

    for (const r of filteredRecords) {
      const cur = map.get(r.contentType) ?? { count: 0, reach: 0, engagement: 0 };
      cur.count += 1;
      cur.reach += r.reach;
      cur.engagement += calcMetaEngagement(r);
      map.set(r.contentType, cur);
    }

    const colorMap: Record<MetaContentType, string> = {
      Reels: '#F9A602',
      Carousel: '#7A6A22',
      Photo: '#10B981',
      Video: '#F59E0B',
      'Paid Campaign': '#3B82F6',
    };

    return Array.from(map.entries())
      .filter(([, v]) => v.count > 0 || baseTypes.includes('Reels'))
      .filter(([k, v]) => baseTypes.includes(k) || v.count > 0)
      .sort((a, b) => b[1].reach - a[1].reach)
      .map(([type, v]) => {
        const er = v.reach > 0 ? (v.engagement / v.reach) * 100 : 0;
        return {
          label: `${type} (${v.count})`,
          value: v.reach,
          valueText: `${formatCompactNum(v.reach)} Reach`,
          subText: `${formatPctId(er, 2)} ER`,
          accentHex: colorMap[type],
        };
      });
  }, [filteredRecords]);

  // Sorted & Paginated rows
  const sortedRecords = useMemo(() => {
    const arr = [...filteredRecords];
    const dir = sortDir === 'asc' ? 1 : -1;
    arr.sort((a, b) => {
      if (sortKey === 'dateISO') return a.dateISO.localeCompare(b.dateISO) * dir;
      if (sortKey === 'platform') return a.platform.localeCompare(b.platform) * dir;
      if (sortKey === 'name') return a.name.localeCompare(b.name) * dir;
      if (sortKey === 'erPct') return (calcMetaErPct(a) - calcMetaErPct(b)) * dir;
      return ((a[sortKey] as number) - (b[sortKey] as number)) * dir;
    });
    return arr;
  }, [filteredRecords, sortKey, sortDir]);

  const totalPages = Math.max(1, Math.ceil(sortedRecords.length / pageSize));
  const safePage = Math.min(page, totalPages);
  const paginatedRows = useMemo(() => {
    const start = (safePage - 1) * pageSize;
    return sortedRecords.slice(start, start + pageSize);
  }, [sortedRecords, safePage, pageSize]);

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) {
      setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir('desc');
    }
    setPage(1);
  };

  // Actions
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const parsed = await parseMetaExportFile(file, periodKey);
      if (parsed.records.length === 0) {
        pushToast('Tidak ditemukan baris metrik Meta yang valid pada file tersebut.', 'warning');
        return;
      }

      const nextData: MetaPeriodData = {
        periodKey,
        savedAtISO: new Date().toISOString(),
        isSeedData: false,
        clearedByUser: false,
        records: periodData.isSeedData
          ? parsed.records
          : [...parsed.records, ...periodData.records],
      };
      setPeriodData(nextData);
      await saveMetaPeriodData(nextData);
      setPage(1);
      pushToast(`Berhasil import ${parsed.records.length} baris (${parsed.detectedLabel}).`);
    } catch (err) {
      pushToast(
        err instanceof Error ? `Gagal import file Meta: ${err.message}` : 'Gagal membaca file Meta.',
        'warning'
      );
    }
  };

  const handleSave = async () => {
    const nextData: MetaPeriodData = {
      ...periodData,
      isSeedData: false,
      savedAtISO: new Date().toISOString(),
    };
    await saveMetaPeriodData(nextData);
    setPeriodData(nextData);
    pushToast(`Data Meta (FB & IG) periode ${formatPeriodLabel(periodKey)} berhasil disimpan.`);
  };

  const handleDeletePeriod = async () => {
    const cleared = await deleteMetaPeriodData(periodKey);
    setPeriodData(cleared);
    setConfirmClear(false);
    setPage(1);
    pushToast(`Data Meta periode ${formatPeriodLabel(periodKey)} telah dihapus.`, 'info');
  };

  const handleLoadSample = async () => {
    const sample = buildDefaultMetaPeriodData(periodKey);
    setPeriodData(sample);
    await saveMetaPeriodData({ ...sample, isSeedData: true });
    pushToast(`Data simulasi Meta periode ${formatPeriodLabel(periodKey)} dimuat kembali.`);
  };

  const handleExportExcel = async () => {
    const rows = sortedRecords.map((r) => ({
      Tanggal: r.dateISO,
      Sumber: r.source === 'paid' ? 'Paid Ads' : 'Konten Organik',
      Platform: r.platform,
      Tipe: r.contentType,
      'Nama Konten / Kampanye': r.name,
      Reach: r.reach,
      Impressions: r.impressions,
      Likes: r.likes,
      Comments: r.comments,
      Shares: r.shares,
      Saves: r.saves,
      'ER (%)': Number(calcMetaErPct(r).toFixed(2)),
      'Profile Visits': r.profileVisits,
      'New Follows': r.follows,
      'Link Clicks': r.linkClicks,
      'Ad Spend (Rp)': r.adSpend,
    }));

    await exportWorkbookXLSX(`Digital_Marketing_Meta_${periodKey}.xlsx`, [
      { name: 'Meta FB & IG', rows },
    ]);
    pushToast(`Laporan Meta ${formatPeriodLabel(periodKey)} berhasil diexport ke Excel.`);
  };

  const renderSortHeader = (label: string, key: SortKey, alignRight = false) => (
    <th
      className={`px-3 py-2.5 text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap select-none cursor-pointer hover:text-[#7A6A22] dark:hover:text-white ${
        alignRight ? 'text-right' : 'text-left'
      }`}
      onClick={() => toggleSort(key)}
    >
      <span className={`inline-flex items-center gap-1 ${alignRight ? 'justify-end' : ''}`}>
        {label}
        <ArrowUpDown
          className={`w-3 h-3 ${
            sortKey === key ? 'opacity-100 text-[#5C4E0E] dark:text-indigo-400' : 'opacity-40'
          }`}
        />
      </span>
    </th>
  );

  return (
    <div className="space-y-6">
      {/* Hidden File Input */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        onChange={handleFileImport}
        className="hidden"
      />

      {/* Header & Action Bar */}
      <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold tracking-tight text-[#5C4E0E] dark:text-white">
            Digital Marketing — Meta (FB &amp; IG)
          </h1>
          <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Monitoring Awareness, Reach, Impressions, Engagement (Saves &amp; Shares), Profile Visits, dan Ad Spend Meta · {formatPeriodLabel(periodKey)}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Pilih Bulan"
            value={selectedMonth}
            onChange={(e) => setSelectedMonth(Number(e.target.value))}
            className="h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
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
            className="h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
          >
            {YEAR_OPTIONS.map((y) => (
              <option key={y} value={y}>
                {y}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>+ Import Export Asli (.csv/.xlsx)</span>
          </button>

          <button
            type="button"
            onClick={() => void handleSave()}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Save className="w-3.5 h-3.5" />
            <span>Simpan Periode</span>
          </button>

          <TableRefreshButton className="h-9" />

          <button
            type="button"
            onClick={() => void handleExportExcel()}
            className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>

          {!confirmClear ? (
            <button
              type="button"
              onClick={() => setConfirmClear(true)}
              className="inline-flex items-center gap-1.5 h-9 px-3 rounded-xl bg-white dark:bg-slate-900 border border-rose-200 dark:border-rose-900/60 hover:bg-rose-50 dark:hover:bg-rose-950/40 text-rose-600 dark:text-rose-400 text-xs font-semibold transition-colors cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Hapus Data Periode</span>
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
          )}
        </div>
      </div>

      {/* Sub-tabs, Platform Filter & Search */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-xl bg-[#FDF9EC] dark:bg-slate-800/80 p-1 border border-[#E8E2CC] dark:border-slate-700">
            {(
              [
                { id: 'all', label: 'Semua' },
                { id: 'organic', label: 'Konten Organik' },
                { id: 'paid', label: 'Paid Ads' },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => {
                  setSubTab(tab.id);
                  setPage(1);
                }}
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

          <select
            aria-label="Filter Platform Meta"
            value={platformFilter}
            onChange={(e) => {
              setPlatformFilter(e.target.value as PlatformFilter);
              setPage(1);
            }}
            className="h-9 px-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
          >
            <option value="all">All Meta (IG &amp; FB)</option>
            <option value="Instagram">Instagram</option>
            <option value="Facebook">Facebook</option>
          </select>
        </div>

        <div className="relative w-full lg:w-72">
          <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => {
              setSearchQuery(e.target.value);
              setPage(1);
            }}
            placeholder="Cari konten, kampanye, tipe..."
            className="w-full h-9 pl-8 pr-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-indigo-500/40"
          />
        </div>
      </div>

      {/* 6 KPI Cards + MoM & LY Growth */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Reach</span>
            <Eye className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.reach)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {formatIntId(kpis.reach)} akun unik
          </div>
          <CrmKpiDeltaStrip curr={kpis.reach} m1={compMetaM1.reach} ly={compMetaLy.reach} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Impressions</span>
            <Layers className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.impressions)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            Freq {kpis.reach > 0 ? (kpis.impressions / kpis.reach).toFixed(2) : '0.00'}x
          </div>
          <CrmKpiDeltaStrip curr={kpis.impressions} m1={compMetaM1.impressions} ly={compMetaLy.impressions} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-[#FAF5E4] dark:bg-indigo-950/35 rounded-2xl border border-[#DDD5B8] dark:border-indigo-500/35 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-indigo-300">
            <span>Total Engagement</span>
            <Bookmark className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.totalEngagement)}
          </div>
          <div className="text-[11px] font-mono-num text-[#5C4E0E] dark:text-indigo-200">
            Saves <strong>{formatIntId(kpis.saves)}</strong> · Shares <strong>{formatIntId(kpis.shares)}</strong>
          </div>
          <CrmKpiDeltaStrip curr={kpis.totalEngagement} m1={compMetaM1.totalEngagement} ly={compMetaLy.totalEngagement} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Avg. ER (%)</span>
            <TrendingUp className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-emerald-700 dark:text-emerald-400">
            {formatPctId(kpis.avgErPct, 2)}
          </div>
          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
            Engagement / Reach
          </div>
          <CrmKpiDeltaStrip curr={kpis.avgErPct} m1={compMetaM1.avgErPct} ly={compMetaLy.avgErPct} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Profile &amp; Follows</span>
            <UserPlus className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatIntId(kpis.profileVisits)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            +{formatIntId(kpis.follows)} New Follows
          </div>
          <CrmKpiDeltaStrip curr={kpis.profileVisits} m1={compMetaM1.profileVisits} ly={compMetaLy.profileVisits} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Ad Spend</span>
            <Wallet className="w-3.5 h-3.5" />
          </div>
          <div className="text-lg font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white truncate">
            {formatRpId(kpis.adSpend)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {formatIntId(kpis.linkClicks)} Link Clicks · CPC {formatRpId(kpis.avgCpc)}
          </div>
          <CrmKpiDeltaStrip curr={kpis.adSpend} m1={compMetaM1.adSpend} ly={compMetaLy.adSpend} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} inverseColor />
        </div>
      </div>

      {/* Perbandingan Tren 3 Bulan & LY — Meta */}
      <CrmPeriodComparisonTable
        title="Perbandingan Tren 3 Bulan & LY — Meta (Instagram & Facebook)"
        periods={comparisonPeriods}
        onRefresh={() => loadPeriod(periodKey)}
        rows={[
          { id: 'meta-reach', label: 'Total Reach', format: 'int', ly: compMetaLy.reach, m2: compMetaM2.reach, m1: compMetaM1.reach, curr: kpis.reach, highlight: true },
          { id: 'meta-impr', label: 'Total Impressions', format: 'int', ly: compMetaLy.impressions, m2: compMetaM2.impressions, m1: compMetaM1.impressions, curr: kpis.impressions },
          { id: 'meta-eng', label: 'Total Engagement', subLabel: 'Likes + Comments + Shares + Saves', format: 'int', ly: compMetaLy.totalEngagement, m2: compMetaM2.totalEngagement, m1: compMetaM1.totalEngagement, curr: kpis.totalEngagement, highlight: true },
          { id: 'meta-er', label: 'Avg. Engagement Rate (ER %)', format: 'pct', ly: compMetaLy.avgErPct, m2: compMetaM2.avgErPct, m1: compMetaM1.avgErPct, curr: kpis.avgErPct },
          { id: 'meta-pv', label: 'Profile Visits', format: 'int', ly: compMetaLy.profileVisits, m2: compMetaM2.profileVisits, m1: compMetaM1.profileVisits, curr: kpis.profileVisits },
          { id: 'meta-flw', label: 'New Follows', format: 'int', ly: compMetaLy.follows, m2: compMetaM2.follows, m1: compMetaM1.follows, curr: kpis.follows },
          { id: 'meta-clk', label: 'Link Clicks', format: 'int', ly: compMetaLy.linkClicks, m2: compMetaM2.linkClicks, m1: compMetaM1.linkClicks, curr: kpis.linkClicks },
          { id: 'meta-spend', label: 'Total Ad Spend', format: 'idr', ly: compMetaLy.adSpend, m2: compMetaM2.adSpend, m1: compMetaM1.adSpend, curr: kpis.adSpend, inverseColor: true },
          { id: 'meta-cpc', label: 'Avg. CPC', format: 'idr', ly: compMetaLy.avgCpc, m2: compMetaM2.avgCpc, m1: compMetaM1.avgCpc, curr: kpis.avgCpc, inverseColor: true },
        ] as CrmComparisonMetricRow[]}
      />

      {/* 2 Charts */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <div className="lg:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Tren Reach vs. Engagement
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Pergerakan jangkauan harian dibanding total interaksi (Likes, Comments, Shares, Saves)
            </p>
          </div>
          <DualAxisTrendChart
            data={trendData}
            primaryLabel="Reach"
            secondaryLabel="Engagement"
            primaryColor="#7A6A22"
            secondaryColor="#F9A602"
          />
        </div>

        <div className="lg:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3.5">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Perbandingan Format Konten
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Distribusi Reach &amp; Engagement Rate antara Reels, Carousel, Photo, dan Kampanye
            </p>
          </div>
          <HorizontalRankBarChart items={formatComparison} />
        </div>
      </div>

      {/* Detail Table with Pagination */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        <div className="px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 bg-[#FAF5E4]/70 dark:bg-slate-900">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail Konten &amp; Kampanye Meta ({formatIntId(sortedRecords.length)} baris)
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Auto-mapping kolom dari Meta Business Suite &amp; Meta Ads Manager · Tanpa metrik omzet/ROAS
            </p>
          </div>
          <div className="flex items-center gap-2 text-xs text-[#7A6A22] dark:text-slate-400">
            <Heart className="w-3.5 h-3.5" />
            <span>Urutkan dengan klik header kolom</span>
            <TableRefreshButton size="xs" />
          </div>
        </div>

        {sortedRecords.length === 0 ? (
          <div className="p-10 text-center space-y-3">
            <p className="text-sm font-semibold text-[#5C4E0E] dark:text-slate-200">
              Belum ada data Meta pada periode {formatPeriodLabel(periodKey)}.
            </p>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Import file CSV/Excel dari Meta Business Suite atau Meta Ads Manager, atau muat data contoh.
            </p>
            <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#7A6A22] dark:bg-[#F9A602] text-white text-xs font-semibold cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Import Export Asli</span>
              </button>
              <button
                type="button"
                onClick={() => void handleLoadSample()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold cursor-pointer"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Muat Contoh Data</span>
              </button>
            </div>
          </div>
        ) : (
          <>
            <div className="overflow-x-auto">
              <table className="w-full text-xs border-collapse">
                <thead className="bg-[#DDD5B8]/55 dark:bg-slate-800/80 border-b border-[#E8E2CC] dark:border-slate-800">
                  <tr>
                    {renderSortHeader('Tanggal', 'dateISO')}
                    {renderSortHeader('Platform', 'platform')}
                    {renderSortHeader('Tipe / Nama Konten atau Kampanye', 'name')}
                    {renderSortHeader('Reach', 'reach', true)}
                    {renderSortHeader('Impressions', 'impressions', true)}
                    {renderSortHeader('Likes', 'likes', true)}
                    {renderSortHeader('Comments', 'comments', true)}
                    {renderSortHeader('Shares', 'shares', true)}
                    {renderSortHeader('Saves', 'saves', true)}
                    {renderSortHeader('ER (%)', 'erPct', true)}
                    {renderSortHeader('Profile Visits', 'profileVisits', true)}
                    {renderSortHeader('Ad Spend', 'adSpend', true)}
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F0E9D6] dark:divide-slate-800/80">
                  {paginatedRows.map((r: MetaRecord) => {
                    const er = calcMetaErPct(r);
                    return (
                      <tr
                        key={r.id}
                        className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors"
                      >
                        <td className="px-3 py-2.5 font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                          {r.dateISO}
                        </td>
                        <td className="px-3 py-2.5 whitespace-nowrap">
                          <span className="font-semibold text-[#5C4E0E] dark:text-slate-100">
                            {r.platform}
                          </span>
                          <span className="block text-[10px] text-[#7A6A22] dark:text-slate-400">
                            {r.source === 'paid' ? 'Paid Ads' : 'Organik'}
                          </span>
                        </td>
                        <td className="px-3 py-2.5 min-w-[240px] max-w-[360px]">
                          <div className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate" title={r.name}>
                            {r.name}
                          </div>
                          <div className="text-[10.5px] text-[#7A6A22] dark:text-slate-400">
                            {r.contentType}
                            {r.adSetName ? ` · ${r.adSetName}` : ''}
                          </div>
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-100">
                          {formatIntId(r.reach)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-300">
                          {formatIntId(r.impressions)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.likes)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.comments)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-indigo-300">
                          {formatIntId(r.shares)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-indigo-300">
                          {formatIntId(r.saves)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-emerald-700 dark:text-emerald-400">
                          {formatPctId(er, 2)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.profileVisits)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
                          {r.adSpend > 0 ? formatRpId(r.adSpend) : '—'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Pagination Bar */}
            <div className="px-4 py-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs text-[#7A6A22] dark:text-slate-400">
              <div className="flex items-center gap-2">
                <span>
                  Menampilkan{' '}
                  <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                    {(safePage - 1) * pageSize + 1}–{Math.min(safePage * pageSize, sortedRecords.length)}
                  </strong>{' '}
                  dari{' '}
                  <strong className="font-mono-num text-[#5C4E0E] dark:text-slate-100">
                    {formatIntId(sortedRecords.length)}
                  </strong>
                </span>
                <select
                  aria-label="Baris per halaman"
                  value={pageSize}
                  onChange={(e) => {
                    setPageSize(Number(e.target.value));
                    setPage(1);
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
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 font-semibold cursor-pointer disabled:cursor-not-allowed"
                >
                  Prev
                </button>
                <span className="px-2 font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                  {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 font-semibold cursor-pointer disabled:cursor-not-allowed"
                >
                  Next
                </button>
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
};
