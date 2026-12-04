import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowUpDown,
  CheckCircle2,
  Clock,
  Download,
  Eye,
  Heart,
  Play,
  RotateCcw,
  Save,
  Search,
  Trash2,
  Upload,
  UserPlus,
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
  TikTokPeriodData,
  TikTokRecord,
  buildDefaultTikTokPeriodData,
  calcTikTokEngagement,
  calcTikTokErPct,
  deleteTikTokPeriodData,
  formatCompactNum,
  formatIntId,
  formatPctId,
  formatRpId,
  loadTikTokPeriodData,
  parseTikTokExportFile,
  saveTikTokPeriodData,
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
type SortKey =
  | 'dateISO'
  | 'title'
  | 'videoViews'
  | 'avgWatchTimeSec'
  | 'fullVideoWatchedPct'
  | 'likes'
  | 'comments'
  | 'shares'
  | 'erPct'
  | 'newFollowers';

function getDefaultYearMonth(): { year: number; month: number } {
  const now = new Date();
  const y = now.getFullYear();
  return {
    year: YEAR_OPTIONS.includes(y) ? y : 2026,
    month: now.getMonth() + 1,
  };
}

export const DigitalMarketingTikTokView: React.FC = () => {
  const { pushToast } = useRetailStore();
  const defaults = useMemo(() => getDefaultYearMonth(), []);
  const [selectedYear, setSelectedYear] = useState<number>(defaults.year);
  const [selectedMonth, setSelectedMonth] = useState<number>(defaults.month);
  const [subTab, setSubTab] = useState<SubTab>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [sortKey, setSortKey] = useState<SortKey>('videoViews');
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

  const [periodData, setPeriodData] = useState<TikTokPeriodData>(() =>
    buildDefaultTikTokPeriodData(periodKey)
  );
  const [comparePeriodsData, setComparePeriodsData] = useState<{
    ly: TikTokPeriodData;
    m2: TikTokPeriodData;
    m1: TikTokPeriodData;
  }>(() => ({
    ly: buildDefaultTikTokPeriodData(comparisonPeriods.lyKey),
    m2: buildDefaultTikTokPeriodData(comparisonPeriods.m2Key),
    m1: buildDefaultTikTokPeriodData(comparisonPeriods.m1Key),
  }));

  const loadPeriod = useCallback(async (targetKey: string) => {
    const [yStr, mStr] = targetKey.split('-');
    const cp = resolveCrmComparisonPeriods(Number(yStr) || selectedYear, Number(mStr) || selectedMonth);
    const res = await globalLoading.track('Memuat Data TikTok...', async (setProgress) => {
      setProgress(25);
      const [curr, m1, m2, ly] = await Promise.all([
        loadTikTokPeriodData(targetKey),
        loadTikTokPeriodData(cp.m1Key),
        loadTikTokPeriodData(cp.m2Key),
        loadTikTokPeriodData(cp.lyKey),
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

  const filteredRecords = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return periodData.records.filter((r) => {
      if (subTab !== 'all' && r.source !== subTab) return false;
      if (q) {
        const hay = `${r.title} ${r.adGroupName || ''} ${r.dateISO}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [periodData.records, subTab, searchQuery]);

  // KPIs (STRICTLY NON-SALES: Video Views, Reach, Engagement, Avg Watch Time, Full Video %, New Followers)
  const kpis = useMemo(() => {
    let totalViews = 0;
    let totalReach = 0;
    let totalLikes = 0;
    let totalComments = 0;
    let totalShares = 0;
    let totalSaves = 0;
    let weightedWatchSec = 0;
    let weightedFullPct = 0;
    let watchDenom = 0;
    let newFollowers = 0;
    let adSpend = 0;

    for (const r of filteredRecords) {
      totalViews += r.videoViews;
      totalReach += r.reach;
      totalLikes += r.likes;
      totalComments += r.comments;
      totalShares += r.shares;
      totalSaves += r.saves;
      newFollowers += r.newFollowers;
      adSpend += r.adSpend;
      const weight = Math.max(1, r.videoViews);
      if (r.avgWatchTimeSec > 0 || r.fullVideoWatchedPct > 0) {
        weightedWatchSec += r.avgWatchTimeSec * weight;
        weightedFullPct += r.fullVideoWatchedPct * weight;
        watchDenom += weight;
      }
    }

    const totalEngagement = totalLikes + totalComments + totalShares + totalSaves;
    const avgWatchTimeSec = watchDenom > 0 ? weightedWatchSec / watchDenom : 0;
    const fullVideoPct = watchDenom > 0 ? weightedFullPct / watchDenom : 0;
    const avgErPct = totalViews > 0 ? (totalEngagement / totalViews) * 100 : 0;

    return {
      totalViews,
      totalReach,
      totalEngagement,
      totalShares,
      avgWatchTimeSec,
      fullVideoPct,
      newFollowers,
      avgErPct,
      adSpend,
    };
  }, [filteredRecords]);

  const summarizeTikTokPeriod = useCallback(
    (pdata: TikTokPeriodData) => {
      const q = searchQuery.trim().toLowerCase();
      let totalViews = 0;
      let totalReach = 0;
      let totalLikes = 0;
      let totalComments = 0;
      let totalShares = 0;
      let totalSaves = 0;
      let weightedWatchSec = 0;
      let weightedFullPct = 0;
      let watchDenom = 0;
      let newFollowers = 0;
      let adSpend = 0;

      for (const r of pdata.records) {
        if (subTab !== 'all' && r.source !== subTab) continue;
        if (q) {
          const hay = `${r.title} ${r.adGroupName || ''} ${r.dateISO}`.toLowerCase();
          if (!hay.includes(q)) continue;
        }
        totalViews += r.videoViews;
        totalReach += r.reach;
        totalLikes += r.likes;
        totalComments += r.comments;
        totalShares += r.shares;
        totalSaves += r.saves;
        newFollowers += r.newFollowers;
        adSpend += r.adSpend;
        const weight = Math.max(1, r.videoViews);
        if (r.avgWatchTimeSec > 0 || r.fullVideoWatchedPct > 0) {
          weightedWatchSec += r.avgWatchTimeSec * weight;
          weightedFullPct += r.fullVideoWatchedPct * weight;
          watchDenom += weight;
        }
      }

      const totalEngagement = totalLikes + totalComments + totalShares + totalSaves;
      const avgWatchTimeSec = watchDenom > 0 ? weightedWatchSec / watchDenom : 0;
      const fullVideoPct = watchDenom > 0 ? weightedFullPct / watchDenom : 0;
      const avgErPct = totalViews > 0 ? (totalEngagement / totalViews) * 100 : 0;

      return {
        totalViews,
        totalReach,
        totalEngagement,
        avgWatchTimeSec,
        fullVideoPct,
        newFollowers,
        avgErPct,
        adSpend,
      };
    },
    [subTab, searchQuery]
  );

  const compTtLy = useMemo(
    () => summarizeTikTokPeriod(comparePeriodsData.ly),
    [summarizeTikTokPeriod, comparePeriodsData.ly]
  );
  const compTtM2 = useMemo(
    () => summarizeTikTokPeriod(comparePeriodsData.m2),
    [summarizeTikTokPeriod, comparePeriodsData.m2]
  );
  const compTtM1 = useMemo(
    () => summarizeTikTokPeriod(comparePeriodsData.m1),
    [summarizeTikTokPeriod, comparePeriodsData.m1]
  );

  // Chart 1: Video Views vs. New Followers
  const trendData: DualTrendPoint[] = useMemo(() => {
    const byDate = new Map<string, { views: number; followers: number }>();
    for (const r of filteredRecords) {
      const k = r.dateISO.slice(0, 10);
      const cur = byDate.get(k) ?? { views: 0, followers: 0 };
      cur.views += r.videoViews;
      cur.followers += r.newFollowers;
      byDate.set(k, cur);
    }
    return Array.from(byDate.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([dateISO, v]) => ({
        label: dateISO.slice(8, 10) + '/' + dateISO.slice(5, 7),
        primary: v.views,
        secondary: v.followers,
      }));
  }, [filteredRecords]);

  // Chart 2: Top 5 Video Terbaik berdasarkan Views & Full Video Watched %
  const topVideos: RankBarItem[] = useMemo(() => {
    return [...filteredRecords]
      .sort((a, b) => b.videoViews - a.videoViews)
      .slice(0, 5)
      .map((r, idx) => ({
        label: `#${idx + 1} ${r.title}`,
        value: r.videoViews,
        valueText: `${formatCompactNum(r.videoViews)} Views`,
        subText: `Full ${formatPctId(r.fullVideoWatchedPct, 1)} · ${r.avgWatchTimeSec.toFixed(1)} dtk`,
        accentHex: idx === 0 ? '#F9A602' : idx === 1 ? '#7A6A22' : undefined,
      }));
  }, [filteredRecords]);

  // Sorted & Paginated table
  const sortedRecords = useMemo(() => {
    const arr = [...filteredRecords];
    const dir = sortDir === 'asc' ? 1 : -1;
    arr.sort((a, b) => {
      if (sortKey === 'dateISO') return a.dateISO.localeCompare(b.dateISO) * dir;
      if (sortKey === 'title') return a.title.localeCompare(b.title) * dir;
      if (sortKey === 'erPct') return (calcTikTokErPct(a) - calcTikTokErPct(b)) * dir;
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

  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const parsed = await parseTikTokExportFile(file, periodKey);
      if (parsed.records.length === 0) {
        pushToast('Tidak ditemukan baris metrik TikTok yang valid pada file tersebut.', 'warning');
        return;
      }

      const nextData: TikTokPeriodData = {
        periodKey,
        savedAtISO: new Date().toISOString(),
        isSeedData: false,
        clearedByUser: false,
        records: periodData.isSeedData
          ? parsed.records
          : [...parsed.records, ...periodData.records],
      };
      setPeriodData(nextData);
      await saveTikTokPeriodData(nextData);
      setPage(1);
      pushToast(`Berhasil import ${parsed.records.length} baris (${parsed.detectedLabel}).`);
    } catch (err) {
      pushToast(
        err instanceof Error
          ? `Gagal import file TikTok: ${err.message}`
          : 'Gagal membaca file TikTok.',
        'warning'
      );
    }
  };

  const handleSave = async () => {
    const nextData: TikTokPeriodData = {
      ...periodData,
      isSeedData: false,
      savedAtISO: new Date().toISOString(),
    };
    await saveTikTokPeriodData(nextData);
    setPeriodData(nextData);
    pushToast(`Data TikTok periode ${formatPeriodLabel(periodKey)} berhasil disimpan.`);
  };

  const handleDeletePeriod = async () => {
    const cleared = await deleteTikTokPeriodData(periodKey);
    setPeriodData(cleared);
    setConfirmClear(false);
    setPage(1);
    pushToast(`Data TikTok periode ${formatPeriodLabel(periodKey)} telah dihapus.`, 'info');
  };

  const handleLoadSample = async () => {
    const sample = buildDefaultTikTokPeriodData(periodKey);
    setPeriodData(sample);
    await saveTikTokPeriodData({ ...sample, isSeedData: true });
    pushToast(`Data simulasi TikTok periode ${formatPeriodLabel(periodKey)} dimuat kembali.`);
  };

  const handleExportExcel = async () => {
    const rows = sortedRecords.map((r) => ({
      Tanggal: r.dateISO,
      Sumber: r.source === 'paid' ? 'TikTok Ads' : 'Video Organik',
      'Judul Video / Kampanye': r.title,
      'Video Views': r.videoViews,
      Reach: r.reach,
      'Avg. Watch Time (dtk)': r.avgWatchTimeSec,
      'Full Video (%)': r.fullVideoWatchedPct,
      Likes: r.likes,
      Comments: r.comments,
      Shares: r.shares,
      'ER (%)': Number(calcTikTokErPct(r).toFixed(2)),
      'New Followers': r.newFollowers,
      'Ad Spend (Rp)': r.adSpend,
    }));

    await exportWorkbookXLSX(`Digital_Marketing_TikTok_${periodKey}.xlsx`, [
      { name: 'TikTok Performance', rows },
    ]);
    pushToast(`Laporan TikTok ${formatPeriodLabel(periodKey)} berhasil diexport ke Excel.`);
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
            Digital Marketing — TikTok
          </h1>
          <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Monitoring Video Views, Retensi Tontonan (Avg. Watch Time &amp; Full Video %), Engagement, dan Pertumbuhan Followers · {formatPeriodLabel(periodKey)}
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

      {/* Sub-tabs & Search */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="inline-flex rounded-xl bg-[#FDF9EC] dark:bg-slate-800/80 p-1 border border-[#E8E2CC] dark:border-slate-700 w-fit">
          {(
            [
              { id: 'all', label: 'Semua' },
              { id: 'organic', label: 'Video Organik' },
              { id: 'paid', label: 'TikTok Ads' },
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

        <div className="relative w-full lg:w-72">
          <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => {
              setSearchQuery(e.target.value);
              setPage(1);
            }}
            placeholder="Cari judul video atau kampanye..."
            className="w-full h-9 pl-8 pr-3 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-indigo-500/40"
          />
        </div>
      </div>

      {/* 6 KPI Cards + MoM & LY Growth */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Video Views</span>
            <Play className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.totalViews)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {formatIntId(kpis.totalViews)} tayangan
          </div>
          <CrmKpiDeltaStrip curr={kpis.totalViews} m1={compTtM1.totalViews} ly={compTtLy.totalViews} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Reach</span>
            <Eye className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.totalReach)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            {formatIntId(kpis.totalReach)} penonton unik
          </div>
          <CrmKpiDeltaStrip curr={kpis.totalReach} m1={compTtM1.totalReach} ly={compTtLy.totalReach} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Total Engagement</span>
            <Heart className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {formatCompactNum(kpis.totalEngagement)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
            ER {formatPctId(kpis.avgErPct, 2)} · Shares {formatIntId(kpis.totalShares)}
          </div>
          <CrmKpiDeltaStrip curr={kpis.totalEngagement} m1={compTtM1.totalEngagement} ly={compTtLy.totalEngagement} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>Avg. Watch Time</span>
            <Clock className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            {kpis.avgWatchTimeSec.toFixed(1)}{' '}
            <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">dtk</span>
          </div>
          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
            Rata-rata durasi tonton
          </div>
          <CrmKpiDeltaStrip curr={kpis.avgWatchTimeSec} m1={compTtM1.avgWatchTimeSec} ly={compTtLy.avgWatchTimeSec} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-[#FAF5E4] dark:bg-indigo-950/35 rounded-2xl border border-[#DDD5B8] dark:border-indigo-500/35 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#5C4E0E] dark:text-indigo-300">
            <span>Watched Full Video</span>
            <CheckCircle2 className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-emerald-700 dark:text-emerald-400">
            {formatPctId(kpis.fullVideoPct, 1)}
          </div>
          <div className="text-[11px] text-[#5C4E0E] dark:text-indigo-200">
            Rasio retensi selesai tonton
          </div>
          <CrmKpiDeltaStrip curr={kpis.fullVideoPct} m1={compTtM1.fullVideoPct} ly={compTtLy.fullVideoPct} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-1.5">
          <div className="flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
            <span>New Followers</span>
            <UserPlus className="w-3.5 h-3.5" />
          </div>
          <div className="text-xl font-bold font-mono-num tabular-nums text-[#5C4E0E] dark:text-white">
            +{formatIntId(kpis.newFollowers)}
          </div>
          <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
            {kpis.adSpend > 0 ? `Ad Spend ${formatRpId(kpis.adSpend)}` : 'Pertumbuhan audiens'}
          </div>
          <CrmKpiDeltaStrip curr={kpis.newFollowers} m1={compTtM1.newFollowers} ly={compTtLy.newFollowers} m1Label={comparisonPeriods.m1Label} lyLabel={comparisonPeriods.lyLabel} />
        </div>
      </div>

      {/* Perbandingan Tren 3 Bulan & LY — TikTok */}
      <CrmPeriodComparisonTable
        title="Perbandingan Tren 3 Bulan & LY — TikTok"
        periods={comparisonPeriods}
        onRefresh={() => loadPeriod(periodKey)}
        rows={[
          { id: 'tt-views', label: 'Total Video Views', format: 'int', ly: compTtLy.totalViews, m2: compTtM2.totalViews, m1: compTtM1.totalViews, curr: kpis.totalViews, highlight: true },
          { id: 'tt-reach', label: 'Total Reach', format: 'int', ly: compTtLy.totalReach, m2: compTtM2.totalReach, m1: compTtM1.totalReach, curr: kpis.totalReach },
          { id: 'tt-eng', label: 'Total Engagement', subLabel: 'Likes + Comments + Shares + Saves', format: 'int', ly: compTtLy.totalEngagement, m2: compTtM2.totalEngagement, m1: compTtM1.totalEngagement, curr: kpis.totalEngagement, highlight: true },
          { id: 'tt-er', label: 'Avg. Engagement Rate (ER %)', format: 'pct', ly: compTtLy.avgErPct, m2: compTtM2.avgErPct, m1: compTtM1.avgErPct, curr: kpis.avgErPct },
          { id: 'tt-watch', label: 'Avg. Watch Time', format: 'sec', ly: compTtLy.avgWatchTimeSec, m2: compTtM2.avgWatchTimeSec, m1: compTtM1.avgWatchTimeSec, curr: kpis.avgWatchTimeSec },
          { id: 'tt-full', label: 'Watched Full Video (%)', format: 'pct', ly: compTtLy.fullVideoPct, m2: compTtM2.fullVideoPct, m1: compTtM1.fullVideoPct, curr: kpis.fullVideoPct },
          { id: 'tt-flw', label: 'New Followers', format: 'int', ly: compTtLy.newFollowers, m2: compTtM2.newFollowers, m1: compTtM1.newFollowers, curr: kpis.newFollowers },
          { id: 'tt-spend', label: 'Total Ad Spend', format: 'idr', ly: compTtLy.adSpend, m2: compTtM2.adSpend, m1: compTtM1.adSpend, curr: kpis.adSpend, inverseColor: true },
        ] as CrmComparisonMetricRow[]}
      />

      {/* 2 Charts */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <div className="lg:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Tren Video Views vs. New Followers
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Korelasi lonjakan tayangan video terhadap pertumbuhan pengikut baru TikTok
            </p>
          </div>
          <DualAxisTrendChart
            data={trendData}
            primaryLabel="Video Views"
            secondaryLabel="New Followers"
            primaryColor="#7A6A22"
            secondaryColor="#EC4899"
          />
        </div>

        <div className="lg:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3.5">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Top 5 Video Terbaik
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Peringkat konten tertinggi berdasarkan Video Views &amp; Full Video Watched (%)
            </p>
          </div>
          <HorizontalRankBarChart items={topVideos} />
        </div>
      </div>

      {/* Paginated Detail Table */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        <div className="px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2 bg-[#FAF5E4]/70 dark:bg-slate-900">
          <div>
            <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
              Detail Video &amp; Kampanye TikTok ({formatIntId(sortedRecords.length)} baris)
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Auto-mapping kolom dari TikTok Studio &amp; TikTok Ads Manager · Fokus awareness &amp; retensi
            </p>
          </div>
          <TableRefreshButton size="xs" />
        </div>

        {sortedRecords.length === 0 ? (
          <div className="p-10 text-center space-y-3">
            <p className="text-sm font-semibold text-[#5C4E0E] dark:text-slate-200">
              Belum ada data TikTok pada periode {formatPeriodLabel(periodKey)}.
            </p>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Import file CSV/Excel dari TikTok Studio atau TikTok Ads Manager, atau muat data contoh.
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
                    {renderSortHeader('Judul Video / Kampanye', 'title')}
                    {renderSortHeader('Video Views', 'videoViews', true)}
                    {renderSortHeader('Avg. Watch Time', 'avgWatchTimeSec', true)}
                    {renderSortHeader('Full Video (%)', 'fullVideoWatchedPct', true)}
                    {renderSortHeader('Likes', 'likes', true)}
                    {renderSortHeader('Comments', 'comments', true)}
                    {renderSortHeader('Shares', 'shares', true)}
                    {renderSortHeader('ER (%)', 'erPct', true)}
                    {renderSortHeader('New Followers', 'newFollowers', true)}
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F0E9D6] dark:divide-slate-800/80">
                  {paginatedRows.map((r: TikTokRecord) => {
                    const er = calcTikTokErPct(r);
                    return (
                      <tr
                        key={r.id}
                        className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors"
                      >
                        <td className="px-3 py-2.5 font-mono-num text-[#7A6A22] dark:text-slate-400 whitespace-nowrap">
                          {r.dateISO}
                        </td>
                        <td className="px-3 py-2.5 min-w-[260px] max-w-[380px]">
                          <div className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate" title={r.title}>
                            {r.title}
                          </div>
                          <div className="text-[10.5px] text-[#7A6A22] dark:text-slate-400">
                            {r.source === 'paid' ? 'TikTok Ads' : 'Video Organik'}
                            {r.adGroupName ? ` · ${r.adGroupName}` : ''}
                            {r.adSpend > 0 ? ` · Spend ${formatRpId(r.adSpend)}` : ''}
                          </div>
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-100">
                          {formatIntId(r.videoViews)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {r.avgWatchTimeSec.toFixed(1)} dtk
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-indigo-300">
                          {formatPctId(r.fullVideoWatchedPct, 1)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.likes)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.comments)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#5C4E0E] dark:text-slate-200">
                          {formatIntId(r.shares)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-emerald-700 dark:text-emerald-400">
                          {formatPctId(er, 2)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-100">
                          +{formatIntId(r.newFollowers)}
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
