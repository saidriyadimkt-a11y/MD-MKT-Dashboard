import React, { useEffect, useMemo, useState } from 'react';
import {
  CheckCircle2,
  Download,
  Eye,
  FileText,
  Image as ImageIcon,
  Instagram,
  Layers,
  Loader2,
  Palette,
  Play,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  Sparkles,
  Trash2,
  Upload,
  AlertCircle,
  Calendar,
} from 'lucide-react';
import { MonthlyReportSlideshow } from './MonthlyReportSlideshow';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { readGroupGmBudgets, readTagProductRules } from '../../utils/tagProductRules';
import {
  DEFAULT_BRAND_ASSETS,
  PPT_MONTHS_ID,
  PptBrandAssets,
  PptEventItem,
  PptMarketingManualInput,
  PptMonthlyReportData,
  buildPptMonthlyReportData,
  loadPptBrandAssets,
  loadPptCustomInsights,
  loadPptMarketingInput,
  savePptBrandAssets,
  savePptCustomInsights,
  savePptMarketingInput,
} from '../../services/pptReportDataBuilder';
import { fmtJtId, fmtPctId, generateMonthlyReportPptx } from '../../services/pptReportGenerator';
import { LA_TOTAL_SLIDES } from '../../utils/lawangAgungSlideTheme';

type ActivePptTab = 'slideshow' | 'preview' | 'insights' | 'marketing' | 'branding';

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Gagal membaca file gambar'));
    reader.readAsDataURL(file);
  });
}

export const MonthlyReportPptxView: React.FC = () => {
  const {
    branches,
    products,
    transactions,
    dailyPerfRecords,
    targets,
    itemTargets,
    histBaselines,
    isTransactionsPartial,
    loadedTxFromDateISO,
    ensureTransactionRangesLoaded,
    resolveItemHierarchy,
    hijriCalendarMap,
    dateBounds,
    pushToast,
  } = useRetailStore();

  const initialYear = Number(dateBounds.endISO.slice(0, 4)) || 2026;
  const initialMonth = Number(dateBounds.endISO.slice(5, 7)) || 11;

  const [selectedYear, setSelectedYear] = useState<number>(initialYear);
  const [selectedMonth, setSelectedMonth] = useState<number>(initialMonth);
  const [activeTab, setActiveTab] = useState<ActivePptTab>('slideshow');
  const [activeSlideNum, setActiveSlideNum] = useState<number>(1);
  const [isFullscreenSlideshow, setIsFullscreenSlideshow] = useState<boolean>(false);
  const [focusedInsightSlide, setFocusedInsightSlide] = useState<number | null>(null);

  const periodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;

  const [brandAssets, setBrandAssets] = useState<PptBrandAssets>(() => loadPptBrandAssets());
  const [marketingInput, setMarketingInput] = useState<PptMarketingManualInput>(() =>
    loadPptMarketingInput(initialYear, initialMonth)
  );
  const [customInsights, setCustomInsights] = useState<Record<number, string>>(() =>
    loadPptCustomInsights(`${initialYear}-${String(initialMonth).padStart(2, '0')}`)
  );

  const [reportData, setReportData] = useState<PptMonthlyReportData | null>(null);
  const [isBuildingData, setIsBuildingData] = useState<boolean>(true);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [exportProgress, setExportProgress] = useState<{ current: number; total: number; label: string } | null>(
    null
  );

  // Sync persisted manual marketing inputs & custom insights whenever period changes
  useEffect(() => {
    setMarketingInput(loadPptMarketingInput(selectedYear, selectedMonth));
    setCustomInsights(loadPptCustomInsights(periodKey));
  }, [selectedYear, selectedMonth, periodKey]);

  const availableYears = useMemo(() => {
    const s = new Set<number>([2024, 2025, 2026, selectedYear]);
    dailyPerfRecords.forEach((r) => {
      const y = Number(r.dateISO.slice(0, 4));
      if (y >= 2020 && y <= 2035) s.add(y);
    });
    return Array.from(s).sort((a, b) => b - a);
  }, [dailyPerfRecords, selectedYear]);

  // Ensure PostgreSQL item-level transactions are loaded for CM, LM, LY1, LY1-LM, LY2 when hydrated partially
  useEffect(() => {
    if (!isTransactionsPartial) return;
    const mkRange = (y: number, m: number) => {
      const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
      const ym = `${y}-${String(m).padStart(2, '0')}`;
      return { start: `${ym}-01`, end: `${ym}-${String(lastDay).padStart(2, '0')}` };
    };
    const lmDt = new Date(Date.UTC(selectedYear, selectedMonth - 2, 1));
    const ly1LmDt = new Date(Date.UTC(selectedYear - 1, selectedMonth - 2, 1));
    void ensureTransactionRangesLoaded([
      mkRange(selectedYear, selectedMonth),
      mkRange(lmDt.getUTCFullYear(), lmDt.getUTCMonth() + 1),
      mkRange(selectedYear - 1, selectedMonth),
      mkRange(ly1LmDt.getUTCFullYear(), ly1LmDt.getUTCMonth() + 1),
      mkRange(selectedYear - 2, selectedMonth),
    ]);
  }, [isTransactionsPartial, selectedYear, selectedMonth, ensureTransactionRangesLoaded]);

  // Build live 36-slide data model synced directly with Report Sales Perform, Report GM%, Daily Sales, Promo, Member & Marketplace
  useEffect(() => {
    let cancelled = false;
    setIsBuildingData(true);
    const timer = window.setTimeout(() => {
      void (async () => {
        try {
          const built = await buildPptMonthlyReportData({
            year: selectedYear,
            month: selectedMonth,
            branches,
            products,
            transactions,
            dailyPerfRecords,
            salesTargets: targets,
            itemTargets,
            histBaselines,
            loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
            resolveItemHierarchy,
            hijriCalendarMap,
            tagRules: readTagProductRules(),
            groupBudgets: readGroupGmBudgets(),
            marketingInput,
          });
          if (!cancelled) setReportData(built);
        } finally {
          if (!cancelled) setIsBuildingData(false);
        }
      })();
    }, 80);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [
    selectedYear,
    selectedMonth,
    branches,
    products,
    transactions,
    dailyPerfRecords,
    targets,
    itemTargets,
    histBaselines,
    isTransactionsPartial,
    loadedTxFromDateISO,
    resolveItemHierarchy,
    hijriCalendarMap,
    marketingInput,
  ]);

  const updateBrandAssets = (patch: Partial<PptBrandAssets>) => {
    setBrandAssets((prev) => {
      const next = { ...prev, ...patch };
      savePptBrandAssets(next);
      return next;
    });
  };

  const updateMarketingInput = (updater: (prev: PptMarketingManualInput) => PptMarketingManualInput) => {
    setMarketingInput((prev) => {
      const next = updater(prev);
      savePptMarketingInput(selectedYear, selectedMonth, next);
      return next;
    });
  };

  const handleUpdateInsight = (slideNum: number, text: string) => {
    setCustomInsights((prev) => {
      const next = { ...prev, [slideNum]: text };
      savePptCustomInsights(periodKey, next);
      return next;
    });
  };

  const handleResetSingleInsight = (slideNum: number) => {
    setCustomInsights((prev) => {
      const next = { ...prev };
      delete next[slideNum];
      savePptCustomInsights(periodKey, next);
      return next;
    });
  };

  const handleResetAllInsights = () => {
    setCustomInsights({});
    savePptCustomInsights(periodKey, {});
    pushToast('Seluruh narasi analisa dikembalikan ke hasil generate otomatis', 'info');
  };

  const handleAssetImageUpload = async (
    field: keyof Pick<
      PptBrandAssets,
      | 'verticalShieldLogoDataUrl'
      | 'horizontalHeaderLogoDataUrl'
      | 'darkPatternBgDataUrl'
      | 'lightContentBgDataUrl'
    >,
    file?: File
  ) => {
    if (!file) return;
    try {
      const dataUrl = await readFileAsDataUrl(file);
      updateBrandAssets({ [field]: dataUrl });
      pushToast(`Aset template "${file.name}" berhasil disimpan`, 'success');
    } catch {
      pushToast('Gagal memproses file gambar', 'warning');
    }
  };

  const handleMarketingImageUpload = async (
    field: 'instagramChartImageDataUrl' | 'instagramFeedImageDataUrl',
    file?: File
  ) => {
    if (!file) return;
    try {
      const dataUrl = await readFileAsDataUrl(file);
      updateMarketingInput((prev) => ({ ...prev, [field]: dataUrl }));
      pushToast(`Gambar "${file.name}" siap dimasukkan ke slide PPTX`, 'success');
    } catch {
      pushToast('Gagal membaca file gambar', 'warning');
    }
  };

  const handleEventPhotoUpload = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    try {
      const incoming: string[] = [];
      for (let i = 0; i < Math.min(files.length, 4); i++) {
        incoming.push(await readFileAsDataUrl(files[i]));
      }
      updateMarketingInput((prev) => ({
        ...prev,
        eventPhotoDataUrls: [...prev.eventPhotoDataUrls, ...incoming].slice(0, 4),
      }));
      pushToast(`${incoming.length} foto dokumentasi booth ditambahkan`, 'success');
    } catch {
      pushToast('Gagal memproses foto dokumentasi event', 'warning');
    }
  };

  const handleAddEventRow = () => {
    const newRow: PptEventItem = {
      id: `evt-${Date.now()}`,
      outlet: 'GAYUNGSARI',
      tanggal: `${selectedYear}-${String(selectedMonth).padStart(2, '0')}-15`,
      eventName: 'Event Manasik Travel',
      struk: 0,
      sales: 0,
      target: 0,
    };
    updateMarketingInput((prev) => ({ ...prev, events: [...prev.events, newRow] }));
  };

  const handleUpdateEventRow = (id: string, patch: Partial<PptEventItem>) => {
    updateMarketingInput((prev) => ({
      ...prev,
      events: prev.events.map((ev) => (ev.id === id ? { ...ev, ...patch } : ev)),
    }));
  };

  const handleDeleteEventRow = (id: string) => {
    updateMarketingInput((prev) => ({
      ...prev,
      events: prev.events.filter((ev) => ev.id !== id),
    }));
  };

  const handleDownloadPptx = async () => {
    if (!reportData || isExporting) return;
    setIsExporting(true);
    setExportProgress({ current: 1, total: LA_TOTAL_SLIDES, label: `Menyiapkan ${LA_TOTAL_SLIDES} slide...` });
    try {
      const mergedInsights: Record<number, string> = {
        ...reportData.autoInsights,
        ...customInsights,
      };
      const fileName = await generateMonthlyReportPptx({
        data: reportData,
        assets: brandAssets,
        insights: mergedInsights,
        onProgress: (current, total, label) => setExportProgress({ current, total, label }),
      });
      pushToast(`Berhasil mengunduh ${fileName} (${LA_TOTAL_SLIDES} Slide Widescreen 16:9)`, 'success');
    } catch (err) {
      console.error('PPTX generation failed:', err);
      pushToast('Terjadi kendala saat membuat file PPTX. Silakan coba lagi.', 'warning');
    } finally {
      setIsExporting(false);
      setExportProgress(null);
    }
  };

  const readinessStats = useMemo(() => {
    if (!reportData) return { ready: 0, partial: 0, needsInput: 0, total: LA_TOTAL_SLIDES };
    let ready = 0;
    let partial = 0;
    let needsInput = 0;
    reportData.slidesMeta.forEach((s) => {
      if (s.status === 'ready') ready += 1;
      else if (s.status === 'partial') partial += 1;
      else needsInput += 1;
    });
    return { ready, partial, needsInput, total: reportData.slidesMeta.length };
  }, [reportData]);

  const groupedSlides = useMemo(() => {
    if (!reportData) return [];
    const map = new Map<string, typeof reportData.slidesMeta>();
    reportData.slidesMeta.forEach((s) => {
      const arr = map.get(s.chapter) ?? [];
      arr.push(s);
      map.set(s.chapter, arr);
    });
    return Array.from(map.entries());
  }, [reportData]);

  const insightSlideNumbers = useMemo(
    () => (reportData ? reportData.slidesMeta.filter((s) => s.hasInsightBox) : []),
    [reportData]
  );

  const mergedInsights = useMemo<Record<number, string>>(
    () => ({
      ...(reportData?.autoInsights ?? {}),
      ...customInsights,
    }),
    [reportData, customInsights]
  );

  return (
    <div className="space-y-5">
      {/* Header Banner — Branding Lawang Agung Gold/Dark Accent */}
      <div className="rounded-2xl bg-gradient-to-r from-[#111111] via-[#1C1B18] to-[#262012] border border-[#F5B800]/40 p-5 sm:p-6 text-white shadow-lg">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="space-y-1.5">
            <div className="inline-flex items-center gap-2 px-2.5 py-1 rounded-full bg-[#F5B800]/15 border border-[#F5B800]/40 text-[#FFD700] text-[11px] font-bold tracking-wide uppercase">
              <Presentation className="w-3.5 h-3.5" />
              <span>Generator Report MD &amp; Marketing · {LA_TOTAL_SLIDES} Slide Widescreen 16:9</span>
            </div>
            <h1 className="font-display text-xl sm:text-2xl font-bold text-white tracking-tight">
              Monthly Report PPTX — {PPT_MONTHS_ID[selectedMonth - 1]} {selectedYear}
            </h1>
            <p className="text-xs sm:text-sm text-slate-300 max-w-2xl">
              Generate otomatis presentasi PowerPoint (<code className="text-[#FFD700]">.pptx</code>)
              berstandar branding Lawang Agung lengkap dengan perbandingan{' '}
              <span className="text-[#FFD700] font-semibold">LM</span>,{' '}
              <span className="text-[#FFD700] font-semibold">LY ({selectedYear - 1})</span>,{' '}
              <span className="text-[#FFD700] font-semibold">LY-2 ({selectedYear - 2})</span>,{' '}
              <span className="text-[#FFD700] font-semibold">Target</span>, dan{' '}
              <span className="text-[#FFD700] font-semibold">YTD</span>.
            </p>
          </div>

          {/* Period Picker & Primary Download Button */}
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-white/10 border border-white/15">
              <Calendar className="w-4 h-4 text-[#FFD700] shrink-0" />
              <select
                value={selectedMonth}
                onChange={(e) => setSelectedMonth(Number(e.target.value))}
                aria-label="Pilih Bulan Laporan"
                className="bg-transparent text-xs sm:text-sm font-semibold text-white focus:outline-none cursor-pointer [&>option]:text-slate-900"
              >
                {PPT_MONTHS_ID.map((mName, idx) => (
                  <option key={mName} value={idx + 1}>
                    {mName}
                  </option>
                ))}
              </select>
              <select
                value={selectedYear}
                onChange={(e) => setSelectedYear(Number(e.target.value))}
                aria-label="Pilih Tahun Laporan"
                className="bg-transparent text-xs sm:text-sm font-semibold text-[#FFD700] focus:outline-none cursor-pointer [&>option]:text-slate-900"
              >
                {availableYears.map((yr) => (
                  <option key={yr} value={yr}>
                    {yr}
                  </option>
                ))}
              </select>
            </div>

            <TableRefreshButton
              className="!bg-white/10 !border-white/20 !text-white hover:!bg-white/20"
            />

            <button
              type="button"
              disabled={isBuildingData || !reportData}
              onClick={() => setIsFullscreenSlideshow(true)}
              className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-white/15 hover:bg-white/25 disabled:opacity-60 border border-[#FFD700]/50 text-[#FFD700] font-bold text-xs sm:text-sm shadow-md transition-all cursor-pointer"
              title="Tampilkan Presentasi Slide Show Layar Penuh Tanpa Export"
            >
              <Play className="w-4 h-4 fill-current" />
              <span>Slide Show</span>
            </button>

            <button
              type="button"
              disabled={isBuildingData || isExporting || !reportData}
              onClick={handleDownloadPptx}
              className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-[#F5B800] hover:bg-[#FFD700] disabled:opacity-60 text-[#111111] font-bold text-xs sm:text-sm shadow-md transition-all cursor-pointer"
            >
              {isExporting ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin" />
                  <span>
                    {exportProgress
                      ? `Slide ${exportProgress.current}/${exportProgress.total}...`
                      : 'Menyusun PPTX...'}
                  </span>
                </>
              ) : (
                <>
                  <Download className="w-4 h-4" />
                  <span>Download .PPTX ({LA_TOTAL_SLIDES} Slide)</span>
                </>
              )}
            </button>
          </div>
        </div>

        {/* Live Data Readiness Summary Strip */}
        <div className="mt-4 pt-4 border-t border-white/10 grid grid-cols-2 sm:grid-cols-4 gap-3">
          <div className="rounded-xl bg-white/5 border border-white/10 px-3.5 py-2.5">
            <div className="text-[11px] text-slate-400">All Store MTD ({PPT_MONTHS_ID[selectedMonth - 1]})</div>
            <div className="text-sm sm:text-base font-bold font-mono-num text-[#FFD700] mt-0.5">
              {reportData ? `Rp ${fmtJtId(reportData.salesOverview[0].mtdCm.ns, 1)} Jt` : 'Memuat...'}
            </div>
            <div className="text-[10px] text-slate-300 mt-0.5">
              Achv: {reportData ? fmtPctId(reportData.salesOverview[0].achMtdNs, 1) : '-'} · GM%:{' '}
              {reportData ? fmtPctId(reportData.salesOverview[0].mtdCm.gmPct, 1) : '-'}
            </div>
          </div>

          <div className="rounded-xl bg-white/5 border border-white/10 px-3.5 py-2.5">
            <div className="text-[11px] text-slate-400">Same Store YTD {selectedYear}</div>
            <div className="text-sm sm:text-base font-bold font-mono-num text-white mt-0.5">
              {reportData ? `Rp ${fmtJtId(reportData.salesOverview[1].ytdCy.ns, 1)} Jt` : 'Memuat...'}
            </div>
            <div className="text-[10px] text-slate-300 mt-0.5">
              Achv YTD: {reportData ? fmtPctId(reportData.salesOverview[1].achYtdNs, 1) : '-'}
            </div>
          </div>

          <div className="rounded-xl bg-white/5 border border-white/10 px-3.5 py-2.5">
            <div className="text-[11px] text-slate-400">Marketplace MTD &amp; YTD</div>
            <div className="text-sm sm:text-base font-bold font-mono-num text-[#E67E22] mt-0.5">
              {reportData ? `Rp ${fmtJtId(reportData.mpOverview[0].mtdNs, 1)} Jt` : 'Memuat...'}
            </div>
            <div className="text-[10px] text-slate-300 mt-0.5">
              YTD: {reportData ? `Rp ${fmtJtId(reportData.mpOverview[0].ytdNs, 1)} Jt` : '-'}
            </div>
          </div>

          <div className="rounded-xl bg-white/5 border border-white/10 px-3.5 py-2.5">
            <div className="text-[11px] text-slate-400">Status Kelengkapan Slide</div>
            <div className="text-sm sm:text-base font-bold font-mono-num text-emerald-400 mt-0.5">
              {readinessStats.ready} / {readinessStats.total} Siap
            </div>
            <div className="text-[10px] text-slate-300 mt-0.5">
              {readinessStats.partial} parsial · {readinessStats.needsInput} input visual opsional
            </div>
          </div>
        </div>
      </div>

      {/* Workspace Navigation Tabs */}
      <div className="flex flex-wrap items-center gap-2 border-b border-[#E8E2CC] dark:border-slate-800 pb-2.5">
        {(
          [
            { id: 'slideshow', label: `Slide Show (${LA_TOTAL_SLIDES} Slide)`, icon: Presentation },
            { id: 'preview', label: `Daftar & Status ${LA_TOTAL_SLIDES} Slide`, icon: Layers },
            { id: 'insights', label: `Editor Analisa AI (${insightSlideNumbers.length} Slide)`, icon: Sparkles },
            { id: 'marketing', label: 'Input Digital Marketing (IG & Event)', icon: Instagram },
            { id: 'branding', label: 'Master Template & Branding', icon: Palette },
          ] as const
        ).map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => setActiveTab(tab.id)}
              className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl text-xs font-semibold transition-colors ${
                active
                  ? 'bg-[#111111] text-[#FFD700] dark:bg-[#F9A602] dark:text-white shadow-xs'
                  : 'bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
              }`}
            >
              <Icon className="w-3.5 h-3.5" />
              <span>{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* TAB 0: IN-APP INTERACTIVE 33-SLIDE SLIDESHOW */}
      {activeTab === 'slideshow' && (
        <div className="space-y-3">
          {isBuildingData && !reportData ? (
            <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-12 text-center text-xs text-slate-500 flex items-center justify-center gap-2">
              <Loader2 className="w-4 h-4 animate-spin text-[#E67E22]" />
              <span>Menyiapkan {LA_TOTAL_SLIDES} slide presentasi dari database dashboard...</span>
            </div>
          ) : reportData ? (
            <MonthlyReportSlideshow
              data={reportData}
              assets={brandAssets}
              insights={mergedInsights}
              initialSlide={activeSlideNum}
              onOpenFullscreenModal={(num) => {
                setActiveSlideNum(num);
                setIsFullscreenSlideshow(true);
              }}
              onEditInsight={(num) => {
                setFocusedInsightSlide(num);
                setActiveTab('insights');
              }}
              onDownloadPptx={handleDownloadPptx}
              isExporting={isExporting}
            />
          ) : null}
        </div>
      )}

      {/* FULLSCREEN PRESENTATION OVERLAY */}
      {isFullscreenSlideshow && reportData && (
        <MonthlyReportSlideshow
          data={reportData}
          assets={brandAssets}
          insights={mergedInsights}
          initialSlide={activeSlideNum}
          isFullscreenModal
          onCloseFullscreenModal={() => setIsFullscreenSlideshow(false)}
          onEditInsight={(num) => {
            setIsFullscreenSlideshow(false);
            setFocusedInsightSlide(num);
            setActiveTab('insights');
          }}
          onDownloadPptx={handleDownloadPptx}
          isExporting={isExporting}
        />
      )}

      {/* TAB 1: LIVE PREVIEW & STATUS 33 SLIDE */}
      {activeTab === 'preview' && (
        <div className="space-y-4">
          {isBuildingData && !reportData ? (
            <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-10 text-center text-xs text-slate-500 flex items-center justify-center gap-2">
              <Loader2 className="w-4 h-4 animate-spin text-[#E67E22]" />
              <span>Menghimpun data seluruh {LA_TOTAL_SLIDES} slide dari database dashboard...</span>
            </div>
          ) : (
            groupedSlides.map(([chapter, slides]) => (
              <div
                key={chapter}
                className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 overflow-hidden"
              >
                <div className="px-4 py-2.5 bg-[#FAF5E4] dark:bg-slate-800/80 border-b border-[#E8E2CC] dark:border-slate-700 flex items-center justify-between">
                  <span className="text-xs font-bold uppercase tracking-wide text-[#5C4E0E] dark:text-amber-300">
                    {chapter}
                  </span>
                  <span className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                    {slides.length} slide
                  </span>
                </div>
                <div className="divide-y divide-slate-100 dark:divide-slate-800">
                  {slides.map((s) => (
                    <div
                      key={s.slideNumber}
                      className="px-4 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2 hover:bg-slate-50/70 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <div className="flex items-start sm:items-center gap-3 min-w-0">
                        <span
                          className={`w-9 h-7 rounded-lg text-[11px] font-mono-num font-bold inline-flex items-center justify-center shrink-0 ${
                            s.sourceType === 'cover-divider'
                              ? 'bg-[#111111] text-[#FFD700]'
                              : 'bg-amber-50 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 border border-[#E8E2CC] dark:border-slate-700'
                          }`}
                        >
                          #{s.slideNumber}
                        </span>
                        <div className="min-w-0">
                          <div className="text-xs font-semibold text-slate-900 dark:text-slate-100 truncate">
                            {s.title}
                          </div>
                          <div className="text-[11px] text-slate-500 dark:text-slate-400 truncate">
                            {s.summaryHint}
                          </div>
                        </div>
                      </div>

                      <div className="flex items-center gap-2 shrink-0">
                        <span
                          className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-semibold ${
                            s.status === 'ready'
                              ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                              : s.status === 'partial'
                                ? 'bg-amber-50 text-amber-700 dark:bg-amber-950/60 dark:text-amber-300'
                                : 'bg-indigo-50 text-indigo-700 dark:bg-indigo-950/60 dark:text-indigo-300'
                          }`}
                        >
                          {s.status === 'ready' ? (
                            <CheckCircle2 className="w-3 h-3" />
                          ) : (
                            <AlertCircle className="w-3 h-3" />
                          )}
                          {s.status === 'ready'
                            ? 'Siap'
                            : s.status === 'partial'
                              ? 'Data Parsial'
                              : 'Input Manual'}
                        </span>

                        <button
                          type="button"
                          onClick={() => {
                            setActiveSlideNum(s.slideNumber);
                            setActiveTab('slideshow');
                          }}
                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#111111] text-[#FFD700] hover:bg-slate-800 text-[11px] font-semibold transition-colors cursor-pointer"
                        >
                          <Eye className="w-3 h-3" />
                          <span>Lihat Slide</span>
                        </button>

                        {s.hasInsightBox && (
                          <button
                            type="button"
                            onClick={() => {
                              setFocusedInsightSlide(s.slideNumber);
                              setActiveTab('insights');
                            }}
                            className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
                          >
                            Edit Analisa
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ))
          )}
        </div>
      )}

      {/* TAB 2: EDITOR NARASI ANALISA AI */}
      {activeTab === 'insights' && reportData && (
        <div className="space-y-4">
          <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-4 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
                <Sparkles className="w-4 h-4 text-[#E67E22]" />
                <span>Auto-Generated Executive Insight (Note / Analisa per Slide)</span>
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                Setiap kotak analisa otomatis dirangkum dari angka aktual periode{' '}
                <strong>{reportData.periodLabel}</strong>. Anda dapat menyunting teks di bawah sebelum export ke PPTX.
              </p>
            </div>
            <button
              type="button"
              onClick={handleResetAllInsights}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>Reset Semua ke Auto</span>
            </button>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {insightSlideNumbers.map((s) => {
              const isEdited = typeof customInsights[s.slideNumber] === 'string';
              const value = isEdited
                ? customInsights[s.slideNumber]
                : reportData.autoInsights[s.slideNumber] || '';
              const highlighted = focusedInsightSlide === s.slideNumber;

              return (
                <div
                  key={s.slideNumber}
                  className={`rounded-2xl bg-white dark:bg-slate-900 border p-4 space-y-2.5 transition-all ${
                    highlighted
                      ? 'border-[#F5B800] ring-2 ring-[#F5B800]/30'
                      : 'border-[#E8E2CC] dark:border-slate-800'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="px-2 py-0.5 rounded-md bg-[#111111] text-[#FFD700] text-[11px] font-mono-num font-bold shrink-0">
                        Slide {s.slideNumber}
                      </span>
                      <span className="text-xs font-bold text-slate-900 dark:text-slate-100 truncate">
                        {s.title}
                      </span>
                    </div>
                    {isEdited && (
                      <button
                        type="button"
                        onClick={() => handleResetSingleInsight(s.slideNumber)}
                        className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#E67E22] hover:underline shrink-0"
                      >
                        <RotateCcw className="w-3 h-3" />
                        <span>Auto</span>
                      </button>
                    )}
                  </div>
                  <textarea
                    rows={4}
                    value={value}
                    onChange={(e) => handleUpdateInsight(s.slideNumber, e.target.value)}
                    className="w-full rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950 px-3 py-2 text-xs text-slate-900 dark:text-slate-100 leading-relaxed focus:outline-none focus:border-[#F5B800]"
                  />
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* TAB 3: INPUT DIGITAL MARKETING (IG, GOOGLE & EVENT) */}
      {activeTab === 'marketing' && (
        <div className="space-y-5">
          {/* Slide 33: Instagram Trend YTD */}
          <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                  Slide 33 — Digital Marketing: Instagram Trend ({selectedYear})
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Isi angka Reach &amp; Account Engaged bulanan (otomatis dibuatkan grafik native di PPTX) atau upload screenshot grafik IG. Data Slide 35 (Google GMB) otomatis ditarik dari menu CRM › Digital Marketing › Google.
                </p>
              </div>
              <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#111111] text-[#FFD700] text-xs font-semibold cursor-pointer hover:opacity-90 shrink-0">
                <Upload className="w-3.5 h-3.5" />
                <span>Upload Screenshot Grafik IG</span>
                <input
                  type="file"
                  accept="image/*"
                  className="hidden"
                  onChange={(e) => void handleMarketingImageUpload('instagramChartImageDataUrl', e.target.files?.[0])}
                />
              </label>
            </div>

            {marketingInput.instagramChartImageDataUrl && (
              <div className="flex items-center gap-3 p-3 rounded-xl bg-amber-50/70 dark:bg-slate-800 border border-[#F5B800]/50">
                <img
                  src={marketingInput.instagramChartImageDataUrl}
                  alt="Preview Grafik IG"
                  className="h-20 w-36 object-contain rounded-lg bg-white border border-slate-200"
                />
                <div className="flex-1 text-xs">
                  <div className="font-semibold text-slate-900 dark:text-white">
                    Screenshot Grafik Instagram Terpasang
                  </div>
                  <div className="text-slate-500 dark:text-slate-400">
                    Gambar ini akan digunakan langsung di Slide 33.
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => updateMarketingInput((prev) => ({ ...prev, instagramChartImageDataUrl: '' }))}
                  className="p-2 rounded-lg text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            )}

            <div className="overflow-x-auto">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                    <th className="py-2 px-3 text-left">Bulan</th>
                    <th className="py-2 px-3 text-right">Reach</th>
                    <th className="py-2 px-3 text-right">Account Engaged</th>
                    <th className="py-2 px-3 text-right">Impressions</th>
                    <th className="py-2 px-3 text-right">Followers</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {marketingInput.instagramMonthly.map((row, idx) => (
                    <tr key={row.monthCode}>
                      <td className="py-1.5 px-3 font-semibold text-slate-800 dark:text-slate-200">
                        {row.monthLabel} {selectedYear}
                      </td>
                      {(['reach', 'engaged', 'impressions', 'followers'] as const).map((field) => (
                        <td key={field} className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={row[field]}
                            onChange={(e) => {
                              const val = Number(e.target.value) || 0;
                              updateMarketingInput((prev) => ({
                                ...prev,
                                instagramMonthly: prev.instagramMonthly.map((it, i) =>
                                  i === idx ? { ...it, [field]: val } : it
                                ),
                              }));
                            }}
                            className="w-28 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num text-slate-900 dark:text-slate-100"
                          />
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Slide 31: Follow & Unfollow + Grid Feed IG */}
          <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-5 grid grid-cols-1 lg:grid-cols-2 gap-5">
            <div className="space-y-3">
              <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                Slide 31 — Follow &amp; Unfollow (3 Bulan Terakhir)
              </h2>
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                    <th className="py-2 px-2.5 text-left">Bulan</th>
                    <th className="py-2 px-2.5 text-right">Follow</th>
                    <th className="py-2 px-2.5 text-right">Unfollow</th>
                    <th className="py-2 px-2.5 text-right">Net Growth</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {marketingInput.followUnfollowRows.map((row, idx) => {
                    const net = (row.follow || 0) - (row.unfollow || 0);
                    return (
                      <tr key={row.monthLabel}>
                        <td className="py-1.5 px-2.5 font-semibold text-slate-800 dark:text-slate-200">
                          {row.monthLabel}
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={row.follow}
                            onChange={(e) => {
                              const val = Number(e.target.value) || 0;
                              updateMarketingInput((prev) => ({
                                ...prev,
                                followUnfollowRows: prev.followUnfollowRows.map((it, i) =>
                                  i === idx ? { ...it, follow: val, netGrowth: val - it.unfollow } : it
                                ),
                              }));
                            }}
                            className="w-24 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={row.unfollow}
                            onChange={(e) => {
                              const val = Number(e.target.value) || 0;
                              updateMarketingInput((prev) => ({
                                ...prev,
                                followUnfollowRows: prev.followUnfollowRows.map((it, i) =>
                                  i === idx ? { ...it, unfollow: val, netGrowth: it.follow - val } : it
                                ),
                              }));
                            }}
                            className="w-24 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td
                          className={`py-1.5 px-2.5 text-right font-mono-num font-bold ${
                            net < 0 ? 'text-red-600 dark:text-rose-400' : 'text-slate-900 dark:text-emerald-400'
                          }`}
                        >
                          {net >= 0 ? '+' : ''}
                          {net.toLocaleString('id-ID')}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                  Grid Feed {brandAssets.instagramHandle}
                </h2>
                <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#111111] text-[#FFD700] text-xs font-semibold cursor-pointer">
                  <Upload className="w-3.5 h-3.5" />
                  <span>Upload Grid Feed</span>
                  <input
                    type="file"
                    accept="image/*"
                    className="hidden"
                    onChange={(e) => void handleMarketingImageUpload('instagramFeedImageDataUrl', e.target.files?.[0])}
                  />
                </label>
              </div>
              {marketingInput.instagramFeedImageDataUrl ? (
                <div className="relative rounded-xl border border-[#E8E2CC] dark:border-slate-700 p-2 bg-slate-50 dark:bg-slate-950">
                  <img
                    src={marketingInput.instagramFeedImageDataUrl}
                    alt="Instagram Feed Preview"
                    className="max-h-48 mx-auto object-contain rounded-lg"
                  />
                  <button
                    type="button"
                    onClick={() => updateMarketingInput((prev) => ({ ...prev, instagramFeedImageDataUrl: '' }))}
                    className="absolute top-2 right-2 p-1.5 rounded-lg bg-rose-600 text-white hover:bg-rose-700"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ) : (
                <div className="h-36 rounded-xl border-2 border-dashed border-slate-300 dark:border-slate-700 flex flex-col items-center justify-center text-xs text-slate-400 gap-1.5">
                  <ImageIcon className="w-6 h-6 opacity-60" />
                  <span>Belum ada screenshot grid Instagram diupload</span>
                </div>
              )}
            </div>
          </div>

          {/* Slide 32: Daftar Event Manasik + Foto Booth */}
          <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-bold text-slate-900 dark:text-white">
                  Slide 32 — Daftar Event Manasik &amp; Dokumentasi Booth
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Input daftar pelaksanaan Event Manasik (Tanggal, Outlet, Travel, Struk, Sales, Target) dan upload maksimal 4 foto booth.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex items-center gap-1.5 text-xs">
                  <span className="text-slate-500 dark:text-slate-400 font-medium">Target NS Event Total:</span>
                  <input
                    type="number"
                    min={0}
                    value={marketingInput.targetNsEventTotal}
                    onChange={(e) =>
                      updateMarketingInput((prev) => ({
                        ...prev,
                        targetNsEventTotal: Number(e.target.value) || 0,
                      }))
                    }
                    className="w-36 px-2.5 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num text-right text-xs"
                  />
                </div>
                <button
                  type="button"
                  onClick={handleAddEventRow}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#F5B800] hover:bg-[#FFD700] text-[#111111] font-bold text-xs"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Tambah Event</span>
                </button>
                <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#111111] text-[#FFD700] font-semibold text-xs cursor-pointer">
                  <Upload className="w-3.5 h-3.5" />
                  <span>Upload Foto Booth ({marketingInput.eventPhotoDataUrls.length}/4)</span>
                  <input
                    type="file"
                    accept="image/*"
                    multiple
                    className="hidden"
                    onChange={(e) => void handleEventPhotoUpload(e.target.files)}
                  />
                </label>
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                    <th className="py-2 px-2 text-center w-10">No</th>
                    <th className="py-2 px-2 text-left">Outlet</th>
                    <th className="py-2 px-2 text-left">Tanggal</th>
                    <th className="py-2 px-2 text-left">Nama Travel / Event</th>
                    <th className="py-2 px-2 text-right">Struk</th>
                    <th className="py-2 px-2 text-right">Sales (Rp)</th>
                    <th className="py-2 px-2 text-right">Target (Rp)</th>
                    <th className="py-2 px-2 text-right">Ach.%</th>
                    <th className="py-2 px-2 text-center w-10">Hapus</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {marketingInput.events.map((ev, idx) => {
                    const ach = ev.target > 0 ? (ev.sales / ev.target) * 100 : null;
                    return (
                      <tr key={ev.id}>
                        <td className="py-1.5 px-2 text-center font-mono-num">{idx + 1}</td>
                        <td className="py-1.5 px-2">
                          <input
                            type="text"
                            value={ev.outlet}
                            onChange={(e) => handleUpdateEventRow(ev.id, { outlet: e.target.value })}
                            className="w-28 px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                          />
                        </td>
                        <td className="py-1.5 px-2">
                          <input
                            type="date"
                            value={ev.tanggal}
                            onChange={(e) => handleUpdateEventRow(ev.id, { tanggal: e.target.value })}
                            className="px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td className="py-1.5 px-2">
                          <input
                            type="text"
                            value={ev.eventName}
                            onChange={(e) => handleUpdateEventRow(ev.id, { eventName: e.target.value })}
                            className="w-full min-w-[180px] px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={ev.struk}
                            onChange={(e) => handleUpdateEventRow(ev.id, { struk: Number(e.target.value) || 0 })}
                            className="w-20 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={ev.sales}
                            onChange={(e) => handleUpdateEventRow(ev.id, { sales: Number(e.target.value) || 0 })}
                            className="w-32 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          <input
                            type="number"
                            min={0}
                            value={ev.target}
                            onChange={(e) => handleUpdateEventRow(ev.id, { target: Number(e.target.value) || 0 })}
                            className="w-32 text-right px-2 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono-num"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right font-mono-num font-bold">
                          {fmtPctId(ach, 1)}
                        </td>
                        <td className="py-1.5 px-2 text-center">
                          <button
                            type="button"
                            onClick={() => handleDeleteEventRow(ev.id)}
                            className="p-1 rounded-lg text-slate-400 hover:text-rose-600"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {marketingInput.eventPhotoDataUrls.length > 0 && (
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 pt-2">
                {marketingInput.eventPhotoDataUrls.map((src, idx) => (
                  <div
                    key={idx}
                    className="relative rounded-xl overflow-hidden border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 h-28"
                  >
                    <img src={src} alt={`Booth Event ${idx + 1}`} className="w-full h-full object-cover" />
                    <button
                      type="button"
                      onClick={() =>
                        updateMarketingInput((prev) => ({
                          ...prev,
                          eventPhotoDataUrls: prev.eventPhotoDataUrls.filter((_, i) => i !== idx),
                        }))
                      }
                      className="absolute top-1.5 right-1.5 p-1 rounded-lg bg-rose-600 text-white hover:bg-rose-700"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* TAB 4: MASTER TEMPLATE & BRANDING ASET */}
      {activeTab === 'branding' && (
        <div className="space-y-5">
          {/* Palette & Identity Info */}
          <div className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h2 className="text-sm font-bold text-slate-900 dark:text-white flex items-center gap-2">
                  <FileText className="w-4 h-4 text-[#E67E22]" />
                  <span>Identitas Slide &amp; Palet Warna Standar Lawang Agung</span>
                </h2>
                <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                  Aset gambar yang diupload tersimpan otomatis di browser dan langsung dipakai pada seluruh {LA_TOTAL_SLIDES} slide. Jika kosong, generator menggunakan logo &amp; pola geometris vektor bawaan.
                </p>
              </div>
              <button
                type="button"
                onClick={() => {
                  setBrandAssets({ ...DEFAULT_BRAND_ASSETS });
                  savePptBrandAssets({ ...DEFAULT_BRAND_ASSETS });
                  pushToast('Pengaturan template dikembalikan ke bawaan Lawang Agung', 'info');
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Reset Default</span>
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-400 mb-1">
                  Nama Perusahaan (Footer &amp; Header)
                </label>
                <input
                  type="text"
                  value={brandAssets.companyName}
                  onChange={(e) => updateBrandAssets({ companyName: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-400 mb-1">
                  Subjudul Cover (Prepared By)
                </label>
                <input
                  type="text"
                  value={brandAssets.preparedByText}
                  onChange={(e) => updateBrandAssets({ preparedByText: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 dark:text-slate-400 mb-1">
                  Handle Instagram (Slide 33–34)
                </label>
                <input
                  type="text"
                  value={brandAssets.instagramHandle}
                  onChange={(e) => updateBrandAssets({ instagramHandle: e.target.value })}
                  className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-xs"
                />
              </div>
            </div>

            {/* Color Swatches */}
            <div className="flex flex-wrap items-center gap-2 pt-1">
              {[
                { name: 'Hitam Pekat', hex: '#111111' },
                { name: 'Kuning Emas', hex: '#F5B800' },
                { name: 'Terracotta', hex: '#E67E22' },
                { name: 'Putih Konten', hex: '#FFFFFF' },
                { name: 'Zebra Tabel', hex: '#F4F6F8' },
                { name: 'Grand Total', hex: '#FFF3CD' },
              ].map((sw) => (
                <div
                  key={sw.hex}
                  className="inline-flex items-center gap-2 px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 text-[11px]"
                >
                  <span
                    className="w-4 h-4 rounded border border-slate-300"
                    style={{ backgroundColor: sw.hex }}
                  />
                  <span className="font-semibold text-slate-700 dark:text-slate-200">{sw.name}</span>
                  <span className="font-mono-num text-slate-400">{sw.hex}</span>
                </div>
              ))}
            </div>
          </div>

          {/* 4 Master Asset Uploaders */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            {(
              [
                {
                  field: 'verticalShieldLogoDataUrl',
                  title: '1. Logo Vertical Shield Lawang Agung',
                  desc: `Digunakan di Cover (Slide 1), seluruh Section Divider, dan Closing Slide (Slide ${LA_TOTAL_SLIDES}).`,
                  darkPreview: true,
                },
                {
                  field: 'horizontalHeaderLogoDataUrl',
                  title: '2. Header Horizontal Logo',
                  desc: 'Tampil di pojok kanan atas setiap slide konten ("Lawang Agung | PUSAT KURMA & OLEH-OLEH HAJI/UMROH").',
                  darkPreview: false,
                },
                {
                  field: 'darkPatternBgDataUrl',
                  title: '3. Background Pattern Hitam Geometris',
                  desc: 'Latar belakang Cover, Section Divider, dan Closing Slide (16:9).',
                  darkPreview: true,
                },
                {
                  field: 'lightContentBgDataUrl',
                  title: '4. Background Slide Konten Putih (Opsional)',
                  desc: 'Latar belakang putih bersih / watermark halus untuk slide tabel data.',
                  darkPreview: false,
                },
              ] as const
            ).map((item) => {
              const currentSrc = brandAssets[item.field];
              return (
                <div
                  key={item.field}
                  className="rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div>
                      <div className="text-xs font-bold text-slate-900 dark:text-white">{item.title}</div>
                      <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">{item.desc}</div>
                    </div>
                    <label className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-[#111111] text-[#FFD700] text-[11px] font-semibold cursor-pointer shrink-0">
                      <Upload className="w-3 h-3" />
                      <span>Upload</span>
                      <input
                        type="file"
                        accept="image/*"
                        className="hidden"
                        onChange={(e) => void handleAssetImageUpload(item.field, e.target.files?.[0])}
                      />
                    </label>
                  </div>

                  <div
                    className={`h-32 rounded-xl border border-dashed border-slate-300 dark:border-slate-700 flex items-center justify-center relative overflow-hidden ${
                      item.darkPreview ? 'bg-[#111111]' : 'bg-slate-50 dark:bg-slate-950'
                    }`}
                  >
                    {currentSrc ? (
                      <>
                        <img
                          src={currentSrc}
                          alt={item.title}
                          className="max-h-28 max-w-full object-contain"
                        />
                        <button
                          type="button"
                          onClick={() => updateBrandAssets({ [item.field]: '' })}
                          className="absolute top-2 right-2 p-1.5 rounded-lg bg-rose-600 text-white hover:bg-rose-700"
                          title="Hapus gambar"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </>
                    ) : (
                      <div className="text-center text-[11px] text-slate-400 px-4">
                        Menggunakan desain vektor bawaan Lawang Agung (upload PNG/JPG untuk menimpa)
                      </div>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
};
