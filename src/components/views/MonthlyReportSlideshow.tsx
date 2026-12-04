import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Download,
  Edit3,
  Grid,
  Loader2,
  Maximize2,
  Minimize2,
  Pause,
  Play,
  Presentation,
  X,
} from 'lucide-react';
import {
  PPT_MONTHS_ID,
  PPT_MONTHS_SHORT,
  PptBrandAssets,
  PptMonthlyReportData,
  PptSectionActionPlan,
  PromoSkuDetailRow,
  RANGE_BELANJA_KEYS,
} from '../../services/pptReportDataBuilder';
import { fmtJtId, fmtNumId, fmtPctId } from '../../services/pptReportGenerator';
import {
  LA_COLORS,
  LA_TOC_CHAPTERS,
  LA_TOTAL_SLIDES,
  computeAdaptiveTableSizing,
  getDefaultClosingBgDataUrl,
  getDefaultContentBgDataUrl,
  getDefaultCoverBgDataUrl,
  getDefaultHorizontalHeaderLogoDataUrl,
  getDefaultTocBgDataUrl,
  getDefaultVerticalShieldLogoDataUrl,
  getShortMonthEnOrId,
} from '../../utils/lawangAgungSlideTheme';
import { calcCrmGrowthPct, formatCrmGrowthPct } from '../../utils/crmComparisonHelper';

const VIRTUAL_W = 1280;
const VIRTUAL_H = 720;

interface SlideshowProps {
  data: PptMonthlyReportData;
  assets: PptBrandAssets;
  insights: Record<number, string>;
  initialSlide?: number; // 1-based (1..36)
  isFullscreenModal?: boolean;
  onCloseFullscreenModal?: () => void;
  onOpenFullscreenModal?: (slideNum: number) => void;
  onEditInsight?: (slideNum: number) => void;
  onDownloadPptx?: () => void;
  isExporting?: boolean;
}

function fmtOverviewJt(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  if (Math.abs(val) < 1000) return '-';
  return Math.round(val / 1_000_000).toLocaleString('id-ID');
}

function fmtOverviewPct(val: number | null | undefined, decimals = 1): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  if (Math.abs(val) < 1e-6) return '-';
  return `${val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  })}%`;
}

function isNegVal(text: string): boolean {
  const t = text.trim();
  return t.startsWith('-') && t !== '-' && /\d/.test(t);
}

// ==================== SHARED SLIDE FRAME (EXACT PDF CHROME) ====================

const ContentSlideFrame: React.FC<{
  bannerTitle: string;
  bannerWidth?: number;
  assets: PptBrandAssets;
  contentBgUrl: string;
  headerLogoUrl: string;
  children: React.ReactNode;
}> = ({ bannerTitle, bannerWidth = 765, assets, contentBgUrl, headerLogoUrl, children }) => {
  const bg = assets.lightContentBgDataUrl || contentBgUrl;
  const logo = assets.horizontalHeaderLogoDataUrl || headerLogoUrl;

  return (
    <div
      className="relative w-full h-full overflow-hidden select-none"
      style={{
        width: VIRTUAL_W,
        height: VIRTUAL_H,
        backgroundColor: `#${LA_COLORS.contentBg}`,
        backgroundImage: bg ? `url("${bg}")` : undefined,
        backgroundSize: 'cover',
        backgroundPosition: 'center',
        fontFamily: 'Calibri, "Segoe UI", Arial, sans-serif',
        color: '#111111',
      }}
    >
      {/* Top-Left Pure Black Flush Banner with Bright Yellow Title (EXACT PDF) */}
      <div
        className="absolute flex items-center"
        style={{
          left: 0,
          top: 26,
          width: bannerWidth,
          height: 76,
          backgroundColor: '#000000',
          paddingLeft: 14,
          paddingRight: 18,
        }}
      >
        <span
          className="font-bold tracking-tight truncate"
          style={{
            color: `#${LA_COLORS.yellowBanner}`,
            fontSize: bannerTitle.length > 42 ? 32 : bannerTitle.length > 32 ? 38 : 44,
            lineHeight: 1.08,
          }}
        >
          {bannerTitle}
        </span>
      </div>

      {/* Top-Right Lawang Agung Horizontal Header Logo (EXACT PDF) */}
      <div
        className="absolute flex items-center justify-end"
        style={{
          top: 22,
          right: 22,
          height: 74,
          maxWidth: 420,
        }}
      >
        {logo ? (
          <img
            src={logo}
            alt="Lawang Agung Pusat Kurma"
            style={{ height: 68, width: 'auto', objectFit: 'contain' }}
          />
        ) : null}
      </div>

      {/* Content Area — Unified Black Header & Black Total Table Theme (Matches Slides 9 & 10) */}
      <style>{`
        [data-la-slide-body="true"] table thead th {
          background-color: #000000 !important;
          color: #FFFFFF !important;
          border-color: #3F3F46 !important;
        }
        [data-la-slide-body="true"] table tr[data-total-row="true"],
        [data-la-slide-body="true"] table tr[data-total-row="true"] td {
          background-color: #000000 !important;
          color: #FFFFFF !important;
          font-weight: 700 !important;
          border-color: #3F3F46 !important;
        }
        [data-la-slide-body="true"] table tr[data-total-row="true"] td[data-neg="true"] {
          color: #FCA5A5 !important;
        }
        [data-la-slide-body="true"] table tr[data-total-row="true"] td[data-pos="true"] {
          color: #86EFAC !important;
        }
      `}</style>
      <div
        data-la-slide-body="true"
        className="absolute flex flex-col"
        style={{
          left: 30,
          right: 30,
          top: 114,
          bottom: 18,
        }}
      >
        {children}
      </div>
    </div>
  );
};

// Bordered "Note:" Box matching PDF Pages 15, 16, 19, 20, 21, 24, 25, 26, 27, 29
const PdfNoteBox: React.FC<{
  text: string;
  bordered?: boolean;
  blueTint?: boolean;
  fontSize?: number;
  className?: string;
}> = ({ text, bordered = true, blueTint = false, fontSize = 14.5, className = '' }) => {
  const lines = (text || '')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  return (
    <div
      className={className}
      style={{
        border: bordered ? `1px solid #${LA_COLORS.borderTable}` : 'none',
        backgroundColor: blueTint
          ? `#${LA_COLORS.noteBlueBg}`
          : bordered
            ? 'rgba(255,255,255,0.68)'
            : 'transparent',
        padding: bordered || blueTint ? '8px 14px' : '4px 6px',
        fontSize,
        lineHeight: 1.38,
        color: '#111111',
      }}
    >
      {(bordered || blueTint) && (
        <div className="font-bold mb-1" style={{ fontSize: fontSize + 0.5 }}>
          {blueTint ? 'Note' : 'Note:'}
        </div>
      )}
      <div className="space-y-1">
        {lines.map((line, i) => {
          const clean = line.replace(/^[•\-*]\s*/, '');
          const hasBullet = /^[•\-*]/.test(line);
          return (
            <div key={i} className="flex items-start gap-2">
              {hasBullet && <span className="font-bold shrink-0">•</span>}
              <span>{clean}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
};

// ==================== MAIN 36-SLIDE SLIDESHOW COMPONENT ====================

export const MonthlyReportSlideshow: React.FC<SlideshowProps> = ({
  data,
  assets,
  insights,
  initialSlide = 1,
  isFullscreenModal = false,
  onCloseFullscreenModal,
  onOpenFullscreenModal,
  onEditInsight,
  onDownloadPptx,
  isExporting = false,
}) => {
  const [slideNum, setSlideNum] = useState<number>(
    Math.max(1, Math.min(LA_TOTAL_SLIDES, initialSlide))
  );
  const [isAutoPlay, setIsAutoPlay] = useState<boolean>(false);
  const [autoPlaySec, setAutoPlaySec] = useState<number>(10);
  const [showGridDrawer, setShowGridDrawer] = useState<boolean>(false);
  const [scale, setScale] = useState<number>(0.75);

  const stageHostRef = useRef<HTMLDivElement | null>(null);
  const modalRootRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setSlideNum(Math.max(1, Math.min(LA_TOTAL_SLIDES, initialSlide)));
  }, [initialSlide]);

  const defaultAssets = useMemo(
    () => ({
      coverBg: getDefaultCoverBgDataUrl(),
      tocBg: getDefaultTocBgDataUrl(),
      closingBg: getDefaultClosingBgDataUrl(),
      contentBg: getDefaultContentBgDataUrl(),
      verticalShield: getDefaultVerticalShieldLogoDataUrl(),
      horizontalLogo: getDefaultHorizontalHeaderLogoDataUrl(),
    }),
    []
  );

  useEffect(() => {
    const el = stageHostRef.current;
    if (!el) return;
    const updateScale = () => {
      const rect = el.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;
      setScale(Math.min(rect.width / VIRTUAL_W, rect.height / VIRTUAL_H));
    };
    updateScale();
    const ro = new ResizeObserver(updateScale);
    ro.observe(el);
    window.addEventListener('resize', updateScale);
    return () => {
      ro.disconnect();
      window.removeEventListener('resize', updateScale);
    };
  }, [isFullscreenModal, showGridDrawer]);

  useEffect(() => {
    if (!isFullscreenModal) return;
    const node = modalRootRef.current;
    if (node && typeof node.requestFullscreen === 'function' && !document.fullscreenElement) {
      node.requestFullscreen().catch(() => {});
    }
    return () => {
      if (document.fullscreenElement) {
        document.exitFullscreen().catch(() => {});
      }
    };
  }, [isFullscreenModal]);

  const goPrev = useCallback(() => {
    setSlideNum((prev) => (prev > 1 ? prev - 1 : LA_TOTAL_SLIDES));
  }, []);

  const goNext = useCallback(() => {
    setSlideNum((prev) => (prev < LA_TOTAL_SLIDES ? prev + 1 : 1));
  }, []);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      ) {
        return;
      }
      if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
        if (isFullscreenModal || document.activeElement?.closest('[data-la-slideshow="true"]')) {
          e.preventDefault();
          goNext();
        }
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        if (isFullscreenModal || document.activeElement?.closest('[data-la-slideshow="true"]')) {
          e.preventDefault();
          goPrev();
        }
      } else if (e.key === 'Home' && isFullscreenModal) {
        e.preventDefault();
        setSlideNum(1);
      } else if (e.key === 'End' && isFullscreenModal) {
        e.preventDefault();
        setSlideNum(LA_TOTAL_SLIDES);
      } else if (e.key === 'Escape' && isFullscreenModal) {
        e.preventDefault();
        onCloseFullscreenModal?.();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [goNext, goPrev, isFullscreenModal, onCloseFullscreenModal]);

  useEffect(() => {
    if (!isAutoPlay) return;
    const id = window.setInterval(goNext, autoPlaySec * 1000);
    return () => window.clearInterval(id);
  }, [isAutoPlay, autoPlaySec, goNext]);

  const getInsight = (n: number) => (insights[n] ?? data.autoInsights[n] ?? '').trim();

  const shortYY = String(data.year).slice(-2);
  const ly1YY = String(data.ly1Year).slice(-2);
  const ly2YY = String(data.ly2Year).slice(-2);
  const fullMonthName = PPT_MONTHS_ID[data.month - 1] ?? '';
  const shortMonEn = getShortMonthEnOrId(data.month, true);
  const lmMonth1Based = data.month === 1 ? 12 : data.month - 1;
  const lmShortYY = String(data.month === 1 ? data.year - 1 : data.year).slice(-2);
  const lmMonEn = getShortMonthEnOrId(lmMonth1Based, true);
  const nextMonth1Based = data.month === 12 ? 1 : data.month + 1;
  const nextMonthName = PPT_MONTHS_ID[nextMonth1Based - 1] ?? '';
  const nextMonthShortYY = String(data.month === 12 ? data.year + 1 : data.year).slice(-2);

  const currentMeta = data.slidesMeta.find((s) => s.slideNumber === slideNum);

  // ==================== COVER, DIVIDER, ACTION PLAN & CLOSING ====================

  const renderCoverSlide = () => {
    const bg = assets.darkPatternBgDataUrl || defaultAssets.coverBg;
    const shield = assets.verticalShieldLogoDataUrl || defaultAssets.verticalShield;
    const preparedLines = (assets.preparedByText || 'PREPARED BY :\nMD & MARKETING TEAM')
      .replace(/^PREPARED BY\s*:\s*/i, 'PREPARED BY :\n')
      .split('\n');

    return (
      <div
        className="relative w-full h-full overflow-hidden select-none"
        style={{
          width: VIRTUAL_W,
          height: VIRTUAL_H,
          backgroundColor: '#000000',
          backgroundImage: bg ? `url("${bg}")` : undefined,
          backgroundSize: 'cover',
          backgroundPosition: 'center',
          fontFamily: 'Calibri, "Segoe UI", Arial, sans-serif',
        }}
      >
        {shield && (
          <img
            src={shield}
            alt="Lawang Agung"
            className="absolute"
            style={{ top: 28, right: 20, width: 108, height: 132, objectFit: 'contain' }}
          />
        )}

        <div className="absolute" style={{ left: 42, top: 66, maxWidth: 820 }}>
          <div style={{ color: '#FFFF00', fontSize: 78, fontWeight: 400, lineHeight: 1.08 }}>
            MD &amp; MARKETING
          </div>
          <div style={{ color: '#FFFF00', fontSize: 78, fontWeight: 400, lineHeight: 1.08 }}>
            REPORT
          </div>
          <div style={{ color: '#FFFFFF', fontSize: 78, fontWeight: 400, lineHeight: 1.12, marginTop: 4 }}>
            {data.periodLabel}
          </div>
        </div>

        <div className="absolute text-center" style={{ left: 96, bottom: 132, width: 260 }}>
          <div style={{ color: '#FFFF00', fontSize: 20, lineHeight: 1.35 }}>
            {preparedLines[0] || 'PREPARED BY :'}
          </div>
          <div style={{ color: '#FFFFFF', fontSize: 20, lineHeight: 1.35 }}>
            {preparedLines.slice(1).join(' ') || 'MD & MARKETING TEAM'}
          </div>
        </div>

        <div
          className="absolute left-0 right-0 text-center"
          style={{ bottom: 14, color: `#${LA_COLORS.footerMuted}`, fontSize: 13.5 }}
        >
          Confidential - Do not duplicate or distribute without written permission |{' '}
          {assets.companyName || 'Lawang agung'} © {data.year}
        </div>
      </div>
    );
  };

  const renderDividerSlide = (activeChapterNum: 1 | 2 | 3 | 4 | 5 | 6) => {
    const bg = assets.darkPatternBgDataUrl || defaultAssets.tocBg;
    const shield = assets.verticalShieldLogoDataUrl || defaultAssets.verticalShield;

    return (
      <div
        className="relative w-full h-full overflow-hidden select-none"
        style={{
          width: VIRTUAL_W,
          height: VIRTUAL_H,
          backgroundColor: '#000000',
          backgroundImage: bg ? `url("${bg}")` : undefined,
          backgroundSize: 'cover',
          backgroundPosition: 'center',
          fontFamily: 'Calibri, "Segoe UI", Arial, sans-serif',
        }}
      >
        {shield && (
          <img
            src={shield}
            alt="Lawang Agung"
            className="absolute"
            style={{ top: 28, right: 20, width: 108, height: 132, objectFit: 'contain' }}
          />
        )}

        <div className="absolute flex items-stretch" style={{ left: 168, top: 138, height: 416 }}>
          <div style={{ width: 10, backgroundColor: '#FFFFFF', marginRight: 26, flexShrink: 0 }} />
          <div className="flex flex-col justify-between py-0.5">
            {LA_TOC_CHAPTERS.map((ch) => {
              const isHighlighted = ch.num === activeChapterNum;
              return (
                <button
                  key={ch.num}
                  type="button"
                  onClick={() => setSlideNum(ch.startSlide)}
                  className="text-left transition-opacity hover:opacity-100 cursor-pointer"
                  style={{
                    fontSize: 47,
                    lineHeight: 1.15,
                    fontWeight: isHighlighted ? 700 : 400,
                    color: isHighlighted ? '#FFFFFF' : `#${LA_COLORS.textInactiveToc}`,
                  }}
                >
                  {ch.text}
                </button>
              );
            })}
          </div>
        </div>
      </div>
    );
  };

  // Executive 2-Column Analisa & Action Plan Slide (Versi Aplikasi) for ALL 6 Dividers!
  const renderActionPlanSlide = (chapterNum: 1 | 2 | 3 | 4 | 5 | 6) => {
    const plan: PptSectionActionPlan = data.actionPlans[chapterNum];
    const customRaw = insights[plan.slideNumber];
    const isCustomEdited =
      typeof customRaw === 'string' &&
      customRaw.trim().length > 0 &&
      customRaw.trim() !== (data.autoInsights[plan.slideNumber] || '').trim();

    const actionItems =
      plan.actionItems && plan.actionItems.length > 0
        ? plan.actionItems
        : plan.actionBullets.map((b) => ({
            program: b,
            pic: 'MD & MKT',
            targetKpi: 'Sesuai Target',
            timeline: 'Bulan Berjalan',
          }));

    return (
      <ContentSlideFrame
        bannerTitle={plan.bannerTitle}
        bannerWidth={840}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="flex flex-col flex-1 gap-2.5 pt-1">
          <div
            className="font-bold uppercase tracking-wide"
            style={{ fontSize: 18, color: '#000000' }}
          >
            {plan.sectionHeading}
          </div>

          {isCustomEdited ? (
            <div
              className="flex-1 bg-white border border-slate-300 rounded-md p-5"
              style={{
                fontSize: 17,
                lineHeight: 1.55,
                color: '#111111',
                whiteSpace: 'pre-line',
              }}
            >
              {customRaw}
            </div>
          ) : (
            <div className="grid grid-cols-12 gap-4 flex-1 min-h-0">
              {/* LEFT COLUMN: ANALISA PERFORMA (VERSI APLIKASI) */}
              <div className="col-span-5 bg-white border border-slate-300 flex flex-col justify-between overflow-hidden">
                <div>
                  <div
                    className="px-3.5 py-2 font-bold uppercase tracking-wide border-b"
                    style={{
                      backgroundColor: '#FFF2CC',
                      borderColor: '#F5B800',
                      fontSize: 13.5,
                      color: '#000000',
                    }}
                  >
                    ANALISA PERFORMA — VERSI APLIKASI
                  </div>
                  <div className="p-3.5 space-y-2" style={{ fontSize: 13.5, lineHeight: 1.42, color: '#111111' }}>
                    {plan.keyFindings.map((item, idx) => (
                      <div key={idx} className="flex items-start gap-2">
                        <span className="font-bold text-amber-700">•</span>
                        <span>{item}</span>
                      </div>
                    ))}
                  </div>
                </div>

                <div
                  className="m-3 p-3 border"
                  style={{
                    backgroundColor: '#FFF8E1',
                    borderColor: '#F5B800',
                  }}
                >
                  <div className="font-bold uppercase tracking-wide mb-1" style={{ fontSize: 12.5, color: '#92400E' }}>
                    DIAGNOSA UTAMA
                  </div>
                  <div style={{ fontSize: 13, lineHeight: 1.4, color: '#111111' }}>
                    {plan.conclusion}
                  </div>
                </div>
              </div>

              {/* RIGHT COLUMN: ACTION PLAN PRIORITAS */}
              <div className="col-span-7 flex flex-col gap-2.5">
                <div
                  className="px-4 py-2.5 border"
                  style={{
                    backgroundColor: '#111111',
                    borderColor: '#F5B800',
                  }}
                >
                  <div className="font-bold uppercase tracking-wider" style={{ fontSize: 12, color: '#FFD700' }}>
                    ACTION PLAN PRIORITAS
                  </div>
                  <div className="font-bold text-white mt-0.5" style={{ fontSize: 14.5, lineHeight: 1.3 }}>
                    {plan.actionFocus}
                  </div>
                </div>

                <table
                  className="w-full border-collapse flex-1"
                  style={{ tableLayout: 'fixed', border: '1px solid #000000', backgroundColor: '#FFFFFF' }}
                >
                  <colgroup>
                    <col style={{ width: '48%' }} />
                    <col style={{ width: '16%' }} />
                    <col style={{ width: '20%' }} />
                    <col style={{ width: '16%' }} />
                  </colgroup>
                  <thead>
                    <tr style={{ backgroundColor: '#FFF2CC' }}>
                      <th style={{ border: '1px solid #000000', padding: '7px 8px', fontSize: 13, textAlign: 'left' }}>
                        Program / Aksi Prioritas
                      </th>
                      <th style={{ border: '1px solid #000000', padding: '7px 6px', fontSize: 13, textAlign: 'center' }}>
                        PIC
                      </th>
                      <th style={{ border: '1px solid #000000', padding: '7px 6px', fontSize: 13, textAlign: 'center' }}>
                        Target KPI
                      </th>
                      <th style={{ border: '1px solid #000000', padding: '7px 6px', fontSize: 13, textAlign: 'center' }}>
                        Timeline
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {actionItems.map((it, idx) => (
                      <tr key={idx} style={{ backgroundColor: idx % 2 === 1 ? '#FAFAFA' : '#FFFFFF' }}>
                        <td style={{ border: '1px solid #BFBFBF', padding: '10px 8px', fontSize: 13, fontWeight: 700, color: '#111111', lineHeight: 1.35 }}>
                          {idx + 1}. {it.program}
                        </td>
                        <td style={{ border: '1px solid #BFBFBF', padding: '10px 6px', fontSize: 12.5, textAlign: 'center', color: '#111111' }}>
                          {it.pic}
                        </td>
                        <td style={{ border: '1px solid #BFBFBF', padding: '10px 6px', fontSize: 12.5, textAlign: 'center', fontWeight: 700, color: '#15803D' }}>
                          {it.targetKpi}
                        </td>
                        <td style={{ border: '1px solid #BFBFBF', padding: '10px 6px', fontSize: 12, textAlign: 'center', color: '#595959' }}>
                          {it.timeline}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                <div
                  className="px-3 py-1.5 border italic"
                  style={{
                    backgroundColor: '#EEF2F7',
                    borderColor: '#BFBFBF',
                    fontSize: 11.5,
                    color: '#595959',
                  }}
                >
                  Catatan Eksekusi: Seluruh angka analisa &amp; rekomendasi disinkronkan otomatis dari database report aplikasi MD &amp; MKT Dashboard.
                </div>
              </div>
            </div>
          )}
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDE 3: EXACT PDF PAGE 3 (12 COLS) ====================

  const renderSlide3SalesPerformance = () => {
    const colPcts = [15.5, 11.5, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3];
    const renderScopeRows = (sc: PptMonthlyReportData['salesOverview'][number]) => {
      const achMtdGm = sc.mtdTarget.gmPct > 0 ? (sc.mtdCm.gmPct / sc.mtdTarget.gmPct) * 100 : null;
      const achYtdGm = sc.ytdTarget.gmPct > 0 ? (sc.ytdCy.gmPct / sc.ytdTarget.gmPct) * 100 : null;
      const rows = [
        {
          desc: 'NS',
          isFirst: true,
          vals: [
            fmtOverviewJt(sc.mtdLy2.ns),
            fmtOverviewJt(sc.mtdLy1.ns),
            fmtOverviewJt(sc.mtdCm.ns),
            fmtOverviewJt(sc.mtdTarget.ns),
            fmtOverviewPct(sc.achMtdNs, 1),
            fmtOverviewJt(sc.ytdLy2.ns),
            fmtOverviewJt(sc.ytdLy1.ns),
            fmtOverviewJt(sc.ytdCy.ns),
            fmtOverviewJt(sc.ytdTarget.ns),
            fmtOverviewPct(sc.achYtdNs, 1),
          ],
          boldAll: false,
        },
        {
          desc: 'GP',
          vals: [
            fmtOverviewJt(sc.mtdLy2.gp),
            fmtOverviewJt(sc.mtdLy1.gp),
            fmtOverviewJt(sc.mtdCm.gp),
            fmtOverviewJt(sc.mtdTarget.gp),
            fmtOverviewPct(sc.achMtdGp, 1),
            fmtOverviewJt(sc.ytdLy2.gp),
            fmtOverviewJt(sc.ytdLy1.gp),
            fmtOverviewJt(sc.ytdCy.gp),
            fmtOverviewJt(sc.ytdTarget.gp),
            fmtOverviewPct(sc.achYtdGp, 1),
          ],
          boldAll: false,
        },
        {
          desc: '%GM',
          isLast: true,
          vals: [
            fmtOverviewPct(sc.mtdLy2.gmPct, 2),
            fmtOverviewPct(sc.mtdLy1.gmPct, 2),
            fmtOverviewPct(sc.mtdCm.gmPct, 2),
            fmtOverviewPct(sc.mtdTarget.gmPct, 2),
            fmtOverviewPct(achMtdGm, 1),
            fmtOverviewPct(sc.ytdLy2.gmPct, 2),
            fmtOverviewPct(sc.ytdLy1.gmPct, 2),
            fmtOverviewPct(sc.ytdCy.gmPct, 2),
            fmtOverviewPct(sc.ytdTarget.gmPct, 2),
            fmtOverviewPct(achYtdGm, 1),
          ],
          boldAll: true,
        },
      ];

      return rows.map((r) => (
        <tr key={`${sc.scope}-${r.desc}`}>
          {r.isFirst && (
            <td
              rowSpan={3}
              style={{
                backgroundColor: '#F7F7F7',
                textAlign: 'center',
                fontSize: 16,
                border: '1px solid #000000',
              }}
            >
              {sc.scope}
            </td>
          )}
          <td
            style={{
              backgroundColor: '#F7F7F7',
              textAlign: 'center',
              fontSize: 16,
              fontWeight: 700,
              borderLeft: '1px solid #000000',
              borderRight: '1px solid #000000',
              borderTop: r.isFirst ? '1px solid #000000' : 'none',
              borderBottom: r.isLast ? '1px solid #000000' : 'none',
              padding: '4px 6px',
            }}
          >
            {r.desc}
          </td>
          {r.vals.map((val, vi) => (
            <td
              key={vi}
              style={{
                backgroundColor: '#FFFFFF',
                textAlign: val === '-' ? 'center' : 'right',
                fontSize: 16,
                fontWeight: r.boldAll || vi === 4 || vi === 9 ? 700 : 400,
                borderRight: vi === 4 || vi === 9 ? '1px solid #000000' : 'none',
                borderTop: r.isFirst ? '1px solid #000000' : 'none',
                borderBottom: r.isLast ? '1px solid #000000' : 'none',
                padding: '4px 8px',
                whiteSpace: 'nowrap',
              }}
            >
              {val}
            </td>
          ))}
        </tr>
      ));
    };

    const colGroup = (
      <colgroup>
        {colPcts.map((p, i) => (
          <col key={i} style={{ width: `${p}%` }} />
        ))}
      </colgroup>
    );

    return (
      <ContentSlideFrame
        bannerTitle={`Sales Performance ${fullMonthName} ${shortYY}`}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums' }}>
          {colGroup}
          <thead>
            <tr>
              <th rowSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 16, fontWeight: 700 }}>
                KETERANGAN
              </th>
              <th rowSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 16, fontWeight: 700 }}>
                DESC
              </th>
              <th colSpan={10} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 16.5, fontWeight: 700, padding: '5px 4px' }}>
                {`${shortMonEn}-${shortYY}`}
              </th>
            </tr>
            <tr>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', borderLeft: '1px solid #000000', borderRight: '1px solid #000000', borderTop: '1px solid #000000', fontSize: 16, fontWeight: 700, padding: '5px 4px' }}>
                MTD
              </th>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', borderLeft: '1px solid #000000', borderRight: '1px solid #000000', borderTop: '1px solid #000000', fontSize: 16, fontWeight: 700, padding: '5px 4px' }}>
                YTD
              </th>
            </tr>
            <tr>
              {[
                `${shortMonEn}-${ly2YY}`,
                `${shortMonEn}-${ly1YY}`,
                `${shortMonEn}-${shortYY}`,
                'Target',
                '%ACH',
                String(data.ly2Year),
                String(data.ly1Year),
                String(data.year),
                'Target',
                '%ACH',
              ].map((h, i) => (
                <th
                  key={i}
                  style={{
                    backgroundColor: '#FFF2CC',
                    borderRight: i === 4 || i === 9 ? '1px solid #000000' : 'none',
                    borderBottom: '1px solid #000000',
                    fontSize: 16,
                    fontWeight: 700,
                    padding: '5px 4px',
                  }}
                >
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>{data.salesOverview[0] && renderScopeRows(data.salesOverview[0])}</tbody>
        </table>

        <div style={{ height: 26 }} />

        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums' }}>
          {colGroup}
          <tbody>
            {data.salesOverview[1] && renderScopeRows(data.salesOverview[1])}
            {data.salesOverview[2] && renderScopeRows(data.salesOverview[2])}
          </tbody>
        </table>

        <div className="mt-4">
          <PdfNoteBox text={getInsight(3)} bordered={false} fontSize={16} />
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDE 4: DYNAMIC QUARTERLY GROWTH EXIST STORE ====================

  const renderSlide4GrowthExistStore = () => {
    // Dynamic quarter & month blocks directly from pptReportDataBuilder:
    // e.g. Nov 26 -> Q1, Q2, Q3, Okt 26, Nov 26, TOTAL (6 blocks)
    // e.g. Sep 26 -> Q1, Q2, Q3, Sept 26, TOTAL (5 blocks)
    const pBlocks = data.sameStorePeriods;
    const blockCount = Math.max(1, pBlocks.length);
    const totalCols = 1 + blockCount * 4;
    const isDense6Blocks = blockCount >= 6;
    const headFs = isDense6Blocks ? 10.2 : 12.2;
    const subFs = isDense6Blocks ? 9.5 : 11.2;
    const cellFs = isDense6Blocks ? 10.2 : 11.8;
    const descWidthPct = isDense6Blocks ? 9.5 : 11;
    const dataColPct = (100 - descWidthPct) / Math.max(1, totalCols - 1);

    const renderBlockHeader = () => (
      <>
        <colgroup>
          <col style={{ width: `${descWidthPct}%` }} />
          {Array.from({ length: blockCount * 4 }).map((_, ci) => (
            <col key={ci} style={{ width: `${dataColPct}%` }} />
          ))}
        </colgroup>
        <thead>
          <tr>
            <th rowSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: headFs, fontWeight: 700 }}>
              DESC
            </th>
            <th colSpan={blockCount * 4} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: headFs + 0.5, fontWeight: 700, padding: '4px' }}>
              {`NS YTY ${data.year} (JUTAAN RP)`}
            </th>
          </tr>
          <tr>
            {pBlocks.map((pb, i) => (
              <th key={i} colSpan={4} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: headFs, fontWeight: 700, padding: '3px 2px' }}>
                {pb.label}
              </th>
            ))}
          </tr>
          <tr>
            {pBlocks.flatMap((_, bi) =>
              [String(data.ly2Year), String(data.ly1Year), String(data.year), 'GRT'].map((sub, si) => (
                <th
                  key={`${bi}-${si}`}
                  style={{
                    backgroundColor: '#FFF2CC',
                    borderRight: si === 3 ? '1px solid #000000' : 'none',
                    borderBottom: '1px solid #000000',
                    fontSize: subFs,
                    fontWeight: 700,
                    padding: '3px 1.5px',
                  }}
                >
                  {sub}
                </th>
              ))
            )}
          </tr>
        </thead>
      </>
    );

    const fmtGrt2 = (v: number | null | undefined) => {
      if (v === null || v === undefined || !Number.isFinite(v)) return '-';
      return `${v.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`;
    };

    return (
      <ContentSlideFrame
        bannerTitle="Growth Exist Store"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        {/* Top Table: NS / GP / %GM */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          {renderBlockHeader()}
          <tbody>
            {(['NS', 'GP', '%GM'] as const).map((metric, mIdx) => (
              <tr key={metric}>
                <td style={{ backgroundColor: '#F7F7F7', border: '1px solid #000000', textAlign: 'center', fontWeight: 700, fontSize: cellFs + 0.3, padding: '6px 4px' }}>
                  {metric}
                </td>
                {pBlocks.flatMap((pb, bi) => {
                  const v24 = metric === 'NS' ? fmtOverviewJt(pb.y2024.ns) : metric === 'GP' ? fmtOverviewJt(pb.y2024.gp) : fmtOverviewPct(pb.y2024.gmPct, 2);
                  const v25 = metric === 'NS' ? fmtOverviewJt(pb.y2025.ns) : metric === 'GP' ? fmtOverviewJt(pb.y2025.gp) : fmtOverviewPct(pb.y2025.gmPct, 2);
                  const v26 = metric === 'NS' ? fmtOverviewJt(pb.y2026.ns) : metric === 'GP' ? fmtOverviewJt(pb.y2026.gp) : fmtOverviewPct(pb.y2026.gmPct, 2);
                  const grtVal =
                    metric === 'NS'
                      ? pb.grtLyNs
                      : metric === 'GP'
                        ? pb.grtLyGp
                        : pb.y2025.gmPct > 0
                          ? ((pb.y2026.gmPct - pb.y2025.gmPct) / pb.y2025.gmPct) * 100
                          : null;
                  const grtTxt = fmtGrt2(grtVal);
                  return [v24, v25, v26, grtTxt].map((txt, si) => (
                    <td
                      key={`${bi}-${si}`}
                      style={{
                        borderRight: si === 3 ? '1px solid #000000' : 'none',
                        borderBottom: mIdx === 2 ? '1px solid #000000' : 'none',
                        textAlign: 'right',
                        fontSize: cellFs,
                        fontWeight: metric === '%GM' || si === 3 ? 700 : 400,
                        color: si === 3 && isNegVal(txt) ? `#${LA_COLORS.redNeg}` : '#111111',
                        padding: '6px 2.5px',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {txt}
                    </td>
                  ));
                })}
              </tr>
            ))}
          </tbody>
        </table>

        <div style={{ height: 22 }} />

        {/* Bottom Table: Real Per-Branch Quarterly/Monthly Breakdown + SAME STORE */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          {renderBlockHeader()}
          <tbody>
            {data.sameStoreBranches.map((br) => {
              const isTot = Boolean(br.isTotal);
              return (
                <tr key={br.branchName} data-total-row={isTot ? 'true' : undefined}>
                  <td
                    style={{
                      backgroundColor: isTot ? '#000000' : '#FFFFFF',
                      borderLeft: '1px solid #000000',
                      borderRight: '1px solid #000000',
                      borderTop: isTot ? '1px solid #000000' : 'none',
                      borderBottom: isTot ? '1px solid #000000' : 'none',
                      textAlign: 'left',
                      fontWeight: isTot ? 700 : 400,
                      fontSize: cellFs,
                      padding: '4.5px 5px',
                      whiteSpace: 'nowrap',
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                    }}
                  >
                    {br.branchName}
                  </td>
                  {pBlocks.flatMap((pb, bi) => {
                    const cellPeriod = br.periods?.[bi];
                    const v24 = isTot ? pb.y2024.ns : (cellPeriod?.y2024Ns ?? 0);
                    const v25 = isTot ? pb.y2025.ns : (cellPeriod?.y2025Ns ?? 0);
                    const v26 = isTot ? pb.y2026.ns : (cellPeriod?.y2026Ns ?? 0);
                    const grt = isTot ? pb.grtLyNs : (cellPeriod?.grtLyNs ?? null);
                    const vals = [fmtOverviewJt(v24), fmtOverviewJt(v25), fmtOverviewJt(v26), fmtGrt2(grt)];
                    return vals.map((txt, si) => (
                      <td
                        key={`${bi}-${si}`}
                        data-neg={si === 3 && isNegVal(txt) ? 'true' : undefined}
                        style={{
                          backgroundColor: isTot ? '#000000' : '#FFFFFF',
                          borderRight: si === 3 ? '1px solid #000000' : 'none',
                          borderTop: isTot ? '1px solid #000000' : 'none',
                          borderBottom: isTot ? '1px solid #000000' : 'none',
                          textAlign: 'right',
                          fontSize: cellFs,
                          fontWeight: isTot || si === 3 ? 700 : 400,
                          color: si === 3 && isNegVal(txt) ? `#${LA_COLORS.redNeg}` : '#111111',
                          padding: '4.5px 2.5px',
                          whiteSpace: 'nowrap',
                        }}
                      >
                        {txt}
                      </td>
                    ));
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDES 5, 6, 7: 26-COL REPORT SALES PERFORM DETAIL SALES ====================

  const render26ColDetailSalesSlide = (
    bannerTitle: string,
    firstColHeader: 'DEPARTMENT' | 'SUBDEPARTMENT' | 'CATEGORY' | 'SUBCATEGORY',
    rows: PptMonthlyReportData['departmentRows'],
    insightSlideNum: number
  ) => {
    const shortMonId = PPT_MONTHS_SHORT[data.month - 1] ?? shortMonEn;
    const lmMonId = PPT_MONTHS_SHORT[lmMonth1Based - 1] ?? lmMonEn;
    const ly2MonthLabel = `${shortMonId}-${ly2YY}`;
    const ly1MonthLabel = `${shortMonId}-${ly1YY}`;
    const lmMonthLabel = `${lmMonId}-${lmShortYY}`;
    const currMonthLabel = `${shortMonId}-${shortYY}`;

    const rowCount = rows.length;
    const headerFs = rowCount > 14 ? 8.2 : 8.6;
    const bodyFs = rowCount > 14 ? 8.2 : rowCount > 11 ? 8.6 : 9.0;
    const padY = rowCount > 14 ? 2.5 : rowCount > 11 ? 3.2 : 4.0;

    // Exact 26 columns summing to 100.0%:
    // [DEPARTMENT/CATEGORY, %Cont NS, NS(8), GP(8), %GM(8)]
    const colPcts = [
      13.6, 4.0,
      3.3, 3.3, 3.3, 3.5, 3.4, 3.6, 3.6, 3.6, // NS (Net Sales) — 8 cols
      3.2, 3.2, 3.2, 3.4, 3.4, 3.6, 3.6, 3.6, // GP (Gross Profit) — 8 cols
      3.4, 3.4, 3.4, 3.5, 3.4, 3.5, 3.5, 3.5, // %GM (Gross Margin) — 8 cols
    ];

    const subHeaders = [
      ly2MonthLabel,
      ly1MonthLabel,
      lmMonthLabel,
      currMonthLabel,
      'Trgt',
      'Grt LM',
      'Grt LY',
      'ACHV.',
    ];

    return (
      <ContentSlideFrame
        bannerTitle={bannerTitle}
        bannerWidth={820}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div
          className="flex items-center justify-between mb-1"
          style={{ fontSize: 10.5, color: '#4B5563' }}
        >
          <span className="font-semibold">
            Sumber: Report Sales Perform ({firstColHeader === 'DEPARTMENT' ? 'Per Department' : 'Per Category'} · Same Store)
          </span>
          <span>Satuan NS &amp; GP: Jutaan Rupiah (Jt) · Urut %Cont NS Terbesar → Terkecil</span>
        </div>

        <table
          className="w-full border-collapse"
          style={{
            tableLayout: 'fixed',
            border: '1px solid #000000',
            fontVariantNumeric: 'tabular-nums',
            backgroundColor: '#FFFFFF',
          }}
        >
          <colgroup>
            {colPcts.map((p, i) => (
              <col key={i} style={{ width: `${p}%` }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th
                rowSpan={2}
                style={{
                  backgroundColor: '#FFF2CC',
                  border: '1px solid #000000',
                  fontSize: headerFs + 0.4,
                  fontWeight: 700,
                  padding: '3px 2px',
                }}
              >
                {firstColHeader}
              </th>
              <th
                rowSpan={2}
                style={{
                  backgroundColor: '#FFF2CC',
                  border: '1px solid #000000',
                  fontSize: headerFs,
                  fontWeight: 700,
                  padding: '3px 1px',
                }}
              >
                %Cont NS
              </th>
              <th
                colSpan={8}
                style={{
                  backgroundColor: '#FFF2CC',
                  borderTop: '1px solid #000000',
                  borderRight: '1px solid #000000',
                  borderBottom: '1px solid #BFBFBF',
                  fontSize: headerFs + 0.5,
                  fontWeight: 700,
                  padding: '3.5px 2px',
                }}
              >
                NS (Net Sales)
              </th>
              <th
                colSpan={8}
                style={{
                  backgroundColor: '#FFF2CC',
                  borderTop: '1px solid #000000',
                  borderRight: '1px solid #000000',
                  borderBottom: '1px solid #BFBFBF',
                  fontSize: headerFs + 0.5,
                  fontWeight: 700,
                  padding: '3.5px 2px',
                }}
              >
                GP (Gross Profit)
              </th>
              <th
                colSpan={8}
                style={{
                  backgroundColor: '#FFF2CC',
                  borderTop: '1px solid #000000',
                  borderRight: '1px solid #000000',
                  borderBottom: '1px solid #BFBFBF',
                  fontSize: headerFs + 0.5,
                  fontWeight: 700,
                  padding: '3.5px 2px',
                }}
              >
                %GM (Gross Margin)
              </th>
            </tr>
            <tr>
              {[0, 1, 2].flatMap((grp) =>
                subHeaders.map((sub, si) => (
                  <th
                    key={`${grp}-${si}`}
                    style={{
                      backgroundColor: '#FFF8E1',
                      borderBottom: '1px solid #000000',
                      borderRight: si === 7 ? '1px solid #000000' : '1px solid #E5E7EB',
                      fontSize: headerFs - 0.2,
                      fontWeight: 700,
                      padding: '2.5px 1px',
                      whiteSpace: 'nowrap',
                    }}
                  >
                    {sub}
                  </th>
                ))
              )}
            </tr>
          </thead>
          <tbody>
            {rows.map((r, rIdx) => {
              const isTot = Boolean(r.isTotal);
              const rowBg = isTot ? '#FFF2CC' : rIdx % 2 === 1 ? '#FAFAFA' : '#FFFFFF';
              const cells: Array<{ t: string; isGrt?: boolean; isBold?: boolean; borderR?: boolean }> = [
                { t: fmtPctId(r.contNs, 2), isBold: true, borderR: true },
                // NS (Net Sales) — 8 cols: ly2, ly1, lm, cm, Trgt, Grt LM, Grt LY, ACHV.
                { t: fmtJtId(r.ly2Ns, 1) },
                { t: fmtJtId(r.ly1Ns, 1) },
                { t: fmtJtId(r.lmNs, 1) },
                { t: fmtJtId(r.cmNs, 1), isBold: true },
                { t: fmtJtId(r.targetNs, 1) },
                { t: fmtPctId(r.grtLmNs, 1), isGrt: true },
                { t: fmtPctId(r.grtLyNs, 1), isGrt: true },
                { t: fmtPctId(r.achvNs, 1), isBold: true, borderR: true },
                // GP (Gross Profit) — 8 cols: ly2, ly1, lm, cm, Trgt, Grt LM, Grt LY, ACHV.
                { t: fmtJtId(r.ly2Gp, 1) },
                { t: fmtJtId(r.ly1Gp, 1) },
                { t: fmtJtId(r.lmGp, 1) },
                { t: fmtJtId(r.cmGp, 1), isBold: true },
                { t: fmtJtId(r.targetGp, 1) },
                { t: fmtPctId(r.grtLmGp, 1), isGrt: true },
                { t: fmtPctId(r.grtLyGp, 1), isGrt: true },
                { t: fmtPctId(r.achvGp, 1), isBold: true, borderR: true },
                // %GM (Gross Margin) — 8 cols: ly2, ly1, lm, cm, Trgt, Grt LM, Grt LY, ACHV.
                { t: fmtPctId(r.ly2GmPct, 1) },
                { t: fmtPctId(r.ly1GmPct, 1) },
                { t: fmtPctId(r.lmGmPct, 1) },
                { t: fmtPctId(r.cmGmPct, 1), isBold: true },
                { t: fmtPctId(r.targetGmPct, 1) },
                { t: fmtPctId(r.grtLmGmPct, 1), isGrt: true },
                { t: fmtPctId(r.grtLyGmPct, 1), isGrt: true },
                { t: fmtPctId(r.achvGmPct, 1), isBold: true, borderR: true },
              ];
              return (
                <tr key={r.name} data-total-row={isTot ? 'true' : undefined} style={{ backgroundColor: rowBg }}>
                  <td
                    title={r.name}
                    style={{
                      borderLeft: '1px solid #000000',
                      borderRight: '1px solid #000000',
                      borderTop: isTot ? '1px solid #000000' : '1px solid #ECECEC',
                      borderBottom: isTot ? '1px solid #000000' : 'none',
                      fontSize: bodyFs,
                      fontWeight: isTot ? 700 : 600,
                      textAlign: 'left',
                      padding: `${padY}px 3.5px`,
                      whiteSpace: 'nowrap',
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                    }}
                  >
                    {r.name}
                  </td>
                  {cells.map((c, ci) => {
                    const isNeg = Boolean(c.isGrt && isNegVal(c.t));
                    return (
                      <td
                        key={ci}
                        data-neg={isNeg ? 'true' : undefined}
                        style={{
                          borderRight: c.borderR ? '1px solid #000000' : '1px solid #F1F5F9',
                          borderTop: isTot ? '1px solid #000000' : '1px solid #ECECEC',
                          borderBottom: isTot ? '1px solid #000000' : 'none',
                          fontSize: bodyFs,
                          fontWeight: isTot || c.isBold ? 700 : 400,
                          color: isNeg ? `#${LA_COLORS.redNeg}` : '#111111',
                          textAlign: 'right',
                          padding: `${padY}px 1.5px`,
                          whiteSpace: 'nowrap',
                        }}
                      >
                        {c.t}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        <div className="mt-2">
          <PdfNoteBox text={getInsight(insightSlideNum)} bordered={false} fontSize={13.5} />
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDE 8: EXACT PDF PAGE 8 (GM% PERFORMANCE) ====================

  const renderSlide8GmPerformance = () => {
    const roles = data.roleGmRows;
    return (
      <ContentSlideFrame
        bannerTitle="GM% Performance"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        {/* Top Table: Unified Black Header & Total (Matches Slides 9 & 10) */}
        <table
          className="w-full border-collapse"
          style={{
            tableLayout: 'fixed',
            border: '1px solid #000000',
            fontVariantNumeric: 'tabular-nums',
            backgroundColor: '#FFFFFF',
          }}
        >
          <thead>
            <tr>
              <th rowSpan={3} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13.5, fontWeight: 700, width: '17%' }}>
                Product Role
              </th>
              <th colSpan={4} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13.5, fontWeight: 700, padding: '4px' }}>
                Net Sales
              </th>
              <th colSpan={4} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13.5, fontWeight: 700, padding: '4px' }}>
                Contribusi NS
              </th>
            </tr>
            <tr>
              <th colSpan={2} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13, fontWeight: 700, padding: '3px' }}>
                {data.ly1Year}
              </th>
              <th colSpan={2} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13, fontWeight: 700, padding: '3px' }}>
                {data.year}
              </th>
              <th colSpan={2} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13, fontWeight: 700, padding: '3px' }}>
                {data.ly1Year}
              </th>
              <th colSpan={2} style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13, fontWeight: 700, padding: '3px' }}>
                {data.year}
              </th>
            </tr>
            <tr>
              {[lmMonEn, shortMonEn, lmMonEn, shortMonEn, lmMonEn, shortMonEn, lmMonEn, shortMonEn].map((lbl, i) => (
                <th
                  key={i}
                  style={{
                    backgroundColor: '#000000',
                    color: '#FFFFFF',
                    border: '1px solid #3F3F46',
                    fontSize: 13,
                    fontWeight: 700,
                    padding: '3px',
                  }}
                >
                  {lbl}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {roles.map((r, rIdx) => {
              const isTot = Boolean(r.isTotal);
              const rowBg = isTot ? '#000000' : rIdx % 2 === 1 ? '#F4F4F4' : '#FFFFFF';
              const vals = [
                fmtNumId(Math.round(r.ly1LmNs), 0),
                fmtNumId(Math.round(r.ly1CmNs), 0),
                fmtNumId(Math.round(r.lmNs), 0),
                fmtNumId(Math.round(r.cmNs), 0),
                fmtPctId(r.ly1ContLm, 2),
                fmtPctId(r.ly1ContCm, 2),
                fmtPctId(r.contLm, 2),
                fmtPctId(r.contCm, 2),
              ];
              return (
                <tr key={r.role} data-total-row={isTot ? 'true' : undefined} style={{ backgroundColor: rowBg }}>
                  <td
                    style={{
                      backgroundColor: rowBg,
                      color: isTot ? '#FFFFFF' : '#111111',
                      border: '1px solid #D9D9D9',
                      fontWeight: 700,
                      fontSize: 13.5,
                      padding: '4.5px 8px',
                    }}
                  >
                    {r.role}
                  </td>
                  {vals.map((v, i) => (
                    <td
                      key={i}
                      style={{
                        backgroundColor: rowBg,
                        color: isTot ? '#FFFFFF' : '#111111',
                        border: '1px solid #E5E7EB',
                        borderRight: i === 3 || i === 7 ? '1px solid #BFBFBF' : '1px solid #E5E7EB',
                        textAlign: 'right',
                        fontWeight: isTot || i === 3 || i === 7 ? 700 : 400,
                        fontSize: 13.5,
                        padding: '4.5px 6px',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {v}
                    </td>
                  ))}
                </tr>
              );
            })}
          </tbody>
        </table>

        <div style={{ height: 14 }} />

        {/* Bottom Table: Weekly GM% + Budget + Achievement (Unified Black Header & Total) */}
        <table
          className="w-full border-collapse"
          style={{
            tableLayout: 'fixed',
            border: '1px solid #000000',
            fontVariantNumeric: 'tabular-nums',
            backgroundColor: '#FFFFFF',
          }}
        >
          <thead>
            <tr>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 13, fontWeight: 700, width: '17%', padding: '6px' }}>
                Product Role
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                WEEK 1
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                WEEK 2
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                WEEK 3
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                WEEK 4
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                LM GM%
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                Diff MoM
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                Grand Total
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                Budget
              </th>
              <th style={{ backgroundColor: '#000000', color: '#FFFFFF', border: '1px solid #3F3F46', fontSize: 12.5, fontWeight: 700 }}>
                Achievement
              </th>
            </tr>
          </thead>
          <tbody>
            {roles.map((r, rIdx) => {
              const isTot = Boolean(r.isTotal);
              const rowBg = isTot ? '#000000' : rIdx % 2 === 1 ? '#F4F4F4' : '#FFFFFF';
              const achGm = r.budgetGmPct > 0 ? (r.cmGmPct / r.budgetGmPct) * 100 : 0;
              const w1 = r.week1GmPct;
              const w2 = r.week2GmPct;
              const w3 = r.week3GmPct;
              const w4 = r.week4GmPct;
              return (
                <tr key={r.role} data-total-row={isTot ? 'true' : undefined} style={{ backgroundColor: rowBg }}>
                  <td style={{ backgroundColor: rowBg, color: isTot ? '#FFFFFF' : '#111111', border: '1px solid #D9D9D9', fontWeight: 700, fontSize: 13, padding: '5px 8px' }}>
                    {r.role}
                  </td>
                  {[w1, w2, w3, w4, r.lmGmPct].map((v, wi) => (
                    <td
                      key={wi}
                      style={{
                        backgroundColor: rowBg,
                        color: isTot ? '#FFFFFF' : '#111111',
                        border: '1px solid #E5E7EB',
                        textAlign: 'center',
                        fontWeight: isTot ? 700 : 600,
                        fontSize: 13,
                        padding: '5px 4px',
                      }}
                    >
                      {fmtPctId(v, 2)}
                    </td>
                  ))}
                  <td
                    data-neg={r.diffGmPp < 0 ? 'true' : undefined}
                    style={{
                      backgroundColor: rowBg,
                      border: '1px solid #E5E7EB',
                      textAlign: 'center',
                      fontWeight: 700,
                      fontSize: 13,
                      color: r.diffGmPp < 0 ? `#${LA_COLORS.redNeg}` : '#111111',
                    }}
                  >
                    {`${r.diffGmPp >= 0 ? '+' : ''}${r.diffGmPp.toFixed(2)} pp`}
                  </td>
                  <td
                    style={{
                      backgroundColor: rowBg,
                      color: isTot ? '#FFFFFF' : '#111111',
                      border: '1px solid #E5E7EB',
                      textAlign: 'center',
                      fontWeight: 700,
                      fontSize: 13,
                    }}
                  >
                    {fmtPctId(r.cmGmPct, 2)}
                  </td>
                  <td
                    style={{
                      backgroundColor: rowBg,
                      color: isTot ? '#FFFFFF' : '#111111',
                      border: '1px solid #E5E7EB',
                      textAlign: 'center',
                      fontWeight: 700,
                      fontSize: 13,
                    }}
                  >
                    {fmtPctId(r.budgetGmPct, 1)}
                  </td>
                  <td
                    style={{
                      backgroundColor: rowBg,
                      color: isTot ? '#FFFFFF' : '#111111',
                      border: '1px solid #E5E7EB',
                      textAlign: 'center',
                      fontWeight: 700,
                      fontSize: 13,
                    }}
                  >
                    {fmtPctId(achGm, 0)}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>

        <div className="mt-2.5">
          <PdfNoteBox text={getInsight(8)} bordered={false} fontSize={14} />
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDES 9 & 10: EXACT PDF PAGES 9 & 10 (BLACK HEADER) ====================

  const renderSlide9ProgramGm = () => {
    const roles = data.roleGmRows;
    const totalCmNs = Math.max(1, roles[roles.length - 1]?.cmNs || 1);
    const totalTargetNs = Math.max(1, data.salesOverview[0]?.mtdTarget.ns || totalCmNs * 1.15);

    return (
      <ContentSlideFrame
        bannerTitle={`Program GM% ${nextMonthName} ${nextMonthShortYY}`}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        {/* Top Black-Header Table: Product Role */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr style={{ backgroundColor: '#000000', color: '#FFFFFF' }}>
              {['Product Role', 'History NS LY', 'History NS LM', 'Target NS', 'Cont. NS History', 'Cont. NS Target', 'GM%.', 'Target GM%', 'Growth NS.'].map((h, i) => (
                <th key={i} style={{ padding: '6px 6px', fontSize: 13, fontWeight: 600, textAlign: i === 0 ? 'center' : 'right' }}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {roles.map((r, idx) => {
              const isTot = Boolean(r.isTotal);
              const tNs = isTot ? totalTargetNs : (r.cmNs / totalCmNs) * totalTargetNs;
              const grt = r.cmNs > 0 ? ((tNs - r.cmNs) / r.cmNs) * 100 : 0;
              return (
                <tr
                  key={r.role}
                  style={{
                    backgroundColor: isTot ? '#000000' : idx === 1 ? '#FFF2CC' : '#F4F4F4',
                    color: isTot ? '#FFFFFF' : '#111111',
                    fontWeight: 700,
                  }}
                >
                  <td style={{ padding: '5px 8px', fontSize: 13, textAlign: 'left' }}>{r.role}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(Math.round(r.ly1CmNs), 0)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(Math.round(r.cmNs), 0)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(Math.round(tNs), 0)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtPctId(r.contCm, 2)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtPctId(r.contCm, 2)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtPctId(r.cmGmPct, 2)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{isTot ? '' : fmtPctId(r.budgetGmPct, 1)}</td>
                  <td style={{ padding: '5px 6px', fontSize: 13, textAlign: 'right' }}>{fmtPctId(grt, 2)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>

        <div style={{ height: 14 }} />

        {/* Bottom Black-Header Table: Program Summary */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr style={{ backgroundColor: '#000000', color: '#FFFFFF' }}>
              {['Program', 'History NS LY', 'History NS LM', 'Target NS', 'Cont. NS History', 'Cont. NS Target', 'GM%.', 'Growth NS.'].map((h, i) => (
                <th key={i} style={{ padding: '6px 6px', fontSize: 13, fontWeight: 600, textAlign: i === 0 ? 'center' : 'right' }}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.promoSummary.slice(0, 9).map((p, idx) => {
              const isTot = Boolean(p.isGrandTotal);
              const grt = p.actualNs > 0 ? ((p.targetNs - p.actualNs) / p.actualNs) * 100 : 0;
              return (
                <tr
                  key={p.mechanism}
                  style={{
                    backgroundColor: isTot ? '#000000' : idx === 0 ? '#FFF2CC' : '#F4F4F4',
                    color: isTot ? '#FFFFFF' : '#111111',
                    fontWeight: isTot || idx === 0 ? 700 : 400,
                  }}
                >
                  <td style={{ padding: '4.5px 8px', fontSize: 12.5, textAlign: 'left', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {p.mechanism}
                  </td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(p.actualNs), 0)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(p.actualNs), 0)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(p.targetNs), 0)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(p.contPct, 2)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(p.contPct, 2)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(p.gmPct, 2)}</td>
                  <td style={{ padding: '4.5px 6px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(grt, 2)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>

        <div className="mt-2.5" style={{ fontSize: 15, lineHeight: 1.4, color: '#111111' }}>
          {getInsight(9)}
        </div>
      </ContentSlideFrame>
    );
  };

  const renderSlide10ProgramGmSku = () => {
    const skuList = [
      ...data.bundlingRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'BUY 2 GET 1 FREE' })),
      ...data.pushApcRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'PUSH APC' })),
      ...data.trafficGenRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'TRAFFIC GENERATOR' })),
    ].slice(0, 14);
    const totHistQty = skuList.reduce((s, r) => s + r.lmQty, 0);
    const totTgtQty = skuList.reduce((s, r) => s + r.targetQty, 0);
    const totTgtNs = skuList.reduce((s, r) => s + r.targetNs, 0);

    return (
      <ContentSlideFrame
        bannerTitle={`Program GM% ${nextMonthName} ${nextMonthShortYY}`}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#F4F4F4' }}>
          <colgroup>
            <col style={{ width: '16%' }} />
            <col style={{ width: '30%' }} />
            <col style={{ width: '8%' }} />
            <col style={{ width: '7%' }} />
            <col style={{ width: '8%' }} />
            <col style={{ width: '8%' }} />
            <col style={{ width: '8%' }} />
            <col style={{ width: '9%' }} />
            <col style={{ width: '6%' }} />
          </colgroup>
          <thead>
            <tr style={{ backgroundColor: '#000000', color: '#FFFFFF' }}>
              {['Nama Program', 'Item Name', 'Price', 'Diskon', 'Fix Price', 'Sales QTY History', 'Sales QTY Target', 'Net Sales Target', 'GM%'].map((h, i) => (
                <th key={i} style={{ padding: '7px 5px', fontSize: 12.5, fontWeight: 600, textAlign: i <= 1 ? 'center' : 'right' }}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {skuList.map((r, i) => {
              const showProg = i === 0 || skuList[i - 1].prog !== r.prog;
              const unitPrice = r.targetQty > 0 ? Math.round(r.targetNs / r.targetQty) : 0;
              return (
                <tr key={`${r.sku}-${i}`} style={{ borderBottom: '1px solid #EAEAEA' }}>
                  <td style={{ padding: '3.5px 6px', fontSize: 12.5, fontWeight: showProg ? 600 : 400 }}>{showProg ? r.prog : ''}</td>
                  <td style={{ padding: '3.5px 6px', fontSize: 12.5, color: '#555555', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{r.itemName}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(unitPrice, 0)}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right', color: '#666666' }}>0</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(unitPrice, 0)}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(r.lmQty, 0)}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(r.targetQty, 0)}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.targetNs), 0)}</td>
                  <td style={{ padding: '3.5px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(r.gmPct, 2)}</td>
                </tr>
              );
            })}
            <tr style={{ backgroundColor: '#000000', color: '#FFFFFF', fontWeight: 700 }}>
              <td colSpan={5} style={{ padding: '5px 8px', fontSize: 13 }}>Grand Total</td>
              <td style={{ padding: '5px 5px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(totHistQty, 0)}</td>
              <td style={{ padding: '5px 5px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(totTgtQty, 0)}</td>
              <td style={{ padding: '5px 5px', fontSize: 13, textAlign: 'right' }}>{fmtNumId(Math.round(totTgtNs), 0)}</td>
              <td />
            </tr>
          </tbody>
        </table>

        <div className="mt-2.5">
          <PdfNoteBox text={getInsight(10)} bordered={false} fontSize={14.5} />
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDE 13 & 14: BAB 2 STD (EXACT PDF PAGES 12 & 13) ====================

  const renderSlide13SalesPerfStore = () => (
    <ContentSlideFrame
      bannerTitle="Sales Performance Store"
      assets={assets}
      contentBgUrl={defaultAssets.contentBg}
      headerLogoUrl={defaultAssets.horizontalLogo}
    >
      {/* Top 10-col Table (EXACT PDF Page 12) */}
      <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
        <thead>
          <tr>
            <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 16, fontWeight: 700, width: '14%' }}>STORE</th>
            <th colSpan={3} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 16, fontWeight: 700, padding: '6px' }}>SPD</th>
            <th colSpan={3} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 16, fontWeight: 700, padding: '6px' }}>STD</th>
            <th colSpan={3} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 16, fontWeight: 700, padding: '6px' }}>APC</th>
          </tr>
          <tr>
            {[0, 1, 2].flatMap((g) =>
              ['TARGET', 'ACTUAL', 'ACV'].map((lbl, i) => (
                <th key={`${g}-${i}`} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', borderRight: i === 2 ? '1px solid #000000' : 'none', fontSize: 15, fontWeight: 700, padding: '5px 4px' }}>
                  {lbl}
                </th>
              ))
            )}
          </tr>
        </thead>
        <tbody>
          {data.spdSummary.map((r, idx) => {
            const isTot = idx === data.spdSummary.length - 1;
            return (
              <tr key={r.scope} data-total-row={isTot ? 'true' : undefined}>
                <td style={{ borderLeft: '1px solid #000000', borderRight: '1px solid #000000', borderBottom: isTot ? '1px solid #000000' : 'none', fontSize: 16, padding: '8px 10px' }}>
                  {r.scope}
                </td>
                <td style={{ textAlign: 'right', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.spdTarget), 0)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.spdActual), 0)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, borderRight: '1px solid #000000', padding: '8px 8px' }}>{fmtPctId(r.spdAcv, 2)}</td>
                <td style={{ textAlign: 'center', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.stdTarget), 0)}</td>
                <td style={{ textAlign: 'center', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.stdActual), 0)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, borderRight: '1px solid #000000', padding: '8px 8px' }}>{fmtPctId(r.stdAcv, 2)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.apcTarget), 0)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, padding: '8px 6px' }}>{fmtNumId(Math.round(r.apcActual), 0)}</td>
                <td style={{ textAlign: 'right', fontSize: 16, borderRight: '1px solid #000000', padding: '8px 8px' }}>{fmtPctId(r.apcAcv, 2)}</td>
              </tr>
            );
          })}
        </tbody>
      </table>

      <div style={{ height: 22 }} />

      {/* Bottom 19-col Table: Lokasi SPD, STD, APC (EXACT PDF Page 12) */}
      <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
        <colgroup>
          <col style={{ width: '11%' }} />
          <col style={{ width: '4.5%' }} /><col style={{ width: '4.5%' }} /><col style={{ width: '4.5%' }} /><col style={{ width: '4.5%' }} /><col style={{ width: '5.2%' }} /><col style={{ width: '5.4%' }} />
          <col style={{ width: '3.4%' }} /><col style={{ width: '3.4%' }} /><col style={{ width: '3.4%' }} /><col style={{ width: '3.4%' }} /><col style={{ width: '4.8%' }} /><col style={{ width: '5.2%' }} />
          <col style={{ width: '6.3%' }} /><col style={{ width: '6.3%' }} /><col style={{ width: '6.3%' }} /><col style={{ width: '6.3%' }} /><col style={{ width: '5.6%' }} /><col style={{ width: '6%' }} />
        </colgroup>
        <thead>
          <tr>
            <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 13.5, fontWeight: 700 }}>Lokasi</th>
            <th colSpan={6} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 14, fontWeight: 700, padding: '4px' }}>SPD</th>
            <th colSpan={6} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 14, fontWeight: 700, padding: '4px' }}>STD</th>
            <th colSpan={6} style={{ backgroundColor: '#FFF2CC', borderTop: '1px solid #000000', borderRight: '1px solid #000000', fontSize: 14, fontWeight: 700, padding: '4px' }}>APC</th>
          </tr>
          <tr>
            {[0, 1, 2].flatMap((g) =>
              [`${shortMonEn}-${ly2YY}`, `${shortMonEn}-${ly1YY}`, `${lmMonEn}-${lmShortYY}`, `${shortMonEn}-${shortYY}`, 'Grwth\nLM', 'Grwth\nLY'].map((sub, si) => (
                <th key={`${g}-${si}`} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', borderRight: si === 5 ? '1px solid #000000' : 'none', fontSize: 11, fontWeight: 700, padding: '4px 1px', whiteSpace: 'pre-line', lineHeight: 1.1 }}>
                  {sub}
                </th>
              ))
            )}
          </tr>
        </thead>
        <tbody>
          {data.spdBranches.filter((b) => !b.isTotal).map((b, idx, arr) => {
            const isLast = idx === arr.length - 1;
            const cells = [
              { t: fmtJtId(b.spdLy2, 2) }, { t: fmtJtId(b.spdLy1, 2) }, { t: fmtJtId(b.spdLm, 2) }, { t: fmtJtId(b.spdCm, 2) },
              { t: fmtPctId(b.spdGrtLm, 2), g: true }, { t: fmtPctId(b.spdGrtLy, 2), g: true, br: true },
              { t: fmtNumId(Math.round(b.stdLy2), 0) }, { t: fmtNumId(Math.round(b.stdLy1), 0) }, { t: fmtNumId(Math.round(b.stdLm), 0) }, { t: fmtNumId(Math.round(b.stdCm), 0) },
              { t: fmtPctId(b.stdGrtLm, 2), g: true }, { t: fmtPctId(b.stdGrtLy, 2), g: true, br: true },
              { t: fmtNumId(Math.round(b.apcLy2), 0) }, { t: fmtNumId(Math.round(b.apcLy1), 0) }, { t: fmtNumId(Math.round(b.apcLm), 0) }, { t: fmtNumId(Math.round(b.apcCm), 0) },
              { t: fmtPctId(b.apcGrtLm, 2), g: true }, { t: fmtPctId(b.apcGrtLy, 2), g: true, br: true },
            ];
            return (
              <tr key={b.branchName}>
                <td style={{ borderLeft: '1px solid #000000', borderRight: '1px solid #000000', borderBottom: isLast ? '1px solid #000000' : 'none', fontSize: 13, padding: '8px 6px', whiteSpace: 'nowrap' }}>
                  {b.branchName}
                </td>
                {cells.map((c, ci) => (
                  <td
                    key={ci}
                    style={{
                      borderRight: c.br ? '1px solid #000000' : 'none',
                      borderBottom: isLast ? '1px solid #000000' : 'none',
                      textAlign: 'right',
                      fontSize: 12.5,
                      color: c.g && isNegVal(c.t) ? `#${LA_COLORS.redNeg}` : '#111111',
                      padding: '8px 2.5px',
                      whiteSpace: 'nowrap',
                    }}
                  >
                    {c.t}
                  </td>
                ))}
              </tr>
            );
          })}
        </tbody>
      </table>
    </ContentSlideFrame>
  );

  const renderSlide14HijriyahStd = () => {
    const rList = data.hijriRangeSummary.filter((r) => !r.isTotal);
    const rTot = data.hijriRangeSummary.find((r) => r.isTotal);
    const oList = data.hijriOutletRanges.filter((o) => !o.isTotal).slice(0, 5);
    const oTot = data.hijriOutletRanges.find((o) => o.isTotal);

    return (
      <ContentSlideFrame
        bannerTitle="Kinerja STD (Versi Hijriyah)"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="grid grid-cols-12 gap-4 items-start">
          {/* Left 60% — 2 Stacked Range Belanja Tables (EXACT PDF Page 13) */}
          <div className="col-span-7 space-y-3">
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 13, fontWeight: 700, width: '24%', padding: '4px' }}>Keterangan</th>
                  <th colSpan={5} style={{ backgroundColor: '#FFF2CC', fontSize: 13, fontWeight: 700, padding: '4px' }}>Range Belanja</th>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 13, fontWeight: 700 }}>Grand Total</th>
                </tr>
                <tr>
                  {RANGE_BELANJA_KEYS.map((k) => (
                    <th key={k} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 12.5, fontWeight: 700, padding: '3px 2px' }}>{k}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                <tr style={{ borderBottom: '1px solid #D9D9D9' }}>
                  <td style={{ padding: '4px 6px', fontWeight: 700, fontSize: 13 }}>{`${shortMonEn}-${ly1YY}`}</td>
                  {rList.map((r) => <td key={r.label} style={{ textAlign: 'right', padding: '4px 6px', fontSize: 13.5 }}>{fmtNumId(r.std2025, 0)}</td>)}
                  <td style={{ textAlign: 'right', padding: '4px 6px', fontWeight: 700, fontSize: 13.5 }}>{fmtNumId(rTot?.std2025 ?? 0, 0)}</td>
                </tr>
                <tr style={{ borderBottom: '1px solid #000000' }}>
                  <td style={{ padding: '4px 6px', fontWeight: 700, fontSize: 13 }}>{`${shortMonEn}-${shortYY}`}</td>
                  {rList.map((r) => <td key={r.label} style={{ textAlign: 'right', padding: '4px 6px', fontSize: 13.5 }}>{fmtNumId(r.std2026, 0)}</td>)}
                  <td style={{ textAlign: 'right', padding: '4px 6px', fontWeight: 700, fontSize: 13.5 }}>{fmtNumId(rTot?.std2026 ?? 0, 0)}</td>
                </tr>
                <tr data-total-row="true" style={{ borderBottom: '1px solid #000000' }}>
                  <td style={{ padding: '4px 6px', fontWeight: 700, fontSize: 13 }}>{`Growth VS ${data.ly1Year}`}</td>
                  {rList.map((r) => {
                    const t = fmtPctId(r.grt26vs25, 0);
                    return <td key={r.label} data-neg={isNegVal(t) ? 'true' : undefined} style={{ textAlign: 'right', padding: '4px 6px', fontWeight: 700, fontSize: 13.5, color: isNegVal(t) ? `#${LA_COLORS.redNeg}` : '#111111' }}>{t}</td>;
                  })}
                  <td data-neg={isNegVal(fmtPctId(rTot?.grt26vs25 ?? null, 0)) ? 'true' : undefined} style={{ textAlign: 'right', padding: '4px 6px', fontWeight: 700, fontSize: 13.5, color: isNegVal(fmtPctId(rTot?.grt26vs25 ?? null, 0)) ? `#${LA_COLORS.redNeg}` : '#111111' }}>
                    {fmtPctId(rTot?.grt26vs25 ?? null, 0)}
                  </td>
                </tr>
              </tbody>
            </table>

            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 12, fontWeight: 700, width: '24%', padding: '3px' }}>Keterangan</th>
                  <th colSpan={5} style={{ backgroundColor: '#FFF2CC', fontSize: 12, fontWeight: 700, padding: '3px' }}>Range Belanja</th>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 12, fontWeight: 700 }}>Grand Total</th>
                </tr>
                <tr>
                  {RANGE_BELANJA_KEYS.map((k) => (
                    <th key={k} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', fontSize: 11.5, fontWeight: 700, padding: '2px' }}>{k}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                <tr style={{ backgroundColor: '#F5F7FA', fontWeight: 700, borderBottom: '1px solid #CCCCCC' }}>
                  <td style={{ padding: '2.5px 6px', fontSize: 12 }}>{`${shortMonEn}-${shortYY}`}</td>
                  {RANGE_BELANJA_KEYS.map((k) => <td key={k} style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12 }}>{fmtNumId(oTot?.buckets[k] ?? 0, 0)}</td>)}
                  <td style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12 }}>{fmtNumId(oTot?.totalStd ?? 0, 0)}</td>
                </tr>
                {oList.map((o) => (
                  <tr key={`cy-${o.outlet}`}>
                    <td style={{ padding: '2.5px 6px', fontSize: 12 }}>{`Outlet ${o.outlet}`}</td>
                    {RANGE_BELANJA_KEYS.map((k) => <td key={k} style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12 }}>{fmtNumId(o.buckets[k], 0)}</td>)}
                    <td style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12 }}>{fmtNumId(o.totalStd, 0)}</td>
                  </tr>
                ))}
                {/* Bordered Growth Box matching PDF Page 13 */}
                <tr style={{ borderTop: '1.5px solid #000000', borderLeft: '1.5px solid #000000', borderRight: '1.5px solid #000000', fontWeight: 700 }}>
                  <td style={{ padding: '3px 6px', fontSize: 12 }}>{`Growth VS ${data.ly1Year}`}</td>
                  {rList.map((r) => {
                    const t = fmtPctId(r.grt26vs25, 0);
                    return <td key={r.label} style={{ textAlign: 'right', padding: '3px 5px', fontSize: 12, color: isNegVal(t) ? `#${LA_COLORS.redNeg}` : '#111111' }}>{t}</td>;
                  })}
                  <td style={{ textAlign: 'right', padding: '3px 5px', fontSize: 12, color: isNegVal(fmtPctId(rTot?.grt26vs25 ?? null, 0)) ? `#${LA_COLORS.redNeg}` : '#111111' }}>
                    {fmtPctId(rTot?.grt26vs25 ?? null, 0)}
                  </td>
                </tr>
                {oList.map((o, idx) => {
                  const isLast = idx === oList.length - 1;
                  const g = fmtPctId(o.grtLy, 0);
                  return (
                    <tr
                      key={`g-${o.outlet}`}
                      style={{
                        borderLeft: '1.5px solid #000000',
                        borderRight: '1.5px solid #000000',
                        borderBottom: isLast ? '1.5px solid #000000' : 'none',
                      }}
                    >
                      <td style={{ padding: '2.5px 6px', fontSize: 12 }}>{`Outlet ${o.outlet}`}</td>
                      {RANGE_BELANJA_KEYS.map((k) => (
                        <td key={k} style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12, color: isNegVal(g) ? `#${LA_COLORS.redNeg}` : '#111111' }}>
                          {g}
                        </td>
                      ))}
                      <td style={{ textAlign: 'right', padding: '2.5px 5px', fontSize: 12, fontWeight: 700, color: isNegVal(g) ? `#${LA_COLORS.redNeg}` : '#111111' }}>
                        {g}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Right 38% — Soft Blue-Grey Note Panel (EXACT PDF Page 13) */}
          <div className="col-span-5">
            <PdfNoteBox text={getInsight(14)} bordered={false} blueTint fontSize={16.5} />
          </div>
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDES 17, 18, 19: BAB 3 PROMO (EXACT PDF PAGES 15-17) ====================

  const renderSlide17PromoPerformance = () => (
    <ContentSlideFrame
      bannerTitle="Promo Performance"
      assets={assets}
      contentBgUrl={defaultAssets.contentBg}
      headerLogoUrl={defaultAssets.horizontalLogo}
    >
      <div className="flex gap-4 items-stretch">
        {/* Left Split Table: SALES RP */}
        <table className="border-collapse" style={{ width: '63%', tableLayout: 'fixed', border: '1px solid #7F7F7F', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, width: '21%' }}>Mekanisme</th>
              <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, width: '10%' }}>Cont.</th>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, padding: '6px' }}>SALES RP</th>
            </tr>
            <tr>
              {['TARGET', `${lmMonEn}-${lmShortYY}`, `${shortMonEn}-${shortYY}`, 'Grt LM', 'Ach %'].map((h, i) => (
                <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12.5, fontWeight: 700, padding: '5px 3px' }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.promoSummary.map((r) => {
              const isNonPromo = /NON PROMO/i.test(r.mechanism);
              const isTotPromo = r.isSubtotal;
              const isGrand = r.isGrandTotal;
              const bg = isGrand ? '#FFFF00' : isNonPromo ? '#FCE4D6' : isTotPromo ? '#F2F2F2' : '#FFFFFF';
              const bold = Boolean(isGrand || isNonPromo || isTotPromo);
              const grtTxt = fmtPctId(r.grtLm ?? null, 1);
              return (
                <tr key={r.mechanism} data-total-row={isGrand ? 'true' : undefined} style={{ backgroundColor: bg, fontWeight: bold ? 700 : 400 }}>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 12.5 }}>{r.mechanism}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(r.contPct, 2)}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.targetNs), 0)}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.lmNs ?? 0), 0)}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.actualNs), 0)}</td>
                  <td data-neg={isNegVal(grtTxt) ? 'true' : undefined} style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right', color: isNegVal(grtTxt) ? `#${LA_COLORS.redNeg}` : '#111111' }}>{grtTxt}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(r.achNs, 1)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>

        {/* Right Split Table: GP */}
        <table className="border-collapse" style={{ width: '35%', tableLayout: 'fixed', border: '1px solid #7F7F7F', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th colSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, padding: '6px' }}>GP</th>
            </tr>
            <tr>
              {['Target GP', `${shortMonEn}-${shortYY}`, 'GM %'].map((h, i) => (
                <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12.5, fontWeight: 700, padding: '5px 3px' }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.promoSummary.map((r) => {
              const isNonPromo = /NON PROMO/i.test(r.mechanism);
              const isTotPromo = r.isSubtotal;
              const isGrand = r.isGrandTotal;
              const bg = isGrand ? '#FFFF00' : isNonPromo ? '#FCE4D6' : isTotPromo ? '#F2F2F2' : '#FFFFFF';
              const bold = Boolean(isGrand || isNonPromo || isTotPromo);
              return (
                <tr key={r.mechanism} data-total-row={isGrand ? 'true' : undefined} style={{ backgroundColor: bg, fontWeight: bold ? 700 : 400 }}>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.targetGp), 0)}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.actualGp), 0)}</td>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 5px', fontSize: 12.5, textAlign: 'right' }}>{fmtPctId(r.gmPct, 1)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div className="mt-4">
        <PdfNoteBox text={getInsight(17)} bordered fontSize={14.5} />
      </div>
    </ContentSlideFrame>
  );

  const renderSplitPromoSkuBlock = (label: string, rows: PromoSkuDetailRow[], maxRows = 7) => {
    const items = rows.filter((r) => !r.isTotal).slice(0, maxRows);
    const total = rows.find((r) => r.isTotal);
    const renderRows = [...items, ...(total ? [total] : [])];

    return (
      <div>
        <div className="font-bold uppercase mb-1" style={{ fontSize: 12, color: '#000000' }}>
          {label}
        </div>
        <div className="flex gap-2.5 items-stretch">
          {/* Block 1: Item + SALES RP */}
          <table className="border-collapse" style={{ width: '58%', tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
            <thead>
              <tr>
                <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, width: '12%' }}>Item Code</th>
                <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, width: '32%' }}>Nama Barang</th>
                <th colSpan={4} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, padding: '2px' }}>SALES RP</th>
              </tr>
              <tr>
                {['TARGET', 'LM Qty', `${shortMonEn}-${shortYY}`, 'Ach %'].map((h, i) => (
                  <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10, padding: '2px' }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {renderRows.map((r, idx) => (
                <tr key={`${r.sku}-${idx}`} data-total-row={r.isTotal ? 'true' : undefined} style={{ fontWeight: r.isTotal ? 700 : 400, borderTop: r.isTotal ? '1px solid #000000' : '1px solid #ECECEC' }}>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5 }}>{r.isTotal ? '' : r.sku}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{r.isTotal ? 'Grand Total' : r.itemName}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.targetNs), 0)}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right' }}>{fmtNumId(r.lmQty, 0)}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.cmNs), 0)}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right', fontWeight: 700 }}>{fmtPctId(r.achNs, 0)}</td>
                </tr>
              ))}
            </tbody>
          </table>

          {/* Block 2: GP */}
          <table className="border-collapse" style={{ width: '21%', tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
            <thead>
              <tr>
                <th colSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, padding: '2px' }}>GP</th>
              </tr>
              <tr>
                <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10, padding: '2px' }}>{`${shortMonEn}-${shortYY}`}</th>
                <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10, padding: '2px' }}>Act Qty</th>
              </tr>
            </thead>
            <tbody>
              {renderRows.map((r, idx) => (
                <tr key={`gp-${idx}`} data-total-row={r.isTotal ? 'true' : undefined} style={{ fontWeight: r.isTotal ? 700 : 400, borderTop: r.isTotal ? '1px solid #000000' : '1px solid #ECECEC' }}>
                  <td data-neg={r.cmGp < 0 ? 'true' : undefined} style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right', color: r.cmGp < 0 ? `#${LA_COLORS.redNeg}` : '#111111' }}>{fmtNumId(Math.round(r.cmGp), 0)}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right' }}>{fmtNumId(r.cmQty, 0)}</td>
                </tr>
              ))}
            </tbody>
          </table>

          {/* Block 3: GM % */}
          <table className="border-collapse" style={{ width: '19%', tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
            <thead>
              <tr>
                <th colSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, padding: '2px' }}>GM %</th>
              </tr>
              <tr>
                <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10, padding: '2px' }}>{`${shortMonEn}-${shortYY}`}</th>
                <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10, padding: '2px' }}>Ach Qty</th>
              </tr>
            </thead>
            <tbody>
              {renderRows.map((r, idx) => (
                <tr key={`gm-${idx}`} data-total-row={r.isTotal ? 'true' : undefined} style={{ fontWeight: r.isTotal ? 700 : 400, borderTop: r.isTotal ? '1px solid #000000' : '1px solid #ECECEC' }}>
                  <td data-neg={r.gmPct < 0 ? 'true' : undefined} style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right', color: r.gmPct < 0 ? `#${LA_COLORS.redNeg}` : '#111111' }}>{fmtPctId(r.gmPct, 2)}</td>
                  <td style={{ padding: '2.5px 4px', fontSize: 10.5, textAlign: 'right' }}>{fmtPctId(r.achQty, 0)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    );
  };

  // ==================== SLIDES 22, 23, 24: BAB 4 MEMBER (EXACT PDF PAGES 19-21) ====================

  const renderSlide22MemberCont = () => {
    const mt = data.memberTables;
    const rowsAll = [...mt.contMbrRows.slice(0, 7), mt.contMbrTotalRow].filter(Boolean);
    return (
      <ContentSlideFrame
        bannerTitle="Kontribusi Member to STD & NS"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="font-bold mb-1.5" style={{ fontSize: 13 }}>Cont. MBR Terhp STD &amp; NS</div>
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #7F7F7F', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12, width: '11%' }}>OUTLET</th>
              <th colSpan={7} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12, padding: '4px' }}>STD</th>
              <th colSpan={7} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12, padding: '4px' }}>NS</th>
            </tr>
            <tr>
              {[
                `${shortMonEn}-${shortYY}`, 'Existing\nMBR', 'Cont.%', 'New MBR', 'Cont.%', 'Non MBR', 'Cont.%',
                `${shortMonEn}-${shortYY}`, 'Existing MBR', 'Cont.%', 'New MBR', 'Cont.%', 'Non MBR', 'Cont.%',
              ].map((h, i) => (
                <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, padding: '4px 2px', whiteSpace: 'pre-line', lineHeight: 1.1 }}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rowsAll.map((r, idx) => {
              const isTot = idx === rowsAll.length - 1;
              const isPeach = !isTot && idx % 2 === 0;
              return (
                <tr key={r.site} data-total-row={isTot ? 'true' : undefined} style={{ fontWeight: isTot ? 700 : 400, backgroundColor: isTot ? '#000000' : '#FFFFFF' }}>
                  <td style={{ border: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 12, fontWeight: 700, textAlign: isTot ? 'center' : 'left', backgroundColor: isPeach ? '#FCE4D6' : undefined }}>
                    {isTot ? 'Total' : r.site}
                  </td>
                  {[
                    fmtNumId(r.stdTotal, 0), fmtNumId(r.stdExisting, 0), fmtPctId(r.stdExistingContPct, 1),
                    fmtNumId(r.stdNew, 0), fmtPctId(r.stdNewContPct, 1), fmtNumId(r.stdNonMbr, 0), fmtPctId(r.stdNonMbrContPct, 1),
                    fmtNumId(Math.round(r.nsTotal), 0), fmtNumId(Math.round(r.nsExisting), 0), fmtPctId(r.nsExistingContPct, 1),
                    fmtNumId(Math.round(r.nsNew), 0), fmtPctId(r.nsNewContPct, 1), fmtNumId(Math.round(r.nsNonMbr), 0), fmtPctId(r.nsNonMbrContPct, 1),
                  ].map((val, ci) => (
                    <td
                      key={ci}
                      style={{
                        border: '1px solid #BFBFBF',
                        padding: '7px 3px',
                        fontSize: ci >= 7 ? 10.5 : 11.5,
                        textAlign: ci < 7 ? 'center' : 'right',
                        backgroundColor: isPeach && (ci === 1 || ci === 3 || ci === 5) ? '#FCE4D6' : undefined,
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {val}
                    </td>
                  ))}
                </tr>
              );
            })}
          </tbody>
        </table>

        <div className="mt-4">
          <PdfNoteBox text={getInsight(22)} bordered fontSize={14} />
        </div>
      </ContentSlideFrame>
    );
  };

  const renderSlide23MemberFreq = () => {
    const mt = data.memberTables;
    const mLabels = mt.threeMonthLabels.length >= 3 ? mt.threeMonthLabels : ['M-2', 'M-1', `${shortMonEn}-${shortYY}`];
    const trendRows = [...(mt.monthlyRepeatRows ?? []).slice(0, 9), mt.monthlyRepeatAvgRow].filter(Boolean);

    return (
      <ContentSlideFrame
        bannerTitle="Data Frekuensi Belanja Member"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        {/* Top 16-col Table (EXACT PDF Page 20) */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 11, width: '9%' }}>Frekuensi{'\n'}Belanja/{'\n'}Bulan</th>
              <th colSpan={15} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 12, padding: '4px' }}>JUMLAH MEMBER</th>
            </tr>
            <tr>
              {mLabels.flatMap((ml, mi) =>
                [ml, 'Existing\nMBR', 'Cont.%', 'New MBR', 'Cont.%'].map((sub, si) => (
                  <th key={`${mi}-${si}`} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 10.5, padding: '3px 1px', whiteSpace: 'pre-line', lineHeight: 1.1 }}>
                    {sub}
                  </th>
                ))
              )}
            </tr>
          </thead>
          <tbody>
            {(mt.frequencyCohortRows ?? []).map((r) => {
              const isTot = r.bucket === 'GRAND_TOTAL';
              return (
                <tr key={r.label} data-total-row={isTot ? 'true' : undefined} style={{ fontWeight: isTot ? 700 : 400, borderTop: isTot ? '1px solid #000000' : '1px solid #ECECEC' }}>
                  <td style={{ borderRight: '1px solid #7F7F7F', padding: '3.5px 4px', fontSize: 11.5, fontWeight: 700, textAlign: 'center' }}>{r.label}</td>
                  {[0, 1, 2].flatMap((mi) => {
                    const m = r.months[mi] ?? { existing: 0, newMbr: 0 };
                    const tot = (m.existing || 0) + (m.newMbr || 0);
                    const exPct = tot > 0 ? (m.existing / tot) * 100 : 0;
                    const nwPct = tot > 0 ? (m.newMbr / tot) * 100 : 0;
                    return [
                      fmtNumId(tot, 0),
                      fmtNumId(m.existing, 0),
                      fmtPctId(exPct, isTot ? 1 : 2),
                      fmtNumId(m.newMbr, 0),
                      fmtPctId(nwPct, isTot ? 1 : 2),
                    ].map((v, si) => (
                      <td key={`${mi}-${si}`} style={{ borderRight: si === 4 ? '1px solid #7F7F7F' : 'none', padding: '3.5px 2px', fontSize: 11.5, textAlign: 'center' }}>
                        {v}
                      </td>
                    ));
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        {/* Bottom Split: Left Repeat Rate Table + Right Bordered Note Box (EXACT PDF Page 20) */}
        <div className="grid grid-cols-12 gap-5 mt-4 items-start">
          <div className="col-span-6">
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #7F7F7F', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr style={{ backgroundColor: '#FFF2CC' }}>
                  {['Frekuensi Belanja/ Bulan', 'Total MBR Belanja', 'AVG Frekuensi Belanja', 'MBR Repeat (≥2x)', 'Repeat Rate', 'Growth vs Bulan Lalu'].map((h, i) => (
                    <th key={i} style={{ border: '1px solid #7F7F7F', fontSize: 10.5, padding: '5px 3px', lineHeight: 1.15 }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {trendRows.map((tr, idx) => {
                  const isAvg = idx === trendRows.length - 1;
                  const grt = isAvg ? '' : fmtPctId(tr.growthVsPrevPct, 0);
                  const neg = isNegVal(grt);
                  return (
                    <tr key={tr.monthLabel} data-total-row={isAvg ? 'true' : undefined} style={{ fontWeight: isAvg ? 700 : 400, borderTop: isAvg ? '1px solid #000000' : 'none' }}>
                      <td style={{ borderRight: '1px solid #7F7F7F', padding: '2.5px 6px', fontSize: 11.5, fontWeight: 700, textAlign: isAvg ? 'center' : 'left' }}>
                        {isAvg ? 'RATA-RATA' : tr.monthLabel}
                      </td>
                      <td style={{ padding: '2.5px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(tr.totalMbrBelanja, 0)}</td>
                      <td style={{ padding: '2.5px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(tr.avgFrekuensi, 1)}</td>
                      <td style={{ padding: '2.5px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(tr.mbrRepeat, 0)}</td>
                      <td style={{ padding: '2.5px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtPctId(tr.repeatRatePct, 0)}</td>
                      <td style={{ padding: '2.5px 4px', fontSize: 11.5, textAlign: 'center', fontWeight: 700, color: neg ? `#${LA_COLORS.redNeg}` : grt ? `#${LA_COLORS.greenPos}` : '#111111' }}>
                        {grt}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="col-span-6 flex flex-col justify-between h-full">
            <PdfNoteBox text={getInsight(23)} bordered fontSize={15.5} />
            <div className="italic text-xs mt-12 text-slate-800">
              *Repeat Rate : Persentase MBR Repeat dibandingkan Total MBR
            </div>
          </div>
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== SLIDES 27-30: BAB 5 MARKETPLACE (100% REPORT MARKETPLACE) ====================

  const renderSlide27MpSummary = () => {
    const ov = data.mpOverview[0];
    const fmtOrDashJt = (n?: number) => (n && Math.abs(n) > 0.01 ? fmtJtId(n, 2) : '-');
    const fmtOrDashPct = (n?: number) => (n && Math.abs(n) > 0.01 ? fmtPctId(n, 2) : '-');
    return (
      <ContentSlideFrame
        bannerTitle="Performance Summary — Marketplace"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        {/* Top Table: Real MTD & YTD (LY-2, LY-1, CY, Target, %ACH) */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th rowSpan={2} style={{ backgroundColor: '#A6A6A6', color: '#FFFFFF', border: '1px solid #000000', fontSize: 14, fontWeight: 700, width: '13%' }}>DESC</th>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 14.5, fontWeight: 700, padding: '5px' }}>MTD</th>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 14.5, fontWeight: 700, padding: '5px' }}>YTD</th>
            </tr>
            <tr>
              {[`${shortMonEn}-${ly2YY}`, `${shortMonEn}-${ly1YY}`, `${shortMonEn}-${shortYY}`, 'Target', '%ACH', String(data.ly2Year), String(data.ly1Year), String(data.year), 'Target', '%ACH'].map((h, i) => (
                <th key={i} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', borderRight: i === 4 || i === 9 ? '1px solid #000000' : 'none', fontSize: 13.5, fontWeight: 700, padding: '4px 3px' }}>
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {[
              {
                lbl: 'NS (Jt)',
                vals: [
                  fmtOrDashJt(ov?.mtdLy2Ns),
                  fmtOrDashJt(ov?.mtdLy1Ns),
                  fmtJtId(ov?.mtdNs, 2),
                  fmtOrDashJt(ov?.mtdTargetNs),
                  fmtPctId(ov?.mtdAchNs, 1),
                  fmtOrDashJt(ov?.ytdLy2Ns),
                  fmtOrDashJt(ov?.ytdLy1Ns),
                  fmtJtId(ov?.ytdNs, 2),
                  fmtOrDashJt(ov?.ytdTargetNs),
                  fmtPctId(ov?.ytdAchNs, 1),
                ],
                peachCols: [2, 4, 7],
                boldAll: false,
              },
              {
                lbl: 'GP (Jt)',
                vals: [
                  fmtOrDashJt(ov?.mtdLy2Gp),
                  fmtOrDashJt(ov?.mtdLy1Gp),
                  fmtJtId(ov?.mtdGp, 2),
                  fmtOrDashJt(ov?.mtdTargetGp),
                  fmtPctId(ov?.mtdAchGp, 1),
                  fmtOrDashJt(ov?.ytdLy2Gp),
                  fmtOrDashJt(ov?.ytdLy1Gp),
                  fmtJtId(ov?.ytdGp, 2),
                  fmtOrDashJt(ov?.ytdTargetGp),
                  fmtPctId(ov?.ytdAchGp, 1),
                ],
                peachCols: [],
                boldAll: false,
              },
              {
                lbl: '%GM',
                vals: [
                  fmtOrDashPct(ov?.mtdLy2GmPct),
                  fmtOrDashPct(ov?.mtdLy1GmPct),
                  fmtPctId(ov?.mtdGmPct, 2),
                  fmtPctId(ov?.mtdTargetGmPct ?? 31, 2),
                  fmtPctId(ov && ov.mtdTargetGmPct > 0 ? (ov.mtdGmPct / ov.mtdTargetGmPct) * 100 : null, 1),
                  fmtOrDashPct(ov?.ytdLy2GmPct),
                  fmtOrDashPct(ov?.ytdLy1GmPct),
                  fmtPctId(ov?.ytdGmPct, 2),
                  fmtPctId(ov?.ytdTargetGmPct ?? 31, 2),
                  fmtPctId(ov && ov.ytdTargetGmPct > 0 ? (ov.ytdGmPct / ov.ytdTargetGmPct) * 100 : null, 1),
                ],
                peachCols: [],
                boldAll: true,
              },
            ].map((row) => (
              <tr key={row.lbl}>
                <td style={{ borderRight: '1px solid #000000', textAlign: 'center', fontWeight: 700, fontSize: 14, padding: '5px' }}>{row.lbl}</td>
                {row.vals.map((v, i) => (
                  <td
                    key={i}
                    style={{
                      backgroundColor: row.peachCols.includes(i) ? '#F8CBAD' : '#FFFFFF',
                      borderRight: i === 4 || i === 9 ? '1px solid #000000' : 'none',
                      textAlign: 'center',
                      fontSize: 14,
                      fontWeight: row.boldAll || i === 4 || i === 9 ? 700 : 400,
                      padding: '5px 3px',
                    }}
                  >
                    {v}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>

        <div style={{ height: 18 }} />

        {/* Bottom Table: 3 Real Channels (Shopee, Tokopedia, TikTok Shop) + Fees & Net Settlement */}
        <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr>
              <th rowSpan={2} style={{ backgroundColor: '#A6A6A6', color: '#FFFFFF', border: '1px solid #000000', fontSize: 13.5, fontWeight: 700, width: '14%' }}>CHANNEL</th>
              <th colSpan={4} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 13, padding: '4px' }}>PERFORMA KUARTALAN ({data.year})</th>
              <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 13, padding: '4px' }}>YTD {data.year} &amp; NET SETTLEMENT</th>
            </tr>
            <tr>
              {['Q1 (Jt)', 'Q2 (Jt)', 'Q3 (Jt)', `${shortMonEn}-${shortYY} (Jt)`, 'YTD NS (Jt)', 'Biaya MP (Jt)', 'Settlement (Jt)', 'Fee %', 'Cont.%'].map((h, i) => (
                <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 12.2, fontWeight: 700, padding: '4px 2px' }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.mpChannelQuarters.map((r) => (
              <tr key={r.channel} data-total-row={r.isTotal ? 'true' : undefined} style={{ backgroundColor: r.isTotal ? '#000000' : '#FFFFFF', fontWeight: r.isTotal ? 700 : 400, borderTop: r.isTotal ? '1px solid #000000' : 'none' }}>
                <td style={{ borderRight: '1px solid #000000', padding: '6px 8px', fontSize: 13.5, fontWeight: 700 }}>{r.channel}</td>
                <td style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13 }}>{fmtJtId(r.q1Ns, 2)}</td>
                <td style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13 }}>{fmtJtId(r.q2Ns, 2)}</td>
                <td style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13 }}>{fmtJtId(r.q3Ns, 2)}</td>
                <td style={{ textAlign: 'right', borderRight: '1px solid #000000', padding: '6px 6px', fontSize: 13, fontWeight: 700 }}>{fmtJtId(r.cmNs, 2)}</td>
                <td style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13, fontWeight: 700 }}>{fmtJtId(r.ytdNs, 2)}</td>
                <td data-neg="true" style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13, color: `#${LA_COLORS.redNeg}` }}>{fmtJtId(r.ytdTotalFees, 2)}</td>
                <td data-pos="true" style={{ textAlign: 'right', padding: '6px 6px', fontSize: 13, fontWeight: 700, color: `#${LA_COLORS.greenPos}` }}>{fmtJtId(r.ytdNetSettlement, 2)}</td>
                <td style={{ textAlign: 'center', padding: '6px 4px', fontSize: 13 }}>{fmtPctId(r.feeRatioPct, 1)}</td>
                <td style={{ textAlign: 'center', padding: '6px 4px', fontSize: 13, fontWeight: 700 }}>{fmtPctId(r.contPct, 1)}</td>
              </tr>
            ))}
          </tbody>
        </table>

        <div className="mt-3.5">
          <PdfNoteBox text={getInsight(27)} bordered fontSize={14} />
        </div>
      </ContentSlideFrame>
    );
  };

  const renderSlide28MarketingTools = () => {
    const ts = data.mpToolsSummary;
    const totalCm = Math.max(1, ts.totalCmSales);
    const shopeePct = (ts.shopeeTotal / totalCm) * 100;
    const topedPct = (ts.tokopediaTotal / totalCm) * 100;
    const tiktokPct = (ts.tiktokTotal / totalCm) * 100;

    const toolRows = [
      { name: 'Sales Total Marketplace', val: ts.totalCmSales, cont: ts.totalCmSales > 0 ? 100 : 0, bg: '#FFFFFF', bold: true },
      { name: 'Shopee Total', val: ts.shopeeTotal, cont: shopeePct, bg: '#FFE699', bold: true },
      { name: '  • Shopee Organik / Produk', val: ts.shopeeOrganic, cont: (ts.shopeeOrganic / totalCm) * 100, bg: '#FFFFFF', bold: false },
      { name: '  • Iklan Shopee', val: ts.shopeeAds, cont: (ts.shopeeAds / totalCm) * 100, bg: '#FFFFFF', bold: false },
      { name: '  • Live & Video/Aff Shopee', val: ts.shopeeLive + ts.shopeeVideoAff, cont: ((ts.shopeeLive + ts.shopeeVideoAff) / totalCm) * 100, bg: '#FFFFFF', bold: false },
      { name: 'Tokopedia Total', val: ts.tokopediaTotal, cont: topedPct, bg: '#C6E0B4', bold: true },
      { name: 'TikTok Shop Total', val: ts.tiktokTotal, cont: tiktokPct, bg: '#E0F2FE', bold: true },
    ];

    const slices = [
      { label: 'Shopee Organik', pct: (ts.shopeeOrganic / totalCm) * 100, color: '#ED7D31' },
      { label: 'Iklan Shopee', pct: (ts.shopeeAds / totalCm) * 100, color: '#FFC000' },
      { label: 'Live/Video Shopee', pct: ((ts.shopeeLive + ts.shopeeVideoAff) / totalCm) * 100, color: '#70AD47' },
      { label: 'Tokopedia', pct: topedPct, color: '#2E7D32' },
      { label: 'TikTok Shop', pct: tiktokPct, color: '#0EA5E9' },
    ];
    let accAngle = -90;
    const piePaths = slices.map((s) => {
      const deg = Math.max(0.5, (s.pct / 100) * 360);
      const startRad = (accAngle * Math.PI) / 180;
      const endRad = ((accAngle + deg) * Math.PI) / 180;
      accAngle += deg;
      const cx = 180, cy = 180, r = 115;
      const x1 = cx + r * Math.cos(startRad), y1 = cy + r * Math.sin(startRad);
      const x2 = cx + r * Math.cos(endRad), y2 = cy + r * Math.sin(endRad);
      const large = deg > 180 ? 1 : 0;
      return { ...s, d: `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z` };
    });

    return (
      <ContentSlideFrame
        bannerTitle="Marketing Tools & Fees Performance"
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="grid grid-cols-12 gap-5 items-center flex-1">
          {/* Left 45% Concentric Donut + Pie */}
          <div className="col-span-5 flex flex-col items-center">
            <div className="font-bold text-sm mb-1">{`KONTRIBUSI TOOLS & KANAL ${shortMonEn.toUpperCase()}-${shortYY}`}</div>
            <svg width="340" height="330" viewBox="0 0 360 360">
              <circle cx="180" cy="180" r="142" fill="none" stroke="#FFE699" strokeWidth="24" />
              {topedPct > 0.5 && (
                <circle
                  cx="180"
                  cy="180"
                  r="142"
                  fill="none"
                  stroke="#C6E0B4"
                  strokeWidth="24"
                  strokeDasharray={`${(topedPct / 100) * 2 * Math.PI * 142} ${2 * Math.PI * 142}`}
                  transform="rotate(-90 180 180)"
                />
              )}
              {piePaths.map((p) => (
                <path key={p.label} d={p.d} fill={p.color} stroke="#FFFFFF" strokeWidth="2" />
              ))}
            </svg>
            <div className="flex flex-wrap justify-center gap-2.5 text-[11.5px] font-bold -mt-2">
              <span className="inline-flex items-center gap-1"><span className="w-3 h-3 rounded-xs" style={{ backgroundColor: '#FFE699' }} />Shopee ({fmtPctId(shopeePct, 1)})</span>
              <span className="inline-flex items-center gap-1"><span className="w-3 h-3 rounded-xs" style={{ backgroundColor: '#C6E0B4' }} />Tokopedia ({fmtPctId(topedPct, 1)})</span>
              <span className="inline-flex items-center gap-1"><span className="w-3 h-3 rounded-xs" style={{ backgroundColor: '#0EA5E9' }} />TikTok ({fmtPctId(tiktokPct, 1)})</span>
            </div>
          </div>

          {/* Right 55% Tools Table + Fees & Settlement Strip */}
          <div className="col-span-7 space-y-3">
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13.5, fontWeight: 700, width: '44%' }}>TOOLS / KANAL</th>
                  <th colSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13.5, fontWeight: 700, padding: '5px' }}>{`${shortMonEn}-${shortYY}`}</th>
                </tr>
                <tr>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, padding: '4px' }}>Value (Rp)</th>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13, fontWeight: 700, padding: '4px' }}>Cont.%</th>
                </tr>
              </thead>
              <tbody>
                {toolRows.map((tr, idx) => (
                  <tr key={tr.name} data-total-row={idx === 0 ? 'true' : undefined} style={{ backgroundColor: tr.bg, fontWeight: tr.bold ? 700 : 400 }}>
                    <td style={{ borderRight: '1px solid #7F7F7F', padding: '5.5px 9px', fontSize: 13.5, whiteSpace: 'pre' }}>{tr.name}</td>
                    <td style={{ padding: '5.5px 9px', fontSize: 13.5, textAlign: 'right' }}>{fmtNumId(Math.round(tr.val), 0)}</td>
                    <td style={{ padding: '5.5px 9px', fontSize: 13.5, textAlign: 'right' }}>{fmtPctId(tr.cont, 2)}</td>
                  </tr>
                ))}
              </tbody>
            </table>

            {/* Fees & Net Settlement Mini Summary Table */}
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11.5, padding: '4px' }}>Admin/Komisi</th>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11.5, padding: '4px' }}>Layanan/Ongkir</th>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11.5, padding: '4px' }}>Promo/Iklan</th>
                  <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11.5, padding: '4px' }}>Total Biaya</th>
                  <th style={{ backgroundColor: '#DCFCE7', border: '1px solid #000000', fontSize: 11.5, padding: '4px' }}>Net Settlement</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td style={{ border: '1px solid #000000', textAlign: 'center', fontSize: 12.5, padding: '5px 3px' }}>{fmtJtId(ts.adminFee, 2)}</td>
                  <td style={{ border: '1px solid #000000', textAlign: 'center', fontSize: 12.5, padding: '5px 3px' }}>{fmtJtId(ts.shippingFee, 2)}</td>
                  <td style={{ border: '1px solid #000000', textAlign: 'center', fontSize: 12.5, padding: '5px 3px' }}>{fmtJtId(ts.promoFee + ts.adsFee, 2)}</td>
                  <td style={{ border: '1px solid #000000', textAlign: 'center', fontSize: 12, fontWeight: 700, color: `#${LA_COLORS.redNeg}`, padding: '5px 3px' }}>
                    {fmtJtId(ts.totalFees, 2)} ({fmtPctId(ts.feeRatioPct, 1)})
                  </td>
                  <td style={{ border: '1px solid #000000', textAlign: 'center', fontSize: 13, fontWeight: 700, color: `#${LA_COLORS.greenPos}`, backgroundColor: '#F0FDF4', padding: '5px 3px' }}>
                    {fmtJtId(ts.netSettlement, 2)}
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>

        <div className="mt-2.5">
          <PdfNoteBox text={getInsight(28)} bordered fontSize={14} />
        </div>
      </ContentSlideFrame>
    );
  };

  const renderSlide29ShopeeAds = () => (
    <ContentSlideFrame
      bannerTitle="Marketing Tools Performance (Iklan)"
      assets={assets}
      contentBgUrl={defaultAssets.contentBg}
      headerLogoUrl={defaultAssets.horizontalLogo}
    >
      <div className="font-bold text-xs uppercase mb-1.5">PERFORMA IKLAN BY MO. (SHOPEE)</div>
      <div className="flex gap-4 items-stretch">
        {/* Left Split Table */}
        <table className="border-collapse" style={{ width: '53%', tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr style={{ backgroundColor: '#FFF2CC' }}>
              {['Bulan', 'Jumlah\nDilihat', 'Jumlah Klik', 'Konversi\nKlik', 'Jumlah\nOrder', 'Konversi\nOrder'].map((h, i) => (
                <th key={i} style={{ border: '1px solid #7F7F7F', fontSize: 11.5, padding: '4px 2px', whiteSpace: 'pre-line', lineHeight: 1.1 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.shopeeAdsRows.slice(0, 14).map((r) => {
              const bg = r.isGrandTotal ? '#D9E1F2' : r.isSubtotal ? '#FFF2CC' : '#FFFFFF';
              const bold = Boolean(r.isGrandTotal || r.isSubtotal);
              return (
                <tr key={r.label} data-total-row={r.isGrandTotal ? 'true' : undefined} style={{ backgroundColor: bg, fontWeight: bold ? 700 : 400, borderTop: bold ? '1px solid #7F7F7F' : 'none' }}>
                  <td style={{ borderRight: '1px solid #7F7F7F', padding: '3px 6px', fontSize: 11.5, fontWeight: 700 }}>{r.label}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(r.views, 0)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(r.clicks, 0)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtPctId(r.ctrPct, 2)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtNumId(r.orders, 0)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtPctId(r.convOrderPct, 2)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>

        {/* Right Split Table */}
        <table className="border-collapse" style={{ width: '45%', tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
          <thead>
            <tr style={{ backgroundColor: '#FFF2CC' }}>
              {['Sales RP\n(iklan)', 'Sales Total', 'Cont.%', 'Biaya Iklan', 'CR%'].map((h, i) => (
                <th key={i} style={{ border: '1px solid #7F7F7F', fontSize: 11.5, padding: '4px 2px', whiteSpace: 'pre-line', lineHeight: 1.1 }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {data.shopeeAdsRows.slice(0, 14).map((r) => {
              const bg = r.isGrandTotal ? '#D9E1F2' : r.isSubtotal ? '#FFF2CC' : '#FFFFFF';
              const bold = Boolean(r.isGrandTotal || r.isSubtotal);
              return (
                <tr key={`r-${r.label}`} data-total-row={r.isGrandTotal ? 'true' : undefined} style={{ backgroundColor: bg, fontWeight: bold ? 700 : 400, borderTop: bold ? '1px solid #7F7F7F' : 'none' }}>
                  <td style={{ padding: '3px 5px', fontSize: 11.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.adsSales), 0)}</td>
                  <td style={{ padding: '3px 5px', fontSize: 11.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.totalSales), 0)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtPctId(r.contPct, 2)}</td>
                  <td style={{ padding: '3px 5px', fontSize: 11.5, textAlign: 'right' }}>{fmtNumId(Math.round(r.adsCost), 0)}</td>
                  <td style={{ padding: '3px 4px', fontSize: 11.5, textAlign: 'center' }}>{fmtPctId(r.crPct, 2)}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div className="mt-3">
        <PdfNoteBox text={getInsight(29)} bordered fontSize={14} />
      </div>
    </ContentSlideFrame>
  );

  // ==================== SLIDES 33, 34 & 35: BAB 6 DIGITAL MARKETING ====================

  const renderSlide33InstagramTrend = () => {
    const igRows = data.marketingInput.instagramMonthly.slice(0, Math.max(9, data.month));
    const maxReach = Math.max(100, ...igRows.map((r) => Math.max(r.reach || 0, r.engaged || 0)));
    const maxFoll = Math.max(100, ...igRows.map((r) => r.followers || 0));
    const minFoll = Math.min(...igRows.map((r) => r.followers || maxFoll));
    const follSpan = Math.max(10, maxFoll - minFoll * 0.96);

    const chartW = 1040;
    const chartH = 225;
    const stepX = chartW / Math.max(1, igRows.length);

    const reachPoints = igRows
      .map((r, i) => {
        const x = stepX * i + stepX / 2;
        const y = chartH - 12 - ((r.reach || 0) / maxReach) * (chartH - 30);
        return `${x},${y}`;
      })
      .join(' ');
    const engPoints = igRows
      .map((r, i) => {
        const x = stepX * i + stepX / 2;
        const y = chartH - 12 - ((r.engaged || 0) / maxReach) * (chartH - 30);
        return `${x},${y}`;
      })
      .join(' ');

    return (
      <ContentSlideFrame
        bannerTitle={`Digital Marketing: Instagram Trend ${shortMonEn}-${shortYY}`}
        bannerWidth={840}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="font-bold text-xs uppercase mb-1">INSTAGRAM STATISTIC VS LM</div>

        {/* Bordered Combo Chart + Integrated Data Table Card (EXACT PDF Page 29) */}
        <div className="bg-white border border-black p-3">
          <div className="text-center font-bold text-slate-600 text-lg mb-2">
            Lawang Agung Instagram Indicator
          </div>

          {data.marketingInput.instagramChartImageDataUrl ? (
            <div className="flex justify-center" style={{ height: 325 }}>
              <img
                src={data.marketingInput.instagramChartImageDataUrl}
                alt="Instagram Indicator"
                className="max-h-full max-w-full object-contain"
              />
            </div>
          ) : (
            <div>
              <div className="flex items-center">
                <div className="w-40 shrink-0" />
                <svg viewBox={`0 0 ${chartW} ${chartH}`} className="flex-1" style={{ height: 215 }}>
                  {[0, 0.25, 0.5, 0.75, 1].map((t) => {
                    const y = chartH - 12 - t * (chartH - 30);
                    return <line key={t} x1={0} x2={chartW} y1={y} y2={y} stroke="#E5E7EB" strokeWidth="1" />;
                  })}
                  {/* Blue Columns: Followers */}
                  {igRows.map((r, i) => {
                    const barW = Math.min(34, stepX * 0.34);
                    const x = stepX * i + stepX / 2 - barW / 2;
                    const norm = r.followers > 0 ? Math.max(0.15, (r.followers - minFoll * 0.96) / follSpan) : 0.04;
                    const bh = norm * (chartH - 38);
                    return (
                      <rect
                        key={r.monthCode}
                        x={x}
                        y={chartH - 12 - bh}
                        width={barW}
                        height={bh}
                        fill="#4472C4"
                      />
                    );
                  })}
                  {/* Red Line: Reach */}
                  <polyline fill="none" stroke="#D93025" strokeWidth="2.8" points={reachPoints} />
                  {igRows.map((r, i) => {
                    const x = stepX * i + stepX / 2;
                    const y = chartH - 12 - ((r.reach || 0) / maxReach) * (chartH - 30);
                    return <circle key={`r-${i}`} cx={x} cy={y} r="4.5" fill="#D93025" />;
                  })}
                  {/* Yellow Line: Account Engaged */}
                  <polyline fill="none" stroke="#FFC000" strokeWidth="2.6" points={engPoints} />
                  {igRows.map((r, i) => {
                    const x = stepX * i + stepX / 2;
                    const y = chartH - 12 - ((r.engaged || 0) / maxReach) * (chartH - 30);
                    return <circle key={`e-${i}`} cx={x} cy={y} r="4" fill="#FFC000" />;
                  })}
                </svg>
              </div>

              {/* Integrated Data Table directly under X-axis (EXACT PDF Page 29) */}
              <table className="w-full border-collapse text-xs" style={{ tableLayout: 'fixed', fontVariantNumeric: 'tabular-nums' }}>
                <thead>
                  <tr>
                    <th style={{ width: 160, border: '1px solid #D1D5DB', padding: '3px 6px' }} />
                    {igRows.map((r) => (
                      <th key={r.monthCode} style={{ border: '1px solid #D1D5DB', padding: '3px 2px', textAlign: 'center', fontWeight: 600, color: '#4B5563' }}>
                        {r.monthLabel}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td style={{ border: '1px solid #D1D5DB', padding: '3px 6px', fontWeight: 600 }}>
                      <span className="inline-block w-3 h-2 mr-1.5" style={{ backgroundColor: '#4472C4' }} />Followers
                    </td>
                    {igRows.map((r) => (
                      <td key={r.monthCode} style={{ border: '1px solid #D1D5DB', padding: '3px 2px', textAlign: 'center' }}>{fmtNumId(r.followers, 0)}</td>
                    ))}
                  </tr>
                  <tr>
                    <td style={{ border: '1px solid #D1D5DB', padding: '3px 6px', fontWeight: 600 }}>
                      <span className="inline-block w-3 h-0.5 mr-1.5 align-middle" style={{ backgroundColor: '#D93025' }} />Reach
                    </td>
                    {igRows.map((r) => (
                      <td key={r.monthCode} style={{ border: '1px solid #D1D5DB', padding: '3px 2px', textAlign: 'center' }}>{fmtNumId(r.reach, 0)}</td>
                    ))}
                  </tr>
                  <tr>
                    <td style={{ border: '1px solid #D1D5DB', padding: '3px 6px', fontWeight: 600 }}>
                      <span className="inline-block w-3 h-0.5 mr-1.5 align-middle" style={{ backgroundColor: '#FFC000' }} />Account Engaged
                    </td>
                    {igRows.map((r) => (
                      <td key={r.monthCode} style={{ border: '1px solid #D1D5DB', padding: '3px 2px', textAlign: 'center' }}>{fmtNumId(r.engaged, 0)}</td>
                    ))}
                  </tr>
                </tbody>
              </table>
            </div>
          )}
        </div>

        <div className="mt-3">
          <PdfNoteBox text={getInsight(33)} bordered fontSize={14.5} />
        </div>
      </ContentSlideFrame>
    );
  };

  const renderSlide34SocmedStrategy = () => (
    <ContentSlideFrame
      bannerTitle="Evaluasi & Strategi Konten Digital Marketing"
      bannerWidth={940}
      assets={assets}
      contentBgUrl={defaultAssets.contentBg}
      headerLogoUrl={defaultAssets.horizontalLogo}
    >
      <div className="grid grid-cols-12 gap-6 items-start flex-1 pt-2">
        <div className="col-span-8 space-y-4" style={{ fontSize: 16.5, lineHeight: 1.38, color: '#111111' }}>
          <div>
            <div className="font-bold uppercase">KONDISI SEBELUMNYA</div>
            <div>Aktivitas konten Digital Marketing sebelumnya lebih banyak berfokus pada:</div>
            <div className="pl-2 mt-1 space-y-0.5">
              <div>• Konten <strong>promosi</strong> dalam format foto.</div>
              <div>• Konten <strong>informasi/fakta</strong> dalam format foto.</div>
              <div>• Fokus pada <strong>konsistensi posting dan pertumbuhan followers.</strong></div>
            </div>
          </div>

          <div>
            <div className="font-bold uppercase">{`STRATEGI KONTEN ${nextMonthName.toUpperCase()}`}</div>
            <div className="font-bold">DARI &ldquo;INFORMASI&rdquo; → &ldquo;EXPERIENCE &amp; STORYTELLING&rdquo;</div>
            <div>Konten video akan lebih banyak menampilkan:</div>
            <div className="mt-1 space-y-1.5" style={{ fontSize: 15.5 }}>
              <div><strong>PRODUCT</strong><br />Mengenalkan produk secara lebih detail, karakteristik, manfaat, dan pilihan produk.</div>
              <div><strong>QUALITY</strong><br />Menunjukkan kualitas produk secara nyata sehingga audience lebih memahami value produk yang ditawarkan.</div>
              <div><strong>PRICE</strong><br />Mengkomunikasikan harga dan value secara lebih menarik dan mudah dipahami.</div>
              <div><strong>STORE</strong><br />Menampilkan kondisi toko, suasana, kelengkapan produk, pelayanan, serta pengalaman customer saat berbelanja.</div>
              <div><strong>STORY</strong><br />Mengemas informasi produk dan toko melalui storytelling yang lebih natural dan menarik untuk ditonton.</div>
            </div>
          </div>
        </div>

        {/* Right 3x3 Instagram Feed Grid (EXACT PDF Page 30) */}
        <div className="col-span-4 flex items-center justify-center">
          {data.marketingInput.instagramFeedImageDataUrl ? (
            <img
              src={data.marketingInput.instagramFeedImageDataUrl}
              alt="Instagram Feed Grid"
              className="w-full max-h-[540px] object-contain border border-slate-300 shadow-sm"
            />
          ) : (
            <div className="w-full h-[500px] border border-slate-300 bg-white/80 rounded-lg flex flex-col items-center justify-center text-center p-6 text-slate-500 text-sm">
              <div className="font-bold text-slate-700 mb-1">Grid Feed Instagram 3×3</div>
              <div>{assets.instagramHandle || '@lawangagung.pusatkurma'}</div>
              <div className="text-xs text-slate-400 mt-2">
                Upload screenshot grid feed pada tab &quot;Input Marketing&quot;
              </div>
            </div>
          )}
        </div>
      </div>
    </ContentSlideFrame>
  );

  const renderSlide35GoogleDigitalMarketing = () => {
    const gm = data.googleDigitalMarketing;
    const p = gm.periods;
    const kpiCards = [
      {
        title: 'TOTAL VIEWS GMB',
        val: fmtNumId(gm.curr.totalViews, 0),
        mom: calcCrmGrowthPct(gm.curr.totalViews, gm.m1.totalViews),
        ly: calcCrmGrowthPct(gm.curr.totalViews, gm.ly.totalViews),
        highlight: false,
      },
      {
        title: 'GOOGLE PENELUSURAN',
        val: fmtNumId(gm.curr.searchViews, 0),
        mom: calcCrmGrowthPct(gm.curr.searchViews, gm.m1.searchViews),
        ly: calcCrmGrowthPct(gm.curr.searchViews, gm.ly.searchViews),
        highlight: false,
      },
      {
        title: 'GOOGLE MAPS VIEWS',
        val: fmtNumId(gm.curr.mapsViews, 0),
        mom: calcCrmGrowthPct(gm.curr.mapsViews, gm.m1.mapsViews),
        ly: calcCrmGrowthPct(gm.curr.mapsViews, gm.ly.mapsViews),
        highlight: false,
      },
      {
        title: 'PERMINTAAN RUTE',
        val: fmtNumId(gm.curr.directionRequests, 0),
        mom: calcCrmGrowthPct(gm.curr.directionRequests, gm.m1.directionRequests),
        ly: calcCrmGrowthPct(gm.curr.directionRequests, gm.ly.directionRequests),
        highlight: true,
      },
      {
        title: 'TELEPON & SITUS WEB',
        val: fmtNumId(gm.curr.totalActions, 0),
        mom: calcCrmGrowthPct(gm.curr.totalActions, gm.m1.totalActions),
        ly: calcCrmGrowthPct(gm.curr.totalActions, gm.ly.totalActions),
        highlight: false,
      },
    ];

    const outletRows = gm.outlets.slice(0, 8);
    const chartOutlets = gm.outlets.filter((o) => !o.isTotal).slice(0, 6);
    const maxRute = Math.max(1, ...chartOutlets.map((o) => Math.max(o.currRute, o.m1Rute)));

    return (
      <ContentSlideFrame
        bannerTitle={`Digital Marketing: Google (GMB) ${shortMonEn}-${shortYY}`}
        bannerWidth={880}
        assets={assets}
        contentBgUrl={defaultAssets.contentBg}
        headerLogoUrl={defaultAssets.horizontalLogo}
      >
        <div className="flex flex-col flex-1 gap-3">
          {/* Top 5 Executive KPI Cards */}
          <div className="grid grid-cols-5 gap-3">
            {kpiCards.map((kc) => (
              <div
                key={kc.title}
                className="px-3 py-2.5 border"
                style={{
                  backgroundColor: kc.highlight ? '#FFF8E1' : '#FFFFFF',
                  borderColor: kc.highlight ? '#F5B800' : '#BFBFBF',
                  borderWidth: kc.highlight ? 2 : 1,
                }}
              >
                <div
                  className="font-bold uppercase tracking-wide"
                  style={{ fontSize: 10.5, color: kc.highlight ? '#92400E' : '#595959' }}
                >
                  {kc.title}
                </div>
                <div
                  className="font-bold mt-0.5"
                  style={{ fontSize: 23, color: '#000000', fontVariantNumeric: 'tabular-nums' }}
                >
                  {kc.val}
                </div>
                <div
                  className="font-bold mt-0.5 flex items-center gap-2"
                  style={{ fontSize: 10.5, fontVariantNumeric: 'tabular-nums' }}
                >
                  <span style={{ color: kc.mom !== null && kc.mom < 0 ? `#${LA_COLORS.redNeg}` : `#${LA_COLORS.greenPos}` }}>
                    MoM {formatCrmGrowthPct(kc.mom, 1)}
                  </span>
                  <span className="text-slate-400">·</span>
                  <span style={{ color: kc.ly !== null && kc.ly < 0 ? `#${LA_COLORS.redNeg}` : '#595959' }}>
                    LY {formatCrmGrowthPct(kc.ly, 1)}
                  </span>
                </div>
              </div>
            ))}
          </div>

          {/* Middle 2-Column: Per-Toko 3-Month & LY Table (Left 61%) + Visual Bar Chart (Right 39%) */}
          <div className="grid grid-cols-12 gap-4 items-stretch">
            <div className="col-span-7 flex flex-col">
              <div className="font-bold uppercase mb-1" style={{ fontSize: 11.5, color: '#000000' }}>
                {`PERFORMA GOOGLE BUSINESS PROFILE PER TOKO (${p.lyLabel} · ${p.m2Label} → ${p.m1Label} → ${p.currLabel})`}
              </div>
              <table
                className="w-full border-collapse"
                style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}
              >
                <colgroup>
                  <col style={{ width: '18%' }} />
                  <col style={{ width: '10%' }} />
                  <col style={{ width: '10%' }} />
                  <col style={{ width: '10%' }} />
                  <col style={{ width: '11%' }} />
                  <col style={{ width: '8.5%' }} />
                  <col style={{ width: '8.5%' }} />
                  <col style={{ width: '9%' }} />
                  <col style={{ width: '7.5%' }} />
                  <col style={{ width: '7.5%' }} />
                </colgroup>
                <thead>
                  <tr>
                    <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11, padding: '4px', textAlign: 'left' }}>TOKO</th>
                    <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 11, padding: '4px' }}>TOTAL VIEWS GMB</th>
                    <th colSpan={3} style={{ backgroundColor: '#FFE699', border: '1px solid #000000', fontSize: 11, padding: '4px' }}>PERMINTAAN RUTE</th>
                    <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 10.5, padding: '4px' }}>AKSI</th>
                  </tr>
                  <tr>
                    <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.lyLabel.replace(' (LY)', ' LY')}</th>
                    <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.m2Label}</th>
                    <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.m1Label}</th>
                    <th style={{ backgroundColor: '#FFF8E1', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.currLabel}</th>
                    <th style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>MoM</th>
                    <th style={{ backgroundColor: '#FFE699', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.m1Label}</th>
                    <th style={{ backgroundColor: '#FFD700', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>{p.currLabel}</th>
                    <th style={{ backgroundColor: '#FFE699', border: '1px solid #000000', fontSize: 9.8, padding: '3px 1px' }}>MoM</th>
                  </tr>
                </thead>
                <tbody>
                  {outletRows.length === 0 ? (
                    <tr>
                      <td colSpan={10} style={{ padding: '24px 12px', textAlign: 'center', fontSize: 12.5, color: '#595959' }}>
                        Belum ada data Google Business Profile pada periode ini (Import di menu CRM › Digital Marketing › Google).
                      </td>
                    </tr>
                  ) : (
                    outletRows.map((o) => {
                      const isTot = Boolean(o.isTotal);
                      const bg = isTot ? '#FFF2CC' : '#FFFFFF';
                      return (
                        <tr
                          key={o.outletName}
                          data-total-row={isTot ? 'true' : undefined}
                          style={{
                            backgroundColor: bg,
                            fontWeight: isTot ? 700 : 400,
                            borderTop: isTot ? '1.5px solid #000000' : '1px solid #E5E7EB',
                          }}
                        >
                          <td style={{ borderRight: '1px solid #000000', padding: '5px 5px', fontSize: 11, fontWeight: 700, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                            {o.outletName}
                          </td>
                          <td style={{ padding: '5px 3px', fontSize: 10.8, textAlign: 'right', color: '#595959' }}>{fmtNumId(o.lyViews, 0)}</td>
                          <td style={{ padding: '5px 3px', fontSize: 10.8, textAlign: 'right' }}>{fmtNumId(o.m2Views, 0)}</td>
                          <td style={{ padding: '5px 3px', fontSize: 10.8, textAlign: 'right' }}>{fmtNumId(o.m1Views, 0)}</td>
                          <td style={{ padding: '5px 3px', fontSize: 11, textAlign: 'right', fontWeight: 700, backgroundColor: isTot ? bg : '#FFFDF5' }}>{fmtNumId(o.currViews, 0)}</td>
                          <td data-neg={o.viewsMomPct !== null && o.viewsMomPct < 0 ? 'true' : undefined} data-pos={o.viewsMomPct !== null && o.viewsMomPct >= 0 ? 'true' : undefined} style={{ borderRight: '1px solid #000000', padding: '5px 2px', fontSize: 10.2, textAlign: 'center', fontWeight: 700, color: o.viewsMomPct !== null && o.viewsMomPct < 0 ? `#${LA_COLORS.redNeg}` : `#${LA_COLORS.greenPos}` }}>
                            {formatCrmGrowthPct(o.viewsMomPct, 0)}
                          </td>
                          <td style={{ padding: '5px 3px', fontSize: 10.8, textAlign: 'right' }}>{fmtNumId(o.m1Rute, 0)}</td>
                          <td style={{ padding: '5px 3px', fontSize: 11, textAlign: 'right', fontWeight: 700, backgroundColor: isTot ? bg : '#FFF8E1' }}>{fmtNumId(o.currRute, 0)}</td>
                          <td data-neg={o.ruteMomPct !== null && o.ruteMomPct < 0 ? 'true' : undefined} data-pos={o.ruteMomPct !== null && o.ruteMomPct >= 0 ? 'true' : undefined} style={{ borderRight: '1px solid #000000', padding: '5px 2px', fontSize: 10.2, textAlign: 'center', fontWeight: 700, color: o.ruteMomPct !== null && o.ruteMomPct < 0 ? `#${LA_COLORS.redNeg}` : `#${LA_COLORS.greenPos}` }}>
                            {formatCrmGrowthPct(o.ruteMomPct, 0)}
                          </td>
                          <td style={{ padding: '5px 4px', fontSize: 10.8, textAlign: 'right' }}>{fmtNumId(o.currCalls + o.currWebClicks, 0)}</td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Right 5 Cols: Ranking Permintaan Rute per Toko Visual Bar Chart */}
            <div className="col-span-5 flex flex-col">
              <div className="font-bold uppercase mb-1" style={{ fontSize: 11.5, color: '#000000' }}>
                {`RANKING PERMINTAAN RUTE PER TOKO (${p.currLabel.toUpperCase()} VS ${p.m1Label.toUpperCase()})`}
              </div>
              <div className="bg-white border border-slate-400 p-3.5 flex-1 flex flex-col justify-between">
                {chartOutlets.length === 0 ? (
                  <div className="flex-1 flex items-center justify-center text-center text-xs text-slate-500">
                    Grafik Ranking Permintaan Rute per Toko otomatis tampil setelah data GMB tersedia.
                  </div>
                ) : (
                  <div className="space-y-2.5">
                    {chartOutlets.map((o) => {
                      const currW = Math.max(4, Math.round((o.currRute / maxRute) * 100));
                      const m1W = Math.max(2, Math.round((o.m1Rute / maxRute) * 100));
                      return (
                        <div key={o.outletName} className="space-y-1">
                          <div className="flex items-center justify-between text-xs">
                            <span className="font-bold text-slate-900">{o.outletName}</span>
                            <span className="font-mono-num text-[11px] font-bold text-slate-800">
                              {fmtNumId(o.currRute, 0)} Rute{' '}
                              <span className="font-normal text-slate-500">
                                ({p.m1Label}: {fmtNumId(o.m1Rute, 0)})
                              </span>
                            </span>
                          </div>
                          <div className="space-y-0.5">
                            <div className="h-2.5 w-full bg-slate-100 rounded-xs overflow-hidden">
                              <div
                                className="h-full rounded-xs"
                                style={{ width: `${currW}%`, backgroundColor: '#F5B800' }}
                              />
                            </div>
                            <div className="h-1.5 w-full bg-slate-100 rounded-xs overflow-hidden">
                              <div
                                className="h-full rounded-xs"
                                style={{ width: `${m1W}%`, backgroundColor: '#BFBFBF' }}
                              />
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                <div className="flex items-center justify-center gap-4 pt-2 border-t border-slate-200 text-[11px] font-semibold text-slate-600 mt-2">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-2.5 inline-block" style={{ backgroundColor: '#F5B800' }} />
                    {`Rute ${p.currLabel}`}
                  </span>
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-2 inline-block" style={{ backgroundColor: '#BFBFBF' }} />
                    {`Rute ${p.m1Label}`}
                  </span>
                </div>
              </div>
            </div>
          </div>

          {/* Bottom Executive Note Box */}
          <PdfNoteBox text={getInsight(35)} bordered fontSize={13.5} />
        </div>
      </ContentSlideFrame>
    );
  };

  // ==================== MASTER 37-SLIDE ROUTER ====================

  const renderSlide = (n: number): React.ReactNode => {
    switch (n) {
      case 1:
        return renderCoverSlide();
      case 2:
        return renderDividerSlide(1);
      case 3:
        return renderSlide3SalesPerformance();
      case 4:
        return renderSlide4GrowthExistStore();
      case 5:
        return render26ColDetailSalesSlide('Performance Department Same Store', 'DEPARTMENT', data.departmentRows, 5);
      case 6:
        return render26ColDetailSalesSlide('Performance Cat. Kurma Same Store', 'SUBDEPARTMENT', data.kurmaRows, 6);
      case 7:
        return render26ColDetailSalesSlide('Performance Cat. Accessories Same Store', 'CATEGORY', data.accReligiousRows, 7);
      case 8:
        return renderSlide8GmPerformance();
      case 9:
        return renderSlide9ProgramGm();
      case 10:
        return renderSlide10ProgramGmSku();
      case 11:
        return renderActionPlanSlide(1);

      case 12:
        return renderDividerSlide(2);
      case 13:
        return renderSlide13SalesPerfStore();
      case 14:
        return renderSlide14HijriyahStd();
      case 15:
        return renderActionPlanSlide(2);

      case 16:
        return renderDividerSlide(3);
      case 17:
        return renderSlide17PromoPerformance();
      case 18:
        return (
          <ContentSlideFrame
            bannerTitle="Breakdown Per Promo"
            assets={assets}
            contentBgUrl={defaultAssets.contentBg}
            headerLogoUrl={defaultAssets.horizontalLogo}
          >
            <div className="space-y-2.5">
              {renderSplitPromoSkuBlock('PROMO PRODUCT FOCUS', data.productFocusRows, 6)}
              {renderSplitPromoSkuBlock('PROMO PRODUCT HERO', data.productHeroRows, 7)}
              <PdfNoteBox text={getInsight(18)} bordered fontSize={12.5} />
            </div>
          </ContentSlideFrame>
        );
      case 19:
        return (
          <ContentSlideFrame
            bannerTitle="Breakdown Per Promo"
            assets={assets}
            contentBgUrl={defaultAssets.contentBg}
            headerLogoUrl={defaultAssets.horizontalLogo}
          >
            <div className="space-y-2.5">
              {renderSplitPromoSkuBlock('PROMO BUNDLING (BUY 2 GET 1 FREE)', data.bundlingRows, 5)}
              {renderSplitPromoSkuBlock('PROMO TEBUS MURAH / PUSH APC', data.pushApcRows, 8)}
              <PdfNoteBox text={getInsight(19)} bordered={false} fontSize={12.5} />
            </div>
          </ContentSlideFrame>
        );
      case 20:
        return renderActionPlanSlide(3);

      case 21:
        return renderDividerSlide(4);
      case 22:
        return renderSlide22MemberCont();
      case 23:
        return renderSlide23MemberFreq();
      case 24: {
        const mt = data.memberTables;
        return (
          <ContentSlideFrame
            bannerTitle="Target Peningkatan Frekuensi Member"
            assets={assets}
            contentBgUrl={defaultAssets.contentBg}
            headerLogoUrl={defaultAssets.horizontalLogo}
          >
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #7F7F7F', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 14, width: '16%' }}>Frekuensi{'\n'}Belanja/{'\n'}Bulan</th>
                  <th colSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 15, padding: '6px' }}>{mt.prevMonthShortLabel || `${lmMonEn}-${lmShortYY}`}</th>
                  <th colSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 15, padding: '6px' }}>{mt.currMonthShortLabel || `${shortMonEn}-${shortYY}`}</th>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 15 }}>Growth</th>
                </tr>
                <tr>
                  {['Total MBR Belanja', 'Cont.%', 'APC', 'Total MBR Belanja', 'Cont.%', 'APC'].map((h, i) => (
                    <th key={i} style={{ backgroundColor: '#FFF2CC', border: '1px solid #7F7F7F', fontSize: 13.5, padding: '5px 4px' }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {(mt.frequencyMomRows ?? []).map((r) => {
                  const isTot = r.bucket === 'GRAND_TOTAL';
                  const apcGrt = r.prevApc > 0 ? ((r.currApc - r.prevApc) / r.prevApc) * 100 : 0;
                  return (
                    <tr key={r.label} data-total-row={isTot ? 'true' : undefined} style={{ fontWeight: isTot ? 700 : 400, borderTop: isTot ? '1px solid #000000' : '1px solid #BFBFBF' }}>
                      <td style={{ borderRight: '1px solid #7F7F7F', padding: '7px 8px', fontSize: 14.5, fontWeight: 700, textAlign: 'center' }}>{r.label}</td>
                      <td style={{ borderRight: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtNumId(r.prevCount, 0)}</td>
                      <td style={{ borderRight: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtPctId(r.prevContPct, 1)}</td>
                      <td style={{ borderRight: '1px solid #7F7F7F', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtNumId(Math.round(r.prevApc), 0)}</td>
                      <td style={{ borderRight: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtNumId(r.currCount, 0)}</td>
                      <td style={{ borderRight: '1px solid #BFBFBF', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtPctId(r.currContPct, 1)}</td>
                      <td style={{ borderRight: '1px solid #7F7F7F', padding: '7px 6px', fontSize: 14.5, textAlign: 'center' }}>{fmtNumId(Math.round(r.currApc), 0)}</td>
                      <td data-neg={apcGrt < 0 ? 'true' : undefined} style={{ padding: '7px 6px', fontSize: 14.5, textAlign: 'center', fontWeight: 700, color: apcGrt < 0 ? `#${LA_COLORS.redNeg}` : '#111111' }}>{fmtPctId(apcGrt, 0)}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
            <div className="mt-5">
              <PdfNoteBox text={getInsight(24)} bordered fontSize={15} />
            </div>
          </ContentSlideFrame>
        );
      }
      case 25:
        return renderActionPlanSlide(4);

      case 26:
        return renderDividerSlide(5);
      case 27:
        return renderSlide27MpSummary();
      case 28:
        return renderSlide28MarketingTools();
      case 29:
        return renderSlide29ShopeeAds();
      case 30: {
        return (
          <ContentSlideFrame
            bannerTitle="Marketing Tools Performance (Live & Video)"
            assets={assets}
            contentBgUrl={defaultAssets.contentBg}
            headerLogoUrl={defaultAssets.horizontalLogo}
          >
            <div className="font-bold text-xs uppercase mb-2">{`PERFORMA LIVE Q2–Q3 VS ${shortMonEn.toUpperCase()}-${shortYY} (DATA AKTUAL REPORT MARKETPLACE)`}</div>
            <table className="w-full border-collapse" style={{ tableLayout: 'fixed', border: '1px solid #000000', fontVariantNumeric: 'tabular-nums', backgroundColor: '#FFFFFF' }}>
              <thead>
                <tr>
                  <th rowSpan={2} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 12.5, width: '11%' }}>KANAL</th>
                  <th colSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 12.5, padding: '5px' }}>Q2</th>
                  <th colSpan={3} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 12.5, padding: '5px' }}>Q3</th>
                  <th colSpan={5} style={{ backgroundColor: '#FFF2CC', border: '1px solid #000000', fontSize: 12.5, padding: '5px' }}>{`LIVE, VIDEO & AFFILIATE (${shortMonEn}-${shortYY})`}</th>
                </tr>
                <tr>
                  {['Sales Q2', 'Live Q2', 'Cont%', 'Sales Q3', 'Live Q3', 'Cont%', `Live ${shortMonEn}`, `Sales ${shortMonEn}`, 'Cont%', 'Video & Aff', 'Tgt 40%'].map((h, i) => (
                    <th key={i} style={{ backgroundColor: '#FFF2CC', borderBottom: '1px solid #000000', borderRight: i === 2 || i === 5 || i === 10 ? '1px solid #000000' : 'none', fontSize: 11, padding: '5px 2px' }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {data.mpLiveRows.map((r) => {
                  const isTot = Boolean(r.isTotal);
                  const q2C = r.q2Sales > 0 ? (r.q2Live / r.q2Sales) * 100 : 0;
                  const q3C = r.q3Sales > 0 ? (r.q3Live / r.q3Sales) * 100 : 0;
                  const cmC = r.cmSales > 0 ? (r.cmLive / r.cmSales) * 100 : 0;
                  return (
                    <tr key={r.channel} data-total-row={isTot ? 'true' : undefined} style={{ backgroundColor: isTot ? '#000000' : '#FFFFFF', fontWeight: isTot ? 700 : 400, borderTop: isTot ? '1px solid #000000' : 'none' }}>
                      <td style={{ borderRight: '1px solid #000000', padding: '9px 5px', fontSize: 12.5, fontWeight: 700, textAlign: 'center' }}>{r.channel}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.q2Sales), 0)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.q2Live), 0)}</td>
                      <td style={{ borderRight: '1px solid #000000', padding: '9px 4px', fontSize: 12, textAlign: 'center', fontWeight: 700, backgroundColor: isTot ? undefined : '#FFF2CC' }}>{fmtPctId(q2C, 1)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.q3Sales), 0)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.q3Live), 0)}</td>
                      <td style={{ borderRight: '1px solid #000000', padding: '9px 4px', fontSize: 12, textAlign: 'center', fontWeight: 700, backgroundColor: isTot ? undefined : '#FFF2CC' }}>{fmtPctId(q3C, 1)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right', fontWeight: 700 }}>{fmtNumId(Math.round(r.cmLive), 0)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.cmSales), 0)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'center', fontWeight: 700, backgroundColor: isTot ? undefined : '#FFF2CC' }}>{fmtPctId(cmC, 1)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'right' }}>{fmtNumId(Math.round(r.cmVideo + r.cmAffiliate), 0)}</td>
                      <td style={{ padding: '9px 4px', fontSize: 12, textAlign: 'center', fontWeight: 700 }}>{fmtPctId(r.target40AchPct, 1)}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>

            <div className="mt-5">
              <PdfNoteBox text={getInsight(30)} bordered fontSize={15} />
            </div>
          </ContentSlideFrame>
        );
      }
      case 31:
        return renderActionPlanSlide(5);

      case 32:
        return renderDividerSlide(6);
      case 33:
        return renderSlide33InstagramTrend();
      case 34:
        return renderSlide34SocmedStrategy();
      case 35:
        return renderSlide35GoogleDigitalMarketing();
      case 36:
        return renderActionPlanSlide(6);

      case 37: {
        // EXACT PDF Page 31: Closing with sweeping golden wave, Shield TOP-RIGHT, underlined bright yellow TERIMA KASIH
        const bg = assets.darkPatternBgDataUrl || defaultAssets.closingBg;
        const shield = assets.verticalShieldLogoDataUrl || defaultAssets.verticalShield;
        return (
          <div
            className="relative w-full h-full overflow-hidden select-none flex items-center justify-center"
            style={{
              width: VIRTUAL_W,
              height: VIRTUAL_H,
              backgroundColor: '#080808',
              backgroundImage: bg ? `url("${bg}")` : undefined,
              backgroundSize: 'cover',
              backgroundPosition: 'center',
              fontFamily: 'Calibri, "Segoe UI", Arial, sans-serif',
            }}
          >
            {shield && (
              <img
                src={shield}
                alt="Lawang Agung"
                className="absolute"
                style={{ top: 28, right: 20, width: 108, height: 132, objectFit: 'contain' }}
              />
            )}
            <div
              style={{
                fontSize: 82,
                fontWeight: 400,
                color: '#FFFF00',
                letterSpacing: '0.02em',
                borderBottom: '5px solid #FFFF00',
                paddingBottom: 2,
                lineHeight: 1.05,
              }}
            >
              TERIMA KASIH
            </div>
            <div
              className="absolute left-0 right-0 text-center"
              style={{ bottom: 14, color: `#${LA_COLORS.footerMuted}`, fontSize: 13.5 }}
            >
              Confidential - Do not duplicate or distribute without written permission |{' '}
              {assets.companyName || 'Lawang agung'} © {data.year}
            </div>
          </div>
        );
      }

      default:
        return renderCoverSlide();
    }
  };

  // ==================== CONTAINER SHELL (INLINE OR FULLSCREEN MODAL) ====================

  return (
    <div
      ref={modalRootRef}
      data-la-slideshow="true"
      tabIndex={0}
      className={
        isFullscreenModal
          ? 'fixed inset-0 z-[9998] bg-[#0B0B0D] text-white flex flex-col outline-none'
          : 'rounded-2xl bg-[#111216] border border-[#F5B800]/35 overflow-hidden shadow-xl flex flex-col outline-none'
      }
    >
      {/* Top Presentation Toolbar */}
      <div className="px-3.5 py-2.5 bg-[#16171C] border-b border-white/10 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2.5 min-w-0">
          <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#F5B800]/15 border border-[#F5B800]/40 text-[#FFD700] text-xs font-bold font-mono-num shrink-0">
            <Presentation className="w-3.5 h-3.5" />
            <span>
              Slide {slideNum} / {LA_TOTAL_SLIDES}
            </span>
          </span>
          <div className="min-w-0">
            <div className="text-xs sm:text-sm font-bold text-white truncate">
              {currentMeta?.title ?? 'Monthly Report Slide'}
            </div>
            <div className="text-[10px] text-slate-400 truncate">
              {currentMeta?.chapter} · {data.periodLabel} · Gunakan ← / → untuk navigasi
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <select
            value={slideNum}
            onChange={(e) => setSlideNum(Number(e.target.value))}
            aria-label="Pilih Slide"
            className="px-2.5 py-1.5 rounded-lg bg-white/10 border border-white/15 text-xs text-white focus:outline-none cursor-pointer [&>option]:text-slate-900 max-w-[210px]"
          >
            {data.slidesMeta.map((s) => (
              <option key={s.slideNumber} value={s.slideNumber}>
                #{s.slideNumber} — {s.title}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={() => setShowGridDrawer((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold border transition-colors cursor-pointer ${
              showGridDrawer
                ? 'bg-[#F5B800] text-[#111111] border-[#F5B800]'
                : 'bg-white/5 hover:bg-white/15 text-slate-200 border-white/15'
            }`}
          >
            <Grid className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Daftar Slide</span>
          </button>

          <div className="inline-flex items-center rounded-lg bg-white/5 border border-white/15 overflow-hidden">
            <button
              type="button"
              onClick={() => setIsAutoPlay((v) => !v)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                isAutoPlay ? 'bg-emerald-500 text-white' : 'text-slate-200 hover:bg-white/10'
              }`}
            >
              {isAutoPlay ? <Pause className="w-3.5 h-3.5" /> : <Play className="w-3.5 h-3.5" />}
              <span className="hidden md:inline">{isAutoPlay ? 'Pause' : 'Auto'}</span>
            </button>
            <select
              value={autoPlaySec}
              onChange={(e) => setAutoPlaySec(Number(e.target.value))}
              aria-label="Interval Auto-Play"
              className="bg-transparent px-1.5 py-1.5 text-[11px] text-slate-300 border-l border-white/10 focus:outline-none cursor-pointer [&>option]:text-slate-900"
            >
              <option value={5}>5d</option>
              <option value={10}>10d</option>
              <option value={15}>15d</option>
            </select>
          </div>

          {currentMeta?.hasInsightBox && onEditInsight && (
            <button
              type="button"
              onClick={() => {
                if (isFullscreenModal) onCloseFullscreenModal?.();
                onEditInsight(slideNum);
              }}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-white/5 hover:bg-white/15 border border-white/15 text-xs font-semibold text-amber-300 transition-colors cursor-pointer"
            >
              <Edit3 className="w-3.5 h-3.5" />
              <span className="hidden lg:inline">Edit Analisa</span>
            </button>
          )}

          {onDownloadPptx && (
            <button
              type="button"
              disabled={isExporting}
              onClick={onDownloadPptx}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#F5B800] hover:bg-[#FFD700] disabled:opacity-60 text-[#111111] text-xs font-bold transition-colors cursor-pointer"
            >
              {isExporting ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
              <span className="hidden sm:inline">Export PPTX</span>
            </button>
          )}

          {isFullscreenModal ? (
            <button
              type="button"
              onClick={onCloseFullscreenModal}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-red-500/20 hover:bg-red-500/35 border border-red-400/40 text-red-200 text-xs font-bold transition-colors cursor-pointer"
            >
              <Minimize2 className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Tutup</span>
            </button>
          ) : (
            onOpenFullscreenModal && (
              <button
                type="button"
                onClick={() => onOpenFullscreenModal(slideNum)}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-indigo-500/25 hover:bg-indigo-500/40 border border-indigo-400/40 text-indigo-100 text-xs font-bold transition-colors cursor-pointer"
              >
                <Maximize2 className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Fullscreen</span>
              </button>
            )
          )}
        </div>
      </div>

      {/* Main Stage + Slide Drawer */}
      <div className="flex flex-1 min-h-0 overflow-hidden relative">
        {showGridDrawer && (
          <div className="w-64 shrink-0 bg-[#14151A] border-r border-white/10 overflow-y-auto p-2.5 space-y-1">
            <div className="flex items-center justify-between px-1.5 pb-1.5 border-b border-white/10 mb-1">
              <span className="text-[11px] font-bold uppercase tracking-wider text-amber-400">
                Daftar {LA_TOTAL_SLIDES} Slide
              </span>
              <button type="button" onClick={() => setShowGridDrawer(false)} className="text-slate-400 hover:text-white cursor-pointer">
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
            {data.slidesMeta.map((s) => {
              const active = s.slideNumber === slideNum;
              return (
                <button
                  key={s.slideNumber}
                  type="button"
                  onClick={() => setSlideNum(s.slideNumber)}
                  className={`w-full text-left px-2.5 py-2 rounded-lg text-xs transition-colors flex items-center gap-2 cursor-pointer ${
                    active ? 'bg-[#F5B800] text-[#111111] font-bold' : 'text-slate-300 hover:bg-white/10'
                  }`}
                >
                  <span className={`w-6 text-center font-mono-num text-[11px] rounded px-1 py-0.5 shrink-0 ${active ? 'bg-black/20 text-[#111111]' : 'bg-white/10 text-amber-300'}`}>
                    {s.slideNumber}
                  </span>
                  <span className="truncate">{s.title}</span>
                </button>
              );
            })}
          </div>
        )}

        <div
          ref={stageHostRef}
          className={`flex-1 relative flex items-center justify-center overflow-hidden p-3 sm:p-5 bg-[#0B0C10] ${
            isFullscreenModal ? '' : 'min-h-[420px] sm:min-h-[540px] lg:min-h-[620px]'
          }`}
        >
          <button
            type="button"
            onClick={goPrev}
            aria-label="Slide Sebelumnya"
            className="absolute left-3 top-1/2 -translate-y-1/2 z-20 w-10 h-10 rounded-full bg-black/60 hover:bg-[#F5B800] text-white hover:text-black border border-white/20 flex items-center justify-center shadow-lg transition-all cursor-pointer"
          >
            <ChevronLeft className="w-5 h-5" />
          </button>

          <div
            className="relative shadow-2xl rounded-xs overflow-hidden shrink-0"
            style={{
              width: Math.round(VIRTUAL_W * scale),
              height: Math.round(VIRTUAL_H * scale),
              boxShadow: '0 22px 60px rgba(0,0,0,0.65)',
            }}
          >
            <div style={{ width: VIRTUAL_W, height: VIRTUAL_H, transform: `scale(${scale})`, transformOrigin: 'top left' }}>
              {renderSlide(slideNum)}
            </div>
          </div>

          <button
            type="button"
            onClick={goNext}
            aria-label="Slide Berikutnya"
            className="absolute right-3 top-1/2 -translate-y-1/2 z-20 w-10 h-10 rounded-full bg-black/60 hover:bg-[#F5B800] text-white hover:text-black border border-white/20 flex items-center justify-center shadow-lg transition-all cursor-pointer"
          >
            <ChevronRight className="w-5 h-5" />
          </button>
        </div>
      </div>

      {/* Bottom Quick Chapter Pills */}
      <div className="px-3.5 py-2 bg-[#16171C] border-t border-white/10 flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-1">
          <button
            type="button"
            onClick={() => setSlideNum(1)}
            className={`px-2 py-1 rounded text-[11px] font-semibold transition-colors cursor-pointer ${
              slideNum === 1 ? 'bg-[#F5B800] text-black' : 'bg-white/5 text-slate-300 hover:bg-white/15'
            }`}
          >
            Cover
          </button>
          {LA_TOC_CHAPTERS.map((ch, idx) => {
            const nextStart = LA_TOC_CHAPTERS[idx + 1]?.startSlide ?? LA_TOTAL_SLIDES;
            const inChapter = slideNum >= ch.startSlide && slideNum < nextStart;
            return (
              <button
                key={ch.num}
                type="button"
                onClick={() => setSlideNum(ch.startSlide)}
                className={`px-2 py-1 rounded text-[11px] font-semibold transition-colors cursor-pointer ${
                  inChapter ? 'bg-[#F5B800] text-black' : 'bg-white/5 text-slate-300 hover:bg-white/15'
                }`}
              >
                {ch.text}
              </button>
            );
          })}
          <button
            type="button"
            onClick={() => setSlideNum(LA_TOTAL_SLIDES)}
            className={`px-2 py-1 rounded text-[11px] font-semibold transition-colors cursor-pointer ${
              slideNum === LA_TOTAL_SLIDES ? 'bg-[#F5B800] text-black' : 'bg-white/5 text-slate-300 hover:bg-white/15'
            }`}
          >
            Closing
          </button>
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={goPrev}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white/10 hover:bg-white/20 text-xs font-semibold text-white cursor-pointer"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
            <span>Prev</span>
          </button>
          <button
            type="button"
            onClick={goNext}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#F5B800] hover:bg-[#FFD700] text-xs font-bold text-[#111111] cursor-pointer"
          >
            <span>Next</span>
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>
    </div>
  );
};
