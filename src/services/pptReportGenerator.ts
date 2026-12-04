import PptxGenJS from 'pptxgenjs';
import {
  DeptPerfRow,
  PPT_MONTHS_ID,
  PPT_MONTHS_SHORT,
  PptBrandAssets,
  PptMonthlyReportData,
  PptSectionActionPlan,
  PromoSkuDetailRow,
  RANGE_BELANJA_KEYS,
} from './pptReportDataBuilder';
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
} from '../utils/lawangAgungSlideTheme';
import { calcCrmGrowthPct, formatCrmGrowthPct } from '../utils/crmComparisonHelper';

// ==================== BRANDING PALETTE & CONSTANTS ====================

const COLORS = {
  black: '000000',
  dark: '111111',
  gold: 'F5B800',
  goldBright: 'FFD700',
  terracotta: 'E67E22',
  white: 'FFFFFF',
  zebra: 'FAFAFA',
  subtotalBg: 'F2F2F2',
  grandTotalBg: 'FFF2CC',
  borderLight: 'BFBFBF',
  borderDark: '7F7F7F',
  textDark: '111111',
  textMuted: '595959',
  green: '15803D',
  red: 'C00000',
};

const SLIDE_W = 13.333;
const SLIDE_H = 7.5;
const MARGIN_X = 0.31;
const CONTENT_W = SLIDE_W - MARGIN_X * 2; // 12.713 in
const TOTAL_SLIDES = LA_TOTAL_SLIDES; // 36
const FONT_MAIN = 'Calibri';

// ==================== INDONESIAN NUMBER FORMATTERS ====================

export function fmtNumId(val: number | null | undefined, decimals = 0): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

export function fmtJtId(val: number | null | undefined, decimals = 1): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  if (Math.abs(val) < 1e-6) return '0';
  return (val / 1_000_000).toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

export function fmtRpId(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return `Rp ${Math.round(val).toLocaleString('id-ID')}`;
}

export function fmtPctId(val: number | null | undefined, decimals = 1, signed = false): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  const sign = signed && val > 0 ? '+' : '';
  return `${sign}${val.toLocaleString('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  })}%`;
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

function fmtGrt2(val: number | null | undefined): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return `${val.toLocaleString('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}%`;
}

function isNegText(text: string): boolean {
  const t = text.trim();
  return t.startsWith('-') && t !== '-' && /\d/.test(t);
}

// ==================== CORE CHROME HELPERS ====================

function drawVerticalShieldEmblem(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  assets: PptBrandAssets,
  x: number,
  y: number,
  w: number,
  h: number
): void {
  const shieldData = assets.verticalShieldLogoDataUrl || getDefaultVerticalShieldLogoDataUrl();
  if (shieldData) {
    slide.addImage({
      data: shieldData,
      x,
      y,
      w,
      h,
      sizing: { type: 'contain', w, h },
    });
    return;
  }

  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w,
    h,
    fill: { color: COLORS.dark },
    line: { color: COLORS.white, width: 1.5 },
  });
  slide.addText('Lawang\nAgung', {
    x,
    y,
    w,
    h,
    fontFace: FONT_MAIN,
    fontSize: 12,
    bold: true,
    color: LA_COLORS.yellowBanner,
    align: 'center',
    valign: 'middle',
  });
}

function addDarkBackdrop(
  _pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  assets: PptBrandAssets,
  year: number,
  variant: 'cover' | 'toc' | 'closing',
  showFooter = true
): void {
  slide.background = { color: COLORS.black };
  const bgData =
    assets.darkPatternBgDataUrl ||
    (variant === 'closing'
      ? getDefaultClosingBgDataUrl()
      : variant === 'toc'
        ? getDefaultTocBgDataUrl()
        : getDefaultCoverBgDataUrl());
  if (bgData) {
    slide.addImage({
      data: bgData,
      x: 0,
      y: 0,
      w: SLIDE_W,
      h: SLIDE_H,
      sizing: { type: 'cover', w: SLIDE_W, h: SLIDE_H },
    });
  }

  if (showFooter) {
    slide.addText(
      `Confidential - Do not duplicate or distribute without written permission | ${assets.companyName || 'Lawang agung'} © ${year}`,
      {
        x: 0.5,
        y: SLIDE_H - 0.34,
        w: SLIDE_W - 1.0,
        h: 0.24,
        fontFace: FONT_MAIN,
        fontSize: 8.5,
        color: LA_COLORS.footerMuted,
        align: 'center',
        valign: 'middle',
      }
    );
  }
}

/**
 * Exact PDF Content Master Header:
 * - Subtle off-white watermark canvas (#FAF9F6)
 * - Flush-left pure black title bar (#000000) with bright yellow (#FFFF00) Calibri bold title
 * - Top-right Horizontal Lawang Agung Logo ("PUSAT KURMA & OLEH-OLEH HAJI/UMROH")
 */
export function addMasterHeader(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  title: string,
  _subtitle: string,
  assets: PptBrandAssets,
  _slideNum: number,
  _year: number,
  bannerWidth = 8.05
): void {
  slide.background = { color: LA_COLORS.contentBg };
  const bgData = assets.lightContentBgDataUrl || getDefaultContentBgDataUrl();
  if (bgData) {
    slide.addImage({
      data: bgData,
      x: 0,
      y: 0,
      w: SLIDE_W,
      h: SLIDE_H,
      sizing: { type: 'cover', w: SLIDE_W, h: SLIDE_H },
    });
  }

  // Top-left pure black flush banner
  slide.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 0.26,
    w: bannerWidth,
    h: 0.78,
    fill: { color: COLORS.black },
    line: { type: 'none' },
  });

  const titleFontSize = title.length > 40 ? 22 : title.length > 32 ? 26 : 30;
  slide.addText(title, {
    x: 0.16,
    y: 0.26,
    w: bannerWidth - 0.28,
    h: 0.78,
    fontFace: FONT_MAIN,
    fontSize: titleFontSize,
    bold: true,
    color: LA_COLORS.yellowBanner,
    align: 'left',
    valign: 'middle',
    fit: 'shrink',
  });

  // Top-right Horizontal Brand Logo
  const headerLogoData =
    assets.horizontalHeaderLogoDataUrl || getDefaultHorizontalHeaderLogoDataUrl();
  if (headerLogoData) {
    slide.addImage({
      data: headerLogoData,
      x: SLIDE_W - 4.05,
      y: 0.22,
      w: 3.82,
      h: 0.74,
      sizing: { type: 'contain', w: 3.82, h: 0.74 },
    });
  }
}

/**
 * Exact PDF Section Divider (Pages 2, 11, 14, 18, 23, 28):
 * - Dark arabesque + palm backdrop
 * - Top-right Lawang Agung Vertical Shield Logo
 * - Thick vertical pure white bar + 6 editable numbered chapters
 */
export function addSectionDivider(
  pptx: PptxGenJS,
  sectionNum: string,
  _title: string,
  _highlightBadge: string,
  assets: PptBrandAssets,
  year: number
): PptxGenJS.Slide {
  const slide = pptx.addSlide();
  addDarkBackdrop(pptx, slide, assets, year, 'toc', false);

  drawVerticalShieldEmblem(pptx, slide, assets, SLIDE_W - 1.32, 0.28, 1.12, 1.38);

  slide.addShape(pptx.ShapeType.rect, {
    x: 1.75,
    y: 1.44,
    w: 0.1,
    h: 4.35,
    fill: { color: COLORS.white },
    line: { type: 'none' },
  });

  const activeNum = Math.max(1, Math.min(6, Number(sectionNum) || 1));

  LA_TOC_CHAPTERS.forEach((ch, idx) => {
    const isActive = ch.num === activeNum;
    slide.addText(ch.text, {
      x: 2.08,
      y: 1.4 + idx * 0.73,
      w: 8.6,
      h: 0.7,
      fontFace: FONT_MAIN,
      fontSize: 34,
      bold: isActive,
      color: isActive ? COLORS.white : LA_COLORS.textInactiveToc,
      align: 'left',
      valign: 'middle',
      fit: 'shrink',
    });
  });

  return slide;
}

/**
 * Executive 2-Column Analisa & Action Plan Slide (Versi Aplikasi) for all 6 Dividers.
 */
function addActionPlanSlide(
  pptx: PptxGenJS,
  plan: PptSectionActionPlan,
  customInsightRaw: string | undefined,
  autoInsightRaw: string | undefined,
  assets: PptBrandAssets,
  year: number
): PptxGenJS.Slide {
  const slide = pptx.addSlide();
  addMasterHeader(pptx, slide, plan.bannerTitle, '', assets, plan.slideNumber, year, 8.65);

  const isCustomEdited =
    typeof customInsightRaw === 'string' &&
    customInsightRaw.trim().length > 0 &&
    customInsightRaw.trim() !== (autoInsightRaw || '').trim();

  // Section Sub-Heading Strip
  slide.addText(plan.sectionHeading.toUpperCase(), {
    x: MARGIN_X,
    y: 1.18,
    w: CONTENT_W,
    h: 0.34,
    fontFace: FONT_MAIN,
    fontSize: 13.5,
    bold: true,
    color: COLORS.black,
    align: 'left',
    valign: 'middle',
  });

  if (isCustomEdited && customInsightRaw) {
    slide.addShape(pptx.ShapeType.rect, {
      x: MARGIN_X,
      y: 1.6,
      w: CONTENT_W,
      h: 5.55,
      fill: { color: COLORS.white },
      line: { color: LA_COLORS.borderSoft, width: 0.85 },
    });
    slide.addText(customInsightRaw.trim(), {
      x: MARGIN_X + 0.22,
      y: 1.74,
      w: CONTENT_W - 0.44,
      h: 5.25,
      fontFace: FONT_MAIN,
      fontSize: 12.5,
      color: COLORS.textDark,
      align: 'left',
      valign: 'top',
      lineSpacingMultiple: 1.25,
      fit: 'shrink',
    });
    return slide;
  }

  // ---- LEFT COLUMN: ANALISA PERFORMA (VERSI APLIKASI) ----
  const leftX = MARGIN_X;
  const leftW = 5.45;
  const topY = 1.58;
  const cardH = 5.62;

  slide.addShape(pptx.ShapeType.rect, {
    x: leftX,
    y: topY,
    w: leftW,
    h: cardH,
    fill: { color: COLORS.white },
    line: { color: LA_COLORS.borderSoft, width: 0.85 },
  });
  slide.addShape(pptx.ShapeType.rect, {
    x: leftX,
    y: topY,
    w: leftW,
    h: 0.38,
    fill: { color: LA_COLORS.creamHeader },
    line: { color: LA_COLORS.gold, width: 0.6 },
  });
  slide.addText('ANALISA PERFORMA — VERSI APLIKASI', {
    x: leftX + 0.14,
    y: topY + 0.04,
    w: leftW - 0.28,
    h: 0.3,
    fontFace: FONT_MAIN,
    fontSize: 10.5,
    bold: true,
    color: COLORS.black,
    valign: 'middle',
  });

  const findingRuns: PptxGenJS.TextProps[] = plan.keyFindings.map((f, idx) => ({
    text: `•  ${f}`,
    options: {
      fontFace: FONT_MAIN,
      fontSize: 10.2,
      color: COLORS.textDark,
      breakLine: idx < plan.keyFindings.length - 1,
    },
  }));
  slide.addText(findingRuns, {
    x: leftX + 0.14,
    y: topY + 0.46,
    w: leftW - 0.28,
    h: 3.32,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.22,
    fit: 'shrink',
  });

  // Diagnosa Utama Callout Box (bottom of left card)
  const diagY = topY + 3.88;
  const diagH = cardH - 4.02;
  slide.addShape(pptx.ShapeType.rect, {
    x: leftX + 0.12,
    y: diagY,
    w: leftW - 0.24,
    h: diagH,
    fill: { color: 'FFF8E1' },
    line: { color: LA_COLORS.gold, width: 1 },
  });
  slide.addText(
    [
      {
        text: 'DIAGNOSA UTAMA',
        options: { fontFace: FONT_MAIN, fontSize: 9.5, bold: true, color: '92400E', breakLine: true },
      },
      {
        text: plan.conclusion,
        options: { fontFace: FONT_MAIN, fontSize: 9.8, color: COLORS.textDark },
      },
    ],
    {
      x: leftX + 0.24,
      y: diagY + 0.08,
      w: leftW - 0.48,
      h: diagH - 0.14,
      align: 'left',
      valign: 'top',
      lineSpacingMultiple: 1.18,
      fit: 'shrink',
    }
  );

  // ---- RIGHT COLUMN: ACTION PLAN PRIORITAS ----
  const rightX = leftX + leftW + 0.24;
  const rightW = CONTENT_W - leftW - 0.24;

  // Dark Focus Header Banner
  slide.addShape(pptx.ShapeType.rect, {
    x: rightX,
    y: topY,
    w: rightW,
    h: 0.78,
    fill: { color: COLORS.dark },
    line: { color: LA_COLORS.gold, width: 1.1 },
  });
  slide.addText(
    [
      {
        text: 'ACTION PLAN PRIORITAS',
        options: { fontFace: FONT_MAIN, fontSize: 9.5, bold: true, color: LA_COLORS.goldBright, breakLine: true },
      },
      {
        text: plan.actionFocus,
        options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.white },
      },
    ],
    {
      x: rightX + 0.16,
      y: topY + 0.07,
      w: rightW - 0.32,
      h: 0.64,
      align: 'left',
      valign: 'middle',
      fit: 'shrink',
    }
  );

  // Structured Action Plan Table
  const actionItems =
    plan.actionItems && plan.actionItems.length > 0
      ? plan.actionItems
      : plan.actionBullets.map((b) => ({
          program: b,
          pic: 'MD & MKT',
          targetKpi: 'Sesuai Target',
          timeline: 'Bulan Berjalan',
        }));

  const apColW = scaleWidths([48, 16, 20, 16], rightW);
  const apRows: PptxGenJS.TableRow[] = [
    [
      cell('Program / Aksi Prioritas', { fill: LA_COLORS.creamHeader, bold: true, align: 'left', fontSize: 9.5, border: B_BLK }),
      cell('PIC', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.5, border: B_BLK }),
      cell('Target KPI', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.5, border: B_BLK }),
      cell('Timeline', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.5, border: B_BLK }),
    ],
    ...actionItems.map((it, idx) => {
      const bg = idx % 2 === 1 ? 'FAFAFA' : COLORS.white;
      return [
        cell(`${idx + 1}. ${it.program}`, { align: 'left', bold: true, fontSize: 9.6, fill: bg, border: B_SOFT, margin: [4, 4, 4, 4] }),
        cell(it.pic, { align: 'center', bold: false, fontSize: 9.2, fill: bg, color: COLORS.textDark, border: B_SOFT, margin: [3, 3, 3, 3] }),
        cell(it.targetKpi, { align: 'center', bold: true, fontSize: 9.2, fill: bg, color: LA_COLORS.greenPos, border: B_SOFT, margin: [3, 3, 3, 3] }),
        cell(it.timeline, { align: 'center', bold: false, fontSize: 9, fill: bg, color: COLORS.textMuted, border: B_SOFT, margin: [3, 3, 3, 3] }),
      ];
    }),
  ];

  slide.addTable(unifyTableRows(apRows, 1), {
    x: rightX,
    y: topY + 0.9,
    w: rightW,
    colW: apColW,
    rowH: 1.08,
    autoPage: false,
  });

  // Bottom quick execution checklist note under table
  const noteY = topY + 0.9 + apRows.length * 1.08 + 0.14;
  if (noteY < SLIDE_H - 0.55) {
    slide.addShape(pptx.ShapeType.rect, {
      x: rightX,
      y: noteY,
      w: rightW,
      h: Math.max(0.42, SLIDE_H - noteY - 0.34),
      fill: { color: LA_COLORS.noteBlueBg },
      line: { color: LA_COLORS.borderSoft, width: 0.6 },
    });
    slide.addText(
      'Catatan Eksekusi: Seluruh angka analisa & rekomendasi disinkronkan otomatis dari database report aplikasi MD & MKT Dashboard.',
      {
        x: rightX + 0.12,
        y: noteY + 0.04,
        w: rightW - 0.24,
        h: Math.max(0.32, SLIDE_H - noteY - 0.42),
        fontFace: FONT_MAIN,
        fontSize: 8.6,
        italic: true,
        color: COLORS.textMuted,
        valign: 'middle',
      }
    );
  }

  return slide;
}

/**
 * Exact PDF Note Box:
 * - bordered=true: crisp 0.75pt grey outline box with bold "Note:" heading + bullet points
 * - blueTint=true: soft blue-grey (#EEF2F7) vertical card (Slide 14 / PDF Page 13)
 * - bordered=false & blueTint=false: clean bullet text directly under table (Slides 3, 5, 6, 7, 8, 9, 10, 19)
 */
function addPdfNoteBox(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  text: string,
  opts: {
    x: number;
    y: number;
    w: number;
    h: number;
    bordered?: boolean;
    blueTint?: boolean;
    fontSize?: number;
  }
): void {
  const { x, y, w, h, bordered = true, blueTint = false, fontSize = 10.5 } = opts;

  if (bordered || blueTint) {
    slide.addShape(pptx.ShapeType.rect, {
      x,
      y,
      w,
      h,
      fill: { color: blueTint ? LA_COLORS.noteBlueBg : COLORS.white, transparency: blueTint ? 0 : 25 },
      line: bordered ? { color: LA_COLORS.borderTable, width: 0.85 } : { type: 'none' },
    });
  }

  const lines = (text || '')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const runs: PptxGenJS.TextProps[] = [];
  if (bordered || blueTint) {
    runs.push({
      text: blueTint ? 'Note' : 'Note:',
      options: {
        fontFace: FONT_MAIN,
        fontSize: fontSize + 0.5,
        bold: true,
        color: COLORS.black,
        breakLine: true,
      },
    });
  }

  lines.forEach((line, idx) => {
    const clean = line.replace(/^[•\-*]\s*/, '');
    const hasBullet = /^[•\-*]/.test(line);
    runs.push({
      text: hasBullet ? `•  ${clean}` : clean,
      options: {
        fontFace: FONT_MAIN,
        fontSize,
        color: COLORS.textDark,
        breakLine: idx < lines.length - 1,
      },
    });
  });

  if (runs.length === 0) {
    runs.push({
      text: 'Data ringkasan belum tersedia untuk periode ini.',
      options: { fontFace: FONT_MAIN, fontSize, color: COLORS.textMuted },
    });
  }

  const padX = bordered || blueTint ? 0.14 : 0.04;
  const padY = bordered || blueTint ? 0.08 : 0.02;
  slide.addText(runs, {
    x: x + padX,
    y: y + padY,
    w: w - padX * 2,
    h: h - padY * 2,
    align: 'left',
    valign: 'top',
    lineSpacingMultiple: 1.18,
    fit: 'shrink',
  });
}

// Legacy exported wrapper preserved for backwards compatibility
export function addInsightBox(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  _heading: string,
  text: string,
  opts: { x: number; y: number; w: number; h: number; fontSize?: number }
): void {
  addPdfNoteBox(pptx, slide, text, { ...opts, bordered: false });
}

// ==================== GENERIC TABLE HELPERS ====================

export interface StyledCellInput {
  text: string;
  align?: 'left' | 'center' | 'right';
  bold?: boolean;
  color?: string;
  fill?: string;
  colspan?: number;
  rowspan?: number;
  isGrowth?: boolean;
}

export interface StyledTableOptions {
  x: number;
  y: number;
  w: number;
  colW: number[];
  fontSize?: number;
  headerFontSize?: number;
  rowH?: number;
  titleBar?: string;
}

export function addStyledDataTable(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  headerRows: StyledCellInput[][],
  bodyRows: Array<{
    cells: StyledCellInput[];
    isSubtotal?: boolean;
    isGrandTotal?: boolean;
  }>,
  opts: StyledTableOptions
): number {
  const { x, y, w, colW, titleBar } = opts;
  const isSplitTable = Boolean(titleBar) || (opts.rowH !== undefined && opts.rowH <= 0.28);
  const adaptive = computeAdaptiveTableSizing({
    colCount: colW.length,
    rowCount: bodyRows.length,
    isSplitTable,
  });

  const finalFontSize = opts.fontSize ?? adaptive.pptFontPt;
  const finalHeaderFontSize = opts.headerFontSize ?? adaptive.pptHeaderFontPt;
  const finalRowH = opts.rowH ?? adaptive.pptRowH;

  let tableY = y;
  if (titleBar) {
    slide.addShape(pptx.ShapeType.rect, {
      x,
      y,
      w,
      h: 0.24,
      fill: { color: COLORS.dark },
      line: { type: 'none' },
    });
    slide.addText(titleBar, {
      x: x + 0.08,
      y,
      w: w - 0.16,
      h: 0.24,
      fontFace: FONT_MAIN,
      fontSize: Math.max(8, finalHeaderFontSize),
      bold: true,
      color: LA_COLORS.yellowBanner,
      valign: 'middle',
    });
    tableY = y + 0.24;
  }

  const pptRows: PptxGenJS.TableRow[] = [];

  headerRows.forEach((hRow) => {
    pptRows.push(
      hRow.map((cell) => ({
        text: cell.text,
        options: {
          fontFace: FONT_MAIN,
          fontSize: finalHeaderFontSize,
          bold: true,
          color: COLORS.white,
          fill: { color: COLORS.black },
          align: cell.align || 'center',
          valign: 'middle' as const,
          colspan: cell.colspan,
          rowspan: cell.rowspan,
          border: { pt: 0.5, color: '3F3F46' },
          margin: [adaptive.pptMarginV, adaptive.pptMarginH, adaptive.pptMarginV, adaptive.pptMarginH] as [
            number,
            number,
            number,
            number,
          ],
        },
      }))
    );
  });

  bodyRows.forEach((rowObj, rIdx) => {
    const isGrand = Boolean(rowObj.isGrandTotal);
    const defaultFill = isGrand
      ? COLORS.black
      : rowObj.isSubtotal
        ? LA_COLORS.subtotalBg
        : rIdx % 2 === 1
          ? LA_COLORS.zebraLight
          : COLORS.white;

    pptRows.push(
      rowObj.cells.map((cell) => {
        const isNeg = cell.isGrowth && isNegText(cell.text);
        const textColor = isGrand
          ? isNeg
            ? 'FCA5A5'
            : COLORS.white
          : cell.color || (isNeg ? LA_COLORS.redNeg : LA_COLORS.textDark);
        return {
          text: cell.text,
          options: {
            fontFace: FONT_MAIN,
            fontSize: finalFontSize,
            bold: Boolean(cell.bold || isGrand || rowObj.isSubtotal),
            color: textColor,
            fill: { color: isGrand ? COLORS.black : cell.fill || defaultFill },
            align: cell.align || 'right',
            valign: 'middle' as const,
            colspan: cell.colspan,
            rowspan: cell.rowspan,
            border: { pt: 0.5, color: isGrand ? '3F3F46' : LA_COLORS.borderSoft },
            margin: [adaptive.pptMarginV, adaptive.pptMarginH, adaptive.pptMarginV, adaptive.pptMarginH] as [
              number,
              number,
              number,
              number,
            ],
          },
        };
      })
    );
  });

  slide.addTable(pptRows, {
    x,
    y: tableY,
    w,
    colW,
    rowH: finalRowH,
    autoPage: false,
  });

  return tableY + pptRows.length * finalRowH;
}

// Helper for crisp exact-PDF cell creation
type BorderSide = { type?: 'solid' | 'none'; pt?: number; color?: string };
type FourBorders = [BorderSide, BorderSide, BorderSide, BorderSide];

function cell(
  text: string,
  opts: {
    fontSize?: number;
    bold?: boolean;
    color?: string;
    fill?: string;
    align?: 'left' | 'center' | 'right';
    colspan?: number;
    rowspan?: number;
    border?: BorderSide | FourBorders;
    margin?: [number, number, number, number];
  } = {}
): PptxGenJS.TableCell {
  return {
    text,
    options: {
      fontFace: FONT_MAIN,
      fontSize: opts.fontSize ?? 9,
      bold: opts.bold ?? false,
      color: opts.color ?? COLORS.textDark,
      fill: opts.fill ? { color: opts.fill } : { color: COLORS.white },
      align: opts.align ?? 'right',
      valign: 'middle',
      colspan: opts.colspan,
      rowspan: opts.rowspan,
      border: (opts.border ?? { pt: 0.5, color: LA_COLORS.borderSoft }) as PptxGenJS.BorderProps,
      margin: opts.margin ?? [1.5, 2.5, 1.5, 2.5],
    },
  };
}

const B_NONE: BorderSide = { type: 'none' };
const B_BLK: BorderSide = { type: 'solid', pt: 0.75, color: '000000' };
const B_BLK_BOLD: BorderSide = { type: 'solid', pt: 1.2, color: '000000' };
const B_GREY: BorderSide = { type: 'solid', pt: 0.5, color: '7F7F7F' };
const B_SOFT: BorderSide = { type: 'solid', pt: 0.4, color: 'D9D9D9' };
const B_RED: BorderSide = { type: 'solid', pt: 1.8, color: 'FF0000' };
const B_HDR_DARK: BorderSide = { type: 'solid', pt: 0.5, color: '3F3F46' };

function scaleWidths(pcts: number[], totalW: number): number[] {
  const sum = pcts.reduce((s, v) => s + v, 0) || 1;
  return pcts.map((p) => Number(((p / sum) * totalW).toFixed(3)));
}

/**
 * Standardizes EVERY table across the presentation to match the Slide 9/10 theme:
 * - Header rows: solid black (#000000) background, bold white (#FFFFFF) text, subtle #3F3F46 dividers.
 * - Total / Grand Total / Summary rows: solid black (#000000) background, bold white (#FFFFFF) text,
 *   with high-contrast coral (#FCA5A5) for negative values and bright green (#86EFAC) for positive values.
 */
function unifyTableRows(
  rows: PptxGenJS.TableRow[],
  headerRowCount: number,
  totalRowIndices: number[] = []
): PptxGenJS.TableRow[] {
  const totalSet = new Set<number>(
    totalRowIndices
      .map((idx) => (idx < 0 ? rows.length + idx : idx))
      .filter((idx) => idx >= headerRowCount && idx < rows.length)
  );

  return rows.map((row, rIdx) => {
    const isHeader = rIdx < headerRowCount;
    const isTotal = totalSet.has(rIdx);
    if (!isHeader && !isTotal) return row;

    return row.map((c) => {
      if (typeof c === 'string') {
        return {
          text: c,
          options: {
            fontFace: FONT_MAIN,
            bold: true,
            fill: { color: COLORS.black },
            color: COLORS.white,
            border: B_HDR_DARK as PptxGenJS.BorderProps,
          },
        };
      }
      const prevOpts = c.options ?? {};
      const oldColor = String(prevOpts.color ?? '').toUpperCase().replace('#', '');
      let nextColor = COLORS.white;
      if (isTotal) {
        if (oldColor === LA_COLORS.redNeg.toUpperCase() || oldColor === 'DC2626' || oldColor === 'D93025') {
          nextColor = 'FCA5A5';
        } else if (oldColor === LA_COLORS.greenPos.toUpperCase() || oldColor === '16A34A') {
          nextColor = '86EFAC';
        }
      }
      return {
        ...c,
        options: {
          ...prevOpts,
          bold: true,
          fill: { color: COLORS.black },
          color: nextColor,
          border: B_HDR_DARK as PptxGenJS.BorderProps,
        },
      };
    });
  });
}

// ==================== SHARED MULTI-SLIDE RENDERERS ====================

function build26ColDetailSalesSlide(
  pptx: PptxGenJS,
  bannerTitle: string,
  firstColHeader: 'DEPARTMENT' | 'SUBDEPARTMENT' | 'CATEGORY' | 'SUBCATEGORY',
  rows: DeptPerfRow[],
  ly2MonthLabel: string,
  ly1MonthLabel: string,
  lmMonthLabel: string,
  currMonthLabel: string,
  insightText: string,
  assets: PptBrandAssets,
  slideNum: number,
  year: number
): void {
  const slide = pptx.addSlide();
  addMasterHeader(pptx, slide, bannerTitle, '', assets, slideNum, year, 8.55);

  // Subtle source & unit caption directly above the 26-col table
  slide.addText(
    `Sumber: Report Sales Perform (${firstColHeader === 'DEPARTMENT' ? 'Per Department' : 'Per Category'} · Same Store)   |   Satuan NS & GP: Jutaan Rupiah (Jt) · Urut %Cont NS Terbesar → Terkecil`,
    {
      x: MARGIN_X,
      y: 1.09,
      w: CONTENT_W,
      h: 0.16,
      fontFace: FONT_MAIN,
      fontSize: 7.5,
      italic: true,
      color: COLORS.textMuted,
      align: 'left',
      valign: 'middle',
    }
  );

  // Exact 26 columns summing to 100.0% across CONTENT_W (12.713 in):
  // [DEPARTMENT/CATEGORY, %Cont NS, NS(8), GP(8), %GM(8)]
  const colW = scaleWidths(
    [
      13.6, 4.0,
      3.3, 3.3, 3.3, 3.5, 3.4, 3.6, 3.6, 3.6, // NS (Net Sales) — 8 cols
      3.2, 3.2, 3.2, 3.4, 3.4, 3.6, 3.6, 3.6, // GP (Gross Profit) — 8 cols
      3.4, 3.4, 3.4, 3.5, 3.4, 3.5, 3.5, 3.5, // %GM (Gross Margin) — 8 cols
    ],
    CONTENT_W
  );

  const rowCount = rows.length;
  const hFs = rowCount > 14 ? 5.6 : 5.9;
  const bFs = rowCount > 14 ? 5.6 : rowCount > 11 ? 5.9 : 6.2;
  const rowH = Math.min(0.26, Math.max(0.185, 3.75 / Math.max(1, rowCount + 2)));

  const h1: PptxGenJS.TableCell[] = [
    cell(firstColHeader, { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs + 0.3, border: B_BLK, margin: [1, 1, 1, 1] }),
    cell('%Cont NS', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_BLK, margin: [1, 1, 1, 1] }),
    cell('NS (Net Sales)', { colspan: 8, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs + 0.4, border: [B_BLK, B_BLK, B_SOFT, B_BLK], margin: [1, 1, 1, 1] }),
    cell('GP (Gross Profit)', { colspan: 8, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs + 0.4, border: [B_BLK, B_BLK, B_SOFT, B_BLK], margin: [1, 1, 1, 1] }),
    cell('%GM (Gross Margin)', { colspan: 8, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs + 0.4, border: [B_BLK, B_BLK, B_SOFT, B_BLK], margin: [1, 1, 1, 1] }),
  ];

  const subLabels = [ly2MonthLabel, ly1MonthLabel, lmMonthLabel, currMonthLabel, 'Trgt', 'Grt LM', 'Grt LY', 'ACHV.'];
  const h2: PptxGenJS.TableCell[] = [0, 1, 2].flatMap(() =>
    subLabels.map((lbl, si) =>
      cell(lbl, {
        fill: 'FFF8E1',
        bold: true,
        align: 'center',
        fontSize: hFs - 0.1,
        border: [B_SOFT, si === 7 ? B_BLK : B_SOFT, B_BLK, B_NONE],
        margin: [1, 0.5, 1, 0.5],
      })
    )
  );

  const body: PptxGenJS.TableRow[] = rows.map((r, rIdx) => {
    const isTot = Boolean(r.isTotal);
    const tb = isTot ? B_BLK : B_SOFT;
    const bb = isTot ? B_BLK : B_NONE;
    const bg = isTot ? LA_COLORS.creamHeader : rIdx % 2 === 1 ? COLORS.zebra : COLORS.white;

    const vals: Array<{ t: string; isGrt?: boolean; isBold?: boolean; br?: boolean }> = [
      { t: fmtPctId(r.contNs, 2), isBold: true, br: true },
      // NS (Net Sales) — 8 cols
      { t: fmtJtId(r.ly2Ns, 1) },
      { t: fmtJtId(r.ly1Ns, 1) },
      { t: fmtJtId(r.lmNs, 1) },
      { t: fmtJtId(r.cmNs, 1), isBold: true },
      { t: fmtJtId(r.targetNs, 1) },
      { t: fmtPctId(r.grtLmNs, 1), isGrt: true },
      { t: fmtPctId(r.grtLyNs, 1), isGrt: true },
      { t: fmtPctId(r.achvNs, 1), isBold: true, br: true },
      // GP (Gross Profit) — 8 cols
      { t: fmtJtId(r.ly2Gp, 1) },
      { t: fmtJtId(r.ly1Gp, 1) },
      { t: fmtJtId(r.lmGp, 1) },
      { t: fmtJtId(r.cmGp, 1), isBold: true },
      { t: fmtJtId(r.targetGp, 1) },
      { t: fmtPctId(r.grtLmGp, 1), isGrt: true },
      { t: fmtPctId(r.grtLyGp, 1), isGrt: true },
      { t: fmtPctId(r.achvGp, 1), isBold: true, br: true },
      // %GM (Gross Margin) — 8 cols
      { t: fmtPctId(r.ly2GmPct, 1) },
      { t: fmtPctId(r.ly1GmPct, 1) },
      { t: fmtPctId(r.lmGmPct, 1) },
      { t: fmtPctId(r.cmGmPct, 1), isBold: true },
      { t: fmtPctId(r.targetGmPct, 1) },
      { t: fmtPctId(r.grtLmGmPct, 1), isGrt: true },
      { t: fmtPctId(r.grtLyGmPct, 1), isGrt: true },
      { t: fmtPctId(r.achvGmPct, 1), isBold: true, br: true },
    ];

    return [
      cell(r.name, {
        align: 'left',
        bold: true,
        fontSize: bFs,
        fill: bg,
        border: [tb, B_BLK, bb, B_BLK],
        margin: [1, 1.5, 1, 1.5],
      }),
      ...vals.map((v) =>
        cell(v.t, {
          align: 'right',
          bold: isTot || Boolean(v.isBold),
          fontSize: bFs,
          color: v.isGrt && isNegText(v.t) ? LA_COLORS.redNeg : COLORS.textDark,
          fill: bg,
          border: [tb, v.br ? B_BLK : B_SOFT, bb, B_NONE],
          margin: [1, 0.8, 1, 0.8],
        })
      ),
    ];
  });

  const startY = 1.27;
  const allRows: PptxGenJS.TableRow[] = [h1, h2, ...body];
  const totIdx = rows.findIndex((r) => Boolean(r.isTotal));
  slide.addTable(unifyTableRows(allRows, 2, totIdx >= 0 ? [totIdx + 2] : []), {
    x: MARGIN_X,
    y: startY,
    w: CONTENT_W,
    colW,
    rowH,
    autoPage: false,
  });

  const endY = Math.min(5.72, startY + allRows.length * rowH + 0.14);
  addPdfNoteBox(pptx, slide, insightText, {
    x: MARGIN_X,
    y: endY,
    w: CONTENT_W,
    h: SLIDE_H - endY - 0.16,
    bordered: false,
    fontSize: 9.6,
  });
}

function addSplitPromoSkuBlock(
  slide: PptxGenJS.Slide,
  label: string,
  rows: PromoSkuDetailRow[],
  shortMonEn: string,
  shortYY: string,
  startY: number,
  maxRows: number
): number {
  const items = rows.filter((r) => !r.isTotal).slice(0, maxRows);
  const total = rows.find((r) => r.isTotal);
  const renderRows = [...items, ...(total ? [total] : [])];

  slide.addText(label.toUpperCase(), {
    x: MARGIN_X,
    y: startY,
    w: CONTENT_W,
    h: 0.2,
    fontFace: FONT_MAIN,
    fontSize: 8.5,
    bold: true,
    color: COLORS.black,
    valign: 'middle',
  });

  const tblY = startY + 0.21;
  const rowH = 0.2;
  const fs = 7.4;
  const hFs = 7.2;

  const gap = 0.18;
  const w1 = Number((CONTENT_W * 0.585).toFixed(3));
  const w2 = Number((CONTENT_W * 0.21).toFixed(3));
  const w3 = Number((CONTENT_W - w1 - w2 - gap * 2).toFixed(3));

  // Block 1: Item + SALES RP
  const b1Rows: PptxGenJS.TableRow[] = [
    [
      cell('Item Code', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_GREY }),
      cell('Nama Barang', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_GREY }),
      cell('SALES RP', { colspan: 4, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_GREY }),
    ],
    ['TARGET', 'LM Qty', `${shortMonEn}-${shortYY}`, 'Ach %'].map((h) =>
      cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs - 0.2, border: B_GREY })
    ),
    ...renderRows.map((r) => {
      const isTot = Boolean(r.isTotal);
      const tb = isTot ? B_BLK : B_SOFT;
      const bb = isTot ? B_BLK : B_SOFT;
      return [
        cell(isTot ? '' : r.sku, { align: 'left', bold: isTot, fontSize: fs, border: [tb, B_SOFT, bb, B_BLK] }),
        cell(isTot ? 'Grand Total' : r.itemName, { align: 'left', bold: isTot, fontSize: fs, border: [tb, B_SOFT, bb, B_SOFT] }),
        cell(fmtNumId(Math.round(r.targetNs), 0), { align: 'right', bold: isTot, fontSize: fs, border: [tb, B_SOFT, bb, B_SOFT] }),
        cell(fmtNumId(r.lmQty, 0), { align: 'right', bold: isTot, fontSize: fs, border: [tb, B_SOFT, bb, B_SOFT] }),
        cell(fmtNumId(Math.round(r.cmNs), 0), { align: 'right', bold: isTot, fontSize: fs, border: [tb, B_SOFT, bb, B_SOFT] }),
        cell(fmtPctId(r.achNs, 0), { align: 'right', bold: true, fontSize: fs, border: [tb, B_BLK, bb, B_SOFT] }),
      ];
    }),
  ];

  slide.addTable(unifyTableRows(b1Rows, 2, total ? [-1] : []), {
    x: MARGIN_X,
    y: tblY,
    w: w1,
    colW: scaleWidths([13, 33, 14, 11, 15, 14], w1),
    rowH,
    autoPage: false,
  });

  // Block 2: GP
  const x2 = MARGIN_X + w1 + gap;
  const b2Rows: PptxGenJS.TableRow[] = [
    [cell('GP', { colspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_GREY })],
    [
      cell(`${shortMonEn}-${shortYY}`, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs - 0.2, border: B_GREY }),
      cell('Act Qty', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs - 0.2, border: B_GREY }),
    ],
    ...renderRows.map((r) => {
      const isTot = Boolean(r.isTotal);
      const tb = isTot ? B_BLK : B_SOFT;
      const bb = isTot ? B_BLK : B_SOFT;
      return [
        cell(fmtNumId(Math.round(r.cmGp), 0), {
          align: 'right',
          bold: isTot,
          fontSize: fs,
          color: r.cmGp < 0 ? LA_COLORS.redNeg : COLORS.textDark,
          border: [tb, B_SOFT, bb, B_BLK],
        }),
        cell(fmtNumId(r.cmQty, 0), { align: 'right', bold: isTot, fontSize: fs, border: [tb, B_BLK, bb, B_SOFT] }),
      ];
    }),
  ];

  slide.addTable(unifyTableRows(b2Rows, 2, total ? [-1] : []), {
    x: x2,
    y: tblY,
    w: w2,
    colW: scaleWidths([62, 38], w2),
    rowH,
    autoPage: false,
  });

  // Block 3: GM %
  const x3 = x2 + w2 + gap;
  const b3Rows: PptxGenJS.TableRow[] = [
    [cell('GM %', { colspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs, border: B_GREY })],
    [
      cell(`${shortMonEn}-${shortYY}`, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs - 0.2, border: B_GREY }),
      cell('Ach Qty', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: hFs - 0.2, border: B_GREY }),
    ],
    ...renderRows.map((r) => {
      const isTot = Boolean(r.isTotal);
      const tb = isTot ? B_BLK : B_SOFT;
      const bb = isTot ? B_BLK : B_SOFT;
      return [
        cell(fmtPctId(r.gmPct, 2), {
          align: 'right',
          bold: isTot,
          fontSize: fs,
          color: r.gmPct < 0 ? LA_COLORS.redNeg : COLORS.textDark,
          border: [tb, B_SOFT, bb, B_BLK],
        }),
        cell(fmtPctId(r.achQty, 0), { align: 'right', bold: isTot, fontSize: fs, border: [tb, B_BLK, bb, B_SOFT] }),
      ];
    }),
  ];

  slide.addTable(unifyTableRows(b3Rows, 2, total ? [-1] : []), {
    x: x3,
    y: tblY,
    w: w3,
    colW: scaleWidths([55, 45], w3),
    rowH,
    autoPage: false,
  });

  return tblY + b1Rows.length * rowH;
}

// ==================== MAIN 36-SLIDE PPTX GENERATOR ====================

export interface GeneratePptxOptions {
  data: PptMonthlyReportData;
  assets: PptBrandAssets;
  insights: Record<number, string>;
  onProgress?: (current: number, total: number, label: string) => void;
}

export async function generateMonthlyReportPptx(options: GeneratePptxOptions): Promise<string> {
  const { data, assets, insights, onProgress } = options;
  const pptx = new PptxGenJS();

  pptx.layout = 'LAYOUT_WIDE'; // Exact 13.333 x 7.5 in (16:9)
  pptx.author = assets.companyName || 'Lawang Agung';
  pptx.company = assets.companyName || 'Lawang Agung';
  pptx.subject = `MD & Marketing Monthly Report ${data.periodLabel}`;
  pptx.title = `MD & MARKETING REPORT ${data.periodLabelUpper}`;

  const tick = (num: number, label: string) => onProgress?.(num, TOTAL_SLIDES, label);
  const getInsight = (slideNum: number): string =>
    (insights[slideNum] ?? data.autoInsights[slideNum] ?? '').trim();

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

  // ==================== SLIDE 1: COVER (EXACT PDF PAGE 1) ====================
  tick(1, 'Cover Report');
  {
    const slide = pptx.addSlide();
    addDarkBackdrop(pptx, slide, assets, data.year, 'cover', true);
    drawVerticalShieldEmblem(pptx, slide, assets, SLIDE_W - 1.32, 0.28, 1.12, 1.38);

    slide.addText(
      [
        { text: 'MD & MARKETING', options: { fontFace: FONT_MAIN, fontSize: 56, color: LA_COLORS.yellowBanner, breakLine: true } },
        { text: 'REPORT', options: { fontFace: FONT_MAIN, fontSize: 56, color: LA_COLORS.yellowBanner, breakLine: true } },
        { text: data.periodLabel, options: { fontFace: FONT_MAIN, fontSize: 56, color: COLORS.white } },
      ],
      {
        x: 0.44,
        y: 0.68,
        w: 8.6,
        h: 3.3,
        align: 'left',
        valign: 'top',
        lineSpacingMultiple: 1.06,
      }
    );

    const preparedLines = (assets.preparedByText || 'PREPARED BY :\nMD & MARKETING TEAM')
      .replace(/^PREPARED BY\s*:\s*/i, 'PREPARED BY :\n')
      .split('\n');

    slide.addText(
      [
        { text: preparedLines[0] || 'PREPARED BY :', options: { fontFace: FONT_MAIN, fontSize: 15, color: LA_COLORS.yellowBanner, breakLine: true } },
        { text: preparedLines.slice(1).join(' ') || 'MD & MARKETING TEAM', options: { fontFace: FONT_MAIN, fontSize: 15, color: COLORS.white } },
      ],
      {
        x: 1.0,
        y: 5.45,
        w: 2.9,
        h: 0.8,
        align: 'center',
        valign: 'middle',
        lineSpacingMultiple: 1.25,
      }
    );
  }

  // ==================== SLIDE 2: DIVIDER 1 — 1.Sales Performance ====================
  tick(2, 'Divider 1: 1.Sales Performance');
  addSectionDivider(pptx, '1', '1.Sales Performance', '', assets, data.year);

  // ==================== SLIDE 3: SALES PERFORMANCE (EXACT PDF PAGE 3 — 12 COLS) ====================
  tick(3, `Sales Performance ${fullMonthName} ${shortYY}`);
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, `Sales Performance ${fullMonthName} ${shortYY}`, '', assets, 3, data.year);

    const colW = scaleWidths([15.5, 11.5, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3, 7.3], CONTENT_W);
    const fs = 10.8;

    const buildScopeRows = (sc: PptMonthlyReportData['salesOverview'][number]): PptxGenJS.TableRow[] => {
      const achMtdGm = sc.mtdTarget.gmPct > 0 ? (sc.mtdCm.gmPct / sc.mtdTarget.gmPct) * 100 : null;
      const achYtdGm = sc.ytdTarget.gmPct > 0 ? (sc.ytdCy.gmPct / sc.ytdTarget.gmPct) * 100 : null;
      const defs = [
        {
          desc: 'NS',
          first: true,
          last: false,
          boldAll: false,
          vals: [
            fmtOverviewJt(sc.mtdLy2.ns), fmtOverviewJt(sc.mtdLy1.ns), fmtOverviewJt(sc.mtdCm.ns),
            fmtOverviewJt(sc.mtdTarget.ns), fmtOverviewPct(sc.achMtdNs, 1),
            fmtOverviewJt(sc.ytdLy2.ns), fmtOverviewJt(sc.ytdLy1.ns), fmtOverviewJt(sc.ytdCy.ns),
            fmtOverviewJt(sc.ytdTarget.ns), fmtOverviewPct(sc.achYtdNs, 1),
          ],
        },
        {
          desc: 'GP',
          first: false,
          last: false,
          boldAll: false,
          vals: [
            fmtOverviewJt(sc.mtdLy2.gp), fmtOverviewJt(sc.mtdLy1.gp), fmtOverviewJt(sc.mtdCm.gp),
            fmtOverviewJt(sc.mtdTarget.gp), fmtOverviewPct(sc.achMtdGp, 1),
            fmtOverviewJt(sc.ytdLy2.gp), fmtOverviewJt(sc.ytdLy1.gp), fmtOverviewJt(sc.ytdCy.gp),
            fmtOverviewJt(sc.ytdTarget.gp), fmtOverviewPct(sc.achYtdGp, 1),
          ],
        },
        {
          desc: '%GM',
          first: false,
          last: true,
          boldAll: true,
          vals: [
            fmtOverviewPct(sc.mtdLy2.gmPct, 2), fmtOverviewPct(sc.mtdLy1.gmPct, 2), fmtOverviewPct(sc.mtdCm.gmPct, 2),
            fmtOverviewPct(sc.mtdTarget.gmPct, 2), fmtOverviewPct(achMtdGm, 1),
            fmtOverviewPct(sc.ytdLy2.gmPct, 2), fmtOverviewPct(sc.ytdLy1.gmPct, 2), fmtOverviewPct(sc.ytdCy.gmPct, 2),
            fmtOverviewPct(sc.ytdTarget.gmPct, 2), fmtOverviewPct(achYtdGm, 1),
          ],
        },
      ];

      return defs.map((d) => {
        const row: PptxGenJS.TableCell[] = [];
        if (d.first) {
          row.push(cell(sc.scope, { rowspan: 3, fill: 'F7F7F7', align: 'center', fontSize: fs, border: B_BLK }));
        }
        row.push(
          cell(d.desc, {
            fill: 'F7F7F7',
            align: 'center',
            bold: true,
            fontSize: fs,
            border: [d.first ? B_BLK : B_NONE, B_BLK, d.last ? B_BLK : B_NONE, B_BLK],
          })
        );
        d.vals.forEach((v, vi) => {
          row.push(
            cell(v, {
              fill: COLORS.white,
              align: v === '-' ? 'center' : 'right',
              bold: d.boldAll || vi === 4 || vi === 9,
              fontSize: fs,
              border: [d.first ? B_BLK : B_NONE, vi === 4 || vi === 9 ? B_BLK : B_NONE, d.last ? B_BLK : B_NONE, B_NONE],
            })
          );
        });
        return row;
      });
    };

    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('KETERANGAN', { rowspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: fs, border: B_BLK }),
        cell('DESC', { rowspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: fs, border: B_BLK }),
        cell(`${shortMonEn}-${shortYY}`, { colspan: 10, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: fs + 0.5, border: B_BLK }),
      ],
      [
        cell('MTD', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: fs, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
        cell('YTD', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: fs, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
      ],
      [
        `${shortMonEn}-${ly2YY}`, `${shortMonEn}-${ly1YY}`, `${shortMonEn}-${shortYY}`, 'Target', '%ACH',
        String(data.ly2Year), String(data.ly1Year), String(data.year), 'Target', '%ACH',
      ].map((h, i) =>
        cell(h, {
          fill: LA_COLORS.creamHeader,
          bold: true,
          align: 'center',
          fontSize: fs,
          border: [B_NONE, i === 4 || i === 9 ? B_BLK : B_NONE, B_BLK, B_NONE],
        })
      ),
      ...(data.salesOverview[0] ? buildScopeRows(data.salesOverview[0]) : []),
    ];

    slide.addTable(unifyTableRows(topRows, 3), {
      x: MARGIN_X,
      y: 1.18,
      w: CONTENT_W,
      colW,
      rowH: 0.34,
      autoPage: false,
    });

    const bottomRows: PptxGenJS.TableRow[] = [
      ...(data.salesOverview[1] ? buildScopeRows(data.salesOverview[1]) : []),
      ...(data.salesOverview[2] ? buildScopeRows(data.salesOverview[2]) : []),
    ];

    slide.addTable(bottomRows, {
      x: MARGIN_X,
      y: 3.48,
      w: CONTENT_W,
      colW,
      rowH: 0.34,
      autoPage: false,
    });

    addPdfNoteBox(pptx, slide, getInsight(3), {
      x: MARGIN_X,
      y: 5.72,
      w: CONTENT_W,
      h: 1.55,
      bordered: false,
      fontSize: 11,
    });
  }

  // ==================== SLIDE 4: DYNAMIC QUARTERLY GROWTH EXIST STORE ====================
  tick(4, 'Growth Exist Store');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Growth Exist Store', '', assets, 4, data.year);

    const pBlocks = data.sameStorePeriods;
    const blockCount = Math.max(1, pBlocks.length);
    const isDense6 = blockCount >= 6;
    const headFs = isDense6 ? 7.0 : 8.4;
    const subFs = isDense6 ? 6.4 : 7.4;
    const bodyFs = isDense6 ? 6.5 : 7.6;
    const descPct = isDense6 ? 9.5 : 10.5;
    const dataPct = (100 - descPct) / (blockCount * 4);
    const colW = scaleWidths([descPct, ...Array(blockCount * 4).fill(dataPct)], CONTENT_W);

    const buildHeader = (): PptxGenJS.TableRow[] => [
      [
        cell('DESC', { rowspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: headFs, border: B_BLK }),
        cell(`NS YTY ${data.year} (JUTAAN RP)`, { colspan: blockCount * 4, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: headFs + 0.3, border: B_BLK }),
      ],
      pBlocks.map((pb) => cell(pb.label, { colspan: 4, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: headFs, border: B_BLK })),
      pBlocks.flatMap(() =>
        [String(data.ly2Year), String(data.ly1Year), String(data.year), 'GRT'].map((sub, si) =>
          cell(sub, {
            fill: LA_COLORS.creamHeader,
            bold: true,
            align: 'center',
            fontSize: subFs,
            border: [B_NONE, si === 3 ? B_BLK : B_NONE, B_BLK, B_NONE],
            margin: [1, 0.8, 1, 0.8],
          })
        )
      ),
    ];

    const topBody: PptxGenJS.TableRow[] = (['NS', 'GP', '%GM'] as const).map((metric, mIdx) => [
      cell(metric, { fill: 'F7F7F7', bold: true, align: 'center', fontSize: headFs, border: B_BLK }),
      ...pBlocks.flatMap((pb) => {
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
        return [v24, v25, v26, fmtGrt2(grtVal)].map((txt, si) =>
          cell(txt, {
            align: 'right',
            bold: metric === '%GM' || si === 3,
            fontSize: bodyFs,
            color: si === 3 && isNegText(txt) ? LA_COLORS.redNeg : COLORS.textDark,
            border: [B_NONE, si === 3 ? B_BLK : B_NONE, mIdx === 2 ? B_BLK : B_NONE, B_NONE],
            margin: [1, 1, 1, 1],
          })
        );
      }),
    ]);

    slide.addTable(unifyTableRows([...buildHeader(), ...topBody], 3), {
      x: MARGIN_X,
      y: 1.24,
      w: CONTENT_W,
      colW,
      rowH: 0.34,
      autoPage: false,
    });

    const botBody: PptxGenJS.TableRow[] = data.sameStoreBranches.map((br) => {
      const isTot = Boolean(br.isTotal);
      const tb = isTot ? B_BLK : B_NONE;
      const bb = isTot ? B_BLK : B_NONE;
      const bg = isTot ? 'F7F7F7' : COLORS.white;

      return [
        cell(br.branchName, { align: 'left', bold: isTot, fontSize: bodyFs + 0.2, fill: bg, border: [tb, B_BLK, bb, B_BLK] }),
        ...pBlocks.flatMap((pb, bi) => {
          const cp = br.periods?.[bi];
          const v24 = isTot ? pb.y2024.ns : (cp?.y2024Ns ?? 0);
          const v25 = isTot ? pb.y2025.ns : (cp?.y2025Ns ?? 0);
          const v26 = isTot ? pb.y2026.ns : (cp?.y2026Ns ?? 0);
          const grt = isTot ? pb.grtLyNs : (cp?.grtLyNs ?? null);
          return [fmtOverviewJt(v24), fmtOverviewJt(v25), fmtOverviewJt(v26), fmtGrt2(grt)].map((txt, si) =>
            cell(txt, {
              align: 'right',
              bold: isTot || si === 3,
              fontSize: bodyFs,
              color: si === 3 && isNegText(txt) ? LA_COLORS.redNeg : COLORS.textDark,
              fill: bg,
              border: [tb, si === 3 ? B_BLK : B_NONE, bb, B_NONE],
              margin: [1, 1, 1, 1],
            })
          );
        }),
      ];
    });

    const s4TotIdx = data.sameStoreBranches.findIndex((b) => Boolean(b.isTotal));
    slide.addTable(unifyTableRows([...buildHeader(), ...botBody], 3, s4TotIdx >= 0 ? [s4TotIdx + 3] : []), {
      x: MARGIN_X,
      y: 3.65,
      w: CONTENT_W,
      colW,
      rowH: 0.3,
      autoPage: false,
    });
  }

  // ==================== SLIDES 5, 6, 7: 26-COL REPORT SALES PERFORM DETAIL SALES ====================
  const shortMonId = PPT_MONTHS_SHORT[data.month - 1] ?? shortMonEn;
  const lmMonId = PPT_MONTHS_SHORT[lmMonth1Based - 1] ?? lmMonEn;
  const ly2DetailLbl = `${shortMonId}-${ly2YY}`;
  const ly1DetailLbl = `${shortMonId}-${ly1YY}`;
  const lmDetailLbl = `${lmMonId}-${lmShortYY}`;
  const currDetailLbl = `${shortMonId}-${shortYY}`;

  tick(5, 'Performance Department Same Store');
  build26ColDetailSalesSlide(
    pptx, 'Performance Department Same Store', 'DEPARTMENT', data.departmentRows,
    ly2DetailLbl, ly1DetailLbl, lmDetailLbl, currDetailLbl, getInsight(5), assets, 5, data.year
  );

  tick(6, 'Performance Cat. Kurma Same Store');
  build26ColDetailSalesSlide(
    pptx, 'Performance Cat. Kurma Same Store', 'SUBDEPARTMENT', data.kurmaRows,
    ly2DetailLbl, ly1DetailLbl, lmDetailLbl, currDetailLbl, getInsight(6), assets, 6, data.year
  );

  tick(7, 'Performance Cat. Accessories Same Store');
  build26ColDetailSalesSlide(
    pptx, 'Performance Cat. Accessories Same Store', 'CATEGORY', data.accReligiousRows,
    ly2DetailLbl, ly1DetailLbl, lmDetailLbl, currDetailLbl, getInsight(7), assets, 7, data.year
  );

  // ==================== SLIDE 8: GM% PERFORMANCE (UNIFIED BLACK HEADER & TOTAL — MATCHES SLIDES 9 & 10) ====================
  tick(8, 'GM% Performance');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'GM% Performance', '', assets, 8, data.year);

    const roles = data.roleGmRows;
    const roleTotIdx = roles.findIndex((r) => Boolean(r.isTotal));

    const topColW = scaleWidths([17, 10.3, 10.3, 10.3, 10.3, 10.4, 10.4, 10.5, 10.5], CONTENT_W);
    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('Product Role', { rowspan: 3, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9.5, border: B_HDR_DARK }),
        cell('Net Sales', { colspan: 4, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9.5, border: B_HDR_DARK }),
        cell('Contribusi NS', { colspan: 4, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9.5, border: B_HDR_DARK }),
      ],
      [
        cell(String(data.ly1Year), { colspan: 2, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9, border: B_HDR_DARK }),
        cell(String(data.year), { colspan: 2, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9, border: B_HDR_DARK }),
        cell(String(data.ly1Year), { colspan: 2, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9, border: B_HDR_DARK }),
        cell(String(data.year), { colspan: 2, fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 9, border: B_HDR_DARK }),
      ],
      [lmMonEn, shortMonEn, lmMonEn, shortMonEn, lmMonEn, shortMonEn, lmMonEn, shortMonEn].map((lbl) =>
        cell(lbl, {
          fill: COLORS.black,
          color: COLORS.white,
          bold: true,
          align: 'center',
          fontSize: 9,
          border: B_HDR_DARK,
        })
      ),
      ...roles.map((r, rIdx) => {
        const isTot = Boolean(r.isTotal);
        const bg = isTot ? COLORS.black : rIdx % 2 === 1 ? 'F4F4F4' : COLORS.white;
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
        return [
          cell(r.role, { align: 'left', bold: true, fontSize: 9.2, fill: bg, border: B_SOFT }),
          ...vals.map((v, i) =>
            cell(v, {
              align: 'right',
              bold: isTot || i === 3 || i === 7,
              fontSize: 9.2,
              fill: bg,
              border: [B_SOFT, i === 3 || i === 7 ? B_GREY : B_SOFT, B_SOFT, B_SOFT],
            })
          ),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(topRows, 3, roleTotIdx >= 0 ? [roleTotIdx + 3] : []), {
      x: MARGIN_X,
      y: 1.18,
      w: CONTENT_W,
      colW: topColW,
      rowH: 0.27,
      autoPage: false,
    });

    // Bottom Table: Weekly GM% + Budget + Achievement
    const botColW = scaleWidths([17, 9.2, 9.2, 9.2, 9.2, 9.2, 9.2, 9.6, 9.1, 9.1], CONTENT_W);
    const botRows: PptxGenJS.TableRow[] = [
      [
        cell('Product Role', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.8, border: B_HDR_DARK }),
        cell('WEEK 1', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('WEEK 2', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('WEEK 3', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('WEEK 4', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('LM GM%', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('Diff MoM', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('Grand Total', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('Budget', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
        cell('Achievement', { fill: COLORS.black, color: COLORS.white, bold: true, align: 'center', fontSize: 8.5, border: B_HDR_DARK }),
      ],
      ...roles.map((r, rIdx) => {
        const isTot = Boolean(r.isTotal);
        const bg = isTot ? COLORS.black : rIdx % 2 === 1 ? 'F4F4F4' : COLORS.white;
        const achGm = r.budgetGmPct > 0 ? (r.cmGmPct / r.budgetGmPct) * 100 : 0;
        const w1 = r.week1GmPct;
        const w2 = r.week2GmPct;
        const w3 = r.week3GmPct;
        const w4 = r.week4GmPct;
        return [
          cell(r.role, { align: 'left', bold: true, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(w1, 2), { align: 'center', bold: isTot, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(w2, 2), { align: 'center', bold: isTot, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(w3, 2), { align: 'center', bold: isTot, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(w4, 2), { align: 'center', bold: isTot, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(r.lmGmPct, 2), { align: 'center', bold: isTot, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(`${r.diffGmPp >= 0 ? '+' : ''}${r.diffGmPp.toFixed(2)} pp`, {
            align: 'center', bold: true, fontSize: 8.8, fill: bg, color: r.diffGmPp < 0 ? LA_COLORS.redNeg : COLORS.textDark, border: B_SOFT,
          }),
          cell(fmtPctId(r.cmGmPct, 2), { align: 'center', bold: true, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(r.budgetGmPct, 1), { align: 'center', bold: true, fontSize: 8.8, fill: bg, border: B_SOFT }),
          cell(fmtPctId(achGm, 0), { align: 'center', bold: true, fontSize: 8.8, fill: bg, border: B_SOFT }),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(botRows, 1, roleTotIdx >= 0 ? [roleTotIdx + 1] : []), {
      x: MARGIN_X,
      y: 3.45,
      w: CONTENT_W,
      colW: botColW,
      rowH: 0.3,
      autoPage: false,
    });

    addPdfNoteBox(pptx, slide, getInsight(8), {
      x: MARGIN_X,
      y: 5.55,
      w: CONTENT_W,
      h: 1.72,
      bordered: false,
      fontSize: 9.8,
    });
  }

  // ==================== SLIDE 9: PROGRAM GM% (EXACT PDF PAGE 9 — BLACK HEADER) ====================
  tick(9, `Program GM% ${nextMonthName} ${nextMonthShortYY}`);
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, `Program GM% ${nextMonthName} ${nextMonthShortYY}`, '', assets, 9, data.year);

    const roles = data.roleGmRows;
    const totalCmNs = Math.max(1, roles[roles.length - 1]?.cmNs || 1);
    const totalTargetNs = Math.max(1, data.salesOverview[0]?.mtdTarget.ns || totalCmNs * 1.15);

    const rColW = scaleWidths([18, 11.5, 11.5, 11.5, 10, 10, 9, 9, 9.5], CONTENT_W);
    const rRows: PptxGenJS.TableRow[] = [
      ['Product Role', 'History NS LY', 'History NS LM', 'Target NS', 'Cont. NS History', 'Cont. NS Target', 'GM%.', 'Target GM%', 'Growth NS.'].map((h, i) =>
        cell(h, { fill: COLORS.black, color: COLORS.white, bold: true, align: i === 0 ? 'center' : 'right', fontSize: 8.6, border: B_NONE })
      ),
      ...roles.map((r, idx) => {
        const isTot = Boolean(r.isTotal);
        const bg = isTot ? COLORS.black : idx === 1 ? LA_COLORS.creamHeader : 'F4F4F4';
        const clr = isTot ? COLORS.white : COLORS.textDark;
        const tNs = isTot ? totalTargetNs : (r.cmNs / totalCmNs) * totalTargetNs;
        const grt = r.cmNs > 0 ? ((tNs - r.cmNs) / r.cmNs) * 100 : 0;
        return [
          cell(r.role, { align: 'left', bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(r.ly1CmNs), 0), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(r.cmNs), 0), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(tNs), 0), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(r.contCm, 2), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(r.contCm, 2), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(r.cmGmPct, 2), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(isTot ? '' : fmtPctId(r.budgetGmPct, 1), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(grt, 2), { bold: true, fontSize: 8.6, fill: bg, color: clr, border: B_NONE }),
        ];
      }),
    ];

    slide.addTable(rRows, { x: MARGIN_X, y: 1.18, w: CONTENT_W, colW: rColW, rowH: 0.28, autoPage: false });

    const pColW = scaleWidths([22, 12.5, 12.5, 12.5, 10.5, 10.5, 9.5, 10], CONTENT_W);
    const pRows: PptxGenJS.TableRow[] = [
      ['Program', 'History NS LY', 'History NS LM', 'Target NS', 'Cont. NS History', 'Cont. NS Target', 'GM%.', 'Growth NS.'].map((h, i) =>
        cell(h, { fill: COLORS.black, color: COLORS.white, bold: true, align: i === 0 ? 'center' : 'right', fontSize: 8.4, border: B_NONE })
      ),
      ...data.promoSummary.slice(0, 9).map((p, idx) => {
        const isTot = Boolean(p.isGrandTotal);
        const bg = isTot ? COLORS.black : idx === 0 ? LA_COLORS.creamHeader : 'F4F4F4';
        const clr = isTot ? COLORS.white : COLORS.textDark;
        const grt = p.actualNs > 0 ? ((p.targetNs - p.actualNs) / p.actualNs) * 100 : 0;
        return [
          cell(p.mechanism, { align: 'left', bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(p.actualNs), 0), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(p.actualNs), 0), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtNumId(Math.round(p.targetNs), 0), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(p.contPct, 2), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(p.contPct, 2), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(p.gmPct, 2), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
          cell(fmtPctId(grt, 2), { bold: isTot || idx === 0, fontSize: 8.3, fill: bg, color: clr, border: B_NONE }),
        ];
      }),
    ];

    slide.addTable(pRows, { x: MARGIN_X, y: 3.15, w: CONTENT_W, colW: pColW, rowH: 0.26, autoPage: false });

    addPdfNoteBox(pptx, slide, getInsight(9), {
      x: MARGIN_X,
      y: 5.95,
      w: CONTENT_W,
      h: 1.32,
      bordered: false,
      fontSize: 10,
    });
  }

  // ==================== SLIDE 10: PROGRAM GM% DETAIL SKU (EXACT PDF PAGE 10) ====================
  tick(10, `Program GM% Detail SKU ${nextMonthName} ${nextMonthShortYY}`);
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, `Program GM% ${nextMonthName} ${nextMonthShortYY}`, '', assets, 10, data.year);

    const skuList = [
      ...data.bundlingRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'BUY 2 GET 1 FREE' })),
      ...data.pushApcRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'PUSH APC' })),
      ...data.trafficGenRows.filter((r) => !r.isTotal).map((r) => ({ ...r, prog: 'TRAFFIC GENERATOR' })),
    ].slice(0, 14);

    const totHistQty = skuList.reduce((s, r) => s + r.lmQty, 0);
    const totTgtQty = skuList.reduce((s, r) => s + r.targetQty, 0);
    const totTgtNs = skuList.reduce((s, r) => s + r.targetNs, 0);

    const colW = scaleWidths([16, 30, 8, 7, 8, 8, 8, 9, 6], CONTENT_W);
    const tblRows: PptxGenJS.TableRow[] = [
      ['Nama Program', 'Item Name', 'Price', 'Diskon', 'Fix Price', 'Sales QTY History', 'Sales QTY Target', 'Net Sales Target', 'GM%'].map((h, i) =>
        cell(h, { fill: COLORS.black, color: COLORS.white, bold: true, align: i <= 1 ? 'center' : 'right', fontSize: 8.2, border: B_NONE })
      ),
      ...skuList.map((r, i) => {
        const showProg = i === 0 || skuList[i - 1].prog !== r.prog;
        const unitPrice = r.targetQty > 0 ? Math.round(r.targetNs / r.targetQty) : 0;
        return [
          cell(showProg ? r.prog : '', { align: 'left', bold: showProg, fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(r.itemName, { align: 'left', fontSize: 8.2, fill: 'F4F4F4', color: '444444', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtNumId(unitPrice, 0), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell('0', { fontSize: 8.2, fill: 'F4F4F4', color: '666666', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtNumId(unitPrice, 0), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtNumId(r.lmQty, 0), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtNumId(r.targetQty, 0), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtNumId(Math.round(r.targetNs), 0), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
          cell(fmtPctId(r.gmPct, 2), { fontSize: 8.2, fill: 'F4F4F4', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
        ];
      }),
      [
        cell('Grand Total', { colspan: 5, align: 'left', bold: true, fontSize: 8.5, fill: COLORS.black, color: COLORS.white, border: B_NONE }),
        cell(fmtNumId(totHistQty, 0), { bold: true, fontSize: 8.5, fill: COLORS.black, color: COLORS.white, border: B_NONE }),
        cell(fmtNumId(totTgtQty, 0), { bold: true, fontSize: 8.5, fill: COLORS.black, color: COLORS.white, border: B_NONE }),
        cell(fmtNumId(Math.round(totTgtNs), 0), { bold: true, fontSize: 8.5, fill: COLORS.black, color: COLORS.white, border: B_NONE }),
        cell('', { bold: true, fontSize: 8.5, fill: COLORS.black, color: COLORS.white, border: B_NONE }),
      ],
    ];

    const rowH = 0.25;
    slide.addTable(tblRows, { x: MARGIN_X, y: 1.18, w: CONTENT_W, colW, rowH, autoPage: false });
    const endY = Math.min(5.5, 1.18 + tblRows.length * rowH + 0.14);

    addPdfNoteBox(pptx, slide, getInsight(10), {
      x: MARGIN_X,
      y: endY,
      w: CONTENT_W,
      h: SLIDE_H - endY - 0.18,
      bordered: false,
      fontSize: 9.8,
    });
  }

  // ==================== SLIDE 11: ACTION PLAN BAB 1 ====================
  tick(11, 'Action Plan Bab 1: Sales Performance');
  addActionPlanSlide(pptx, data.actionPlans[1], insights[11], data.autoInsights[11], assets, data.year);

  // ==================== SLIDE 12: DIVIDER 2 — 2.STD ====================
  tick(12, 'Divider 2: 2.STD');
  addSectionDivider(pptx, '2', '2.STD', '', assets, data.year);

  // ==================== SLIDE 13: SALES PERFORMANCE STORE (EXACT PDF PAGE 12) ====================
  tick(13, 'Sales Performance Store (SPD, STD, APC)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Sales Performance Store', '', assets, 13, data.year);

    const topColW = scaleWidths([14, 10.5, 10.5, 7.6, 9, 9, 7.6, 11.5, 11.5, 8.8], CONTENT_W);
    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('STORE', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10.5, border: B_BLK }),
        cell('SPD', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10.5, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
        cell('STD', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10.5, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
        cell('APC', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10.5, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
      ],
      [0, 1, 2].flatMap(() =>
        ['TARGET', 'ACTUAL', 'ACV'].map((lbl, i) =>
          cell(lbl, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.8, border: [B_NONE, i === 2 ? B_BLK : B_NONE, B_BLK, B_NONE] })
        )
      ),
      ...data.spdSummary.map((r, idx) => {
        const bb = idx === data.spdSummary.length - 1 ? B_BLK : B_NONE;
        return [
          cell(r.scope, { align: 'left', fontSize: 10.5, border: [B_NONE, B_BLK, bb, B_BLK] }),
          cell(fmtNumId(Math.round(r.spdTarget), 0), { fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.spdActual), 0), { fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.spdAcv, 2), { fontSize: 10.5, border: [B_NONE, B_BLK, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.stdTarget), 0), { align: 'center', fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.stdActual), 0), { align: 'center', fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.stdAcv, 2), { fontSize: 10.5, border: [B_NONE, B_BLK, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.apcTarget), 0), { fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.apcActual), 0), { fontSize: 10.5, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.apcAcv, 2), { fontSize: 10.5, border: [B_NONE, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(topRows, 2, data.spdSummary.length > 0 ? [-1] : []), { x: MARGIN_X, y: 1.24, w: CONTENT_W, colW: topColW, rowH: 0.38, autoPage: false });

    const botColW = scaleWidths(
      [11, 4.5, 4.5, 4.5, 4.5, 5.2, 5.4, 3.4, 3.4, 3.4, 3.4, 4.8, 5.2, 6.3, 6.3, 6.3, 6.3, 5.6, 6],
      CONTENT_W
    );
    const branches = data.spdBranches.filter((b) => !b.isTotal);
    const botRows: PptxGenJS.TableRow[] = [
      [
        cell('Lokasi', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9, border: B_BLK }),
        cell('SPD', { colspan: 6, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
        cell('STD', { colspan: 6, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
        cell('APC', { colspan: 6, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: [B_BLK, B_BLK, B_NONE, B_BLK] }),
      ],
      [0, 1, 2].flatMap(() =>
        [`${shortMonEn}-${ly2YY}`, `${shortMonEn}-${ly1YY}`, `${lmMonEn}-${lmShortYY}`, `${shortMonEn}-${shortYY}`, 'Grwth\nLM', 'Grwth\nLY'].map((sub, si) =>
          cell(sub, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.2, border: [B_NONE, si === 5 ? B_BLK : B_NONE, B_BLK, B_NONE], margin: [1, 1, 1, 1] })
        )
      ),
      ...branches.map((b, idx) => {
        const bb = idx === branches.length - 1 ? B_BLK : B_NONE;
        const vals = [
          { t: fmtJtId(b.spdLy2, 2) }, { t: fmtJtId(b.spdLy1, 2) }, { t: fmtJtId(b.spdLm, 2) }, { t: fmtJtId(b.spdCm, 2) },
          { t: fmtPctId(b.spdGrtLm, 2), g: true }, { t: fmtPctId(b.spdGrtLy, 2), g: true, br: true },
          { t: fmtNumId(Math.round(b.stdLy2), 0) }, { t: fmtNumId(Math.round(b.stdLy1), 0) }, { t: fmtNumId(Math.round(b.stdLm), 0) }, { t: fmtNumId(Math.round(b.stdCm), 0) },
          { t: fmtPctId(b.stdGrtLm, 2), g: true }, { t: fmtPctId(b.stdGrtLy, 2), g: true, br: true },
          { t: fmtNumId(Math.round(b.apcLy2), 0) }, { t: fmtNumId(Math.round(b.apcLy1), 0) }, { t: fmtNumId(Math.round(b.apcLm), 0) }, { t: fmtNumId(Math.round(b.apcCm), 0) },
          { t: fmtPctId(b.apcGrtLm, 2), g: true }, { t: fmtPctId(b.apcGrtLy, 2), g: true, br: true },
        ];
        return [
          cell(b.branchName, { align: 'left', fontSize: 8.4, border: [B_NONE, B_BLK, bb, B_BLK] }),
          ...vals.map((v) =>
            cell(v.t, {
              align: 'right',
              fontSize: 8,
              color: v.g && isNegText(v.t) ? LA_COLORS.redNeg : COLORS.textDark,
              border: [B_NONE, v.br ? B_BLK : B_NONE, bb, B_NONE],
              margin: [1, 1.5, 1, 1.5],
            })
          ),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(botRows, 2), { x: MARGIN_X, y: 3.45, w: CONTENT_W, colW: botColW, rowH: 0.42, autoPage: false });
  }

  // ==================== SLIDE 14: KINERJA STD (VERSI HIJRIYAH) (EXACT PDF PAGE 13) ====================
  tick(14, 'Kinerja STD (Versi Hijriyah)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Kinerja STD (Versi Hijriyah)', '', assets, 14, data.year);

    const leftW = 7.45;
    const colW = scaleWidths([24, 12.2, 12.2, 12.2, 12.2, 12.2, 15], leftW);
    const rList = data.hijriRangeSummary.filter((r) => !r.isTotal);
    const rTot = data.hijriRangeSummary.find((r) => r.isTotal);
    const oList = data.hijriOutletRanges.filter((o) => !o.isTotal).slice(0, 5);
    const oTot = data.hijriOutletRanges.find((o) => o.isTotal);

    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('Keterangan', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
        cell('Range Belanja', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_NONE }),
        cell('Grand Total', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
      ],
      RANGE_BELANJA_KEYS.map((k) => cell(k, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.5, border: [B_NONE, B_NONE, B_BLK, B_NONE] })),
      [
        cell(`${shortMonEn}-${ly1YY}`, { align: 'left', bold: true, fontSize: 8.8, border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
        ...rList.map((r) => cell(fmtNumId(r.std2025, 0), { fontSize: 8.8, border: [B_NONE, B_NONE, B_SOFT, B_NONE] })),
        cell(fmtNumId(rTot?.std2025 ?? 0, 0), { bold: true, fontSize: 8.8, border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
      ],
      [
        cell(`${shortMonEn}-${shortYY}`, { align: 'left', bold: true, fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
        ...rList.map((r) => cell(fmtNumId(r.std2026, 0), { fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] })),
        cell(fmtNumId(rTot?.std2026 ?? 0, 0), { bold: true, fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
      ],
      [
        cell(`Growth VS ${data.ly1Year}`, { align: 'left', bold: true, fontSize: 8.8, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
        ...rList.map((r) => {
          const t = fmtPctId(r.grt26vs25, 0);
          return cell(t, { bold: true, fontSize: 8.8, color: isNegText(t) ? LA_COLORS.redNeg : COLORS.textDark, border: [B_NONE, B_NONE, B_BLK, B_NONE] });
        }),
        cell(fmtPctId(rTot?.grt26vs25 ?? null, 0), {
          bold: true, fontSize: 8.8, color: isNegText(fmtPctId(rTot?.grt26vs25 ?? null, 0)) ? LA_COLORS.redNeg : COLORS.textDark, border: [B_NONE, B_NONE, B_BLK, B_NONE],
        }),
      ],
    ];

    slide.addTable(unifyTableRows(topRows, 2, [-1]), { x: MARGIN_X, y: 1.2, w: leftW, colW, rowH: 0.28, autoPage: false });

    const botRows: PptxGenJS.TableRow[] = [
      [
        cell('Keterangan', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.2, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
        cell('Range Belanja', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.2, border: B_NONE }),
        cell('Grand Total', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.2, border: [B_NONE, B_NONE, B_BLK, B_NONE] }),
      ],
      RANGE_BELANJA_KEYS.map((k) => cell(k, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8, border: [B_NONE, B_NONE, B_BLK, B_NONE] })),
      [
        cell(`${shortMonEn}-${shortYY}`, { align: 'left', bold: true, fontSize: 8.2, fill: 'F5F7FA', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
        ...RANGE_BELANJA_KEYS.map((k) => cell(fmtNumId(oTot?.buckets[k] ?? 0, 0), { bold: true, fontSize: 8.2, fill: 'F5F7FA', border: [B_NONE, B_NONE, B_SOFT, B_NONE] })),
        cell(fmtNumId(oTot?.totalStd ?? 0, 0), { bold: true, fontSize: 8.2, fill: 'F5F7FA', border: [B_NONE, B_NONE, B_SOFT, B_NONE] }),
      ],
      ...oList.map((o) => [
        cell(`Outlet ${o.outlet}`, { align: 'left', fontSize: 8.2, border: B_NONE }),
        ...RANGE_BELANJA_KEYS.map((k) => cell(fmtNumId(o.buckets[k], 0), { fontSize: 8.2, border: B_NONE })),
        cell(fmtNumId(o.totalStd, 0), { fontSize: 8.2, border: B_NONE }),
      ]),
      [
        cell(`Growth VS ${data.ly1Year}`, { align: 'left', bold: true, fontSize: 8.2, border: [B_BLK_BOLD, B_NONE, B_NONE, B_BLK_BOLD] }),
        ...rList.map((r) => {
          const t = fmtPctId(r.grt26vs25, 0);
          return cell(t, { bold: true, fontSize: 8.2, color: isNegText(t) ? LA_COLORS.redNeg : COLORS.textDark, border: [B_BLK_BOLD, B_NONE, B_NONE, B_NONE] });
        }),
        cell(fmtPctId(rTot?.grt26vs25 ?? null, 0), {
          bold: true, fontSize: 8.2, color: isNegText(fmtPctId(rTot?.grt26vs25 ?? null, 0)) ? LA_COLORS.redNeg : COLORS.textDark, border: [B_BLK_BOLD, B_BLK_BOLD, B_NONE, B_NONE],
        }),
      ],
      ...oList.map((o, idx) => {
        const isLast = idx === oList.length - 1;
        const g = fmtPctId(o.grtLy, 0);
        const neg = isNegText(g);
        const bb = isLast ? B_BLK_BOLD : B_NONE;
        return [
          cell(`Outlet ${o.outlet}`, { align: 'left', fontSize: 8.2, border: [B_NONE, B_NONE, bb, B_BLK_BOLD] }),
          ...RANGE_BELANJA_KEYS.map(() => cell(g, { fontSize: 8.2, color: neg ? LA_COLORS.redNeg : COLORS.textDark, border: [B_NONE, B_NONE, bb, B_NONE] })),
          cell(g, { bold: true, fontSize: 8.2, color: neg ? LA_COLORS.redNeg : COLORS.textDark, border: [B_NONE, B_BLK_BOLD, bb, B_NONE] }),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(botRows, 2), { x: MARGIN_X, y: 2.85, w: leftW, colW, rowH: 0.25, autoPage: false });

    // Right Vertical Blue-Tint Note Card (EXACT PDF Page 13)
    addPdfNoteBox(pptx, slide, getInsight(14), {
      x: MARGIN_X + leftW + 0.3,
      y: 1.2,
      w: CONTENT_W - leftW - 0.3,
      h: 5.55,
      bordered: false,
      blueTint: true,
      fontSize: 11.2,
    });
  }

  // ==================== SLIDE 15: ACTION PLAN BAB 2 ====================
  tick(15, 'Action Plan Bab 2: STD Performance');
  addActionPlanSlide(pptx, data.actionPlans[2], insights[15], data.autoInsights[15], assets, data.year);

  // ==================== SLIDE 16: DIVIDER 3 — 3.Promo Performance ====================
  tick(16, 'Divider 3: 3.Promo Performance');
  addSectionDivider(pptx, '3', '3.Promo Performance', '', assets, data.year);

  // ==================== SLIDE 17: PROMO PERFORMANCE (EXACT PDF PAGE 15) ====================
  tick(17, 'Promo Performance');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Promo Performance', '', assets, 17, data.year);

    const gap = 0.28;
    const leftW = Number((CONTENT_W * 0.635).toFixed(3));
    const rightW = Number((CONTENT_W - leftW - gap).toFixed(3));
    const rowH = Math.min(0.32, 3.6 / Math.max(1, data.promoSummary.length + 2));

    const leftRows: PptxGenJS.TableRow[] = [
      [
        cell('Mekanisme', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_GREY }),
        cell('Cont.', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_GREY }),
        cell('SALES RP', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_GREY }),
      ],
      ['TARGET', `${lmMonEn}-${lmShortYY}`, `${shortMonEn}-${shortYY}`, 'Grt LM', 'Ach %'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.5, border: B_GREY })
      ),
      ...data.promoSummary.map((r) => {
        const isNonPromo = /NON PROMO/i.test(r.mechanism);
        const bg = r.isGrandTotal ? LA_COLORS.yellowGrandTotal : isNonPromo ? LA_COLORS.peachZebra : r.isSubtotal ? LA_COLORS.subtotalBg : COLORS.white;
        const bold = Boolean(r.isGrandTotal || isNonPromo || r.isSubtotal);
        const grtTxt = fmtPctId(r.grtLm ?? null, 1);
        return [
          cell(r.mechanism, { align: 'left', bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtPctId(r.contPct, 2), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtNumId(Math.round(r.targetNs), 0), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtNumId(Math.round(r.lmNs ?? 0), 0), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtNumId(Math.round(r.actualNs), 0), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(grtTxt, { bold, fontSize: 8.5, fill: bg, color: isNegText(grtTxt) ? LA_COLORS.redNeg : COLORS.textDark, border: B_GREY }),
          cell(fmtPctId(r.achNs, 1), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
        ];
      }),
    ];

    const rightRows: PptxGenJS.TableRow[] = [
      [cell('GP', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_GREY })],
      ['Target GP', `${shortMonEn}-${shortYY}`, 'GM %'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.5, border: B_GREY })
      ),
      ...data.promoSummary.map((r) => {
        const isNonPromo = /NON PROMO/i.test(r.mechanism);
        const bg = r.isGrandTotal ? LA_COLORS.yellowGrandTotal : isNonPromo ? LA_COLORS.peachZebra : r.isSubtotal ? LA_COLORS.subtotalBg : COLORS.white;
        const bold = Boolean(r.isGrandTotal || isNonPromo || r.isSubtotal);
        return [
          cell(fmtNumId(Math.round(r.targetGp), 0), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtNumId(Math.round(r.actualGp), 0), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
          cell(fmtPctId(r.gmPct, 1), { bold, fontSize: 8.5, fill: bg, border: B_GREY }),
        ];
      }),
    ];

    const promoGrandIdx = data.promoSummary.findIndex((r) => Boolean(r.isGrandTotal));
    const promoTotIdxs = promoGrandIdx >= 0 ? [promoGrandIdx + 2] : [];
    slide.addTable(unifyTableRows(leftRows, 2, promoTotIdxs), { x: MARGIN_X, y: 1.24, w: leftW, colW: scaleWidths([22, 10, 15, 14, 15, 12, 12], leftW), rowH, autoPage: false });
    slide.addTable(unifyTableRows(rightRows, 2, promoTotIdxs), { x: MARGIN_X + leftW + gap, y: 1.24, w: rightW, colW: scaleWidths([36, 36, 28], rightW), rowH, autoPage: false });

    const endY = Math.min(5.35, 1.24 + leftRows.length * rowH + 0.25);
    addPdfNoteBox(pptx, slide, getInsight(17), {
      x: MARGIN_X,
      y: endY,
      w: CONTENT_W,
      h: SLIDE_H - endY - 0.22,
      bordered: true,
      fontSize: 10,
    });
  }

  // ==================== SLIDE 18: BREAKDOWN PER PROMO — FOCUS & HERO (EXACT PDF PAGE 16) ====================
  tick(18, 'Breakdown Per Promo (Product Focus & Hero)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Breakdown Per Promo', '', assets, 18, data.year);

    const y1 = addSplitPromoSkuBlock(slide, 'PROMO PRODUCT FOCUS', data.productFocusRows, shortMonEn, shortYY, 1.15, 6);
    const y2 = addSplitPromoSkuBlock(slide, 'PROMO PRODUCT HERO', data.productHeroRows, shortMonEn, shortYY, y1 + 0.16, 7);

    addPdfNoteBox(pptx, slide, getInsight(18), {
      x: MARGIN_X,
      y: Math.min(5.65, y2 + 0.14),
      w: CONTENT_W,
      h: Math.max(1.2, SLIDE_H - Math.min(5.65, y2 + 0.14) - 0.18),
      bordered: true,
      fontSize: 9.2,
    });
  }

  // ==================== SLIDE 19: BREAKDOWN PER PROMO — BUNDLING & PUSH APC (EXACT PDF PAGE 17) ====================
  tick(19, 'Breakdown Per Promo (Bundling & Push APC)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Breakdown Per Promo', '', assets, 19, data.year);

    const y1 = addSplitPromoSkuBlock(slide, 'PROMO BUNDLING (BUY 2 GET 1 FREE)', data.bundlingRows, shortMonEn, shortYY, 1.15, 5);
    const y2 = addSplitPromoSkuBlock(slide, 'PROMO TEBUS MURAH / PUSH APC', data.pushApcRows, shortMonEn, shortYY, y1 + 0.16, 8);

    addPdfNoteBox(pptx, slide, getInsight(19), {
      x: MARGIN_X,
      y: Math.min(5.72, y2 + 0.14),
      w: CONTENT_W,
      h: Math.max(1.15, SLIDE_H - Math.min(5.72, y2 + 0.14) - 0.16),
      bordered: false,
      fontSize: 9.2,
    });
  }

  // ==================== SLIDE 20: ACTION PLAN BAB 3 ====================
  tick(20, 'Action Plan Bab 3: Promo Performance');
  addActionPlanSlide(pptx, data.actionPlans[3], insights[20], data.autoInsights[20], assets, data.year);

  // ==================== SLIDE 21: DIVIDER 4 — 4.Member Optimalization ====================
  tick(21, 'Divider 4: 4.Member Optimalization');
  addSectionDivider(pptx, '4', '4.Member Optimalization', '', assets, data.year);

  // ==================== SLIDE 22: KONTRIBUSI MEMBER TO STD & NS (EXACT PDF PAGE 19) ====================
  tick(22, 'Kontribusi Member to STD & NS');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Kontribusi Member to STD & NS', '', assets, 22, data.year);

    slide.addText('Cont. MBR Terhp STD & NS', {
      x: MARGIN_X,
      y: 1.14,
      w: 5.0,
      h: 0.22,
      fontFace: FONT_MAIN,
      fontSize: 9.5,
      bold: true,
      color: COLORS.black,
    });

    const mt = data.memberTables;
    const rowsAll = [...mt.contMbrRows.slice(0, 7), mt.contMbrTotalRow].filter(Boolean);
    const colW = scaleWidths([11, 5.5, 6, 5.5, 5.5, 5.5, 5.5, 5.5, 8.2, 8.2, 5.5, 7.6, 5.5, 8.5, 6.5], CONTENT_W);

    const tblRows: PptxGenJS.TableRow[] = [
      [
        cell('OUTLET', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.4, border: B_GREY }),
        cell('STD', { colspan: 7, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.6, border: B_GREY }),
        cell('NS', { colspan: 7, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.6, border: B_GREY }),
      ],
      [
        `${shortMonEn}-${shortYY}`, 'Existing\nMBR', 'Cont.%', 'New MBR', 'Cont.%', 'Non MBR', 'Cont.%',
        `${shortMonEn}-${shortYY}`, 'Existing MBR', 'Cont.%', 'New MBR', 'Cont.%', 'Non MBR', 'Cont.%',
      ].map((h) => cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.2, border: B_GREY, margin: [1, 1, 1, 1] })),
      ...rowsAll.map((r, idx) => {
        const isTot = idx === rowsAll.length - 1;
        const isPeach = !isTot && idx % 2 === 0;
        const vals = [
          fmtNumId(r.stdTotal, 0), fmtNumId(r.stdExisting, 0), fmtPctId(r.stdExistingContPct, 1),
          fmtNumId(r.stdNew, 0), fmtPctId(r.stdNewContPct, 1), fmtNumId(r.stdNonMbr, 0), fmtPctId(r.stdNonMbrContPct, 1),
          fmtNumId(Math.round(r.nsTotal), 0), fmtNumId(Math.round(r.nsExisting), 0), fmtPctId(r.nsExistingContPct, 1),
          fmtNumId(Math.round(r.nsNew), 0), fmtPctId(r.nsNewContPct, 1), fmtNumId(Math.round(r.nsNonMbr), 0), fmtPctId(r.nsNonMbrContPct, 1),
        ];
        return [
          cell(isTot ? 'Total' : r.site, {
            align: isTot ? 'center' : 'left',
            bold: true,
            fontSize: 8.2,
            fill: isTot ? 'F5F5F5' : isPeach ? LA_COLORS.peachZebra : COLORS.white,
            border: B_GREY,
          }),
          ...vals.map((v, ci) =>
            cell(v, {
              align: ci < 7 ? 'center' : 'right',
              bold: isTot,
              fontSize: ci >= 7 ? 7.2 : 7.8,
              fill: isTot ? 'F5F5F5' : isPeach && (ci === 1 || ci === 3 || ci === 5) ? LA_COLORS.peachZebra : COLORS.white,
              border: B_GREY,
              margin: [1, 1.2, 1, 1.2],
            })
          ),
        ];
      }),
    ];

    const rowH = 0.34;
    slide.addTable(unifyTableRows(tblRows, 2, rowsAll.length > 0 ? [-1] : []), { x: MARGIN_X, y: 1.4, w: CONTENT_W, colW, rowH, autoPage: false });
    const endY = Math.min(5.2, 1.4 + tblRows.length * rowH + 0.22);

    addPdfNoteBox(pptx, slide, getInsight(22), {
      x: MARGIN_X,
      y: endY,
      w: CONTENT_W,
      h: SLIDE_H - endY - 0.22,
      bordered: true,
      fontSize: 9.8,
    });
  }

  // ==================== SLIDE 23: DATA FREKUENSI BELANJA MEMBER (EXACT PDF PAGE 20) ====================
  tick(23, 'Data Frekuensi Belanja Member');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Data Frekuensi Belanja Member', '', assets, 23, data.year);

    const mt = data.memberTables;
    const mLabels = mt.threeMonthLabels.length >= 3 ? mt.threeMonthLabels : ['M-2', 'M-1', `${shortMonEn}-${shortYY}`];
    const topColW = scaleWidths([9, ...Array(15).fill(6.06)], CONTENT_W);

    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('Frekuensi\nBelanja/\nBulan', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.4, border: B_GREY }),
        cell('JUMLAH MEMBER', { colspan: 15, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.5, border: B_GREY }),
      ],
      mLabels.flatMap((ml) =>
        [ml, 'Existing\nMBR', 'Cont.%', 'New MBR', 'Cont.%'].map((sub) =>
          cell(sub, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.2, border: B_GREY, margin: [1, 1, 1, 1] })
        )
      ),
      ...(mt.frequencyCohortRows ?? []).map((r) => {
        const isTot = r.bucket === 'GRAND_TOTAL';
        const tb = isTot ? B_BLK : B_SOFT;
        const bb = isTot ? B_BLK : B_SOFT;
        return [
          cell(r.label, { align: 'center', bold: true, fontSize: 8, border: [tb, B_GREY, bb, B_BLK] }),
          ...[0, 1, 2].flatMap((mi) => {
            const m = r.months[mi] ?? { existing: 0, newMbr: 0 };
            const tot = (m.existing || 0) + (m.newMbr || 0);
            const exPct = tot > 0 ? (m.existing / tot) * 100 : 0;
            const nwPct = tot > 0 ? (m.newMbr / tot) * 100 : 0;
            return [fmtNumId(tot, 0), fmtNumId(m.existing, 0), fmtPctId(exPct, isTot ? 1 : 2), fmtNumId(m.newMbr, 0), fmtPctId(nwPct, isTot ? 1 : 2)].map((v, si) =>
              cell(v, {
                align: 'center',
                bold: isTot,
                fontSize: 7.8,
                border: [tb, si === 4 ? B_GREY : B_NONE, bb, B_NONE],
                margin: [1, 1, 1, 1],
              })
            );
          }),
        ];
      }),
    ];

    const s23TopTotIdx = (mt.frequencyCohortRows ?? []).findIndex((r) => r.bucket === 'GRAND_TOTAL');
    slide.addTable(unifyTableRows(topRows, 2, s23TopTotIdx >= 0 ? [s23TopTotIdx + 2] : []), { x: MARGIN_X, y: 1.18, w: CONTENT_W, colW: topColW, rowH: 0.24, autoPage: false });

    // Bottom Left: Repeat Rate Table
    const leftW = 6.2;
    const trendRows = [...(mt.monthlyRepeatRows ?? []).slice(0, 9), mt.monthlyRepeatAvgRow].filter(Boolean);
    const botRows: PptxGenJS.TableRow[] = [
      ['Frekuensi Belanja/\nBulan', 'Total MBR\nBelanja', 'AVG\nFrekuensi', 'MBR Repeat\n(≥2x)', 'Repeat Rate', 'Growth vs\nBulan Lalu'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.3, border: B_GREY })
      ),
      ...trendRows.map((tr, idx) => {
        const isAvg = idx === trendRows.length - 1;
        const grt = isAvg ? '' : fmtPctId(tr.growthVsPrevPct, 0);
        const neg = isNegText(grt);
        const tb = isAvg ? B_BLK : B_NONE;
        const bb = isAvg ? B_BLK : B_NONE;
        return [
          cell(isAvg ? 'RATA-RATA' : tr.monthLabel, { align: isAvg ? 'center' : 'left', bold: true, fontSize: 8, border: [tb, B_GREY, bb, B_GREY] }),
          cell(fmtNumId(tr.totalMbrBelanja, 0), { align: 'center', bold: isAvg, fontSize: 8, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(tr.avgFrekuensi, 1), { align: 'center', bold: isAvg, fontSize: 8, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(tr.mbrRepeat, 0), { align: 'center', bold: isAvg, fontSize: 8, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(tr.repeatRatePct, 0), { align: 'center', bold: isAvg, fontSize: 8, border: [tb, B_NONE, bb, B_NONE] }),
          cell(grt, {
            align: 'center', bold: true, fontSize: 8, color: neg ? LA_COLORS.redNeg : grt ? LA_COLORS.greenPos : COLORS.textDark, border: [tb, B_GREY, bb, B_NONE],
          }),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(botRows, 1, trendRows.length > 0 ? [-1] : []), {
      x: MARGIN_X,
      y: 3.65,
      w: leftW,
      colW: scaleWidths([22, 16, 15, 16, 15, 16], leftW),
      rowH: 0.28,
      autoPage: false,
    });

    // Bottom Right: Bordered Note Box + Footnote
    const rightX = MARGIN_X + leftW + 0.35;
    const rightW = CONTENT_W - leftW - 0.35;
    addPdfNoteBox(pptx, slide, getInsight(23), {
      x: rightX,
      y: 3.65,
      w: rightW,
      h: 2.8,
      bordered: true,
      fontSize: 10.5,
    });

    slide.addText('*Repeat Rate : Persentase MBR Repeat dibandingkan Total MBR', {
      x: rightX,
      y: 6.72,
      w: rightW,
      h: 0.25,
      fontFace: FONT_MAIN,
      fontSize: 8.5,
      italic: true,
      color: COLORS.textDark,
    });
  }

  // ==================== SLIDE 24: TARGET PENINGKATAN FREKUENSI MEMBER (EXACT PDF PAGE 21) ====================
  tick(24, 'Target Peningkatan Frekuensi Member');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Target Peningkatan Frekuensi Member', '', assets, 24, data.year);

    const mt = data.memberTables;
    const colW = scaleWidths([16, 12, 10, 14, 12, 10, 14, 12], CONTENT_W);
    const tblRows: PptxGenJS.TableRow[] = [
      [
        cell('Frekuensi\nBelanja/\nBulan', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.5, border: B_GREY }),
        cell(mt.prevMonthShortLabel || `${lmMonEn}-${lmShortYY}`, { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10, border: B_GREY }),
        cell(mt.currMonthShortLabel || `${shortMonEn}-${shortYY}`, { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10, border: B_GREY }),
        cell('Growth', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 10, border: B_GREY }),
      ],
      ['Total MBR Belanja', 'Cont.%', 'APC', 'Total MBR Belanja', 'Cont.%', 'APC'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: B_GREY })
      ),
      ...(mt.frequencyMomRows ?? []).map((r) => {
        const isTot = r.bucket === 'GRAND_TOTAL';
        const apcGrt = r.prevApc > 0 ? ((r.currApc - r.prevApc) / r.prevApc) * 100 : 0;
        const tb = isTot ? B_BLK : B_GREY;
        const bb = isTot ? B_BLK : B_GREY;
        return [
          cell(r.label, { align: 'center', bold: true, fontSize: 9.8, border: [tb, B_GREY, bb, B_GREY] }),
          cell(fmtNumId(r.prevCount, 0), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_SOFT, bb, B_NONE] }),
          cell(fmtPctId(r.prevContPct, 1), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_SOFT, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.prevApc), 0), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_GREY, bb, B_NONE] }),
          cell(fmtNumId(r.currCount, 0), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_SOFT, bb, B_NONE] }),
          cell(fmtPctId(r.currContPct, 1), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_SOFT, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.currApc), 0), { align: 'center', bold: isTot, fontSize: 9.8, border: [tb, B_GREY, bb, B_NONE] }),
          cell(fmtPctId(apcGrt, 0), {
            align: 'center', bold: true, fontSize: 9.8, color: apcGrt < 0 ? LA_COLORS.redNeg : COLORS.textDark, border: [tb, B_GREY, bb, B_NONE],
          }),
        ];
      }),
    ];

    const s24TotIdx = (mt.frequencyMomRows ?? []).findIndex((r) => r.bucket === 'GRAND_TOTAL');
    slide.addTable(unifyTableRows(tblRows, 2, s24TotIdx >= 0 ? [s24TotIdx + 2] : []), { x: MARGIN_X, y: 1.24, w: CONTENT_W, colW, rowH: 0.38, autoPage: false });

    addPdfNoteBox(pptx, slide, getInsight(24), {
      x: MARGIN_X,
      y: 4.95,
      w: CONTENT_W,
      h: 2.25,
      bordered: true,
      fontSize: 10.5,
    });
  }

  // ==================== SLIDE 25: ACTION PLAN BAB 4 (EXACT PDF PAGE 22) ====================
  tick(25, 'Action Plan Bab 4: Member Performance');
  addActionPlanSlide(pptx, data.actionPlans[4], insights[25], data.autoInsights[25], assets, data.year);

  // ==================== SLIDE 26: DIVIDER 5 — 5.Marketplace ====================
  tick(26, 'Divider 5: 5.Marketplace');
  addSectionDivider(pptx, '5', '5.Marketplace', '', assets, data.year);

  // ==================== SLIDE 27: PERFORMANCE SUMMARY MARKETPLACE (100% REPORT MARKETPLACE) ====================
  tick(27, 'Marketplace: Performance Summary');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Performance Summary — Marketplace', '', assets, 27, data.year);

    const ov = data.mpOverview[0];
    const fmtOrDashJt = (n?: number) => (n && Math.abs(n) > 0.01 ? fmtJtId(n, 2) : '-');
    const fmtOrDashPct = (n?: number) => (n && Math.abs(n) > 0.01 ? fmtPctId(n, 2) : '-');
    const topColW = scaleWidths([13, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7, 8.7], CONTENT_W);
    const mpMetricRows = [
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
        peach: [2, 4, 7],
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
        peach: [],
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
        peach: [],
        boldAll: true,
      },
    ];

    const topRows: PptxGenJS.TableRow[] = [
      [
        cell('DESC', { rowspan: 2, fill: LA_COLORS.greyDescCol, color: COLORS.white, bold: true, align: 'center', fontSize: 9.8, border: B_BLK }),
        cell('MTD', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.8, border: B_BLK }),
        cell('YTD', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.8, border: B_BLK }),
      ],
      [`${shortMonEn}-${ly2YY}`, `${shortMonEn}-${ly1YY}`, `${shortMonEn}-${shortYY}`, 'Target', '%ACH', String(data.ly2Year), String(data.ly1Year), String(data.year), 'Target', '%ACH'].map((h, i) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: [B_NONE, i === 4 || i === 9 ? B_BLK : B_NONE, B_BLK, B_NONE] })
      ),
      ...mpMetricRows.map((mr, rIdx) => {
        const bb = rIdx === 2 ? B_BLK : B_NONE;
        return [
          cell(mr.lbl, { align: 'center', bold: true, fontSize: 9.6, border: [B_NONE, B_BLK, bb, B_BLK] }),
          ...mr.vals.map((v, i) =>
            cell(v, {
              align: 'center',
              bold: mr.boldAll || i === 4 || i === 9,
              fontSize: 9.4,
              fill: mr.peach.includes(i) ? LA_COLORS.peachHighlight : COLORS.white,
              border: [B_NONE, i === 4 || i === 9 ? B_BLK : B_NONE, bb, B_NONE],
            })
          ),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(topRows, 2), { x: MARGIN_X, y: 1.2, w: CONTENT_W, colW: topColW, rowH: 0.33, autoPage: false });

    const botColW = scaleWidths([14, 9, 9, 9, 10, 10.5, 10.5, 11, 8.5, 8.5], CONTENT_W);
    const botRows: PptxGenJS.TableRow[] = [
      [
        cell('CHANNEL', { rowspan: 2, fill: LA_COLORS.greyDescCol, color: COLORS.white, bold: true, align: 'center', fontSize: 9.2, border: B_BLK }),
        cell(`PERFORMA KUARTALAN (${data.year})`, { colspan: 4, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: B_BLK }),
        cell(`YTD ${data.year} & NET SETTLEMENT`, { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: B_BLK }),
      ],
      ['Q1 (Jt)', 'Q2 (Jt)', 'Q3 (Jt)', `${shortMonEn}-${shortYY} (Jt)`, 'YTD NS (Jt)', 'Biaya MP (Jt)', 'Settlement (Jt)', 'Fee %', 'Cont.%'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.6, border: B_BLK })
      ),
      ...data.mpChannelQuarters.map((r) => {
        const tb = r.isTotal ? B_BLK : B_NONE;
        const bb = r.isTotal ? B_BLK : B_NONE;
        const bg = r.isTotal ? LA_COLORS.creamHeader : COLORS.white;
        return [
          cell(r.channel, { align: 'left', bold: true, fontSize: 9.2, fill: bg, border: [tb, B_BLK, bb, B_BLK] }),
          cell(fmtJtId(r.q1Ns, 2), { bold: Boolean(r.isTotal), fontSize: 9, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtJtId(r.q2Ns, 2), { bold: Boolean(r.isTotal), fontSize: 9, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtJtId(r.q3Ns, 2), { bold: Boolean(r.isTotal), fontSize: 9, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtJtId(r.cmNs, 2), { bold: true, fontSize: 9, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
          cell(fmtJtId(r.ytdNs, 2), { bold: true, fontSize: 9, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtJtId(r.ytdTotalFees, 2), { bold: Boolean(r.isTotal), fontSize: 9, fill: bg, color: LA_COLORS.redNeg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtJtId(r.ytdNetSettlement, 2), { bold: true, fontSize: 9, fill: bg, color: LA_COLORS.greenPos, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.feeRatioPct, 1), { align: 'center', bold: Boolean(r.isTotal), fontSize: 9, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.contPct, 1), { align: 'center', bold: true, fontSize: 9, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    const mpChTotIdx = data.mpChannelQuarters.findIndex((r) => Boolean(r.isTotal));
    slide.addTable(unifyTableRows(botRows, 2, mpChTotIdx >= 0 ? [mpChTotIdx + 2] : []), { x: MARGIN_X, y: 3.12, w: CONTENT_W, colW: botColW, rowH: 0.34, autoPage: false });

    addPdfNoteBox(pptx, slide, getInsight(27), {
      x: MARGIN_X,
      y: 5.42,
      w: CONTENT_W,
      h: 1.82,
      bordered: true,
      fontSize: 9.8,
    });
  }

  // ==================== SLIDE 28: MARKETING TOOLS & FEES BREAKDOWN (LIVE REPORT MARKETPLACE) ====================
  tick(28, 'Marketplace: Marketing Tools & Fees');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Marketing Tools & Fees Performance', '', assets, 28, data.year);

    const ts = data.mpToolsSummary;
    const totalCm = Math.max(1, ts.totalCmSales);

    // Left: Editable native PowerPoint Pie Chart
    slide.addText(`KONTRIBUSI TOOLS & KANAL ${shortMonEn.toUpperCase()}-${shortYY}`, {
      x: MARGIN_X,
      y: 1.18,
      w: 5.1,
      h: 0.26,
      fontFace: FONT_MAIN,
      fontSize: 10,
      bold: true,
      color: COLORS.black,
      align: 'center',
    });

    slide.addChart(
      pptx.ChartType.pie,
      [
        {
          name: 'Marketing Tools',
          labels: ['Shopee Organik', 'Iklan Shopee', 'Live & Video Shopee', 'Tokopedia', 'TikTok Shop'],
          values: [
            Math.round(ts.shopeeOrganic) || (ts.totalCmSales === 0 ? 1 : 0),
            Math.round(ts.shopeeAds) || 0,
            Math.round(ts.shopeeLive + ts.shopeeVideoAff) || 0,
            Math.round(ts.tokopediaTotal) || 0,
            Math.round(ts.tiktokTotal) || 0,
          ],
        },
      ],
      {
        x: MARGIN_X + 0.05,
        y: 1.48,
        w: 5.0,
        h: 3.72,
        chartColors: ['ED7D31', 'FFC000', '70AD47', '2E7D32', '0EA5E9'],
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 8.2,
        showPercent: true,
        dataLabelFontSize: 8.2,
        dataLabelColor: COLORS.white,
      }
    );

    // Right Top: Real Tools Table
    const rightX = MARGIN_X + 5.3;
    const rightW = CONTENT_W - 5.3;
    const toolRows = [
      { name: 'Sales Total Marketplace', val: ts.totalCmSales, cont: ts.totalCmSales > 0 ? 100 : 0, bg: COLORS.white, bold: true },
      { name: 'Shopee Total', val: ts.shopeeTotal, cont: (ts.shopeeTotal / totalCm) * 100, bg: LA_COLORS.yellowShopeeRow, bold: true },
      { name: '  • Shopee Organik / Produk', val: ts.shopeeOrganic, cont: (ts.shopeeOrganic / totalCm) * 100, bg: COLORS.white, bold: false },
      { name: '  • Iklan Shopee', val: ts.shopeeAds, cont: (ts.shopeeAds / totalCm) * 100, bg: COLORS.white, bold: false },
      { name: '  • Live & Video/Aff Shopee', val: ts.shopeeLive + ts.shopeeVideoAff, cont: ((ts.shopeeLive + ts.shopeeVideoAff) / totalCm) * 100, bg: COLORS.white, bold: false },
      { name: 'Tokopedia Total', val: ts.tokopediaTotal, cont: (ts.tokopediaTotal / totalCm) * 100, bg: LA_COLORS.greenTokpedRow, bold: true },
      { name: 'TikTok Shop Total', val: ts.tiktokTotal, cont: (ts.tiktokTotal / totalCm) * 100, bg: 'E0F2FE', bold: true },
    ];

    const tblRows: PptxGenJS.TableRow[] = [
      [
        cell('TOOLS / KANAL', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: B_BLK }),
        cell(`${shortMonEn}-${shortYY}`, { colspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9.2, border: B_BLK }),
      ],
      [
        cell('Value (Rp)', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_BLK }),
        cell('Cont.%', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.8, border: B_BLK }),
      ],
      ...toolRows.map((tr, idx) => {
        const bb = idx === toolRows.length - 1 ? B_BLK : B_NONE;
        return [
          cell(tr.name, { align: 'left', bold: tr.bold, fontSize: 9, fill: tr.bg, border: [B_NONE, B_GREY, bb, B_BLK] }),
          cell(fmtNumId(Math.round(tr.val), 0), { bold: tr.bold, fontSize: 9, fill: tr.bg, border: [B_NONE, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(tr.cont, 2), { bold: tr.bold, fontSize: 9, fill: tr.bg, border: [B_NONE, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    slide.addTable(unifyTableRows(tblRows, 2, [2]), {
      x: rightX,
      y: 1.46,
      w: rightW,
      colW: scaleWidths([44, 34, 22], rightW),
      rowH: 0.31,
      autoPage: false,
    });

    // Right Bottom: Fees & Net Settlement Strip
    const feeRows: PptxGenJS.TableRow[] = [
      [
        cell('Admin/Komisi', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8, border: B_BLK }),
        cell('Layanan/Ongkir', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8, border: B_BLK }),
        cell('Promo/Iklan', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8, border: B_BLK }),
        cell('Total Biaya', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8, border: B_BLK }),
        cell('Net Settlement', { fill: 'DCFCE7', bold: true, align: 'center', fontSize: 8, border: B_BLK }),
      ],
      [
        cell(fmtJtId(ts.adminFee, 2), { align: 'center', fontSize: 8.5, border: B_BLK }),
        cell(fmtJtId(ts.shippingFee, 2), { align: 'center', fontSize: 8.5, border: B_BLK }),
        cell(fmtJtId(ts.promoFee + ts.adsFee, 2), { align: 'center', fontSize: 8.5, border: B_BLK }),
        cell(`${fmtJtId(ts.totalFees, 2)} (${fmtPctId(ts.feeRatioPct, 1)})`, { align: 'center', bold: true, fontSize: 8.3, color: LA_COLORS.redNeg, border: B_BLK }),
        cell(fmtJtId(ts.netSettlement, 2), { align: 'center', bold: true, fontSize: 8.8, color: LA_COLORS.greenPos, fill: 'F0FDF4', border: B_BLK }),
      ],
    ];
    slide.addTable(unifyTableRows(feeRows, 1), {
      x: rightX,
      y: 4.46,
      w: rightW,
      colW: scaleWidths([18, 18, 18, 24, 22], rightW),
      rowH: 0.34,
      autoPage: false,
    });

    addPdfNoteBox(pptx, slide, getInsight(28), {
      x: MARGIN_X,
      y: 5.4,
      w: CONTENT_W,
      h: 1.85,
      bordered: true,
      fontSize: 9.8,
    });
  }

  // ==================== SLIDE 29: SHOPEE ADS (EXACT PDF PAGE 26 — SIDE-BY-SIDE SPLIT) ====================
  tick(29, 'Marketing Tools Performance (Iklan)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Marketing Tools Performance (Iklan)', '', assets, 29, data.year);

    slide.addText('PERFORMA IKLAN BY MO. (SHOPEE)', {
      x: MARGIN_X,
      y: 1.14,
      w: 5.0,
      h: 0.22,
      fontFace: FONT_MAIN,
      fontSize: 9,
      bold: true,
      color: COLORS.black,
    });

    const adsRows = data.shopeeAdsRows.slice(0, 14);
    const gap = 0.26;
    const leftW = Number((CONTENT_W * 0.535).toFixed(3));
    const rightW = Number((CONTENT_W - leftW - gap).toFixed(3));
    const rowH = Math.min(0.26, 3.7 / Math.max(1, adsRows.length + 1));

    const lRows: PptxGenJS.TableRow[] = [
      ['Bulan', 'Jumlah\nDilihat', 'Jumlah Klik', 'Konversi\nKlik', 'Jumlah\nOrder', 'Konversi\nOrder'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.8, border: B_GREY })
      ),
      ...adsRows.map((r, idx) => {
        const bg = r.isGrandTotal ? LA_COLORS.steelBlueHeader : r.isSubtotal ? LA_COLORS.creamHeader : COLORS.white;
        const bold = Boolean(r.isGrandTotal || r.isSubtotal);
        const tb = bold ? B_GREY : B_NONE;
        const bb = idx === adsRows.length - 1 ? B_BLK : B_NONE;
        return [
          cell(r.label, { align: 'left', bold: true, fontSize: 7.8, fill: bg, border: [tb, B_GREY, bb, B_BLK] }),
          cell(fmtNumId(r.views, 0), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(r.clicks, 0), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.ctrPct, 2), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(r.orders, 0), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.convOrderPct, 2), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    const rRows: PptxGenJS.TableRow[] = [
      ['Sales RP\n(iklan)', 'Sales Total', 'Cont.%', 'Biaya Iklan', 'CR%'].map((h) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.8, border: B_GREY })
      ),
      ...adsRows.map((r, idx) => {
        const bg = r.isGrandTotal ? LA_COLORS.steelBlueHeader : r.isSubtotal ? LA_COLORS.creamHeader : COLORS.white;
        const bold = Boolean(r.isGrandTotal || r.isSubtotal);
        const tb = bold ? B_GREY : B_NONE;
        const bb = idx === adsRows.length - 1 ? B_BLK : B_NONE;
        return [
          cell(fmtNumId(Math.round(r.adsSales), 0), { bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_BLK] }),
          cell(fmtNumId(Math.round(r.totalSales), 0), { bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.contPct, 2), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.adsCost), 0), { bold, fontSize: 7.8, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.crPct, 2), { align: 'center', bold, fontSize: 7.8, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    const adsTotIdx = adsRows.findIndex((r) => Boolean(r.isGrandTotal));
    const adsTotIdxs = adsTotIdx >= 0 ? [adsTotIdx + 1] : [];
    slide.addTable(unifyTableRows(lRows, 1, adsTotIdxs), { x: MARGIN_X, y: 1.4, w: leftW, colW: scaleWidths([22, 16, 16, 15, 15, 16], leftW), rowH, autoPage: false });
    slide.addTable(unifyTableRows(rRows, 1, adsTotIdxs), { x: MARGIN_X + leftW + gap, y: 1.4, w: rightW, colW: scaleWidths([24, 24, 15, 22, 15], rightW), rowH, autoPage: false });

    const endY = Math.min(5.38, 1.4 + lRows.length * rowH + 0.18);
    addPdfNoteBox(pptx, slide, getInsight(29), {
      x: MARGIN_X,
      y: endY,
      w: CONTENT_W,
      h: SLIDE_H - endY - 0.18,
      bordered: true,
      fontSize: 9.6,
    });
  }

  // ==================== SLIDE 30: MARKETING TOOLS LIVE, VIDEO & AFFILIATE (LIVE REPORT MARKETPLACE) ====================
  tick(30, 'Marketing Tools Performance (Live, Video & Affiliate)');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Marketing Tools Performance (Live & Video)', '', assets, 30, data.year);

    slide.addText(`PERFORMA LIVE Q2–Q3 VS ${shortMonEn.toUpperCase()}-${shortYY} (DATA AKTUAL REPORT MARKETPLACE)`, {
      x: MARGIN_X,
      y: 1.18,
      w: 9.0,
      h: 0.24,
      fontFace: FONT_MAIN,
      fontSize: 9.2,
      bold: true,
      color: COLORS.black,
    });

    const colW = scaleWidths([10.5, 9, 8.5, 6.2, 9, 8.5, 6.2, 9, 9, 6.6, 9, 8.5], CONTENT_W);
    const tblRows: PptxGenJS.TableRow[] = [
      [
        cell('KANAL', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 8.6, border: B_BLK }),
        cell('Q2', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9, border: B_BLK }),
        cell('Q3', { colspan: 3, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9, border: B_BLK }),
        cell(`LIVE, VIDEO & AFFILIATE (${shortMonEn}-${shortYY})`, { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 9, border: B_BLK }),
      ],
      ['Sales Q2', 'Live Q2', 'Cont%', 'Sales Q3', 'Live Q3', 'Cont%', `Live ${shortMonEn}`, `Sales ${shortMonEn}`, 'Cont%', 'Video & Aff', 'Tgt 40%'].map((h, i) =>
        cell(h, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.8, border: [B_NONE, i === 2 || i === 5 || i === 10 ? B_BLK : B_NONE, B_BLK, B_NONE] })
      ),
      ...data.mpLiveRows.map((r) => {
        const isTot = Boolean(r.isTotal);
        const q2C = r.q2Sales > 0 ? (r.q2Live / r.q2Sales) * 100 : 0;
        const q3C = r.q3Sales > 0 ? (r.q3Live / r.q3Sales) * 100 : 0;
        const cmC = r.cmSales > 0 ? (r.cmLive / r.cmSales) * 100 : 0;
        const tb = isTot ? B_BLK : B_NONE;
        const bb = isTot ? B_BLK : B_NONE;
        const bg = isTot ? LA_COLORS.creamHeader : COLORS.white;
        return [
          cell(r.channel, { align: 'center', bold: true, fontSize: 8.6, fill: bg, border: [tb, B_BLK, bb, B_BLK] }),
          cell(fmtNumId(Math.round(r.q2Sales), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.q2Live), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(q2C, 1), { align: 'center', bold: true, fontSize: 8.2, fill: isTot ? bg : LA_COLORS.creamHeader, border: [tb, B_BLK, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.q3Sales), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.q3Live), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(q3C, 1), { align: 'center', bold: true, fontSize: 8.2, fill: isTot ? bg : LA_COLORS.creamHeader, border: [tb, B_BLK, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.cmLive), 0), { bold: true, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.cmSales), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(cmC, 1), { align: 'center', bold: true, fontSize: 8.2, fill: isTot ? bg : LA_COLORS.creamHeader, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtNumId(Math.round(r.cmVideo + r.cmAffiliate), 0), { bold: isTot, fontSize: 8.2, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
          cell(fmtPctId(r.target40AchPct, 1), { align: 'center', bold: true, fontSize: 8.2, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
        ];
      }),
    ];

    const liveTotIdx = data.mpLiveRows.findIndex((r) => Boolean(r.isTotal));
    slide.addTable(unifyTableRows(tblRows, 2, liveTotIdx >= 0 ? [liveTotIdx + 2] : []), { x: MARGIN_X, y: 1.48, w: CONTENT_W, colW, rowH: 0.4, autoPage: false });

    addPdfNoteBox(pptx, slide, getInsight(30), {
      x: MARGIN_X,
      y: 4.35,
      w: CONTENT_W,
      h: 2.65,
      bordered: true,
      fontSize: 10.4,
    });
  }

  // ==================== SLIDE 31: ACTION PLAN BAB 5 ====================
  tick(31, 'Action Plan Bab 5: Marketplace');
  addActionPlanSlide(pptx, data.actionPlans[5], insights[31], data.autoInsights[31], assets, data.year);

  // ==================== SLIDE 32: DIVIDER 6 — 6.Digital Marketing ====================
  tick(32, 'Divider 6: 6.Digital Marketing');
  addSectionDivider(pptx, '6', '6.Digital Marketing', '', assets, data.year);

  // ==================== SLIDE 33: DIGITAL MARKETING — INSTAGRAM TREND ====================
  tick(33, `Digital Marketing: Instagram Trend ${shortMonEn}-${shortYY}`);
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, `Digital Marketing: Instagram Trend ${shortMonEn}-${shortYY}`, '', assets, 33, data.year);

    slide.addText('INSTAGRAM STATISTIC VS LM', {
      x: MARGIN_X,
      y: 1.12,
      w: 5.0,
      h: 0.22,
      fontFace: FONT_MAIN,
      fontSize: 9,
      bold: true,
      color: COLORS.black,
    });

    // Bordered Chart + Integrated Data Table Card
    const cardY = 1.38;
    const cardH = 3.92;
    slide.addShape(pptx.ShapeType.rect, {
      x: MARGIN_X,
      y: cardY,
      w: CONTENT_W,
      h: cardH,
      fill: { color: COLORS.white },
      line: { color: COLORS.black, width: 0.9 },
    });
    slide.addText('Lawang Agung Instagram Indicator', {
      x: MARGIN_X + 0.2,
      y: cardY + 0.06,
      w: CONTENT_W - 0.4,
      h: 0.28,
      fontFace: FONT_MAIN,
      fontSize: 13,
      bold: true,
      color: '4B5563',
      align: 'center',
    });

    if (data.marketingInput.instagramChartImageDataUrl) {
      slide.addImage({
        data: data.marketingInput.instagramChartImageDataUrl,
        x: MARGIN_X + 0.2,
        y: cardY + 0.38,
        w: CONTENT_W - 0.4,
        h: cardH - 0.48,
        sizing: { type: 'contain', w: CONTENT_W - 0.4, h: cardH - 0.48 },
      });
    } else {
      const igRows = data.marketingInput.instagramMonthly.slice(0, Math.max(9, data.month));
      const labels = igRows.map((r) => r.monthLabel);

      // Native Editable Chart (Followers bar + Reach & Account Engaged lines)
      slide.addChart(
        pptx.ChartType.bar,
        [
          { name: 'Followers', labels, values: igRows.map((r) => r.followers || 0) },
          { name: 'Reach', labels, values: igRows.map((r) => r.reach || 0) },
          { name: 'Account Engaged', labels, values: igRows.map((r) => r.engaged || 0) },
        ],
        {
          x: MARGIN_X + 1.55,
          y: cardY + 0.34,
          w: CONTENT_W - 1.75,
          h: 2.38,
          barDir: 'col',
          barGrouping: 'clustered',
          chartColors: ['4472C4', 'D93025', 'FFC000'],
          showLegend: false,
          valGridLine: { color: 'E5E7EB', size: 0.5 },
          catAxisLabelFontFace: FONT_MAIN,
          catAxisLabelFontSize: 8,
          valAxisLabelFontFace: FONT_MAIN,
          valAxisLabelFontSize: 7.5,
        }
      );

      // Integrated Data Table directly under chart
      const tblW = CONTENT_W - 0.3;
      const mCount = Math.max(1, igRows.length);
      const colW = scaleWidths([15, ...Array(mCount).fill(85 / mCount)], tblW);
      const igTableRows: PptxGenJS.TableRow[] = [
        [
          cell('', { fill: COLORS.white, border: B_SOFT, fontSize: 7.8 }),
          ...igRows.map((r) => cell(r.monthLabel, { align: 'center', bold: true, fontSize: 7.8, color: '4B5563', border: B_SOFT })),
        ],
        [
          cell('■  Followers', { align: 'left', bold: true, fontSize: 7.8, color: '4472C4', border: B_SOFT }),
          ...igRows.map((r) => cell(fmtNumId(r.followers, 0), { align: 'center', fontSize: 7.8, border: B_SOFT })),
        ],
        [
          cell('—  Reach', { align: 'left', bold: true, fontSize: 7.8, color: 'D93025', border: B_SOFT }),
          ...igRows.map((r) => cell(fmtNumId(r.reach, 0), { align: 'center', fontSize: 7.8, border: B_SOFT })),
        ],
        [
          cell('—  Account Engaged', { align: 'left', bold: true, fontSize: 7.8, color: 'B45309', border: B_SOFT }),
          ...igRows.map((r) => cell(fmtNumId(r.engaged, 0), { align: 'center', fontSize: 7.8, border: B_SOFT })),
        ],
      ];

      slide.addTable(unifyTableRows(igTableRows, 1), {
        x: MARGIN_X + 0.15,
        y: cardY + 2.78,
        w: tblW,
        colW,
        rowH: 0.25,
        autoPage: false,
      });
    }

    addPdfNoteBox(pptx, slide, getInsight(33), {
      x: MARGIN_X,
      y: 5.45,
      w: CONTENT_W,
      h: 1.82,
      bordered: true,
      fontSize: 10,
    });
  }

  // ==================== SLIDE 34: EVALUASI & STRATEGI KONTEN DIGITAL MARKETING ====================
  tick(34, 'Evaluasi & Strategi Konten Digital Marketing');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, 'Evaluasi & Strategi Konten Digital Marketing', '', assets, 34, data.year, 9.2);

    const strategyRuns: PptxGenJS.TextProps[] = [
      { text: 'KONDISI SEBELUMNYA', options: { fontFace: FONT_MAIN, fontSize: 12.5, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Aktivitas konten Digital Marketing sebelumnya lebih banyak berfokus pada:', options: { fontFace: FONT_MAIN, fontSize: 11.5, color: COLORS.textDark, breakLine: true } },
      { text: '•  Konten promosi dalam format foto.', options: { fontFace: FONT_MAIN, fontSize: 11.5, color: COLORS.textDark, breakLine: true } },
      { text: '•  Konten informasi/fakta dalam format foto.', options: { fontFace: FONT_MAIN, fontSize: 11.5, color: COLORS.textDark, breakLine: true } },
      { text: '•  Fokus pada konsistensi posting dan pertumbuhan followers.', options: { fontFace: FONT_MAIN, fontSize: 11.5, color: COLORS.textDark, breakLine: true } },
      { text: ' ', options: { fontSize: 7, breakLine: true } },
      { text: `STRATEGI KONTEN ${nextMonthName.toUpperCase()}`, options: { fontFace: FONT_MAIN, fontSize: 12.5, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'DARI "INFORMASI" → "EXPERIENCE & STORYTELLING"', options: { fontFace: FONT_MAIN, fontSize: 12, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Konten video akan lebih banyak menampilkan:', options: { fontFace: FONT_MAIN, fontSize: 11.2, color: COLORS.textDark, breakLine: true } },
      { text: 'PRODUCT', options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Mengenalkan produk secara lebih detail, karakteristik, manfaat, dan pilihan produk.', options: { fontFace: FONT_MAIN, fontSize: 10.8, color: COLORS.textDark, breakLine: true } },
      { text: 'QUALITY', options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Menunjukkan kualitas produk secara nyata sehingga audience lebih memahami value produk yang ditawarkan.', options: { fontFace: FONT_MAIN, fontSize: 10.8, color: COLORS.textDark, breakLine: true } },
      { text: 'PRICE', options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Mengkomunikasikan harga dan value secara lebih menarik dan mudah dipahami.', options: { fontFace: FONT_MAIN, fontSize: 10.8, color: COLORS.textDark, breakLine: true } },
      { text: 'STORE', options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Menampilkan kondisi toko, suasana, kelengkapan produk, pelayanan, serta pengalaman customer saat berbelanja.', options: { fontFace: FONT_MAIN, fontSize: 10.8, color: COLORS.textDark, breakLine: true } },
      { text: 'STORY', options: { fontFace: FONT_MAIN, fontSize: 11, bold: true, color: COLORS.black, breakLine: true } },
      { text: 'Mengemas informasi produk dan toko melalui storytelling yang lebih natural dan menarik untuk ditonton.', options: { fontFace: FONT_MAIN, fontSize: 10.8, color: COLORS.textDark } },
    ];

    slide.addText(strategyRuns, {
      x: MARGIN_X + 0.05,
      y: 1.24,
      w: 8.15,
      h: 5.95,
      align: 'left',
      valign: 'top',
      lineSpacingMultiple: 1.15,
      fit: 'shrink',
    });

    // Right 3x3 Instagram Feed Grid Preview
    const rightX = 8.75;
    const rightW = SLIDE_W - rightX - MARGIN_X;
    const rightY = 1.24;
    const rightH = 5.85;

    if (data.marketingInput.instagramFeedImageDataUrl) {
      slide.addImage({
        data: data.marketingInput.instagramFeedImageDataUrl,
        x: rightX,
        y: rightY,
        w: rightW,
        h: rightH,
        sizing: { type: 'contain', w: rightW, h: rightH },
      });
    } else {
      slide.addShape(pptx.ShapeType.rect, {
        x: rightX,
        y: rightY,
        w: rightW,
        h: rightH,
        fill: { color: COLORS.white },
        line: { color: LA_COLORS.borderSoft, width: 1 },
      });
      slide.addText(
        `Grid Feed Instagram 3×3\n${assets.instagramHandle || '@lawangagung.pusatkurma'}\n\n(Upload screenshot grid feed di tab "Input Marketing")`,
        {
          x: rightX + 0.2,
          y: rightY + 0.5,
          w: rightW - 0.4,
          h: rightH - 1.0,
          fontFace: FONT_MAIN,
          fontSize: 11,
          color: COLORS.textMuted,
          align: 'center',
          valign: 'middle',
        }
      );
    }
  }

  // ==================== SLIDE 35: DIGITAL MARKETING — GOOGLE BUSINESS PROFILE (GMB & SEARCH) ====================
  tick(35, 'Digital Marketing: Google Business Profile');
  {
    const slide = pptx.addSlide();
    addMasterHeader(pptx, slide, `Digital Marketing: Google (GMB) ${shortMonEn}-${shortYY}`, '', assets, 35, data.year, 8.9);

    const gm = data.googleDigitalMarketing;
    const p = gm.periods;

    // Top 5 Executive KPI Cards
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

    const cardGap = 0.14;
    const cardW = (CONTENT_W - cardGap * 4) / 5;
    kpiCards.forEach((kc, idx) => {
      const cx = MARGIN_X + idx * (cardW + cardGap);
      const cy = 1.18;
      const ch = 0.96;
      slide.addShape(pptx.ShapeType.rect, {
        x: cx,
        y: cy,
        w: cardW,
        h: ch,
        fill: { color: kc.highlight ? 'FFF8E1' : COLORS.white },
        line: { color: kc.highlight ? LA_COLORS.gold : LA_COLORS.borderSoft, width: kc.highlight ? 1.4 : 0.8 },
      });
      slide.addText(kc.title, {
        x: cx + 0.08,
        y: cy + 0.06,
        w: cardW - 0.16,
        h: 0.2,
        fontFace: FONT_MAIN,
        fontSize: 7.5,
        bold: true,
        color: kc.highlight ? '92400E' : COLORS.textMuted,
      });
      slide.addText(kc.val, {
        x: cx + 0.08,
        y: cy + 0.28,
        w: cardW - 0.16,
        h: 0.36,
        fontFace: FONT_MAIN,
        fontSize: 16.5,
        bold: true,
        color: COLORS.black,
      });
      const momTxt = `MoM ${formatCrmGrowthPct(kc.mom, 1)}  ·  LY ${formatCrmGrowthPct(kc.ly, 1)}`;
      slide.addText(momTxt, {
        x: cx + 0.08,
        y: cy + 0.68,
        w: cardW - 0.16,
        h: 0.22,
        fontFace: FONT_MAIN,
        fontSize: 7.4,
        bold: true,
        color: kc.mom !== null && kc.mom < 0 ? LA_COLORS.redNeg : LA_COLORS.greenPos,
      });
    });

    // Middle Left (60%): Per-Outlet 3-Month & LY Table
    const leftW = Number((CONTENT_W * 0.61).toFixed(3));
    const rightX = MARGIN_X + leftW + 0.22;
    const rightW = Number((CONTENT_W - leftW - 0.22).toFixed(3));
    const midY = 2.28;

    slide.addText(`PERFORMA GOOGLE BUSINESS PROFILE PER TOKO (${p.lyLabel} · ${p.m2Label} → ${p.m1Label} → ${p.currLabel})`, {
      x: MARGIN_X,
      y: midY,
      w: leftW,
      h: 0.22,
      fontFace: FONT_MAIN,
      fontSize: 8.2,
      bold: true,
      color: COLORS.black,
    });

    const outletRows = gm.outlets.slice(0, 8);
    const gColW = scaleWidths([18, 10, 10, 10, 11, 8.5, 8.5, 9, 7.5, 7.5], leftW);
    const gTblRows: PptxGenJS.TableRow[] = [
      [
        cell('TOKO', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'left', fontSize: 7.8, border: B_BLK }),
        cell('TOTAL VIEWS GMB', { colspan: 5, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.8, border: B_BLK }),
        cell('PERMINTAAN RUTE', { colspan: 3, fill: 'FFE699', bold: true, align: 'center', fontSize: 7.8, border: B_BLK }),
        cell('AKSI', { rowspan: 2, fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7.4, border: B_BLK }),
      ],
      [
        cell(p.lyLabel.replace(' (LY)', '\nLY'), { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell(p.m2Label, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell(p.m1Label, { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell(p.currLabel, { fill: 'FFF8E1', bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell('MoM', { fill: LA_COLORS.creamHeader, bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell(p.m1Label, { fill: 'FFE699', bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell(p.currLabel, { fill: 'FFD700', bold: true, align: 'center', fontSize: 7, border: B_BLK }),
        cell('MoM', { fill: 'FFE699', bold: true, align: 'center', fontSize: 7, border: B_BLK }),
      ],
      ...(outletRows.length > 0
        ? outletRows.map((o) => {
            const isTot = Boolean(o.isTotal);
            const bg = isTot ? LA_COLORS.creamHeader : COLORS.white;
            const tb = isTot ? B_BLK : B_NONE;
            const bb = isTot ? B_BLK : B_SOFT;
            return [
              cell(o.outletName, { align: 'left', bold: true, fontSize: 7.8, fill: bg, border: [tb, B_BLK, bb, B_BLK] }),
              cell(fmtNumId(o.lyViews, 0), { bold: isTot, fontSize: 7.6, fill: bg, color: COLORS.textMuted, border: [tb, B_NONE, bb, B_NONE] }),
              cell(fmtNumId(o.m2Views, 0), { bold: isTot, fontSize: 7.6, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
              cell(fmtNumId(o.m1Views, 0), { bold: isTot, fontSize: 7.6, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
              cell(fmtNumId(o.currViews, 0), { bold: true, fontSize: 7.8, fill: isTot ? bg : 'FFFDF5', border: [tb, B_NONE, bb, B_NONE] }),
              cell(formatCrmGrowthPct(o.viewsMomPct, 0), {
                align: 'center', bold: true, fontSize: 7.4, fill: bg,
                color: o.viewsMomPct !== null && o.viewsMomPct < 0 ? LA_COLORS.redNeg : LA_COLORS.greenPos,
                border: [tb, B_BLK, bb, B_NONE],
              }),
              cell(fmtNumId(o.m1Rute, 0), { align: 'right', bold: isTot, fontSize: 7.6, fill: bg, border: [tb, B_NONE, bb, B_NONE] }),
              cell(fmtNumId(o.currRute, 0), { align: 'right', bold: true, fontSize: 7.8, fill: isTot ? bg : 'FFF8E1', border: [tb, B_NONE, bb, B_NONE] }),
              cell(formatCrmGrowthPct(o.ruteMomPct, 0), {
                align: 'center', bold: true, fontSize: 7.4, fill: bg,
                color: o.ruteMomPct !== null && o.ruteMomPct < 0 ? LA_COLORS.redNeg : LA_COLORS.greenPos,
                border: [tb, B_BLK, bb, B_NONE],
              }),
              cell(fmtNumId(o.currCalls + o.currWebClicks, 0), { align: 'right', bold: isTot, fontSize: 7.6, fill: bg, border: [tb, B_BLK, bb, B_NONE] }),
            ];
          })
        : [
            [
              cell('Belum ada data Google Business Profile pada periode ini (Import melalui CRM › Digital Marketing › Google)', {
                colspan: 10,
                align: 'center',
                fontSize: 8.5,
                color: COLORS.textMuted,
                fill: COLORS.white,
                border: B_SOFT,
              }),
            ],
          ]),
    ];

    const gTotIdx = outletRows.findIndex((o) => Boolean(o.isTotal));
    slide.addTable(unifyTableRows(gTblRows, 2, gTotIdx >= 0 ? [gTotIdx + 2] : []), {
      x: MARGIN_X,
      y: midY + 0.25,
      w: leftW,
      colW: gColW,
      rowH: 0.3,
      autoPage: false,
    });

    // Middle Right (39%): Native PowerPoint Bar Chart (Performa Rute per Toko + Tren 3 Bulan)
    slide.addText(`RANKING PERMINTAAN RUTE PER TOKO (${p.currLabel.toUpperCase()})`, {
      x: rightX,
      y: midY,
      w: rightW,
      h: 0.22,
      fontFace: FONT_MAIN,
      fontSize: 8.2,
      bold: true,
      color: COLORS.black,
    });

    const chartOutlets = gm.outlets.filter((o) => !o.isTotal).slice(0, 6);
    slide.addShape(pptx.ShapeType.rect, {
      x: rightX,
      y: midY + 0.25,
      w: rightW,
      h: 2.95,
      fill: { color: COLORS.white },
      line: { color: LA_COLORS.borderSoft, width: 0.8 },
    });

    if (chartOutlets.length > 0) {
      slide.addChart(
        pptx.ChartType.bar,
        [
          {
            name: `Rute ${p.m1Label}`,
            labels: chartOutlets.map((o) => o.outletName),
            values: chartOutlets.map((o) => o.m1Rute || 0),
          },
          {
            name: `Rute ${p.currLabel}`,
            labels: chartOutlets.map((o) => o.outletName),
            values: chartOutlets.map((o) => o.currRute || 0),
          },
        ],
        {
          x: rightX + 0.08,
          y: midY + 0.32,
          w: rightW - 0.16,
          h: 2.8,
          barDir: 'bar',
          barGrouping: 'clustered',
          chartColors: ['BFBFBF', 'F5B800'],
          showLegend: true,
          legendPos: 'b',
          legendFontSize: 7.5,
          catAxisLabelFontFace: FONT_MAIN,
          catAxisLabelFontSize: 7.5,
          valAxisLabelFontFace: FONT_MAIN,
          valAxisLabelFontSize: 7,
          valGridLine: { color: 'E5E7EB', size: 0.5 },
        }
      );
    } else {
      slide.addText('Grafik Ranking Permintaan Rute per Toko\n(Otomatis tampil setelah import GMB)', {
        x: rightX + 0.2,
        y: midY + 0.8,
        w: rightW - 0.4,
        h: 1.8,
        fontFace: FONT_MAIN,
        fontSize: 9.5,
        color: COLORS.textMuted,
        align: 'center',
        valign: 'middle',
      });
    }

    // Bottom Executive Note Box
    addPdfNoteBox(pptx, slide, getInsight(35), {
      x: MARGIN_X,
      y: 5.62,
      w: CONTENT_W,
      h: 1.62,
      bordered: true,
      fontSize: 9.6,
    });
  }

  // ==================== SLIDE 36: ACTION PLAN BAB 6 ====================
  tick(36, 'Action Plan Bab 6: Digital Marketing');
  addActionPlanSlide(pptx, data.actionPlans[6], insights[36], data.autoInsights[36], assets, data.year);

  // ==================== SLIDE 37: CLOSING (EXACT PDF PAGE 31) ====================
  tick(37, 'Closing: TERIMA KASIH');
  {
    const slide = pptx.addSlide();
    addDarkBackdrop(pptx, slide, assets, data.year, 'closing', true);

    // Shield Logo TOP-RIGHT (EXACT PDF Page 31)
    drawVerticalShieldEmblem(pptx, slide, assets, SLIDE_W - 1.32, 0.28, 1.12, 1.38);

    // Centered large bright yellow underlined TERIMA KASIH (EXACT PDF Page 31)
    slide.addText('TERIMA KASIH', {
      x: 1.0,
      y: 2.95,
      w: SLIDE_W - 2.0,
      h: 1.35,
      fontFace: FONT_MAIN,
      fontSize: 60,
      bold: false,
      underline: { style: 'sng', color: LA_COLORS.yellowBanner },
      color: LA_COLORS.yellowBanner,
      align: 'center',
      valign: 'middle',
    });
  }

  const safeFileMonth = data.periodLabel.replace(/\s+/g, '_');
  const fileName = `MD_Marketing_Report_${safeFileMonth}.pptx`;
  await pptx.writeFile({ fileName });
  return fileName;
}
