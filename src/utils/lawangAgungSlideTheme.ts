import { PPT_MONTHS_SHORT } from '../services/pptReportDataBuilder';

// ==================== LAWANG AGUNG EXACT TEMPLATE CONSTANTS ====================

export const LA_COLORS = {
  black: '000000',
  dark: '111111',
  yellowBanner: 'FFFF00',
  yellowGrandTotal: 'FFFF00',
  yellowShopeeRow: 'FFE699',
  greenTokpedRow: 'C6E0B4',
  gold: 'F5B800',
  goldBright: 'FFD700',
  terracotta: 'E67E22',
  creamHeader: 'FFF2CC',
  creamSubHeader: 'FEF4D4',
  creamTotal: 'FFF2CC',
  steelBlueHeader: 'D9E1F2',
  peachHighlight: 'F8CBAD',
  peachZebra: 'FCE4D6',
  greyDescCol: 'A6A6A6',
  noteBlueBg: 'EEF2F7',
  scopeLabelBg: 'F6F6F6',
  white: 'FFFFFF',
  contentBg: 'FAF9F6',
  zebraLight: 'FAFAFA',
  subtotalBg: 'F2F2F2',
  borderTable: '7F7F7F',
  borderSoft: 'BFBFBF',
  textBlack: '000000',
  textDark: '1A1A1A',
  textMuted: '595959',
  textInactiveToc: '7F7F7F',
  footerMuted: '888888',
  redNeg: 'C00000',
  redFrame: 'FF0000',
  greenPos: '15803D',
} as const;

export const LA_TOTAL_SLIDES = 37;

export const LA_TOC_CHAPTERS = [
  { num: 1, text: '1.Sales Performance', startSlide: 2, dividerSlide: 2, actionPlanSlide: 11 },
  { num: 2, text: '2.STD', startSlide: 12, dividerSlide: 12, actionPlanSlide: 15 },
  { num: 3, text: '3.Promo Performance', startSlide: 16, dividerSlide: 16, actionPlanSlide: 20 },
  { num: 4, text: '4.Member Optimalization', startSlide: 21, dividerSlide: 21, actionPlanSlide: 25 },
  { num: 5, text: '5.Marketplace', startSlide: 26, dividerSlide: 26, actionPlanSlide: 31 },
  { num: 6, text: '6.Digital Marketing', startSlide: 32, dividerSlide: 32, actionPlanSlide: 36 },
] as const;

export function getShortMonthEnOrId(month1Based: number, useEnShort = false): string {
  const en = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const idx = Math.max(0, Math.min(11, month1Based - 1));
  return useEnShort ? en[idx] : PPT_MONTHS_SHORT[idx];
}

// ==================== ADAPTIVE TABLE TYPOGRAPHY ENGINE ====================

export interface AdaptiveTableSizing {
  // For In-App 1280x720 virtual 16:9 canvas (pixels)
  webFontPx: number;
  webHeaderFontPx: number;
  webPadX: number;
  webPadY: number;
  // For Editable PPTX 13.333x7.5 in (points & inches)
  pptFontPt: number;
  pptHeaderFontPt: number;
  pptRowH: number;
  pptMarginV: number;
  pptMarginH: number;
}

/**
 * Dynamically scales table font sizes & paddings based on column count and row count:
 * - Few columns (e.g. Sales Overview / Promo Summary / Follow-Unfollow): automatically enlarged & crisp.
 * - Many columns (e.g. Performance Department 17 cols / SPD-STD-APC 19 cols): smoothly compacted while remaining sharp.
 */
export function computeAdaptiveTableSizing(params: {
  colCount: number;
  rowCount: number;
  isSplitTable?: boolean;
  isSalesOverview?: boolean;
}): AdaptiveTableSizing {
  const { colCount, rowCount, isSplitTable = false, isSalesOverview = false } = params;

  // Special exact tuning for Sales Overview MTD & YTD (15 cols, 9 data rows — matches File 3)
  if (isSalesOverview) {
    return {
      webFontPx: 14.5,
      webHeaderFontPx: 14,
      webPadX: 6,
      webPadY: 5,
      pptFontPt: 10.5,
      pptHeaderFontPt: 10,
      pptRowH: 0.34,
      pptMarginV: 2,
      pptMarginH: 3,
    };
  }

  let webFontPx: number;
  let webHeaderFontPx: number;
  let webPadX: number;
  let webPadY: number;
  let pptFontPt: number;
  let pptHeaderFontPt: number;
  let pptRowH: number;
  let pptMarginV: number;
  let pptMarginH: number;

  if (colCount <= 6) {
    webFontPx = 15.5;
    webHeaderFontPx = 15;
    webPadX = 11;
    webPadY = 7;
    pptFontPt = 11.5;
    pptHeaderFontPt = 11;
    pptRowH = 0.42;
    pptMarginV = 2.5;
    pptMarginH = 4;
  } else if (colCount <= 9) {
    webFontPx = 14;
    webHeaderFontPx = 13.5;
    webPadX = 9;
    webPadY = 6;
    pptFontPt = 10;
    pptHeaderFontPt = 9.5;
    pptRowH = 0.38;
    pptMarginV = 2;
    pptMarginH = 3.5;
  } else if (colCount <= 12) {
    webFontPx = 12.8;
    webHeaderFontPx = 12.2;
    webPadX = 7;
    webPadY = 5;
    pptFontPt = 9;
    pptHeaderFontPt = 8.5;
    pptRowH = 0.34;
    pptMarginV = 1.8;
    pptMarginH = 3;
  } else if (colCount <= 15) {
    webFontPx = 11.6;
    webHeaderFontPx = 11;
    webPadX = 5;
    webPadY = 4;
    pptFontPt = 8.2;
    pptHeaderFontPt = 7.8;
    pptRowH = 0.31;
    pptMarginV = 1.5;
    pptMarginH = 2.5;
  } else if (colCount <= 18) {
    // Performance Department / Cat Kurma / Acc & Religious (17 cols)
    webFontPx = 10.6;
    webHeaderFontPx = 10;
    webPadX = 4;
    webPadY = 3.5;
    pptFontPt = 7.4;
    pptHeaderFontPt = 7.0;
    pptRowH = 0.29;
    pptMarginV = 1.2;
    pptMarginH = 2;
  } else {
    // Extra-wide tables (19+ cols e.g. SPD/STD/APC Branch History)
    webFontPx = 9.8;
    webHeaderFontPx = 9.2;
    webPadX = 3;
    webPadY = 3;
    pptFontPt = 6.7;
    pptHeaderFontPt = 6.4;
    pptRowH = 0.26;
    pptMarginV = 1;
    pptMarginH = 1.6;
  }

  // Vertical density adjustment when table has many rows or sits stacked with another table
  if (isSplitTable) {
    webFontPx = Math.max(9.2, webFontPx - 1.2);
    webHeaderFontPx = Math.max(8.8, webHeaderFontPx - 1.0);
    webPadY = Math.max(2.5, webPadY - 1.5);
    pptFontPt = Math.max(6.4, pptFontPt - 0.8);
    pptHeaderFontPt = Math.max(6.2, pptHeaderFontPt - 0.6);
    pptRowH = Math.max(0.22, pptRowH - 0.06);
  }

  if (rowCount > 14) {
    webFontPx = Math.max(9.2, webFontPx - 1.2);
    webPadY = Math.max(2, webPadY - 1.5);
    pptFontPt = Math.max(6.5, pptFontPt - 0.7);
    pptRowH = Math.max(0.22, pptRowH - 0.06);
  } else if (rowCount > 11) {
    webFontPx = Math.max(9.6, webFontPx - 0.6);
    webPadY = Math.max(2.5, webPadY - 0.8);
    pptFontPt = Math.max(6.8, pptFontPt - 0.35);
    pptRowH = Math.max(0.25, pptRowH - 0.03);
  }

  return {
    webFontPx: Number(webFontPx.toFixed(1)),
    webHeaderFontPx: Number(webHeaderFontPx.toFixed(1)),
    webPadX,
    webPadY,
    pptFontPt: Number(pptFontPt.toFixed(1)),
    pptHeaderFontPt: Number(pptHeaderFontPt.toFixed(1)),
    pptRowH: Number(pptRowH.toFixed(2)),
    pptMarginV,
    pptMarginH,
  };
}

// ==================== BUILT-IN PROCEDURAL CANVAS ASSETS FOR PPTX ====================

const cachedAssets: Partial<
  Record<'coverBg' | 'tocBg' | 'closingBg' | 'contentBg' | 'verticalShield' | 'horizontalLogo', string>
> = {};

function drawPalmTree(
  ctx: CanvasRenderingContext2D,
  baseX: number,
  baseY: number,
  trunkH: number,
  leanX: number,
  crownScale: number,
  color: string
) {
  ctx.save();
  ctx.strokeStyle = color;
  ctx.fillStyle = color;

  // Slightly curved tapered trunk
  const topX = baseX + leanX;
  const topY = baseY - trunkH;
  const ctrlX = baseX + leanX * 0.45;
  const ctrlY = baseY - trunkH * 0.55;

  ctx.beginPath();
  ctx.moveTo(baseX - 8 * crownScale, baseY);
  ctx.quadraticCurveTo(ctrlX - 5 * crownScale, ctrlY, topX - 3 * crownScale, topY);
  ctx.lineTo(topX + 3 * crownScale, topY);
  ctx.quadraticCurveTo(ctrlX + 5 * crownScale, ctrlY, baseX + 8 * crownScale, baseY);
  ctx.closePath();
  ctx.fill();

  // Palm fronds radiating from top
  const fronds = [
    { angle: -2.75, len: 88, droop: 36 },
    { angle: -2.25, len: 98, droop: 28 },
    { angle: -1.75, len: 92, droop: 18 },
    { angle: -1.25, len: 96, droop: 20 },
    { angle: -0.75, len: 98, droop: 30 },
    { angle: -0.32, len: 88, droop: 42 },
    { angle: 0.15, len: 74, droop: 46 },
    { angle: -3.05, len: 72, droop: 42 },
  ];

  fronds.forEach((f) => {
    const len = f.len * crownScale;
    const endX = topX + Math.cos(f.angle) * len;
    const endY = topY + Math.sin(f.angle) * len + f.droop * crownScale;
    const midX = (topX + endX) / 2;
    const midY = (topY + endY) / 2 - 18 * crownScale;

    ctx.beginPath();
    ctx.moveTo(topX, topY);
    ctx.quadraticCurveTo(midX, midY, endX, endY);
    ctx.lineWidth = Math.max(2, 4.5 * crownScale);
    ctx.stroke();

    // Leaflets along frond
    const steps = 12;
    for (let i = 2; i < steps; i++) {
      const t = i / steps;
      const px = (1 - t) * (1 - t) * topX + 2 * (1 - t) * t * midX + t * t * endX;
      const py = (1 - t) * (1 - t) * topY + 2 * (1 - t) * t * midY + t * t * endY;
      const leafLen = (1 - Math.abs(t - 0.45)) * 22 * crownScale;
      ctx.beginPath();
      ctx.moveTo(px, py);
      ctx.lineTo(px + Math.cos(f.angle + 0.9) * leafLen, py + Math.abs(Math.sin(f.angle + 0.9)) * leafLen + 6 * crownScale);
      ctx.lineWidth = Math.max(1.2, 2.2 * crownScale);
      ctx.stroke();
    }
  });
  ctx.restore();
}

function drawArchGateSilhouette(
  ctx: CanvasRenderingContext2D,
  x: number,
  baseY: number,
  w: number,
  h: number,
  color: string
) {
  ctx.save();
  ctx.fillStyle = color;
  ctx.beginPath();
  ctx.moveTo(x, baseY);
  ctx.lineTo(x, baseY - h * 0.85);
  ctx.lineTo(x + w * 0.5, baseY - h);
  ctx.lineTo(x + w, baseY - h * 0.85);
  ctx.lineTo(x + w, baseY);
  // Cut out inner arch
  ctx.lineTo(x + w * 0.72, baseY);
  ctx.lineTo(x + w * 0.72, baseY - h * 0.46);
  ctx.quadraticCurveTo(x + w * 0.5, baseY - h * 0.68, x + w * 0.28, baseY - h * 0.46);
  ctx.lineTo(x + w * 0.28, baseY);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

function drawArabesqueGlow(ctx: CanvasRenderingContext2D, w: number, h: number, centerX: number, centerY: number) {
  // Warm golden-amber radial glow
  const grad = ctx.createRadialGradient(centerX, centerY, 20, centerX, centerY, w * 0.42);
  grad.addColorStop(0, 'rgba(184, 134, 22, 0.55)');
  grad.addColorStop(0.35, 'rgba(120, 82, 12, 0.34)');
  grad.addColorStop(0.7, 'rgba(42, 28, 5, 0.14)');
  grad.addColorStop(1, 'rgba(0, 0, 0, 0)');
  ctx.fillStyle = grad;
  ctx.fillRect(0, 0, w, h);

  // Subtle decorative arabesque lattice texture inside glow area
  ctx.save();
  ctx.strokeStyle = 'rgba(245, 198, 66, 0.08)';
  ctx.lineWidth = 1;
  const step = 36;
  for (let gx = centerX - w * 0.38; gx < centerX + w * 0.38; gx += step) {
    for (let gy = centerY - h * 0.45; gy < centerY + h * 0.45; gy += step) {
      const dist = Math.hypot(gx - centerX, gy - centerY);
      if (dist > w * 0.34) continue;
      ctx.beginPath();
      ctx.arc(gx, gy, 14, 0, Math.PI * 2);
      ctx.stroke();
    }
  }
  ctx.restore();
}

/**
 * Generates exact Cover dark arabesque + palm + golden diagonal lines PNG data URL (File 1).
 */
export function getDefaultCoverBgDataUrl(): string {
  if (cachedAssets.coverBg) return cachedAssets.coverBg;
  if (typeof document === 'undefined') return '';
  const w = 1600;
  const h = 900;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  // Pure deep black base
  ctx.fillStyle = '#000000';
  ctx.fillRect(0, 0, w, h);

  // Warm golden arabesque glow right-of-center
  drawArabesqueGlow(ctx, w, h, w * 0.63, h * 0.66);

  // Desert dunes silhouette at bottom right
  ctx.fillStyle = 'rgba(10, 8, 5, 0.88)';
  ctx.beginPath();
  ctx.moveTo(w * 0.36, h);
  ctx.quadraticCurveTo(w * 0.56, h * 0.78, w * 0.76, h * 0.86);
  ctx.quadraticCurveTo(w * 0.9, h * 0.8, w, h * 0.74);
  ctx.lineTo(w, h);
  ctx.closePath();
  ctx.fill();

  // Palm trees & archway silhouettes on right (exact positions matching File 1)
  drawPalmTree(ctx, w * 0.805, h * 0.96, 520, -14, 1.35, 'rgba(18, 16, 13, 0.94)');
  drawPalmTree(ctx, w * 0.71, h * 0.98, 410, -8, 1.08, 'rgba(15, 13, 10, 0.92)');
  drawPalmTree(ctx, w * 0.635, h * 0.99, 290, -5, 0.82, 'rgba(18, 15, 10, 0.90)');
  drawPalmTree(ctx, w * 0.555, h * 1.0, 175, -3, 0.56, 'rgba(20, 16, 10, 0.88)');
  drawPalmTree(ctx, w * 0.94, h * 0.98, 360, 8, 1.05, 'rgba(12, 11, 9, 0.92)');
  drawArchGateSilhouette(ctx, w * 0.84, h, 108, 245, 'rgba(15, 14, 12, 0.95)');

  // Diagonal golden accent lines (right side — exact `/` parallel angle of File 1)
  const drawDiagLine = (x1: number, y1: number, x2: number, y2: number, alpha: number, width: number) => {
    const g = ctx.createLinearGradient(x1, y1, x2, y2);
    g.addColorStop(0, `rgba(218, 165, 32, ${alpha * 0.3})`);
    g.addColorStop(0.5, `rgba(245, 198, 66, ${alpha})`);
    g.addColorStop(1, `rgba(218, 165, 32, ${alpha * 0.75})`);
    ctx.strokeStyle = g;
    ctx.lineWidth = width;
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };

  drawDiagLine(w * 0.42, h, w * 0.89, 0, 0.85, 2.6);
  drawDiagLine(w * 0.62, h, w * 0.98, h * 0.25, 0.6, 2.0);
  drawDiagLine(w * 0.68, h, w, h * 0.37, 0.75, 2.2);

  const out = canvas.toDataURL('image/png');
  cachedAssets.coverBg = out;
  return out;
}

/**
 * Generates exact TOC & Section Divider dark arabesque + palm + left/right diagonal gold lines PNG (File 2 & 4).
 */
export function getDefaultTocBgDataUrl(): string {
  if (cachedAssets.tocBg) return cachedAssets.tocBg;
  if (typeof document === 'undefined') return '';
  const w = 1600;
  const h = 900;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  ctx.fillStyle = '#000000';
  ctx.fillRect(0, 0, w, h);

  // Rich golden arabesque center-bottom glow
  drawArabesqueGlow(ctx, w, h, w * 0.48, h * 0.62);

  // Rolling dark dunes at bottom
  ctx.fillStyle = 'rgba(10, 8, 5, 0.9)';
  ctx.beginPath();
  ctx.moveTo(0, h);
  ctx.quadraticCurveTo(w * 0.2, h * 0.88, w * 0.36, h * 0.91);
  ctx.quadraticCurveTo(w * 0.56, h * 0.98, w * 0.76, h * 0.86);
  ctx.quadraticCurveTo(w * 0.9, h * 0.79, w, h * 0.76);
  ctx.lineTo(w, h);
  ctx.closePath();
  ctx.fill();

  // Palm trees & archway silhouettes on right
  drawPalmTree(ctx, w * 0.835, h * 0.98, 490, -10, 1.25, 'rgba(18, 16, 12, 0.94)');
  drawPalmTree(ctx, w * 0.745, h * 0.99, 390, -6, 1.02, 'rgba(15, 13, 10, 0.92)');
  drawPalmTree(ctx, w * 0.68, h * 1.0, 275, -4, 0.78, 'rgba(18, 15, 10, 0.9)');
  drawPalmTree(ctx, w * 0.605, h * 1.0, 165, -2, 0.52, 'rgba(20, 16, 10, 0.88)');
  drawPalmTree(ctx, w * 0.94, h * 0.99, 355, 6, 1.0, 'rgba(12, 11, 9, 0.92)');
  drawArchGateSilhouette(ctx, w * 0.855, h, 102, 235, 'rgba(16, 15, 13, 0.95)');

  const drawDiagLine = (x1: number, y1: number, x2: number, y2: number, alpha: number, width: number) => {
    const g = ctx.createLinearGradient(x1, y1, x2, y2);
    g.addColorStop(0, `rgba(218, 165, 32, ${alpha * 0.25})`);
    g.addColorStop(0.5, `rgba(245, 198, 66, ${alpha})`);
    g.addColorStop(1, `rgba(218, 165, 32, ${alpha * 0.35})`);
    ctx.strokeStyle = g;
    ctx.lineWidth = width;
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };

  // Left diagonal gold accents (matching File 2 & File 4)
  drawDiagLine(0, h * 0.34, w * 0.14, 0, 0.7, 2.2);
  drawDiagLine(0, h * 0.44, w * 0.19, 0, 0.5, 1.8);
  drawDiagLine(0, h * 0.67, w * 0.13, h * 0.4, 0.55, 1.8);
  drawDiagLine(0, h * 0.86, w * 0.15, h * 0.57, 0.7, 2.2);
  drawDiagLine(w * 0.05, h, w * 0.22, h * 0.66, 0.65, 2.0);
  // Right diagonal gold accents
  drawDiagLine(w * 0.78, h * 0.28, w * 0.95, 0, 0.55, 2.0);
  drawDiagLine(w * 0.86, h * 0.62, w, h * 0.38, 0.7, 2.2);

  const out = canvas.toDataURL('image/png');
  cachedAssets.tocBg = out;
  return out;
}

/**
 * Generates exact Closing dark arabesque + sweeping golden ribbon wave + palm silhouettes PNG (PDF Page 31).
 */
export function getDefaultClosingBgDataUrl(): string {
  if (cachedAssets.closingBg) return cachedAssets.closingBg;
  if (typeof document === 'undefined') return '';
  const w = 1600;
  const h = 900;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  ctx.fillStyle = '#080808';
  ctx.fillRect(0, 0, w, h);

  // Subtle geometric lattice on right half
  ctx.save();
  ctx.strokeStyle = 'rgba(255, 255, 255, 0.045)';
  ctx.lineWidth = 1;
  for (let gx = w * 0.56; gx < w; gx += 42) {
    for (let gy = 0; gy < h; gy += 42) {
      ctx.strokeRect(gx, gy, 24, 24);
    }
  }
  ctx.restore();

  // Sweeping golden silk wave across center-right (matching PDF Page 31)
  ctx.save();
  const waveGrad = ctx.createLinearGradient(w * 0.35, h, w * 0.78, 0);
  waveGrad.addColorStop(0, 'rgba(62, 46, 22, 0.15)');
  waveGrad.addColorStop(0.42, 'rgba(145, 108, 45, 0.48)');
  waveGrad.addColorStop(0.65, 'rgba(180, 140, 62, 0.35)');
  waveGrad.addColorStop(1, 'rgba(55, 42, 20, 0.15)');
  ctx.fillStyle = waveGrad;
  ctx.beginPath();
  ctx.moveTo(w * 0.38, h);
  ctx.bezierCurveTo(w * 0.44, h * 0.52, w * 0.56, h * 0.35, w * 0.73, 0);
  ctx.lineTo(w * 0.81, 0);
  ctx.bezierCurveTo(w * 0.72, h * 0.46, w * 0.55, h * 0.62, w * 0.48, h);
  ctx.closePath();
  ctx.fill();

  // Golden highlight glow on wave crest
  const crestGlow = ctx.createRadialGradient(w * 0.58, h * 0.56, 8, w * 0.58, h * 0.56, 170);
  crestGlow.addColorStop(0, 'rgba(255, 210, 90, 0.55)');
  crestGlow.addColorStop(0.5, 'rgba(198, 145, 42, 0.18)');
  crestGlow.addColorStop(1, 'rgba(0, 0, 0, 0)');
  ctx.fillStyle = crestGlow;
  ctx.fillRect(0, 0, w, h);
  ctx.restore();

  // Palm trees & archway silhouettes on right
  drawPalmTree(ctx, w * 0.85, h * 0.99, 510, -8, 1.25, 'rgba(14, 14, 14, 0.94)');
  drawPalmTree(ctx, w * 0.75, h * 1.0, 390, -5, 1.0, 'rgba(16, 15, 14, 0.9)');
  drawPalmTree(ctx, w * 0.66, h * 1.0, 260, -3, 0.74, 'rgba(18, 16, 14, 0.88)');
  drawArchGateSilhouette(ctx, w * 0.81, h, 102, 235, 'rgba(14, 14, 14, 0.95)');

  const drawDiagLine = (x1: number, y1: number, x2: number, y2: number, alpha: number, width: number) => {
    const g = ctx.createLinearGradient(x1, y1, x2, y2);
    g.addColorStop(0, `rgba(218, 165, 32, ${alpha * 0.25})`);
    g.addColorStop(0.5, `rgba(245, 198, 66, ${alpha})`);
    g.addColorStop(1, `rgba(218, 165, 32, ${alpha * 0.3})`);
    ctx.strokeStyle = g;
    ctx.lineWidth = width;
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };

  drawDiagLine(0, h * 0.22, w * 0.085, 0, 0.72, 2.2);
  drawDiagLine(0, h * 0.34, w * 0.13, 0, 0.52, 1.8);
  drawDiagLine(w * 0.86, h, w, h * 0.66, 0.72, 2.2);
  drawDiagLine(w * 0.90, h, w, h * 0.76, 0.55, 1.8);

  const out = canvas.toDataURL('image/png');
  cachedAssets.closingBg = out;
  return out;
}

/**
 * Generates exact Light Content slide watermark background PNG (File 3).
 */
export function getDefaultContentBgDataUrl(): string {
  if (cachedAssets.contentBg) return cachedAssets.contentBg;
  if (typeof document === 'undefined') return '';
  const w = 1600;
  const h = 900;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  // Clean warm off-white base
  ctx.fillStyle = '#FAF9F6';
  ctx.fillRect(0, 0, w, h);

  // Subtle cream diagonal lines on top-left & right
  ctx.strokeStyle = 'rgba(222, 198, 146, 0.28)';
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(0, h * 0.24);
  ctx.lineTo(w * 0.12, 0);
  ctx.moveTo(0, h * 0.36);
  ctx.lineTo(w * 0.18, 0);
  ctx.moveTo(w * 0.86, h);
  ctx.lineTo(w, h * 0.72);
  ctx.stroke();

  // Ultra-faint palm tree watermark silhouettes on right half (matching File 3)
  drawPalmTree(ctx, w * 0.82, h * 0.98, 520, -10, 1.35, 'rgba(180, 175, 165, 0.075)');
  drawPalmTree(ctx, w * 0.72, h * 0.98, 410, -6, 1.05, 'rgba(180, 175, 165, 0.065)');
  drawPalmTree(ctx, w * 0.94, h * 0.98, 380, 6, 1.0, 'rgba(180, 175, 165, 0.06)');

  const out = canvas.toDataURL('image/png');
  cachedAssets.contentBg = out;
  return out;
}

/**
 * Draws the exact Lawang Agung Vertical Shield Logo (white frame, black body, gold arch gate,
 * yellow "Lawang Agung", white bottom chevron with orange-gold diamond) onto a canvas context.
 */
function paintVerticalShield(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number) {
  ctx.save();
  // Outer white rectangular card border
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(x, y, w, h);

  const pad = Math.max(2, w * 0.025);
  const ix = x + pad;
  const iy = y + pad;
  const iw = w - pad * 2;
  const ih = h - pad * 2;

  // Inner black shield shape (flat top, angled chevron bottom)
  const chevronY = iy + ih * 0.82;
  ctx.fillStyle = '#0A0A0A';
  ctx.beginPath();
  ctx.moveTo(ix, iy);
  ctx.lineTo(ix + iw, iy);
  ctx.lineTo(ix + iw, chevronY);
  ctx.lineTo(ix + iw * 0.5, iy + ih * 0.91);
  ctx.lineTo(ix, chevronY);
  ctx.closePath();
  ctx.fill();

  // Golden Lawang (arched gate/doorway) emblem at top center
  const gx = ix + iw * 0.5;
  const gy = iy + ih * 0.14;
  const gw = iw * 0.36;
  const gh = ih * 0.33;

  ctx.fillStyle = '#F5C419';
  ctx.beginPath();
  ctx.moveTo(gx - gw * 0.5, gy + gh);
  ctx.lineTo(gx - gw * 0.5, gy + gh * 0.36);
  ctx.quadraticCurveTo(gx, gy - gh * 0.12, gx + gw * 0.5, gy + gh * 0.36);
  ctx.lineTo(gx + gw * 0.5, gy + gh);
  ctx.closePath();
  ctx.fill();

  // Vertical dark gate bars inside golden arch
  ctx.fillStyle = '#0A0A0A';
  const barW = gw * 0.1;
  const barH = gh * 0.62;
  const barTop = gy + gh * 0.35;
  ctx.fillRect(gx - gw * 0.28, barTop, barW, barH);
  ctx.fillRect(gx - barW * 0.5, barTop - gh * 0.08, barW, barH + gh * 0.08);
  ctx.fillRect(gx + gw * 0.18, barTop, barW, barH);
  // Horizontal top arch inner outline
  ctx.strokeStyle = '#0A0A0A';
  ctx.lineWidth = Math.max(1.5, iw * 0.018);
  ctx.beginPath();
  ctx.moveTo(gx - gw * 0.36, gy + gh * 0.44);
  ctx.quadraticCurveTo(gx, gy + gh * 0.05, gx + gw * 0.36, gy + gh * 0.44);
  ctx.stroke();

  // Bold yellow text: "Lawang" / "Agung"
  ctx.fillStyle = '#F5C419';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  const fontSize = Math.round(iw * 0.215);
  ctx.font = `700 ${fontSize}px Calibri, "Segoe UI", Arial, sans-serif`;
  ctx.fillText('Lawang', gx, iy + ih * 0.585);
  ctx.fillText('Agung', gx, iy + ih * 0.71);

  // Bottom white chevron band with orange-gold diamond
  const dyTop = iy + ih * 0.875;
  const dyMid = iy + ih * 0.935;
  const dyBot = iy + ih * 0.99;
  const dw = iw * 0.34;
  const grad = ctx.createLinearGradient(gx - dw, dyMid, gx + dw, dyMid);
  grad.addColorStop(0, '#F5B800');
  grad.addColorStop(0.5, '#E67E22');
  grad.addColorStop(1, '#F5B800');
  ctx.fillStyle = grad;
  ctx.beginPath();
  ctx.moveTo(gx, dyTop);
  ctx.lineTo(gx + dw, dyMid);
  ctx.lineTo(gx, dyBot);
  ctx.lineTo(gx - dw, dyMid);
  ctx.closePath();
  ctx.fill();

  ctx.restore();
}

export function getDefaultVerticalShieldLogoDataUrl(): string {
  if (cachedAssets.verticalShield) return cachedAssets.verticalShield;
  if (typeof document === 'undefined') return '';
  const w = 320;
  const h = 390;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';
  paintVerticalShield(ctx, 0, 0, w, h);
  const out = canvas.toDataURL('image/png');
  cachedAssets.verticalShield = out;
  return out;
}

/**
 * Generates exact Horizontal Header Logo PNG (File 3 top-right: Shield + "PUSAT KURMA / & OLEH-OLEH HAJI/UMROH").
 */
export function getDefaultHorizontalHeaderLogoDataUrl(): string {
  if (cachedAssets.horizontalLogo) return cachedAssets.horizontalLogo;
  if (typeof document === 'undefined') return '';
  const w = 820;
  const h = 160;
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return '';

  ctx.clearRect(0, 0, w, h);

  // Left shield icon
  paintVerticalShield(ctx, 8, 8, 118, 144);

  // Right bold lockup text matching File 3
  ctx.fillStyle = '#111111';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.font = '800 72px Calibri, "Segoe UI", Arial, sans-serif';
  ctx.fillText('PUSAT KURMA', 142, 60);

  ctx.font = '700 42px Calibri, "Segoe UI", Arial, sans-serif';
  ctx.fillText('& OLEH-OLEH HAJI/UMROH', 144, 122);

  const out = canvas.toDataURL('image/png');
  cachedAssets.horizontalLogo = out;
  return out;
}
