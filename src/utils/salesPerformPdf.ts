import jsPDF from 'jspdf';
import autoTable, { CellHookData } from 'jspdf-autotable';
import { DisplayUnit } from '../types/retail';
import {
  formatCompactIDR,
  formatDateID,
  formatIDR,
  formatMillionIDR,
  formatNumber,
  formatPercent,
  formatReportAmount,
} from './formatters';
import { HierarchyLevel, SalesDetailRow } from './salesDetailCalc';

export interface PdfKpiSummary {
  netSales: number;
  targetNetSales: number;
  lmNetSales: number;
  lyNetSales: number;
  nsAchPct: number;
  nsGrowthLmPct: number | null;
  nsGrowthLyPct: number | null;
  spd: number;
  targetSpd: number;
  lmSpd: number;
  lySpd: number;
  spdAchPct: number;
  spdGrowthLmPct: number | null;
  spdGrowthLyPct: number | null;
  std: number;
  targetStd: number;
  lmStd: number;
  lyStd: number;
  stdAchPct: number;
  stdGrowthLmPct: number | null;
  stdGrowthLyPct: number | null;
  apc: number;
  targetApc: number;
  lmApc: number;
  lyApc: number;
  apcAchPct: number;
  apcGrowthLmPct: number | null;
  apcGrowthLyPct: number | null;
  totalTransactions: number;
  storeCount: number;
  workingDays: number;
}

export interface PdfAnnualPoint {
  code: string;
  prevYearSales: number;
  currYearSales: number | null;
  mtmPrevPct: number | null;
  mtmCurrPct: number | null;
  ytyPct: number | null;
}

export interface PdfStoreGroupSummary {
  label: string;
  mtdLy2Ns: number;
  mtdLy2Gp: number;
  mtdLy1Ns: number;
  mtdLy1Gp: number;
  mtdLmNs: number;
  mtdLmGp: number;
  mtdCmNs: number;
  mtdCmGp: number;
  mtdTargetNs: number;
  mtdTargetGp: number;
  ytdPrev2Ns: number;
  ytdPrev2Gp: number;
  ytdPrev1Ns: number;
  ytdPrev1Gp: number;
  ytdCurrNs: number;
  ytdCurrGp: number;
  ytdTargetNs: number;
  ytdTargetGp: number;
}

export interface ExportSalesPerformPdfInput {
  brandName: string;
  branchLabel: string;
  startISO: string;
  endISO: string;
  unit: DisplayUnit;
  kpi: PdfKpiSummary;
  period: {
    mtdStartISO: string;
    mtdEndISO: string;
    currMonthLabel: string;
    lmMonthLabel: string;
    ly1MonthLabel: string;
    ly2MonthLabel: string;
    currYearLabel: string;
    ly1YearLabel: string;
    ly2YearLabel: string;
  };
  annualData: PdfAnnualPoint[];
  storeGroupSummaries: PdfStoreGroupSummary[];
  detailSales: {
    groupBy: HierarchyLevel;
    ly2MonthLabel: string;
    ly1MonthLabel: string;
    lmMonthLabel: string;
    currMonthLabel: string;
    rows: SalesDetailRow[];
    grandTotal: SalesDetailRow;
  };
}

const INDIGO: [number, number, number] = [94, 92, 230];
const SLATE_900: [number, number, number] = [15, 23, 42];
const SLATE_700: [number, number, number] = [51, 65, 85];
const SLATE_500: [number, number, number] = [100, 116, 139];
const BORDER_SLATE: [number, number, number] = [226, 232, 240];
const AMBER_HEADER: [number, number, number] = [254, 243, 199];
const AMBER_SUB: [number, number, number] = [255, 251, 235];
const FOOTER_BG: [number, number, number] = [241, 245, 249];
const EMERALD: [number, number, number] = [5, 150, 105];
const ROSE: [number, number, number] = [225, 29, 72];
const BLUE_SERIES: [number, number, number] = [59, 130, 246];

function unitLabelText(unit: DisplayUnit): string {
  if (unit === 'full') return 'Rupiah Penuh (Rp)';
  if (unit === 'billion') return 'Satuan Miliyaran (M)';
  return 'Satuan Jutaan (Jt)';
}

function fmtGrowth(val: number | null, decimals = 1): string {
  if (val === null || !Number.isFinite(val)) return '-';
  return formatPercent(val, true, decimals);
}

function fmtAnnualCell(val: number, unit: DisplayUnit): string {
  if (unit === 'full') {
    return formatCompactIDR(val).replace('Rp ', '');
  }
  if (unit === 'billion') {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(val / 1_000_000_000);
  }
  const inMil = val / 1_000_000;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: Math.abs(inMil) >= 100 ? 0 : 1,
    maximumFractionDigits: Math.abs(inMil) >= 100 ? 0 : 1,
  }).format(inMil);
}

function calcGmPct(gp: number, ns: number): number {
  return ns > 0 ? (gp / ns) * 100 : 0;
}

function calcAchPct(curr: number, target: number): number {
  return target > 0 ? (curr / target) * 100 : 0;
}

function calcGrowthPct(curr: number, prev: number): number | null {
  return prev > 0 ? ((curr - prev) / prev) * 100 : null;
}

function applyGrowthColor(data: CellHookData, colSet: Set<number>): void {
  if (data.section === 'head') return;
  if (!colSet.has(data.column.index)) return;
  const raw = String(data.cell.raw ?? '').trim();
  if (!raw || raw === '-') return;
  if (raw.startsWith('-')) {
    data.cell.styles.textColor = ROSE;
    data.cell.styles.fontStyle = 'bold';
  } else if (raw.startsWith('+')) {
    data.cell.styles.textColor = EMERALD;
    data.cell.styles.fontStyle = 'bold';
  }
}

function drawPageHeader(
  doc: jsPDF,
  opts: {
    brandName: string;
    sectionTitle: string;
    branchLabel: string;
    startISO: string;
    endISO: string;
    unit: DisplayUnit;
    pageNumber: number;
  }
): number {
  const pageW = doc.internal.pageSize.getWidth();
  const margin = 12;

  // Indigo top accent bar
  doc.setFillColor(...INDIGO);
  doc.rect(0, 0, pageW, 2.2, 'F');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(...SLATE_900);
  doc.text(`${opts.brandName} — ${opts.sectionTitle}`, margin, 10.5);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(...SLATE_500);
  doc.text(
    `Periode: ${formatDateID(opts.startISO)} s.d. ${formatDateID(opts.endISO)}  |  Outlet: ${opts.branchLabel}  |  Satuan: ${unitLabelText(opts.unit)}`,
    margin,
    15.2
  );

  doc.setFontSize(8);
  doc.setTextColor(...INDIGO);
  doc.setFont('helvetica', 'bold');
  doc.text(`Lembar ${opts.pageNumber}`, pageW - margin, 10.5, { align: 'right' });

  doc.setDrawColor(...BORDER_SLATE);
  doc.setLineWidth(0.35);
  doc.line(margin, 17.8, pageW - margin, 17.8);

  return 21.5;
}

function drawKpiCardsGrid(doc: jsPDF, input: ExportSalesPerformPdfInput, startY: number): number {
  const pageW = doc.internal.pageSize.getWidth();
  const margin = 12;
  const gap = 4;
  const cardW = (pageW - margin * 2 - gap) / 2;
  const cardH = 31;

  const { kpi, unit } = input;
  const cards = [
    {
      title: 'Total Net Sales',
      subtitle: `${kpi.totalTransactions.toLocaleString('id-ID')} transaksi (${kpi.storeCount} toko · ${kpi.workingDays} hari)`,
      main: formatMillionIDR(kpi.netSales, unit),
      rows: [
        ['NS Target', formatMillionIDR(kpi.targetNetSales, unit)],
        ['NS LM', kpi.lmNetSales > 0 ? formatMillionIDR(kpi.lmNetSales, unit) : '-'],
        ['NS LY', kpi.lyNetSales > 0 ? formatMillionIDR(kpi.lyNetSales, unit) : '-'],
      ],
      ach: kpi.targetNetSales > 0 ? formatPercent(kpi.nsAchPct, false) : '-',
      achGood: kpi.targetNetSales > 0 && kpi.nsAchPct >= 100,
      grtLm: fmtGrowth(kpi.nsGrowthLmPct),
      grtLy: fmtGrowth(kpi.nsGrowthLyPct),
    },
    {
      title: 'SPD (Sales Per Day)',
      subtitle: 'Net Sales ÷ Jumlah Toko ÷ Hari Kerja (STD × APC)',
      main: formatIDR(kpi.spd),
      rows: [
        ['SPD Target', formatIDR(kpi.targetSpd)],
        ['SPD LM', kpi.lmSpd > 0 ? formatIDR(kpi.lmSpd) : '-'],
        ['SPD LY', kpi.lySpd > 0 ? formatIDR(kpi.lySpd) : '-'],
      ],
      ach: kpi.targetSpd > 0 ? formatPercent(kpi.spdAchPct, false) : '-',
      achGood: kpi.targetSpd > 0 && kpi.spdAchPct >= 100,
      grtLm: fmtGrowth(kpi.spdGrowthLmPct),
      grtLy: fmtGrowth(kpi.spdGrowthLyPct),
    },
    {
      title: 'STD (Struk Per Day)',
      subtitle: 'Total Transaksi ÷ Jumlah Toko ÷ Hari Kerja',
      main: formatNumber(kpi.std, 1),
      rows: [
        ['STD Target', formatNumber(kpi.targetStd, 1)],
        ['STD LM', kpi.lmStd > 0 ? formatNumber(kpi.lmStd, 1) : '-'],
        ['STD LY', kpi.lyStd > 0 ? formatNumber(kpi.lyStd, 1) : '-'],
      ],
      ach: kpi.targetStd > 0 ? formatPercent(kpi.stdAchPct, false) : '-',
      achGood: kpi.targetStd > 0 && kpi.stdAchPct >= 100,
      grtLm: fmtGrowth(kpi.stdGrowthLmPct),
      grtLy: fmtGrowth(kpi.stdGrowthLyPct),
    },
    {
      title: 'APC (Average Purchase)',
      subtitle: 'Rata-rata belanja per struk (Net Sales ÷ Transaksi)',
      main: formatIDR(kpi.apc),
      rows: [
        ['APC Target', formatIDR(kpi.targetApc)],
        ['APC LM', kpi.lmApc > 0 ? formatIDR(kpi.lmApc) : '-'],
        ['APC LY', kpi.lyApc > 0 ? formatIDR(kpi.lyApc) : '-'],
      ],
      ach: kpi.targetApc > 0 ? formatPercent(kpi.apcAchPct, false) : '-',
      achGood: kpi.targetApc > 0 && kpi.apcAchPct >= 100,
      grtLm: fmtGrowth(kpi.apcGrowthLmPct),
      grtLy: fmtGrowth(kpi.apcGrowthLyPct),
    },
  ];

  cards.forEach((c, idx) => {
    const col = idx % 2;
    const row = Math.floor(idx / 2);
    const x = margin + col * (cardW + gap);
    const y = startY + row * (cardH + gap);

    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(...BORDER_SLATE);
    doc.setLineWidth(0.3);
    doc.roundedRect(x, y, cardW, cardH, 2, 2, 'FD');

    // Header row inside card
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9);
    doc.setTextColor(...SLATE_900);
    doc.text(c.title, x + 4, y + 5.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(...SLATE_500);
    doc.text(c.subtitle, x + 4, y + 9);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(...SLATE_900);
    doc.text(c.main, x + cardW - 4, y + 7.2, { align: 'right' });

    // Target / LM / LY rows
    doc.setDrawColor(241, 245, 249);
    doc.line(x + 4, y + 10.8, x + cardW - 4, y + 10.8);

    c.rows.forEach(([lbl, val], rIdx) => {
      const ry = y + 14 + rIdx * 3.5;
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7);
      doc.setTextColor(...SLATE_500);
      doc.text(lbl, x + 4, ry);

      doc.setFont('helvetica', 'bold');
      doc.setTextColor(...SLATE_700);
      doc.text(val, x + cardW - 4, ry, { align: 'right' });
    });

    // Bottom 3 metric strip
    doc.setDrawColor(241, 245, 249);
    doc.line(x + 4, y + 22.8, x + cardW - 4, y + 22.8);

    const thirdW = (cardW - 8) / 3;
    // Col 1: Achievement VS Target
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.2);
    doc.setTextColor(...SLATE_500);
    doc.text('Achievement (VS Target)', x + 4, y + 25.5);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...(c.ach === '-' ? SLATE_500 : c.achGood ? EMERALD : ROSE));
    doc.text(c.ach, x + 4, y + 29);

    // Col 2: Growth VS LM
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.2);
    doc.setTextColor(...SLATE_500);
    doc.text('Pertumbuhan (VS LM)', x + 4 + thirdW, y + 25.5);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...(c.grtLm === '-' ? SLATE_500 : c.grtLm.startsWith('-') ? ROSE : EMERALD));
    doc.text(c.grtLm, x + 4 + thirdW, y + 29);

    // Col 3: Growth VS LY
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.2);
    doc.setTextColor(...SLATE_500);
    doc.text('Pertumbuhan (VS LY)', x + 4 + thirdW * 2, y + 25.5);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...(c.grtLy === '-' ? SLATE_500 : c.grtLy.startsWith('-') ? ROSE : EMERALD));
    doc.text(c.grtLy, x + 4 + thirdW * 2, y + 29);
  });

  return startY + cardH * 2 + gap + 4;
}

function drawOverallSalesChartAndTable(
  doc: jsPDF,
  input: ExportSalesPerformPdfInput,
  startY: number
): void {
  const pageW = doc.internal.pageSize.getWidth();
  const margin = 12;
  const chartW = pageW - margin * 2;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(...SLATE_900);
  doc.text(
    `Overall Sales — NS ${input.period.ly1YearLabel} VS ${input.period.currYearLabel} (Januari – Desember)`,
    margin,
    startY + 2
  );

  // Legend top-right
  doc.setFontSize(7.5);
  doc.setFillColor(...BLUE_SERIES);
  doc.rect(pageW - margin - 46, startY - 0.5, 4, 1.5, 'F');
  doc.setTextColor(...SLATE_700);
  doc.text(input.period.ly1YearLabel, pageW - margin - 40, startY + 1);

  doc.setFillColor(...ROSE);
  doc.rect(pageW - margin - 23, startY - 0.5, 4, 1.5, 'F');
  doc.text(input.period.currYearLabel, pageW - margin - 17, startY + 1);

  // Mini Vector Line Chart box
  const chartBoxY = startY + 4;
  const chartBoxH = 38;
  doc.setFillColor(255, 255, 255);
  doc.setDrawColor(...BORDER_SLATE);
  doc.setLineWidth(0.25);
  doc.roundedRect(margin, chartBoxY, chartW, chartBoxH, 1.5, 1.5, 'FD');

  const padLeft = 24;
  const padRight = 6;
  const padTop = 6;
  const padBottom = 6;
  const plotW = chartW - padLeft - padRight;
  const plotH = chartBoxH - padTop - padBottom;
  const maxVal = Math.max(
    ...input.annualData.flatMap((d) => [d.prevYearSales, d.currYearSales ?? 0]),
    100_000
  ) * 1.18;

  // Gridlines
  [0, 0.5, 1].forEach((ratio) => {
    const gy = chartBoxY + padTop + plotH - ratio * plotH;
    doc.setDrawColor(241, 245, 249);
    doc.line(margin + padLeft, gy, margin + chartW - padRight, gy);
  });

  const pts = input.annualData.map((d, idx) => {
    const x = margin + padLeft + ((idx + 0.5) / Math.max(1, input.annualData.length)) * plotW;
    const yPrev = chartBoxY + padTop + plotH - (d.prevYearSales / maxVal) * plotH;
    const yCurr =
      d.currYearSales !== null
        ? chartBoxY + padTop + plotH - (d.currYearSales / maxVal) * plotH
        : null;
    return { x, yPrev, yCurr, prevVal: d.prevYearSales, currVal: d.currYearSales };
  });

  // Draw prev year line
  doc.setDrawColor(...BLUE_SERIES);
  doc.setLineWidth(0.6);
  for (let i = 0; i < pts.length - 1; i++) {
    doc.line(pts[i].x, pts[i].yPrev, pts[i + 1].x, pts[i + 1].yPrev);
  }
  pts.forEach((p) => {
    doc.setFillColor(...BLUE_SERIES);
    doc.circle(p.x, p.yPrev, 0.85, 'F');
  });

  // Draw curr year line
  doc.setDrawColor(...ROSE);
  doc.setLineWidth(0.7);
  const currPts = pts.filter((p): p is typeof p & { yCurr: number } => p.yCurr !== null);
  for (let i = 0; i < currPts.length - 1; i++) {
    doc.line(currPts[i].x, currPts[i].yCurr, currPts[i + 1].x, currPts[i + 1].yCurr);
  }
  currPts.forEach((p) => {
    doc.setFillColor(...ROSE);
    doc.circle(p.x, p.yCurr, 0.95, 'F');
  });

  // 12-Month Matrix Table immediately below the chart on Page 1
  const headRow = ['METRIK', ...input.annualData.map((d) => d.code)];
  const bodyRows = [
    [
      input.period.ly1YearLabel,
      ...input.annualData.map((d) =>
        d.prevYearSales > 0 ? fmtAnnualCell(d.prevYearSales, input.unit) : '-'
      ),
    ],
    [
      input.period.currYearLabel,
      ...input.annualData.map((d) =>
        d.currYearSales !== null && d.currYearSales > 0
          ? fmtAnnualCell(d.currYearSales, input.unit)
          : '-'
      ),
    ],
    [
      `GRWTH MTM ${input.period.ly1YearLabel.slice(-2)}`,
      ...input.annualData.map((d) => fmtGrowth(d.mtmPrevPct, 2)),
    ],
    [
      `GRWTH MTM ${input.period.currYearLabel.slice(-2)}`,
      ...input.annualData.map((d) => fmtGrowth(d.mtmCurrPct, 2)),
    ],
    ['GRWTH YTY', ...input.annualData.map((d) => fmtGrowth(d.ytyPct, 2))],
  ];

  autoTable(doc, {
    startY: chartBoxY + chartBoxH + 3,
    margin: { left: margin, right: margin },
    head: [headRow],
    body: bodyRows,
    theme: 'grid',
    styles: {
      fontSize: 6.8,
      cellPadding: 1.7,
      halign: 'right',
      textColor: SLATE_700,
      lineColor: BORDER_SLATE,
      lineWidth: 0.2,
    },
    headStyles: {
      fillColor: AMBER_HEADER,
      textColor: SLATE_900,
      fontStyle: 'bold',
      halign: 'center',
    },
    columnStyles: {
      0: { halign: 'left', fontStyle: 'bold', cellWidth: 30, fillColor: [248, 250, 252] },
    },
    didParseCell: (data) => {
      if (data.section === 'body' && data.row.index >= 2 && data.column.index > 0) {
        const raw = String(data.cell.raw ?? '').trim();
        if (raw.startsWith('-')) {
          data.cell.styles.textColor = ROSE;
          data.cell.styles.fontStyle = 'bold';
        } else if (raw.startsWith('+')) {
          data.cell.styles.textColor = EMERALD;
          data.cell.styles.fontStyle = 'bold';
        }
      }
    },
  });
}

function drawMtdYtdPage(doc: jsPDF, input: ExportSalesPerformPdfInput, startY: number): void {
  const margin = 12;
  const { period, storeGroupSummaries, unit } = input;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(...SLATE_500);
  doc.text(
    `Periode MTD ${formatDateID(period.mtdStartISO)} s.d. ${formatDateID(period.mtdEndISO)} · Pembanding ${period.lmMonthLabel} & ${period.ly2YearLabel}–${period.ly1YearLabel}`,
    margin,
    startY + 1
  );

  const head = [
    [
      { content: 'KETERANGAN', rowSpan: 2, styles: { valign: 'middle', halign: 'left' } },
      { content: 'DESC', rowSpan: 2, styles: { valign: 'middle', halign: 'center' } },
      {
        content: `MTD (Month-to-Date · ${period.currMonthLabel})`,
        colSpan: 8,
        styles: { halign: 'center' },
      },
      {
        content: `YTD (Year-to-Date · ${period.currYearLabel} s.d. ${period.currMonthLabel})`,
        colSpan: 6,
        styles: { halign: 'center' },
      },
    ],
    [
      period.ly2MonthLabel,
      period.ly1MonthLabel,
      period.lmMonthLabel,
      period.currMonthLabel,
      'Target',
      '%ACH',
      'Grt LM',
      'Grt LY',
      period.ly2YearLabel,
      period.ly1YearLabel,
      period.currYearLabel,
      'Target',
      '%ACH',
      'Grt LY',
    ],
  ];

  const body: Array<Array<string | { content: string; rowSpan?: number; styles?: Record<string, unknown> }>> = [];

  storeGroupSummaries.forEach((grp) => {
    const gmLy2 = calcGmPct(grp.mtdLy2Gp, grp.mtdLy2Ns);
    const gmLy1 = calcGmPct(grp.mtdLy1Gp, grp.mtdLy1Ns);
    const gmLm = calcGmPct(grp.mtdLmGp, grp.mtdLmNs);
    const gmCm = calcGmPct(grp.mtdCmGp, grp.mtdCmNs);
    const gmTgt = calcGmPct(grp.mtdTargetGp, grp.mtdTargetNs);

    const ytdGmPrev2 = calcGmPct(grp.ytdPrev2Gp, grp.ytdPrev2Ns);
    const ytdGmPrev1 = calcGmPct(grp.ytdPrev1Gp, grp.ytdPrev1Ns);
    const ytdGmCurr = calcGmPct(grp.ytdCurrGp, grp.ytdCurrNs);
    const ytdGmTgt = calcGmPct(grp.ytdTargetGp, grp.ytdTargetNs);

    body.push([
      {
        content: grp.label,
        rowSpan: 3,
        styles: { valign: 'middle', halign: 'left', fontStyle: 'bold', fillColor: [248, 250, 252] },
      },
      { content: 'NS', styles: { halign: 'center', fontStyle: 'bold' } },
      grp.mtdLy2Ns > 0 ? formatReportAmount(grp.mtdLy2Ns, unit) : '-',
      grp.mtdLy1Ns > 0 ? formatReportAmount(grp.mtdLy1Ns, unit) : '-',
      formatReportAmount(grp.mtdLmNs, unit),
      { content: formatReportAmount(grp.mtdCmNs, unit), styles: { fontStyle: 'bold' } },
      formatReportAmount(grp.mtdTargetNs, unit),
      `${calcAchPct(grp.mtdCmNs, grp.mtdTargetNs).toFixed(1)}%`,
      fmtGrowth(calcGrowthPct(grp.mtdCmNs, grp.mtdLmNs)),
      fmtGrowth(calcGrowthPct(grp.mtdCmNs, grp.mtdLy1Ns)),
      grp.ytdPrev2Ns > 0 ? formatReportAmount(grp.ytdPrev2Ns, unit) : '-',
      grp.ytdPrev1Ns > 0 ? formatReportAmount(grp.ytdPrev1Ns, unit) : '-',
      { content: formatReportAmount(grp.ytdCurrNs, unit), styles: { fontStyle: 'bold' } },
      formatReportAmount(grp.ytdTargetNs, unit),
      `${calcAchPct(grp.ytdCurrNs, grp.ytdTargetNs).toFixed(1)}%`,
      fmtGrowth(calcGrowthPct(grp.ytdCurrNs, grp.ytdPrev1Ns)),
    ]);

    body.push([
      { content: 'GP', styles: { halign: 'center', fontStyle: 'bold' } },
      grp.mtdLy2Gp > 0 ? formatReportAmount(grp.mtdLy2Gp, unit) : '-',
      grp.mtdLy1Gp > 0 ? formatReportAmount(grp.mtdLy1Gp, unit) : '-',
      formatReportAmount(grp.mtdLmGp, unit),
      { content: formatReportAmount(grp.mtdCmGp, unit), styles: { fontStyle: 'bold' } },
      formatReportAmount(grp.mtdTargetGp, unit),
      `${calcAchPct(grp.mtdCmGp, grp.mtdTargetGp).toFixed(1)}%`,
      fmtGrowth(calcGrowthPct(grp.mtdCmGp, grp.mtdLmGp)),
      fmtGrowth(calcGrowthPct(grp.mtdCmGp, grp.mtdLy1Gp)),
      grp.ytdPrev2Gp > 0 ? formatReportAmount(grp.ytdPrev2Gp, unit) : '-',
      grp.ytdPrev1Gp > 0 ? formatReportAmount(grp.ytdPrev1Gp, unit) : '-',
      { content: formatReportAmount(grp.ytdCurrGp, unit), styles: { fontStyle: 'bold' } },
      formatReportAmount(grp.ytdTargetGp, unit),
      `${calcAchPct(grp.ytdCurrGp, grp.ytdTargetGp).toFixed(1)}%`,
      fmtGrowth(calcGrowthPct(grp.ytdCurrGp, grp.ytdPrev1Gp)),
    ]);

    body.push([
      { content: '%GM', styles: { halign: 'center', fontStyle: 'bold', fillColor: [248, 250, 252] } },
      { content: grp.mtdLy2Ns > 0 ? `${gmLy2.toFixed(2)}%` : '-', styles: { fillColor: [248, 250, 252] } },
      { content: grp.mtdLy1Ns > 0 ? `${gmLy1.toFixed(2)}%` : '-', styles: { fillColor: [248, 250, 252] } },
      { content: `${gmLm.toFixed(2)}%`, styles: { fillColor: [248, 250, 252] } },
      {
        content: `${gmCm.toFixed(2)}%`,
        styles: { fontStyle: 'bold', textColor: INDIGO, fillColor: [248, 250, 252] },
      },
      { content: `${gmTgt.toFixed(2)}%`, styles: { fillColor: [248, 250, 252] } },
      { content: `${calcAchPct(gmCm, gmTgt).toFixed(1)}%`, styles: { fillColor: [248, 250, 252] } },
      {
        content: fmtGrowth(gmLm > 0 ? gmCm - gmLm : null),
        styles: { fillColor: [248, 250, 252] },
      },
      {
        content: fmtGrowth(gmLy1 > 0 ? gmCm - gmLy1 : null),
        styles: { fillColor: [248, 250, 252] },
      },
      {
        content: grp.ytdPrev2Ns > 0 ? `${ytdGmPrev2.toFixed(2)}%` : '-',
        styles: { fillColor: [248, 250, 252] },
      },
      {
        content: grp.ytdPrev1Ns > 0 ? `${ytdGmPrev1.toFixed(2)}%` : '-',
        styles: { fillColor: [248, 250, 252] },
      },
      {
        content: `${ytdGmCurr.toFixed(2)}%`,
        styles: { fontStyle: 'bold', textColor: INDIGO, fillColor: [248, 250, 252] },
      },
      { content: `${ytdGmTgt.toFixed(2)}%`, styles: { fillColor: [248, 250, 252] } },
      {
        content: `${calcAchPct(ytdGmCurr, ytdGmTgt).toFixed(1)}%`,
        styles: { fillColor: [248, 250, 252] },
      },
      {
        content: fmtGrowth(ytdGmPrev1 > 0 ? ytdGmCurr - ytdGmPrev1 : null),
        styles: { fillColor: [248, 250, 252] },
      },
    ]);
  });

  const growthCols = new Set([8, 9, 15]);

  autoTable(doc, {
    startY: startY + 5,
    margin: { left: margin, right: margin },
    head: head as never,
    body: body as never,
    theme: 'grid',
    styles: {
      fontSize: unit === 'full' ? 6.1 : 7.3,
      cellPadding: unit === 'full' ? 1.8 : 2.3,
      halign: 'right',
      textColor: SLATE_700,
      lineColor: BORDER_SLATE,
      lineWidth: 0.22,
    },
    headStyles: {
      fillColor: AMBER_HEADER,
      textColor: SLATE_900,
      fontStyle: 'bold',
      halign: 'right',
    },
    didParseCell: (data) => {
      if (data.section === 'head' && data.row.index === 1) {
        data.cell.styles.fillColor = AMBER_SUB;
      }
      applyGrowthColor(data, growthCols);
    },
  });
}

function drawDetailSalesPage(doc: jsPDF, input: ExportSalesPerformPdfInput, startY: number): void {
  const margin = 12;
  const { detailSales, unit } = input;
  const { groupBy, ly2MonthLabel, ly1MonthLabel, lmMonthLabel, currMonthLabel, rows, grandTotal } =
    detailSales;

  const firstColTitle =
    groupBy === 'dept'
      ? 'DEPARTMENT'
      : groupBy === 'subdept'
        ? 'SUBDEPARTMENT'
        : groupBy === 'category'
          ? 'CATEGORY'
          : groupBy === 'subcategory'
            ? 'SUBCATEGORY'
            : 'ITEM';

  const head = [
    [
      { content: firstColTitle, rowSpan: 2, styles: { valign: 'middle', halign: 'center' } },
      { content: '%Cont NS', rowSpan: 2, styles: { valign: 'middle', halign: 'center' } },
      { content: 'NS (Net Sales)', colSpan: 8, styles: { halign: 'center' } },
      { content: 'GP (Gross Profit)', colSpan: 8, styles: { halign: 'center' } },
      { content: '%GM (Gross Margin)', colSpan: 8, styles: { halign: 'center' } },
    ],
    [
      ly2MonthLabel,
      ly1MonthLabel,
      lmMonthLabel,
      currMonthLabel,
      'Trgt',
      'Grt LM',
      'Grt LY',
      'ACHV.',
      ly2MonthLabel,
      ly1MonthLabel,
      lmMonthLabel,
      currMonthLabel,
      'Trgt',
      'Grt LM',
      'Grt LY',
      'ACHV.',
      ly2MonthLabel,
      ly1MonthLabel,
      lmMonthLabel,
      currMonthLabel,
      'Trgt',
      'Grt LM',
      'Grt LY',
      'ACHV.',
    ],
  ];

  const toRow = (r: SalesDetailRow) => [
    r.label,
    `${r.contNs.toFixed(2)}%`,
    formatReportAmount(r.nsLy2, unit, 1, false),
    formatReportAmount(r.nsLy1, unit, 1, false),
    formatReportAmount(r.nsLm, unit, 1, false),
    formatReportAmount(r.nsCm, unit, 1, false),
    formatReportAmount(r.nsTrgt, unit, 1, false),
    fmtGrowth(r.nsGrtLm),
    fmtGrowth(r.nsGrtLy),
    `${r.nsAchv.toFixed(1)}%`,
    formatReportAmount(r.gpLy2, unit, 1, false),
    formatReportAmount(r.gpLy1, unit, 1, false),
    formatReportAmount(r.gpLm, unit, 1, false),
    formatReportAmount(r.gpCm, unit, 1, false),
    formatReportAmount(r.gpTrgt, unit, 1, false),
    fmtGrowth(r.gpGrtLm),
    fmtGrowth(r.gpGrtLy),
    `${r.gpAchv.toFixed(1)}%`,
    `${r.gmLy2.toFixed(2)}%`,
    `${r.gmLy1.toFixed(2)}%`,
    `${r.gmLm.toFixed(2)}%`,
    `${r.gmCm.toFixed(2)}%`,
    `${r.gmTrgt.toFixed(2)}%`,
    fmtGrowth(r.gmGrtLm, 2),
    fmtGrowth(r.gmGrtLy, 2),
    `${r.gmAchv.toFixed(1)}%`,
  ];

  const body = rows.map(toRow);
  const foot = [toRow(grandTotal)];
  const growthCols = new Set([7, 8, 15, 16, 23, 24]);

  autoTable(doc, {
    startY,
    margin: { left: margin, right: margin },
    head: head as never,
    body,
    foot,
    theme: 'grid',
    showFoot: 'lastPage',
    styles: {
      fontSize: unit === 'full' ? 4.4 : 5.3,
      cellPadding: unit === 'full' ? 0.95 : 1.3,
      halign: 'right',
      textColor: SLATE_700,
      lineColor: BORDER_SLATE,
      lineWidth: 0.2,
    },
    headStyles: {
      fillColor: AMBER_HEADER,
      textColor: SLATE_900,
      fontStyle: 'bold',
      halign: 'center',
    },
    footStyles: {
      fillColor: FOOTER_BG,
      textColor: SLATE_900,
      fontStyle: 'bold',
      halign: 'right',
    },
    columnStyles: {
      0: { halign: 'left', fontStyle: 'bold', cellWidth: unit === 'full' ? 22 : 27 },
      5: { fontStyle: 'bold' },
      13: { fontStyle: 'bold' },
      21: { fontStyle: 'bold', textColor: INDIGO },
    },
    didParseCell: (data) => {
      if (data.section === 'head' && data.row.index === 1) {
        data.cell.styles.fillColor = AMBER_SUB;
      }
      if (data.section === 'foot' && data.column.index === 0) {
        data.cell.styles.halign = 'left';
      }
      applyGrowthColor(data, growthCols);
    },
  });
}

export function exportSalesPerformPDF(input: ExportSalesPerformPdfInput): void {
  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: 'a4',
  });

  // Page 1: KPI Sales Perform + Overall Sales
  const y1 = drawPageHeader(doc, {
    brandName: input.brandName,
    sectionTitle: 'Sales Perform & Overall Sales',
    branchLabel: input.branchLabel,
    startISO: input.startISO,
    endISO: input.endISO,
    unit: input.unit,
    pageNumber: 1,
  });
  const afterKpiY = drawKpiCardsGrid(doc, input, y1);
  drawOverallSalesChartAndTable(doc, input, afterKpiY);

  // Page 2: Ringkasan Totalan MTD & YTD
  doc.addPage();
  const y2 = drawPageHeader(doc, {
    brandName: input.brandName,
    sectionTitle: 'Ringkasan Totalan MTD & YTD',
    branchLabel: input.branchLabel,
    startISO: input.startISO,
    endISO: input.endISO,
    unit: input.unit,
    pageNumber: 2,
  });
  drawMtdYtdPage(doc, input, y2);

  // Page 3: Detail Sales
  doc.addPage();
  const y3 = drawPageHeader(doc, {
    brandName: input.brandName,
    sectionTitle: 'Detail Sales',
    branchLabel: input.branchLabel,
    startISO: input.startISO,
    endISO: input.endISO,
    unit: input.unit,
    pageNumber: 3,
  });
  drawDetailSalesPage(doc, input, y3);

  // Add subtle consistent page footers
  const totalPages = doc.getNumberOfPages();
  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  for (let i = 1; i <= totalPages; i++) {
    doc.setPage(i);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(...SLATE_500);
    doc.text(`${input.brandName} · Laporan Sales Perform`, 12, pageH - 6);
    doc.text(`Halaman ${i} dari ${totalPages}`, pageW - 12, pageH - 6, { align: 'right' });
  }

  doc.save(`Sales-Perform-${input.startISO}_${input.endISO}.pdf`);
}
