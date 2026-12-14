import React, { useMemo, useState } from 'react';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  AlertTriangle,
  Award,
  BarChart3,
  Calendar,
  CheckCircle2,
  Download,
  FileDown,
  TrendingUp,
} from 'lucide-react';
import { exportWorkbookXLSX } from '../../utils/promoMerchEngine';
import {
  KPI_MAX_WEIGHT_PCT,
  KPI_MONTH_NAMES_ID,
  KpiEmployeeSheet,
  KpiTargetUnit,
  computeKpiAcvPct,
  computeKpiAxC,
  formatKpiPeriodLabel,
  getKpiScoreCategory,
} from '../../utils/kpiStorage';

export type KpiReportMode = 'monthly' | 'quarterly' | 'annual';
export type KpiQuarterKey = 'Q1' | 'Q2' | 'Q3' | 'Q4';

const QUARTER_DEFS: Record<
  KpiQuarterKey,
  { label: string; shortLabel: string; months: [number, number, number]; monthShort: [string, string, string] }
> = {
  Q1: { label: 'Q1 (Jan–Mar)', shortLabel: 'Q1', months: [1, 2, 3], monthShort: ['Jan', 'Feb', 'Mar'] },
  Q2: { label: 'Q2 (Apr–Jun)', shortLabel: 'Q2', months: [4, 5, 6], monthShort: ['Apr', 'Mei', 'Jun'] },
  Q3: { label: 'Q3 (Jul–Sep)', shortLabel: 'Q3', months: [7, 8, 9], monthShort: ['Jul', 'Ags', 'Sep'] },
  Q4: { label: 'Q4 (Okt–Des)', shortLabel: 'Q4', months: [10, 11, 12], monthShort: ['Okt', 'Nov', 'Des'] },
};

const ANNUAL_MONTH_COLS = [
  { month: 1, code: '01_JAN' },
  { month: 2, code: '02_FEB' },
  { month: 3, code: '03_MAR' },
  { month: 4, code: '04_APR' },
  { month: 5, code: '05_MEI' },
  { month: 6, code: '06_JUN' },
  { month: 7, code: '07_JUL' },
  { month: 8, code: '08_AGS' },
  { month: 9, code: '09_SEP' },
  { month: 10, code: '10_OKT' },
  { month: 11, code: '11_NOV' },
  { month: 12, code: '12_DES' },
] as const;

const AVAILABLE_YEARS = [2025, 2026, 2027, 2028];

function formatTargetDisplay(val: number, unit: KpiTargetUnit, rawDisplay: string): string {
  if (unit === 'Text') return rawDisplay || '-';
  if (!Number.isFinite(val) || val === 0) return rawDisplay || '0';
  if (unit === 'Rp') return `Rp ${Math.round(val).toLocaleString('id-ID')}`;
  if (unit === '%') return `${val.toLocaleString('id-ID', { maximumFractionDigits: 2 })}%`;
  return `${val.toLocaleString('id-ID', { maximumFractionDigits: 2 })} ${unit}`;
}

function formatAchievementDisplay(val: number | null | undefined, unit: KpiTargetUnit): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  if (unit === 'Rp') return `Rp ${Math.round(val).toLocaleString('id-ID')}`;
  if (unit === '%') return `${val.toLocaleString('id-ID', { maximumFractionDigits: 2 })}%`;
  if (unit === 'Text') return String(val);
  return `${val.toLocaleString('id-ID', { maximumFractionDigits: 2 })} ${unit}`;
}

function formatShortDate(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso.slice(0, 10);
  return d.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' });
}

export interface KpiReportSectionProps {
  sheet: KpiEmployeeSheet;
  employeeName: string;
  employeeUsername: string;
  employeeRoleLabel: string;
  selectedYear: number;
  selectedMonth: number;
  onChangeYear: (yr: number) => void;
  onChangeMonth: (mo: number) => void;
  canExport: boolean;
  pushToast: (msg: string, type?: 'success' | 'info' | 'warning') => void;
}

export const KpiReportSection: React.FC<KpiReportSectionProps> = ({
  sheet,
  employeeName,
  employeeUsername,
  employeeRoleLabel,
  selectedYear,
  selectedMonth,
  onChangeYear,
  onChangeMonth,
  canExport,
  pushToast,
}) => {
  const [reportMode, setReportMode] = useState<KpiReportMode>('monthly');
  const [selectedQuarter, setSelectedQuarter] = useState<KpiQuarterKey>(() => {
    if (selectedMonth <= 3) return 'Q1';
    if (selectedMonth <= 6) return 'Q2';
    if (selectedMonth <= 9) return 'Q3';
    return 'Q4';
  });

  const monthPeriodKey = `${selectedYear}-${String(selectedMonth).padStart(2, '0')}`;
  const monthPeriodLabel = formatKpiPeriodLabel(monthPeriodKey);
  const quarterMeta = QUARTER_DEFS[selectedQuarter];

  // ==================== MODE 1: MONTHLY AGGREGATION ====================
  const monthlyReport = useMemo(() => {
    const rec = sheet.monthly[monthPeriodKey];
    let totalBobot = 0;
    let totalAxC = 0;
    let acvSum = 0;
    let acvCnt = 0;
    let okCount = 0;
    let attentionCount = 0;
    let unscoredCount = 0;

    const rows = sheet.items.map((item, idx) => {
      const entry = rec?.entries?.[item.id];
      const bobot = Number.isFinite(item.bobotPct) ? Math.max(0, item.bobotPct) : 0;
      const score = entry?.tolokUkurScore ?? null;
      const axc = computeKpiAxC(bobot, score);
      const acvPct = computeKpiAcvPct(entry?.totalPencapaian ?? null, item.targetValue);

      totalBobot += bobot;
      totalAxC += axc;
      if (acvPct !== null) {
        acvSum += acvPct;
        acvCnt += 1;
      }
      if (score !== null && score >= 3) okCount += 1;
      else if (score !== null && score > 0) attentionCount += 1;
      else unscoredCount += 1;

      return {
        no: idx + 1,
        item,
        score,
        axc,
        totalPencapaian: entry?.totalPencapaian ?? null,
        acvPct,
        kendala: entry?.kendala || '',
        solusi: entry?.solusi || '',
      };
    });

    return {
      rows,
      totalBobot: Math.round(totalBobot * 100) / 100,
      totalAxC: Math.round(totalAxC * 1000) / 1000,
      avgAcvPct: acvCnt > 0 ? acvSum / acvCnt : null,
      okCount,
      attentionCount,
      unscoredCount,
      category: getKpiScoreCategory(totalAxC),
    };
  }, [sheet.items, sheet.monthly, monthPeriodKey]);

  // ==================== MODE 2: QUARTERLY AGGREGATION (Q1-Q4) ====================
  const quarterlyReport = useMemo(() => {
    const mNums = quarterMeta.months;
    const mKeys = mNums.map((m) => `${selectedYear}-${String(m).padStart(2, '0')}`);

    let totalBobot = 0;
    const monthTotals = mNums.map(() => ({ axc: 0, acvSum: 0, acvCnt: 0, scored: 0 }));

    const rows = sheet.items.map((item, idx) => {
      const bobot = Number.isFinite(item.bobotPct) ? Math.max(0, item.bobotPct) : 0;
      totalBobot += bobot;

      let rowAxcSum = 0;
      let rowAxcCnt = 0;
      let rowAcvSum = 0;
      let rowAcvCnt = 0;
      let lowScoreMonths = 0;
      let okScoreMonths = 0;

      const cells = mKeys.map((pk, mIdx) => {
        const entry = sheet.monthly[pk]?.entries?.[item.id];
        const score = entry?.tolokUkurScore ?? null;
        const axc = computeKpiAxC(bobot, score);
        const acvPct = computeKpiAcvPct(entry?.totalPencapaian ?? null, item.targetValue);

        if (score !== null && score > 0) {
          rowAxcSum += axc;
          rowAxcCnt += 1;
          monthTotals[mIdx].axc += axc;
          monthTotals[mIdx].scored += 1;
          if (score >= 3) okScoreMonths += 1;
          else lowScoreMonths += 1;
        }
        if (acvPct !== null) {
          rowAcvSum += acvPct;
          rowAcvCnt += 1;
          monthTotals[mIdx].acvSum += acvPct;
          monthTotals[mIdx].acvCnt += 1;
        }
        return { periodKey: pk, score, axc, acvPct };
      });

      const avgAxc = rowAxcCnt > 0 ? rowAxcSum / rowAxcCnt : 0;
      const avgAcv = rowAcvCnt > 0 ? rowAcvSum / rowAcvCnt : null;

      let evaluationNote = 'Belum dinilai';
      if (lowScoreMonths >= 2) {
        evaluationNote = `Perhatian berulang (${lowScoreMonths}/3 bln < 3)`;
      } else if (lowScoreMonths === 1) {
        evaluationNote = 'Perlu perbaikan (1 bln < 3)';
      } else if (okScoreMonths === 3) {
        evaluationNote = 'Stabil & memenuhi target (3/3 bln)';
      } else if (okScoreMonths > 0) {
        evaluationNote = `Baik (${okScoreMonths} bln memenuhi)`;
      }

      return {
        no: idx + 1,
        item,
        cells,
        avgAxc,
        avgAcv,
        lowScoreMonths,
        okScoreMonths,
        evaluationNote,
      };
    });

    const activeMonthTotals = monthTotals.filter((mt) => mt.scored > 0);
    const quarterAvgAxC =
      activeMonthTotals.length > 0
        ? activeMonthTotals.reduce((s, mt) => s + mt.axc, 0) / activeMonthTotals.length
        : 0;
    const allAcvRows = rows.filter((r) => r.avgAcv !== null);
    const quarterAvgAcv =
      allAcvRows.length > 0
        ? allAcvRows.reduce((s, r) => s + (r.avgAcv ?? 0), 0) / allAcvRows.length
        : null;

    const mostStable =
      [...rows]
        .filter((r) => r.okScoreMonths > 0)
        .sort((a, b) => b.okScoreMonths - a.okScoreMonths || b.avgAxc - a.avgAxc)[0] ?? null;
    const recurringAttention = rows.filter((r) => r.lowScoreMonths >= 2);

    return {
      rows,
      totalBobot: Math.round(totalBobot * 100) / 100,
      monthTotals,
      quarterAvgAxC: Math.round(quarterAvgAxC * 1000) / 1000,
      quarterAvgAcv,
      mostStable,
      recurringAttention,
      category: getKpiScoreCategory(quarterAvgAxC),
    };
  }, [sheet.items, sheet.monthly, selectedYear, quarterMeta]);

  // ==================== MODE 3: ANNUAL AGGREGATION (01_JAN - 12_DES) ====================
  const annualReport = useMemo(() => {
    let totalBobot = 0;
    const monthTotals = ANNUAL_MONTH_COLS.map(() => ({ axc: 0, acvSum: 0, acvCnt: 0, scored: 0 }));

    const rows = sheet.items.map((item, idx) => {
      const bobot = Number.isFinite(item.bobotPct) ? Math.max(0, item.bobotPct) : 0;
      totalBobot += bobot;

      let rowAxcSum = 0;
      let rowAxcCnt = 0;
      let rowAcvSum = 0;
      let rowAcvCnt = 0;

      const cells = ANNUAL_MONTH_COLS.map((mc, mIdx) => {
        const pk = `${selectedYear}-${String(mc.month).padStart(2, '0')}`;
        const entry = sheet.monthly[pk]?.entries?.[item.id];
        const score = entry?.tolokUkurScore ?? null;
        const axc = computeKpiAxC(bobot, score);
        const acvPct = computeKpiAcvPct(entry?.totalPencapaian ?? null, item.targetValue);

        if (score !== null && score > 0) {
          rowAxcSum += axc;
          rowAxcCnt += 1;
          monthTotals[mIdx].axc += axc;
          monthTotals[mIdx].scored += 1;
        }
        if (acvPct !== null) {
          rowAcvSum += acvPct;
          rowAcvCnt += 1;
          monthTotals[mIdx].acvSum += acvPct;
          monthTotals[mIdx].acvCnt += 1;
        }
        return { periodKey: pk, score, axc, acvPct };
      });

      const avgAxc = rowAxcCnt > 0 ? rowAxcSum / rowAxcCnt : 0;
      const avgAcv = rowAcvCnt > 0 ? rowAcvSum / rowAcvCnt : null;
      const avgScoreRatio = bobot > 0 ? avgAxc / (bobot / 100) : 0;

      return {
        no: idx + 1,
        item,
        cells,
        avgAxc,
        avgAcv,
        scoredMonths: rowAxcCnt,
        avgScoreRatio,
      };
    });

    const activeMonths = monthTotals.filter((mt) => mt.scored > 0);
    const annualFinalAxC =
      activeMonths.length > 0
        ? activeMonths.reduce((s, mt) => s + mt.axc, 0) / activeMonths.length
        : 0;
    const scoredAcvRows = rows.filter((r) => r.avgAcv !== null);
    const annualAvgAcv =
      scoredAcvRows.length > 0
        ? scoredAcvRows.reduce((s, r) => s + (r.avgAcv ?? 0), 0) / scoredAcvRows.length
        : null;

    const scoredRows = rows.filter((r) => r.scoredMonths > 0);
    const bestKpi =
      [...scoredRows].sort(
        (a, b) => b.avgScoreRatio - a.avgScoreRatio || (b.avgAcv ?? 0) - (a.avgAcv ?? 0)
      )[0] ?? null;
    const lowestKpi =
      [...scoredRows].sort(
        (a, b) => a.avgScoreRatio - b.avgScoreRatio || (a.avgAcv ?? 999) - (b.avgAcv ?? 999)
      )[0] ?? null;

    return {
      rows,
      totalBobot: Math.round(totalBobot * 100) / 100,
      monthTotals,
      activeMonthCount: activeMonths.length,
      annualFinalAxC: Math.round(annualFinalAxC * 1000) / 1000,
      annualAvgAcv,
      bestKpi,
      lowestKpi,
      category: getKpiScoreCategory(annualFinalAxC),
    };
  }, [sheet.items, sheet.monthly, selectedYear]);

  // ==================== EXPORT EXCEL ====================
  const handleExportExcel = () => {
    if (reportMode === 'monthly') {
      const rows = monthlyReport.rows.map((r) => ({
        No: r.no,
        'Program Kerja': r.item.programKerja,
        Target: formatTargetDisplay(r.item.targetValue, r.item.targetUnit, r.item.targetDisplay),
        'Tolok Ukur (B)': `5:${r.item.tolokUkur.s5} | 4:${r.item.tolokUkur.s4} | 3:${r.item.tolokUkur.s3} | 2:${r.item.tolokUkur.s2} | 1:${r.item.tolokUkur.s1}`,
        'Bobot (A) %': r.item.bobotPct,
        'Tolok Ukur (C)': r.score ?? '-',
        'A x C': r.score ? Number(r.axc.toFixed(3)) : '-',
        'Total Pencapaian': formatAchievementDisplay(r.totalPencapaian, r.item.targetUnit),
        'Acv%': r.acvPct !== null ? `${r.acvPct.toFixed(1)}%` : '-',
        Kendala: r.kendala,
        Solusi: r.solusi,
      }));
      void exportWorkbookXLSX(`Report_KPI_Perbulan_${employeeUsername}_${monthPeriodKey}.xlsx`, [
        { name: `KPI ${monthPeriodLabel}`, rows },
      ]);
      pushToast(`Report KPI Perbulan (${monthPeriodLabel}) berhasil diekspor ke Excel.`, 'success');
      return;
    }

    if (reportMode === 'quarterly') {
      const rows = quarterlyReport.rows.map((r) => {
        const obj: Record<string, string | number> = {
          No: r.no,
          'Program Kerja': r.item.programKerja,
          'Bobot (A) %': r.item.bobotPct,
        };
        quarterMeta.monthShort.forEach((mLabel, i) => {
          const c = r.cells[i];
          obj[`${mLabel} Acv%`] = c.acvPct !== null ? `${c.acvPct.toFixed(1)}%` : '-';
          obj[`${mLabel} A x C`] = c.score ? Number(c.axc.toFixed(3)) : '-';
        });
        obj[`Rata-Rata ${selectedQuarter} Acv%`] =
          r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-';
        obj[`Rata-Rata ${selectedQuarter} A x C`] = Number(r.avgAxc.toFixed(3));
        obj['Catatan Evaluasi'] = r.evaluationNote;
        return obj;
      });
      void exportWorkbookXLSX(
        `Report_KPI_Perkuartal_${employeeUsername}_${selectedYear}_${selectedQuarter}.xlsx`,
        [{ name: `KPI ${selectedQuarter} ${selectedYear}`, rows }]
      );
      pushToast(
        `Report KPI Perkuartal (${selectedQuarter} ${selectedYear}) berhasil diekspor ke Excel.`,
        'success'
      );
      return;
    }

    const rows = annualReport.rows.map((r) => {
      const obj: Record<string, string | number> = {
        No: r.no,
        'Program Kerja': r.item.programKerja,
        'Target Tahunan': formatTargetDisplay(
          r.item.targetValue,
          r.item.targetUnit,
          r.item.targetDisplay
        ),
        'Bobot (A) %': r.item.bobotPct,
      };
      ANNUAL_MONTH_COLS.forEach((mc, i) => {
        const c = r.cells[i];
        obj[`${mc.code} (Acv% | AxC)`] =
          c.score || c.acvPct !== null
            ? `${c.acvPct !== null ? `${c.acvPct.toFixed(0)}%` : '-'} | ${c.score ? c.axc.toFixed(2) : '-'}`
            : '-';
      });
      obj['Rata-Rata Acv% Setahun'] = r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-';
      obj['Nilai Akhir Terbobot (A x C)'] = Number(r.avgAxc.toFixed(3));
      return obj;
    });
    void exportWorkbookXLSX(`Report_KPI_Pertahun_${employeeUsername}_${selectedYear}.xlsx`, [
      { name: `KPI ${selectedYear}`, rows },
    ]);
    pushToast(`Report KPI Pertahun (${selectedYear}) berhasil diekspor ke Excel.`, 'success');
  };

  // ==================== EXPORT PDF ====================
  const handleExportPdf = () => {
    const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    const titleSuffix =
      reportMode === 'monthly'
        ? `Perbulan — ${monthPeriodLabel}`
        : reportMode === 'quarterly'
          ? `Perkuartal — ${quarterMeta.label} ${selectedYear}`
          : `Pertahun — ${selectedYear} (01_JAN s.d. 12_DES)`;

    doc.setFontSize(13);
    doc.setTextColor(92, 78, 14);
    doc.text(`REPORT KPI — ${titleSuffix}`, 14, 14);

    doc.setFontSize(9);
    doc.setTextColor(90, 90, 90);
    doc.text(
      `Karyawan: ${employeeName} (@${employeeUsername}) · ${employeeRoleLabel} | Status Rencana: ${sheet.approvalStatus.toUpperCase()}`,
      14,
      20
    );

    if (reportMode === 'monthly') {
      doc.text(
        `Total Bobot (A): ${monthlyReport.totalBobot}% | Total Skor (A x C): ${monthlyReport.totalAxC.toFixed(2)} (${monthlyReport.category.label}) | Rata-Rata Acv%: ${
          monthlyReport.avgAcvPct !== null ? `${monthlyReport.avgAcvPct.toFixed(1)}%` : '-'
        } | Memenuhi (>=3): ${monthlyReport.okCount} · Perhatian (<3): ${monthlyReport.attentionCount}`,
        14,
        25
      );

      autoTable(doc, {
        startY: 29,
        styles: { fontSize: 7.5, cellPadding: 1.8 },
        headStyles: { fillColor: [92, 78, 14], textColor: [255, 255, 255] },
        head: [
          [
            'No',
            'Program Kerja',
            'Target',
            'Bobot (A)',
            'Skor (C)',
            'A x C',
            'Total Pencapaian',
            'Acv%',
            'Kendala',
            'Solusi',
          ],
        ],
        body: [
          ...monthlyReport.rows.map((r) => [
            String(r.no),
            r.item.programKerja || '-',
            formatTargetDisplay(r.item.targetValue, r.item.targetUnit, r.item.targetDisplay),
            `${r.item.bobotPct}%`,
            r.score !== null ? String(r.score) : '-',
            r.score !== null ? r.axc.toFixed(2) : '-',
            formatAchievementDisplay(r.totalPencapaian, r.item.targetUnit),
            r.acvPct !== null ? `${r.acvPct.toFixed(1)}%` : '-',
            r.kendala || '-',
            r.solusi || '-',
          ]),
          [
            '',
            'TOTAL / REKAP',
            '',
            `${monthlyReport.totalBobot}%`,
            '-',
            monthlyReport.totalAxC.toFixed(2),
            '-',
            monthlyReport.avgAcvPct !== null ? `${monthlyReport.avgAcvPct.toFixed(1)}%` : '-',
            '',
            monthlyReport.category.label,
          ],
        ],
      });
      doc.save(`Report_KPI_Perbulan_${employeeUsername}_${monthPeriodKey}.pdf`);
      pushToast(`PDF Report KPI Perbulan (${monthPeriodLabel}) berhasil diunduh.`, 'success');
      return;
    }

    if (reportMode === 'quarterly') {
      doc.text(
        `Total Bobot (A): ${quarterlyReport.totalBobot}% | Rata-Rata Kuartal (A x C): ${quarterlyReport.quarterAvgAxC.toFixed(2)} (${quarterlyReport.category.label}) | Acv% Kuartal: ${
          quarterlyReport.quarterAvgAcv !== null
            ? `${quarterlyReport.quarterAvgAcv.toFixed(1)}%`
            : '-'
        }`,
        14,
        25
      );

      autoTable(doc, {
        startY: 29,
        styles: { fontSize: 7.5, cellPadding: 1.8 },
        headStyles: { fillColor: [92, 78, 14], textColor: [255, 255, 255] },
        head: [
          [
            'No',
            'Program Kerja',
            'Bobot (A)',
            `${quarterMeta.monthShort[0]} (Acv% | AxC)`,
            `${quarterMeta.monthShort[1]} (Acv% | AxC)`,
            `${quarterMeta.monthShort[2]} (Acv% | AxC)`,
            `Rata-Rata ${selectedQuarter} (Acv% | AxC)`,
            'Catatan Evaluasi',
          ],
        ],
        body: [
          ...quarterlyReport.rows.map((r) => [
            String(r.no),
            r.item.programKerja || '-',
            `${r.item.bobotPct}%`,
            ...r.cells.map(
              (c) =>
                `${c.acvPct !== null ? `${c.acvPct.toFixed(0)}%` : '-'} | ${c.score ? c.axc.toFixed(2) : '-'}`
            ),
            `${r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-'} | ${r.avgAxc.toFixed(2)}`,
            r.evaluationNote,
          ]),
          [
            '',
            `TOTAL ${selectedQuarter}`,
            `${quarterlyReport.totalBobot}%`,
            ...quarterlyReport.monthTotals.map((mt) =>
              mt.scored > 0
                ? `${mt.acvCnt > 0 ? `${(mt.acvSum / mt.acvCnt).toFixed(0)}%` : '-'} | ${mt.axc.toFixed(2)}`
                : '-'
            ),
            `${quarterlyReport.quarterAvgAcv !== null ? `${quarterlyReport.quarterAvgAcv.toFixed(1)}%` : '-'} | ${quarterlyReport.quarterAvgAxC.toFixed(2)}`,
            quarterlyReport.category.label,
          ],
        ],
      });
      doc.save(`Report_KPI_Perkuartal_${employeeUsername}_${selectedYear}_${selectedQuarter}.pdf`);
      pushToast(
        `PDF Report KPI Perkuartal (${selectedQuarter} ${selectedYear}) berhasil diunduh.`,
        'success'
      );
      return;
    }

    doc.text(
      `Total Bobot (A): ${annualReport.totalBobot}% | Nilai Akhir Tahunan (A x C): ${annualReport.annualFinalAxC.toFixed(2)} (${annualReport.category.label}) | Acv% YTD: ${
        annualReport.annualAvgAcv !== null ? `${annualReport.annualAvgAcv.toFixed(1)}%` : '-'
      }`,
      14,
      25
    );

    autoTable(doc, {
      startY: 29,
      styles: { fontSize: 6.5, cellPadding: 1.4 },
      headStyles: { fillColor: [92, 78, 14], textColor: [255, 255, 255] },
      head: [
        [
          'No',
          'Program Kerja',
          'Target',
          'Bobot',
          ...ANNUAL_MONTH_COLS.map((m) => m.code),
          'Avg Acv%',
          'Nilai Akhir',
        ],
      ],
      body: [
        ...annualReport.rows.map((r) => [
          String(r.no),
          r.item.programKerja || '-',
          formatTargetDisplay(r.item.targetValue, r.item.targetUnit, r.item.targetDisplay),
          `${r.item.bobotPct}%`,
          ...r.cells.map((c) => (c.score ? c.axc.toFixed(2) : '-')),
          r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-',
          r.avgAxc.toFixed(2),
        ]),
        [
          '',
          `TOTAL ${selectedYear}`,
          '',
          `${annualReport.totalBobot}%`,
          ...annualReport.monthTotals.map((mt) => (mt.scored > 0 ? mt.axc.toFixed(2) : '-')),
          annualReport.annualAvgAcv !== null ? `${annualReport.annualAvgAcv.toFixed(1)}%` : '-',
          annualReport.annualFinalAxC.toFixed(2),
        ],
      ],
    });
    doc.save(`Report_KPI_Pertahun_${employeeUsername}_${selectedYear}.pdf`);
    pushToast(`PDF Report KPI Pertahun (${selectedYear}) berhasil diunduh.`, 'success');
  };

  return (
    <div className="space-y-4">
      {/* Report Mode Switcher + Mode-Specific Period Filter + Export Excel/PDF */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 shadow-xs flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {/* 3 Mode Tabs */}
          <div className="inline-flex items-center p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            {(
              [
                { id: 'monthly', label: 'Perbulan' },
                { id: 'quarterly', label: 'Perkuartal' },
                { id: 'annual', label: 'Pertahun' },
              ] as Array<{ id: KpiReportMode; label: string }>
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setReportMode(tab.id)}
                className={`px-3 py-1.5 rounded-lg font-bold transition-colors whitespace-nowrap cursor-pointer ${
                  reportMode === tab.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950 shadow-2xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {/* Mode-Specific Period Picker */}
          <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs">
            <Calendar className="w-3.5 h-3.5 text-[#7A6A22] dark:text-[#F9A602] shrink-0" />
            <select
              value={selectedYear}
              onChange={(e) => onChangeYear(Number(e.target.value))}
              aria-label="Pilih Tahun Report KPI"
              className="bg-transparent font-bold text-[#5C4E0E] dark:text-white focus:outline-none cursor-pointer"
            >
              {AVAILABLE_YEARS.map((yr) => (
                <option
                  key={yr}
                  value={yr}
                  className="bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                >
                  {yr}
                </option>
              ))}
            </select>

            {reportMode === 'monthly' && (
              <select
                value={selectedMonth}
                onChange={(e) => onChangeMonth(Number(e.target.value))}
                aria-label="Pilih Bulan Report KPI"
                className="bg-transparent font-bold text-[#5C4E0E] dark:text-white border-l border-[#DDD5B8] dark:border-slate-700 pl-1.5 focus:outline-none cursor-pointer"
              >
                {KPI_MONTH_NAMES_ID.map((mName, idx) => (
                  <option
                    key={mName}
                    value={idx + 1}
                    className="bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {mName}
                  </option>
                ))}
              </select>
            )}

            {reportMode === 'quarterly' && (
              <select
                value={selectedQuarter}
                onChange={(e) => setSelectedQuarter(e.target.value as KpiQuarterKey)}
                aria-label="Pilih Kuartal Report KPI"
                className="bg-transparent font-bold text-[#5C4E0E] dark:text-white border-l border-[#DDD5B8] dark:border-slate-700 pl-1.5 focus:outline-none cursor-pointer"
              >
                {(Object.keys(QUARTER_DEFS) as KpiQuarterKey[]).map((qk) => (
                  <option
                    key={qk}
                    value={qk}
                    className="bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                  >
                    {QUARTER_DEFS[qk].label}
                  </option>
                ))}
              </select>
            )}
          </div>
        </div>

        {/* Export Excel & PDF Buttons */}
        {canExport && (
          <div className="flex flex-wrap items-center gap-2 no-print">
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#5C4E0E] hover:bg-[#493E0B] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Excel</span>
            </button>
            <button
              type="button"
              onClick={handleExportPdf}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-xs font-bold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
            >
              <FileDown className="w-3.5 h-3.5 text-rose-600 dark:text-rose-400" />
              <span>Export PDF</span>
            </button>
          </div>
        )}
      </div>

      {/* ==================== MODE 1: PERBULAN ==================== */}
      {reportMode === 'monthly' && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Total Bobot (Σ A)
              </div>
              <div className="mt-1 flex items-baseline gap-1.5">
                <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                  {monthlyReport.totalBobot.toLocaleString('id-ID', { maximumFractionDigits: 2 })}%
                </span>
                <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
                  / {KPI_MAX_WEIGHT_PCT}%
                </span>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Total Skor (Σ A × C)
              </div>
              <div className="mt-1 flex items-center gap-2">
                <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                  {monthlyReport.totalAxC.toFixed(2)}
                </span>
                <span
                  className={`px-2 py-0.5 rounded-full border text-[10px] font-bold ${monthlyReport.category.badgeClass}`}
                >
                  {monthlyReport.category.label}
                </span>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Rata-Rata Pencapaian (Acv%)
              </div>
              <div className="mt-1 text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                {monthlyReport.avgAcvPct !== null ? `${monthlyReport.avgAcvPct.toFixed(1)}%` : '-'}
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Status KPI ({monthPeriodLabel})
              </div>
              <div className="mt-1.5 flex items-center gap-3 text-xs font-bold font-mono-num">
                <span className="inline-flex items-center gap-1 text-emerald-700 dark:text-emerald-400">
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  {monthlyReport.okCount} Memenuhi (≥3)
                </span>
                <span className="inline-flex items-center gap-1 text-rose-600 dark:text-rose-400">
                  <AlertTriangle className="w-3.5 h-3.5" />
                  {monthlyReport.attentionCount} Perhatian (&lt;3)
                </span>
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <BarChart3 className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
                <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                  Report KPI Perbulan — {monthPeriodLabel}
                </h2>
                <span className="px-2 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300">
                  {employeeName}
                </span>
              </div>
            </div>

            <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-max min-w-full text-[11px] border-separate border-spacing-0">
                <thead>
                  <tr>
                    <th
                      colSpan={5}
                      className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold text-center py-2 px-3 border-b border-r border-[#C9BE98] dark:border-slate-700 uppercase"
                    >
                      RENCANA KINERJA
                    </th>
                    <th
                      colSpan={6}
                      className="bg-[#E8E2CC] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-200 font-bold text-center py-2 px-3 border-b border-[#C9BE98] dark:border-slate-700 uppercase"
                    >
                      PENCAPAIAN {monthPeriodLabel}
                    </th>
                  </tr>
                  <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-bold">
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-center">No</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left min-w-[180px]">Program Kerja</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left whitespace-nowrap">Target</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left min-w-[160px]">Tolok Ukur (B)</th>
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">Bobot (A)</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-center whitespace-nowrap">Tolok Ukur (C)</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">A × C</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">Total Pencapaian</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">Acv%</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left min-w-[140px]">Kendala</th>
                    <th className="border-b border-[#E8E2CC] dark:border-slate-700 px-2.5 py-2 text-left min-w-[140px]">Solusi</th>
                  </tr>
                </thead>
                <tbody>
                  {monthlyReport.rows.map((r) => (
                    <tr key={r.item.id} className="align-top hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40">
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-center font-mono-num font-bold">{r.no}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 font-semibold text-[#5C4E0E] dark:text-white">{r.item.programKerja || '-'}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 font-mono-num font-semibold whitespace-nowrap">
                        {formatTargetDisplay(r.item.targetValue, r.item.targetUnit, r.item.targetDisplay)}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-[10px] space-y-0.5 text-[#5C4E0E] dark:text-slate-300">
                        <div><strong>5:</strong> {r.item.tolokUkur.s5}</div>
                        <div><strong>4:</strong> {r.item.tolokUkur.s4}</div>
                        <div><strong>3:</strong> {r.item.tolokUkur.s3}</div>
                        <div><strong>2:</strong> {r.item.tolokUkur.s2}</div>
                        <div><strong>1:</strong> {r.item.tolokUkur.s1}</div>
                      </td>
                      <td className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num font-bold whitespace-nowrap">{r.item.bobotPct}%</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-center font-mono-num font-bold">
                        <span
                          className={`inline-flex items-center justify-center min-w-[24px] h-6 px-1.5 rounded-lg ${
                            r.score === null
                              ? 'bg-slate-100 text-slate-400 dark:bg-slate-800'
                              : r.score >= 3
                                ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                                : 'bg-rose-50 text-rose-700 dark:bg-rose-950/60 dark:text-rose-300'
                          }`}
                        >
                          {r.score ?? '-'}
                        </span>
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold bg-[#FAF5E4]/50 dark:bg-slate-800/50 text-[#5C4E0E] dark:text-amber-300">
                        {r.score !== null ? r.axc.toFixed(2) : '-'}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-semibold whitespace-nowrap">
                        {formatAchievementDisplay(r.totalPencapaian, r.item.targetUnit)}
                      </td>
                      <td
                        className={`border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold whitespace-nowrap ${
                          r.acvPct === null
                            ? 'text-slate-400'
                            : r.acvPct >= 100
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : r.acvPct >= 90
                                ? 'text-amber-700 dark:text-amber-400'
                                : 'text-rose-600 dark:text-rose-400'
                        }`}
                      >
                        {r.acvPct !== null ? `${r.acvPct.toFixed(1)}%` : '-'}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 whitespace-pre-wrap text-[#5C4E0E] dark:text-slate-300">{r.kendala || '-'}</td>
                      <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 whitespace-pre-wrap text-[#5C4E0E] dark:text-slate-300">{r.solusi || '-'}</td>
                    </tr>
                  ))}
                  {monthlyReport.rows.length === 0 && (
                    <tr>
                      <td colSpan={11} className="py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400">
                        Belum ada data KPI untuk {employeeName} tahun {selectedYear}.
                      </td>
                    </tr>
                  )}
                </tbody>
                {monthlyReport.rows.length > 0 && (
                  <tfoot>
                    <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 font-bold text-[#5C4E0E] dark:text-white">
                      <td colSpan={4} className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right uppercase">
                        TOTAL / REKAP
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {monthlyReport.totalBobot}%
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-center">-</td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num text-[#5C4E0E] dark:text-amber-300">
                        {monthlyReport.totalAxC.toFixed(2)}
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right">-</td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {monthlyReport.avgAcvPct !== null ? `${monthlyReport.avgAcvPct.toFixed(1)}%` : '-'}
                      </td>
                      <td colSpan={2} className="border-t border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                        <span className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-bold ${monthlyReport.category.badgeClass}`}>
                          Kategori: {monthlyReport.category.label}
                        </span>
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        </>
      )}

      {/* ==================== MODE 2: PERKUARTAL (Q1-Q4) ==================== */}
      {reportMode === 'quarterly' && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Skor Kuartal {selectedQuarter} (A × C)
              </div>
              <div className="mt-1 flex items-center gap-2">
                <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                  {quarterlyReport.quarterAvgAxC.toFixed(2)}
                </span>
                <span className={`px-2 py-0.5 rounded-full border text-[10px] font-bold ${quarterlyReport.category.badgeClass}`}>
                  {quarterlyReport.category.label}
                </span>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Rata-Rata Acv% ({selectedQuarter})
              </div>
              <div className="mt-1 text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                {quarterlyReport.quarterAvgAcv !== null
                  ? `${quarterlyReport.quarterAvgAcv.toFixed(1)}%`
                  : '-'}
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-emerald-700 dark:text-emerald-400">
                KPI Paling Stabil
              </div>
              <div
                className="mt-1 text-xs font-bold text-[#5C4E0E] dark:text-white truncate"
                title={quarterlyReport.mostStable?.item.programKerja || '-'}
              >
                {quarterlyReport.mostStable?.item.programKerja || '-'}
              </div>
              {quarterlyReport.mostStable && (
                <div className="text-[10px] font-mono-num text-emerald-700 dark:text-emerald-400 mt-0.5">
                  {quarterlyReport.mostStable.okScoreMonths}/3 bln ≥3 · Avg A×C{' '}
                  {quarterlyReport.mostStable.avgAxc.toFixed(2)}
                </div>
              )}
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-rose-600 dark:text-rose-400">
                Perlu Perhatian Berulang
              </div>
              <div className="mt-1 text-2xl font-bold font-mono-num text-rose-600 dark:text-rose-400">
                {quarterlyReport.recurringAttention.length}{' '}
                <span className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">KPI</span>
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
            <div className="flex items-center gap-2">
              <TrendingUp className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Matriks KPI Perkuartal — {quarterMeta.label} {selectedYear}
              </h2>
              <span className="px-2 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300">
                {employeeName}
              </span>
            </div>

            <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-max min-w-full text-[11px] border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold">
                    <th rowSpan={2} className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-center">No</th>
                    <th rowSpan={2} className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left min-w-[200px]">Program Kerja</th>
                    <th rowSpan={2} className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">Bobot (A)</th>
                    {quarterMeta.monthShort.map((mLabel) => (
                      <th
                        key={mLabel}
                        colSpan={2}
                        className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center"
                      >
                        {mLabel} {String(selectedYear).slice(-2)}
                      </th>
                    ))}
                    <th
                      colSpan={2}
                      className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-1.5 text-center bg-[#E8E2CC] dark:bg-indigo-950/60"
                    >
                      Rata-Rata {selectedQuarter}
                    </th>
                    <th rowSpan={2} className="border-b border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left min-w-[175px]">
                      Catatan Evaluasi
                    </th>
                  </tr>
                  <tr className="bg-[#FAF5E4] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-bold">
                    {quarterMeta.monthShort.map((mLabel) => (
                      <React.Fragment key={`sub-${mLabel}`}>
                        <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap">Acv%</th>
                        <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap">A × C</th>
                      </React.Fragment>
                    ))}
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap">Acv%</th>
                    <th className="border-b border-r border-[#E8E2CC] dark:border-slate-700 px-2 py-1.5 text-right whitespace-nowrap">A × C</th>
                  </tr>
                </thead>
                <tbody>
                  {quarterlyReport.rows.map((r) => (
                    <tr key={r.item.id} className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40">
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-center font-mono-num font-bold">{r.no}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white">{r.item.programKerja || '-'}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold">{r.item.bobotPct}%</td>
                      {r.cells.map((c) => (
                        <React.Fragment key={c.periodKey}>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num">
                            {c.acvPct !== null ? `${c.acvPct.toFixed(1)}%` : '-'}
                          </td>
                          <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 bg-[#FAF5E4]/35 dark:bg-slate-800/30">
                            {c.score ? c.axc.toFixed(2) : '-'}
                          </td>
                        </React.Fragment>
                      ))}
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold bg-[#FAF5E4]/60 dark:bg-indigo-950/20">
                        {r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-'}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 bg-[#FAF5E4]/60 dark:bg-indigo-950/20">
                        {r.avgAxc > 0 ? r.avgAxc.toFixed(2) : '-'}
                      </td>
                      <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-3 py-2">
                        <span
                          className={`inline-flex px-2 py-0.5 rounded-full text-[10px] font-semibold ${
                            r.lowScoreMonths >= 2
                              ? 'bg-rose-50 text-rose-700 dark:bg-rose-950/60 dark:text-rose-300'
                              : r.okScoreMonths === 3
                                ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                                : 'bg-[#FAF5E4] text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-300'
                          }`}
                        >
                          {r.evaluationNote}
                        </span>
                      </td>
                    </tr>
                  ))}
                  {quarterlyReport.rows.length === 0 && (
                    <tr>
                      <td colSpan={12} className="py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400">
                        Belum ada data KPI untuk {employeeName} tahun {selectedYear}.
                      </td>
                    </tr>
                  )}
                </tbody>
                {quarterlyReport.rows.length > 0 && (
                  <tfoot>
                    <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 font-bold text-[#5C4E0E] dark:text-white">
                      <td colSpan={2} className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right uppercase">
                        TOTAL {selectedQuarter}
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {quarterlyReport.totalBobot}%
                      </td>
                      {quarterlyReport.monthTotals.map((mt, idx) => (
                        <React.Fragment key={`ft-${idx}`}>
                          <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                            {mt.acvCnt > 0 ? `${(mt.acvSum / mt.acvCnt).toFixed(1)}%` : '-'}
                          </td>
                          <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num text-[#5C4E0E] dark:text-amber-300">
                            {mt.scored > 0 ? mt.axc.toFixed(2) : '-'}
                          </td>
                        </React.Fragment>
                      ))}
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {quarterlyReport.quarterAvgAcv !== null
                          ? `${quarterlyReport.quarterAvgAcv.toFixed(1)}%`
                          : '-'}
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num text-[#5C4E0E] dark:text-amber-300">
                        {quarterlyReport.quarterAvgAxC.toFixed(2)}
                      </td>
                      <td className="border-t border-[#C9BE98] dark:border-slate-700 px-3 py-2.5">
                        <span className={`inline-flex px-2 py-0.5 rounded-full border text-[10px] font-bold ${quarterlyReport.category.badgeClass}`}>
                          {quarterlyReport.category.label}
                        </span>
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        </>
      )}

      {/* ==================== MODE 3: PERTAHUN (01_JAN - 12_DES) ==================== */}
      {reportMode === 'annual' && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Skor Akhir Tahunan (A × C)
              </div>
              <div className="mt-1 flex items-center gap-2">
                <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                  {annualReport.annualFinalAxC.toFixed(2)}
                </span>
                <span className={`px-2 py-0.5 rounded-full border text-[10px] font-bold ${annualReport.category.badgeClass}`}>
                  {annualReport.category.label}
                </span>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400">
                Acv% Tahunan (YTD {selectedYear})
              </div>
              <div className="mt-1 flex items-baseline gap-1.5">
                <span className="text-2xl font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                  {annualReport.annualAvgAcv !== null
                    ? `${annualReport.annualAvgAcv.toFixed(1)}%`
                    : '-'}
                </span>
                <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
                  ({annualReport.activeMonthCount}/12 bln)
                </span>
              </div>
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-emerald-700 dark:text-emerald-400">
                KPI Terbaik ({selectedYear})
              </div>
              <div
                className="mt-1 text-xs font-bold text-[#5C4E0E] dark:text-white truncate"
                title={annualReport.bestKpi?.item.programKerja || '-'}
              >
                {annualReport.bestKpi?.item.programKerja || '-'}
              </div>
              {annualReport.bestKpi && (
                <div className="text-[10px] font-mono-num text-emerald-700 dark:text-emerald-400 mt-0.5">
                  Avg A×C {annualReport.bestKpi.avgAxc.toFixed(2)} · Acv{' '}
                  {annualReport.bestKpi.avgAcv !== null
                    ? `${annualReport.bestKpi.avgAcv.toFixed(1)}%`
                    : '-'}
                </div>
              )}
            </div>

            <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
              <div className="text-[11px] font-semibold uppercase tracking-wide text-rose-600 dark:text-rose-400">
                KPI Terendah ({selectedYear})
              </div>
              <div
                className="mt-1 text-xs font-bold text-[#5C4E0E] dark:text-white truncate"
                title={annualReport.lowestKpi?.item.programKerja || '-'}
              >
                {annualReport.lowestKpi?.item.programKerja || '-'}
              </div>
              {annualReport.lowestKpi && (
                <div className="text-[10px] font-mono-num text-rose-600 dark:text-rose-400 mt-0.5">
                  Avg A×C {annualReport.lowestKpi.avgAxc.toFixed(2)} · Acv{' '}
                  {annualReport.lowestKpi.avgAcv !== null
                    ? `${annualReport.lowestKpi.avgAcv.toFixed(1)}%`
                    : '-'}
                </div>
              )}
            </div>
          </div>

          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
            <div className="flex items-center gap-2">
              <Award className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                Matriks KPI Pertahun — {selectedYear} (01_JAN s.d. 12_DES)
              </h2>
              <span className="px-2 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300">
                {employeeName}
              </span>
            </div>

            <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
              <table className="w-max min-w-full text-[11px] border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold">
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-center">No</th>
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2 text-left min-w-[190px]">Program Kerja</th>
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-left whitespace-nowrap">Target Tahunan</th>
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap">Bobot (A)</th>
                    {ANNUAL_MONTH_COLS.map((mc) => (
                      <th
                        key={mc.code}
                        className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap font-mono-num"
                      >
                        {mc.code}
                      </th>
                    ))}
                    <th className="border-b border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right whitespace-nowrap bg-[#E8E2CC] dark:bg-indigo-950/60">
                      Rata-Rata Acv%
                    </th>
                    <th className="border-b border-[#C9BE98] dark:border-slate-700 px-2.5 py-2 text-right whitespace-nowrap bg-[#E8E2CC] dark:bg-indigo-950/60">
                      Nilai Akhir (A × C)
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {annualReport.rows.map((r) => (
                    <tr key={r.item.id} className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40">
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-center font-mono-num font-bold">{r.no}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white">{r.item.programKerja || '-'}</td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 font-mono-num whitespace-nowrap">
                        {formatTargetDisplay(r.item.targetValue, r.item.targetUnit, r.item.targetDisplay)}
                      </td>
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold">{r.item.bobotPct}%</td>
                      {r.cells.map((c) => (
                        <td
                          key={c.periodKey}
                          className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1.5 text-right font-mono-num whitespace-nowrap"
                        >
                          {c.score || c.acvPct !== null ? (
                            <div className="leading-tight">
                              <div className="font-bold text-[#5C4E0E] dark:text-amber-300">
                                {c.score ? c.axc.toFixed(2) : '-'}
                              </div>
                              <div className="text-[9px] text-[#7A6A22] dark:text-slate-400">
                                {c.acvPct !== null ? `${c.acvPct.toFixed(0)}%` : '-'}
                              </div>
                            </div>
                          ) : (
                            <span className="text-slate-300 dark:text-slate-600">-</span>
                          )}
                        </td>
                      ))}
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-2 text-right font-mono-num font-bold bg-[#FAF5E4]/60 dark:bg-indigo-950/20">
                        {r.avgAcv !== null ? `${r.avgAcv.toFixed(1)}%` : '-'}
                      </td>
                      <td className="border-b border-[#E8E2CC] dark:border-slate-800 px-2.5 py-2 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 bg-[#FAF5E4]/60 dark:bg-indigo-950/20">
                        {r.avgAxc > 0 ? r.avgAxc.toFixed(2) : '-'}
                      </td>
                    </tr>
                  ))}
                  {annualReport.rows.length === 0 && (
                    <tr>
                      <td colSpan={18} className="py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400">
                        Belum ada data KPI untuk {employeeName} tahun {selectedYear}.
                      </td>
                    </tr>
                  )}
                </tbody>
                {annualReport.rows.length > 0 && (
                  <tfoot>
                    <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 font-bold text-[#5C4E0E] dark:text-white">
                      <td colSpan={3} className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-right uppercase">
                        TOTAL / RATA-RATA {selectedYear}
                      </td>
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {annualReport.totalBobot}%
                      </td>
                      {annualReport.monthTotals.map((mt, idx) => (
                        <td
                          key={`ann-ft-${idx}`}
                          className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2 text-right font-mono-num"
                        >
                          {mt.scored > 0 ? mt.axc.toFixed(2) : '-'}
                        </td>
                      ))}
                      <td className="border-t border-r border-[#C9BE98] dark:border-slate-700 px-2 py-2.5 text-right font-mono-num">
                        {annualReport.annualAvgAcv !== null
                          ? `${annualReport.annualAvgAcv.toFixed(1)}%`
                          : '-'}
                      </td>
                      <td className="border-t border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right font-mono-num text-[#5C4E0E] dark:text-amber-300">
                        {annualReport.annualFinalAxC.toFixed(2)}
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>

            {/* Annual Sign-off / Pengesahan Summary Block */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 pt-2">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 text-xs">
                <div className="text-[10px] font-bold uppercase text-[#7A6A22] dark:text-slate-400">
                  Karyawan
                </div>
                <div className="mt-1 font-bold text-[#5C4E0E] dark:text-white">{employeeName}</div>
                <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">{employeeRoleLabel}</div>
              </div>
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 text-xs">
                <div className="text-[10px] font-bold uppercase text-[#7A6A22] dark:text-slate-400">
                  Pengesahan / Approval
                </div>
                <div className="mt-1 font-bold text-[#5C4E0E] dark:text-white">
                  {sheet.approvedBy || 'Super Admin'}
                </div>
                <div className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400">
                  Tgl : {formatShortDate(sheet.approvedAtISO)}
                </div>
              </div>
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900/60 p-3 text-xs">
                <div className="text-[10px] font-bold uppercase text-[#7A6A22] dark:text-slate-400">
                  Predikat Tahunan ({selectedYear})
                </div>
                <div className="mt-1 flex items-center gap-2">
                  <span className="text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                    {annualReport.annualFinalAxC.toFixed(2)}
                  </span>
                  <span className={`px-2 py-0.5 rounded-full border text-[10px] font-bold ${annualReport.category.badgeClass}`}>
                    {annualReport.category.label}
                  </span>
                </div>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
