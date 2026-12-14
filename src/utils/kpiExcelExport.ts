import {
  KpiEmployeeSheet,
  KpiMeasurementGroup,
  computeKpiAcvPct,
  computeKpiAxC,
  formatKpiPeriodLabel,
  normalizeKpiMeasurementGroup,
} from './kpiStorage';

export interface KpiExportUserSheetInput {
  sheet: KpiEmployeeSheet;
  employeeName: string;
  employeeUsername: string;
  employeeJobTitle: string;
  employeeRoleLabel: string;
}

function sanitizeExcelSheetName(raw: string, usedNames: Set<string>): string {
  const cleaned = (raw || 'KPI')
    .replace(/[\\/?*[\]:]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31) || 'KPI';

  if (!usedNames.has(cleaned.toLowerCase())) {
    usedNames.add(cleaned.toLowerCase());
    return cleaned;
  }

  for (let i = 2; i < 99; i++) {
    const suffix = ` (${i})`;
    const candidate = `${cleaned.slice(0, 31 - suffix.length)}${suffix}`;
    if (!usedNames.has(candidate.toLowerCase())) {
      usedNames.add(candidate.toLowerCase());
      return candidate;
    }
  }
  return cleaned;
}

function formatShortDateId(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso.slice(0, 10);
  return d.toLocaleDateString('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

function setCell(
  ws: Record<string, unknown>,
  XLSX: typeof import('xlsx'),
  r: number,
  c: number,
  cell: Record<string, unknown>
) {
  const addr = XLSX.utils.encode_cell({ r, c });
  ws[addr] = cell;
}

function buildOfficialKpiWorksheet(
  XLSX: typeof import('xlsx'),
  entry: KpiExportUserSheetInput,
  periodKey: string
) {
  const { sheet, employeeName, employeeJobTitle, employeeRoleLabel } = entry;
  const periodLabel = formatKpiPeriodLabel(periodKey);
  const monthlyRec = sheet.monthly[periodKey];
  const items = sheet.items;

  const ws: Record<string, unknown> = {};
  const merges: Array<{ s: { r: number; c: number }; e: { r: number; c: number } }> = [];

  // ==================== HEADER & IDENTITAS (Rows 1..7, 0-indexed 0..6) ====================
  setCell(ws, XLSX, 0, 1, { t: 's', v: 'PT UTAMA USAHA BERSAUDARA' });
  setCell(ws, XLSX, 1, 1, { t: 's', v: 'FORM PENILAIAN HASIL KERJA (KPI)' });
  setCell(ws, XLSX, 2, 1, { t: 's', v: 'PERIODE' });
  setCell(ws, XLSX, 2, 3, { t: 's', v: `: ${periodLabel}` });

  setCell(ws, XLSX, 4, 1, { t: 's', v: 'NIK' });
  setCell(ws, XLSX, 4, 3, { t: 's', v: ':' });
  setCell(ws, XLSX, 4, 4, { t: 's', v: 'Divisi/Departemen' });
  setCell(ws, XLSX, 4, 6, { t: 's', v: `: ${employeeRoleLabel || '-'}` });

  setCell(ws, XLSX, 5, 1, { t: 's', v: 'Nama' });
  setCell(ws, XLSX, 5, 3, { t: 's', v: `: ${employeeName.toUpperCase()}` });
  setCell(ws, XLSX, 5, 4, { t: 's', v: 'HO/Branch' });
  setCell(ws, XLSX, 5, 6, { t: 's', v: ': HO' });

  setCell(ws, XLSX, 6, 1, { t: 's', v: 'Jabatan' });
  setCell(ws, XLSX, 6, 3, { t: 's', v: `: ${(employeeJobTitle || employeeRoleLabel || '-').toUpperCase()}` });
  setCell(ws, XLSX, 6, 4, { t: 's', v: 'Tanggal Menjabat' });
  setCell(ws, XLSX, 6, 6, { t: 's', v: ':' });

  // ==================== TABLE GROUP & COLUMN HEADERS (Rows 8..10, 0-indexed 7..9) ====================
  // Row 8 (r=7)
  setCell(ws, XLSX, 7, 1, { t: 's', v: 'RENCANA KINERJA' });
  merges.push({ s: { r: 7, c: 1 }, e: { r: 7, c: 8 } }); // B8:I8

  setCell(ws, XLSX, 7, 10, { t: 's', v: `PENCAPAIAN ${periodLabel}` });
  merges.push({ s: { r: 7, c: 10 }, e: { r: 7, c: 15 } }); // K8:P8

  // Row 9..10 (r=8..9)
  const colHeadersRow9: Array<{ c: number; label: string; mergeVert: boolean }> = [
    { c: 1, label: 'No', mergeVert: true },
    { c: 2, label: 'Program Kerja', mergeVert: true },
    { c: 3, label: 'Target', mergeVert: true },
    { c: 4, label: 'TOLOK UKUR', mergeVert: false },
    { c: 6, label: 'Deskripsi/ Batasan KPI', mergeVert: true },
    { c: 7, label: 'Sumber Data Telusur', mergeVert: true },
    { c: 8, label: 'Formula Penghitungan Pencapaian', mergeVert: true },
    { c: 9, label: 'BOBOT', mergeVert: true },
    { c: 10, label: 'Tolak Ukur', mergeVert: true },
    { c: 11, label: 'A X C', mergeVert: true },
    { c: 12, label: 'Total Pencapaian', mergeVert: true },
    { c: 13, label: 'Acv%', mergeVert: true },
    { c: 14, label: 'Kendala', mergeVert: true },
    { c: 15, label: 'Solusi', mergeVert: true },
  ];

  colHeadersRow9.forEach(({ c, label, mergeVert }) => {
    setCell(ws, XLSX, 8, c, { t: 's', v: label });
    if (mergeVert) {
      merges.push({ s: { r: 8, c }, e: { r: 9, c } });
    }
  });
  // E9:F9 = TOLOK UKUR, E10:F10 = (B)
  merges.push({ s: { r: 8, c: 4 }, e: { r: 8, c: 5 } });
  setCell(ws, XLSX, 9, 4, { t: 's', v: '(B)' });
  merges.push({ s: { r: 9, c: 4 }, e: { r: 9, c: 5 } });

  // ==================== DATA ROWS (Start at Row 12 -> r=11, 5 rows per KPI item) ====================
  const dataStartRow = 11; // Excel row 12
  let cursorRow = dataStartRow;

  // Track vertical group spans in Column A (c=0)
  const groupRuns: Array<{ group: KpiMeasurementGroup; startR: number; endR: number }> = [];

  items.forEach((item, idx) => {
    const r0 = cursorRow;
    const r4 = cursorRow + 4;
    const excelRowNum = r0 + 1; // 1-based Excel row for formulas

    const grp = normalizeKpiMeasurementGroup(item.measurementGroup);
    const prevRun = groupRuns[groupRuns.length - 1];
    if (prevRun && prevRun.group === grp) {
      prevRun.endR = r4;
    } else {
      groupRuns.push({ group: grp, startR: r0, endR: r4 });
    }

    const rowEntry = monthlyRec?.entries?.[item.id] ?? {
      tolokUkurScore: null,
      totalPencapaian: null,
      kendala: '',
      solusi: '',
    };

    const bobotPct = Number.isFinite(item.bobotPct) ? Math.max(0, item.bobotPct) : 0;
    const axc = computeKpiAxC(bobotPct, rowEntry.tolokUkurScore);
    const acvPct = computeKpiAcvPct(rowEntry.totalPencapaian, item.targetValue);

    // Col B (1): No
    setCell(ws, XLSX, r0, 1, { t: 'n', v: idx + 1, z: '#,##0' });
    merges.push({ s: { r: r0, c: 1 }, e: { r: r4, c: 1 } });

    // Col C (2): Program Kerja
    setCell(ws, XLSX, r0, 2, { t: 's', v: item.programKerja || '' });
    merges.push({ s: { r: r0, c: 2 }, e: { r: r4, c: 2 } });

    // Col D (3): Target
    if (item.targetUnit === 'Text') {
      setCell(ws, XLSX, r0, 3, { t: 's', v: item.targetDisplay || '-' });
    } else if (item.targetUnit === '%') {
      const pctDecimal = (Number(item.targetValue) || 0) / 100;
      const isWholePct = Math.abs(item.targetValue - Math.round(item.targetValue)) < 0.001;
      setCell(ws, XLSX, r0, 3, {
        t: 'n',
        v: pctDecimal,
        z: isWholePct ? '0%' : '0.00%',
      });
    } else {
      const intVal = Math.round(Number(item.targetValue) || 0);
      setCell(ws, XLSX, r0, 3, { t: 'n', v: intVal, z: '#,##0' });
    }
    merges.push({ s: { r: r0, c: 3 }, e: { r: r4, c: 3 } });

    // Col E (4) & F (5): 5 vertical rows for TOLOK UKUR (5..1)
    const scales: Array<{ score: number; text: string }> = [
      { score: 5, text: item.tolokUkur.s5 || '' },
      { score: 4, text: item.tolokUkur.s4 || '' },
      { score: 3, text: item.tolokUkur.s3 || '' },
      { score: 2, text: item.tolokUkur.s2 || '' },
      { score: 1, text: item.tolokUkur.s1 || '' },
    ];
    scales.forEach((sc, offset) => {
      setCell(ws, XLSX, r0 + offset, 4, { t: 'n', v: sc.score, z: '0' });
      setCell(ws, XLSX, r0 + offset, 5, { t: 's', v: sc.text });
    });

    // Col G (6): Deskripsi / Batasan KPI
    setCell(ws, XLSX, r0, 6, { t: 's', v: item.deskripsi || '' });
    merges.push({ s: { r: r0, c: 6 }, e: { r: r4, c: 6 } });

    // Col H (7): Sumber Data Telusur
    setCell(ws, XLSX, r0, 7, { t: 's', v: item.sumberData || '' });
    merges.push({ s: { r: r0, c: 7 }, e: { r: r4, c: 7 } });

    // Col I (8): Formula Penghitungan Pencapaian
    setCell(ws, XLSX, r0, 8, { t: 's', v: item.formula || '' });
    merges.push({ s: { r: r0, c: 8 }, e: { r: r4, c: 8 } });

    // Col J (9): BOBOT (A)
    setCell(ws, XLSX, r0, 9, { t: 'n', v: bobotPct / 100, z: '0.0%' });
    merges.push({ s: { r: r0, c: 9 }, e: { r: r4, c: 9 } });

    // Col K (10): Tolak Ukur (C: 1..5)
    if (rowEntry.tolokUkurScore !== null && rowEntry.tolokUkurScore !== undefined) {
      setCell(ws, XLSX, r0, 10, { t: 'n', v: rowEntry.tolokUkurScore, z: '0' });
    } else {
      setCell(ws, XLSX, r0, 10, { t: 's', v: '' });
    }
    merges.push({ s: { r: r0, c: 10 }, e: { r: r4, c: 10 } });

    // Col L (11): A X C (formula =$J{row}*K{row})
    setCell(ws, XLSX, r0, 11, {
      t: 'n',
      f: `J${excelRowNum}*K${excelRowNum}`,
      v: Number(axc.toFixed(4)),
      z: '0.00',
    });
    merges.push({ s: { r: r0, c: 11 }, e: { r: r4, c: 11 } });

    // Col M (12): Total Pencapaian
    if (rowEntry.totalPencapaian !== null && rowEntry.totalPencapaian !== undefined) {
      if (item.targetUnit === '%') {
        setCell(ws, XLSX, r0, 12, {
          t: 'n',
          v: rowEntry.totalPencapaian / 100,
          z: '0.00%',
        });
      } else {
        setCell(ws, XLSX, r0, 12, {
          t: 'n',
          v: Math.round(rowEntry.totalPencapaian),
          z: '#,##0',
        });
      }
    } else {
      setCell(ws, XLSX, r0, 12, { t: 's', v: '' });
    }
    merges.push({ s: { r: r0, c: 12 }, e: { r: r4, c: 12 } });

    // Col N (13): Acv%
    if (item.targetUnit !== 'Text' && item.targetValue > 0) {
      setCell(ws, XLSX, r0, 13, {
        t: 'n',
        f: `IF(D${excelRowNum}>0,M${excelRowNum}/D${excelRowNum},0)`,
        v: acvPct !== null ? acvPct / 100 : 0,
        z: '0.00%',
      });
    } else {
      setCell(ws, XLSX, r0, 13, { t: 's', v: acvPct !== null ? `${acvPct.toFixed(1)}%` : '' });
    }
    merges.push({ s: { r: r0, c: 13 }, e: { r: r4, c: 13 } });

    // Col O (14): Kendala
    setCell(ws, XLSX, r0, 14, { t: 's', v: rowEntry.kendala || '' });
    merges.push({ s: { r: r0, c: 14 }, e: { r: r4, c: 14 } });

    // Col P (15): Solusi
    setCell(ws, XLSX, r0, 15, { t: 's', v: rowEntry.solusi || '' });
    merges.push({ s: { r: r0, c: 15 }, e: { r: r4, c: 15 } });

    cursorRow += 5;
  });

  // Apply vertical Group KPI merged bands in Col A (c=0)
  groupRuns.forEach((run) => {
    setCell(ws, XLSX, run.startR, 0, { t: 's', v: run.group });
    merges.push({ s: { r: run.startR, c: 0 }, e: { r: run.endR, c: 0 } });
  });

  // ==================== SUMMARY & FOOTER BLOCK ====================
  const lastDataExcelRow = Math.max(dataStartRow + 1, cursorRow);
  const totalRow = cursorRow;

  const totalBobotDecimal =
    items.reduce((s, it) => s + (Number.isFinite(it.bobotPct) ? Math.max(0, it.bobotPct) : 0), 0) /
    100;
  const totalAxC = items.reduce((s, it) => {
    const e = monthlyRec?.entries?.[it.id];
    return s + computeKpiAxC(it.bobotPct, e?.tolokUkurScore ?? null);
  }, 0);

  if (items.length > 0) {
    setCell(ws, XLSX, totalRow, 9, {
      t: 'n',
      f: `SUM(J${dataStartRow + 1}:J${lastDataExcelRow})`,
      v: Number(totalBobotDecimal.toFixed(4)),
      z: '0%',
    });
    setCell(ws, XLSX, totalRow, 11, {
      t: 'n',
      f: `SUM(L${dataStartRow + 1}:L${lastDataExcelRow})`,
      v: Number(totalAxC.toFixed(4)),
      z: '0.00',
    });
  } else {
    setCell(ws, XLSX, totalRow, 9, { t: 'n', v: 0, z: '0%' });
    setCell(ws, XLSX, totalRow, 11, { t: 'n', v: 0, z: '0.00' });
  }

  // Note block
  const noteRow = totalRow + 1;
  setCell(ws, XLSX, noteRow, 1, { t: 's', v: 'Note :' });
  if (items.length > 0) {
    setCell(ws, XLSX, noteRow, 9, {
      t: 'n',
      f: `COUNT(J${dataStartRow + 1}:J${lastDataExcelRow})`,
      v: items.length,
      z: '#,##0',
    });
  }
  setCell(ws, XLSX, noteRow + 1, 1, { t: 's', v: 'Maksimal KPI adalah 12 program kerja' });
  setCell(ws, XLSX, noteRow + 2, 1, { t: 's', v: 'Maksimal bobot KPI adalah 100%' });

  // Signature / Approval block
  const sigStart = noteRow + 4;
  setCell(ws, XLSX, sigStart, 1, { t: 's', v: 'KARYAWAN' });
  merges.push({ s: { r: sigStart, c: 1 }, e: { r: sigStart, c: 3 } });
  merges.push({ s: { r: sigStart, c: 4 }, e: { r: sigStart, c: 5 } });

  setCell(ws, XLSX, sigStart + 1, 1, { t: 's', v: 'Perencanaan' });
  merges.push({ s: { r: sigStart + 1, c: 1 }, e: { r: sigStart + 1, c: 2 } });
  setCell(ws, XLSX, sigStart + 1, 3, { t: 's', v: 'Penilaian' });
  setCell(ws, XLSX, sigStart + 1, 4, { t: 's', v: 'Penilaian' });
  merges.push({ s: { r: sigStart + 1, c: 4 }, e: { r: sigStart + 1, c: 5 } });

  // 4 signature box rows
  merges.push({ s: { r: sigStart + 2, c: 1 }, e: { r: sigStart + 5, c: 2 } });
  merges.push({ s: { r: sigStart + 2, c: 3 }, e: { r: sigStart + 5, c: 3 } });
  merges.push({ s: { r: sigStart + 2, c: 4 }, e: { r: sigStart + 5, c: 5 } });

  const planDateStr = formatShortDateId(sheet.submittedAtISO || sheet.updatedAtISO);
  const approveDateStr = formatShortDateId(sheet.approvedAtISO);
  const monthDateStr = formatShortDateId(monthlyRec?.updatedAtISO);

  setCell(ws, XLSX, sigStart + 6, 1, { t: 's', v: `Tgl : ${planDateStr}` });
  merges.push({ s: { r: sigStart + 6, c: 1 }, e: { r: sigStart + 6, c: 2 } });
  setCell(ws, XLSX, sigStart + 6, 3, { t: 's', v: `Tgl : ${approveDateStr}` });
  setCell(ws, XLSX, sigStart + 6, 4, { t: 's', v: `Tgl : ${monthDateStr}` });
  merges.push({ s: { r: sigStart + 6, c: 4 }, e: { r: sigStart + 6, c: 5 } });

  setCell(ws, XLSX, sigStart + 7, 1, { t: 's', v: `( ${employeeName} )` });
  merges.push({ s: { r: sigStart + 7, c: 1 }, e: { r: sigStart + 7, c: 2 } });
  setCell(ws, XLSX, sigStart + 7, 3, {
    t: 's',
    v: `( ${sheet.approvedBy || '                      '} )`,
  });
  setCell(ws, XLSX, sigStart + 7, 4, { t: 's', v: '(                      )' });
  merges.push({ s: { r: sigStart + 7, c: 4 }, e: { r: sigStart + 7, c: 5 } });

  const finalRow = sigStart + 7;
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: finalRow, c: 15 } });
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 4 }, // A: Group KPI
    { wch: 6 }, // B: No
    { wch: 30 }, // C: Program Kerja
    { wch: 16 }, // D: Target
    { wch: 5 }, // E: Scale 5..1
    { wch: 16 }, // F: Criteria
    { wch: 34 }, // G: Deskripsi
    { wch: 24 }, // H: Sumber Data
    { wch: 34 }, // I: Formula
    { wch: 10 }, // J: BOBOT
    { wch: 11 }, // K: Tolak Ukur
    { wch: 10 }, // L: A X C
    { wch: 18 }, // M: Total Pencapaian
    { wch: 10 }, // N: Acv%
    { wch: 24 }, // O: Kendala
    { wch: 24 }, // P: Solusi
  ];

  return ws;
}

/**
 * Export KPI data in the exact official Form KPI layout (multi-row header + 5-row merged blocks per KPI),
 * packaged as 1 .xlsx file with 1 sheet per user.
 */
export async function exportKpiWorkbookMultiUser(params: {
  entries: KpiExportUserSheetInput[];
  periodKey: string;
  fileName: string;
}): Promise<number> {
  const { entries, periodKey, fileName } = params;
  if (entries.length === 0) return 0;

  const XLSX = await import('xlsx');
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  entries.forEach((entry) => {
    const ws = buildOfficialKpiWorksheet(XLSX, entry, periodKey);
    const sheetName = sanitizeExcelSheetName(entry.employeeName || entry.employeeUsername, usedNames);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });

  XLSX.writeFile(wb, fileName);
  return entries.length;
}
