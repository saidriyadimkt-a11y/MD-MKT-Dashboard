import {
  KPI_MAX_WEIGHT_PCT,
  KpiMeasurementGroup,
  KpiMonthlyRowEntry,
  KpiPlanItem,
  KpiScaleCriteria,
  KpiTargetUnit,
  createEmptyKpiItem,
  defaultScaleCriteria,
  normalizeKpiMeasurementGroup,
} from './kpiStorage';
import { parseFlexibleNumber } from './promoMerchEngine';

export interface ParsedKpiImportRow {
  no: number | null;
  item: KpiPlanItem;
  monthlyEntry: KpiMonthlyRowEntry;
  hasMonthlyData: boolean;
}

export interface ParsedKpiWorkbookResult {
  format: 'company_form' | 'flat_template';
  sheetName: string;
  employeeNameHint?: string;
  rows: ParsedKpiImportRow[];
}

interface RawCellInfo {
  raw: unknown;
  text: string;
  isPctFormat: boolean;
}

function getCellInfo(
  ws: Record<string, { v?: unknown; w?: string; z?: string; t?: string }>,
  XLSX: typeof import('xlsx'),
  rowIdx: number,
  colIdx: number
): RawCellInfo {
  if (colIdx < 0 || rowIdx < 0) return { raw: undefined, text: '', isPctFormat: false };
  const addr = XLSX.utils.encode_cell({ r: rowIdx, c: colIdx });
  const cell = ws[addr];
  if (!cell) return { raw: undefined, text: '', isPctFormat: false };
  const raw = cell.v;
  const text =
    typeof cell.w === 'string' && cell.w.trim() !== ''
      ? cell.w.trim()
      : raw === null || raw === undefined
        ? ''
        : String(raw).trim();
  const fmtStr = typeof cell.z === 'string' ? cell.z : '';
  const isPctFormat = fmtStr.includes('%') || text.includes('%');
  return { raw, text, isPctFormat };
}

function parseNullableNumberFromCell(info: RawCellInfo): number | null {
  const txt = info.text.replace(/\*/g, '').trim();
  if (!txt || txt === '-' || txt === '—' || txt === '–' || /^-\s*$/.test(txt)) {
    return null;
  }
  if (typeof info.raw === 'number' && Number.isFinite(info.raw)) {
    if (info.isPctFormat && Math.abs(info.raw) <= 10 && !txt.includes('Rp')) {
      // Excel stores 36.95% as 0.3695 and 1% as 0.01
      const scaled = info.raw * 100;
      return Math.round(scaled * 100) / 100;
    }
    return info.raw;
  }
  if (!/\d/.test(txt)) return null;
  const parsed = parseFlexibleNumber(txt);
  return Number.isFinite(parsed) ? parsed : null;
}

function parseBobotFromCell(info: RawCellInfo): number {
  const txt = info.text.replace(/\*/g, '').trim();
  if (!txt || txt === '-') return 0;
  if (typeof info.raw === 'number' && Number.isFinite(info.raw)) {
    const pct =
      info.isPctFormat || (info.raw > 0 && info.raw <= 1) ? info.raw * 100 : info.raw;
    return Math.round(Math.min(KPI_MAX_WEIGHT_PCT, Math.max(0, pct)) * 100) / 100;
  }
  const hasPct = txt.includes('%');
  const num = parseFlexibleNumber(txt);
  if (!Number.isFinite(num) || num <= 0) return 0;
  const pct = !hasPct && num > 0 && num <= 1 ? num * 100 : num;
  return Math.round(Math.min(KPI_MAX_WEIGHT_PCT, Math.max(0, pct)) * 100) / 100;
}

function parseScoreFromCell(info: RawCellInfo): number | null {
  const txt = info.text.replace(/\*/g, '').trim();
  if (!txt || txt === '-') return null;
  const n =
    typeof info.raw === 'number' && Number.isFinite(info.raw)
      ? Math.round(info.raw)
      : Math.round(parseFlexibleNumber(txt));
  if (!Number.isFinite(n) || n < 1 || n > 5) return null;
  return n;
}

function detectTargetUnitSmart(
  targetInfo: RawCellInfo,
  unitInfo: RawCellInfo | null,
  programKerja: string,
  parsedVal: number | null
): KpiTargetUnit {
  const explicit = (unitInfo?.text ?? '').trim().toLowerCase();
  if (explicit === '%' || explicit === 'persen' || explicit === 'percent') return '%';
  if (explicit === 'rp' || explicit === 'idr' || explicit === 'rupiah') return 'Rp';
  if (explicit === 'qty' || explicit === 'pcs' || explicit === 'unit') return 'Qty';
  if (explicit === 'hari' || explicit === 'day' || explicit === 'days') return 'Hari';
  if (explicit === 'skor' || explicit === 'score') return 'Skor';
  if (explicit === 'text' || explicit === 'teks') return 'Text';

  if (targetInfo.isPctFormat) return '%';
  const tLow = targetInfo.text.toLowerCase();
  if (tLow.includes('rp')) return 'Rp';
  if (tLow.includes('hari')) return 'Hari';
  if (tLow.includes('skor')) return 'Skor';
  if (tLow.includes('qty') || tLow.includes('pcs') || tLow.includes('unit')) return 'Qty';

  const progLow = programKerja.toLowerCase();
  if (/\b(gm%|oos|margin|persen|%|rasio|ratio|acv)\b/.test(progLow)) return '%';
  if (/\b(dsi|jhk|hari|lead\s*time|lt)\b/.test(progLow)) return 'Hari';
  if (/\b(revenue|sales|profit|opex|budget|omzet|omset|biaya|pendapatan|net\s*sales|gross\s*profit)\b/.test(progLow)) {
    return 'Rp';
  }
  if (/\b(qty|sku|item|jumlah|unit|toko|outlet)\b/.test(progLow)) return 'Qty';
  if (/\b(skor|score|nilai)\b/.test(progLow)) return 'Skor';

  if (parsedVal !== null) {
    if (Math.abs(parsedVal) >= 100_000) return 'Rp';
    return '%';
  }
  return targetInfo.text && targetInfo.text !== '-' ? 'Text' : '%';
}

function formatTargetDisplayLocal(val: number, unit: KpiTargetUnit, rawText: string): string {
  if (unit === 'Text') return rawText || '-';
  if (!Number.isFinite(val) || val === 0) return rawText || '0';
  if (unit === 'Rp') return Math.round(val).toLocaleString('en-US', { maximumFractionDigits: 0 });
  if (unit === '%') return `${val.toLocaleString('en-US', { maximumFractionDigits: 2 })}%`;
  return Math.round(val).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function isFooterRowText(text: string): boolean {
  const low = text.trim().toLowerCase();
  if (!low) return false;
  return (
    /^note\s*:/i.test(low) ||
    /^catatan\s*:/i.test(low) ||
    /^maksimal\s+kpi/i.test(low) ||
    /^maksimal\s+bobot/i.test(low) ||
    /^karyawan$/i.test(low) ||
    /^perencanaan$/i.test(low) ||
    /^penilaian$/i.test(low) ||
    /^total$/i.test(low) ||
    /^grand\s*total$/i.test(low)
  );
}

/**
 * Parse both:
 * 1) Official Company KPI Form Excel (multi-row header + 5-row merged KPI blocks with vertical Tolok Ukur 5..1)
 * 2) Flat 1-row-per-KPI Template Excel (with Tolok Ukur (5)..(1) columns)
 */
export async function parseKpiExcelFile(file: File): Promise<ParsedKpiWorkbookResult> {
  const XLSX = await import('xlsx');
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellStyles: false, cellNF: true });

  // Prefer first sheet that contains a "Program Kerja" header, fallback to first sheet
  let chosenSheetName = wb.SheetNames[0] || '';
  let headerRowIdx = -1;
  let colMap: Record<string, number> = {};

  const scanSheetForHeader = (sheetName: string) => {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) return null;
    const range = XLSX.utils.decode_range(ws['!ref']);
    const maxScanRow = Math.min(range.e.r, 25);

    for (let r = range.s.r; r <= maxScanRow; r++) {
      let progCol = -1;
      let targetCol = -1;
      let bobotCol = -1;
      const found: Record<string, number> = {};

      for (let c = range.s.c; c <= range.e.c; c++) {
        const txt = getCellInfo(ws, XLSX, r, c).text.replace(/\s+/g, ' ').trim();
        if (!txt) continue;
        const low = txt.toLowerCase();

        if (/^group(\s*kpi)?$|^kategori\s*kpi$|^measurement/i.test(low)) {
          found.group = c;
        } else if (/^no\.?$/i.test(low) || /^nomor$/i.test(low)) {
          if (found.no === undefined) found.no = c;
        } else if (/^program\s*kerja/i.test(low) || /^indikator\s*kerja/i.test(low)) {
          progCol = c;
          found.programKerja = c;
        } else if (/^satuan$/i.test(low) || /^unit$/i.test(low)) {
          found.unit = c;
        } else if (/^target/i.test(low) && !/pencapaian/i.test(low)) {
          if (found.target === undefined) {
            targetCol = c;
            found.target = c;
          }
        } else if (/tol[oa]k\s*ukur.*5/i.test(low) || /^skala\s*5$/i.test(low)) {
          found.s5 = c;
        } else if (/tol[oa]k\s*ukur.*4/i.test(low) || /^skala\s*4$/i.test(low)) {
          found.s4 = c;
        } else if (/tol[oa]k\s*ukur.*3/i.test(low) || /^skala\s*3$/i.test(low)) {
          found.s3 = c;
        } else if (/tol[oa]k\s*ukur.*2/i.test(low) || /^skala\s*2$/i.test(low)) {
          found.s2 = c;
        } else if (/tol[oa]k\s*ukur.*1/i.test(low) || /^skala\s*1$/i.test(low)) {
          found.s1 = c;
        } else if (/deskripsi|batasan\s*kpi/i.test(low)) {
          found.deskripsi = c;
        } else if (/sumber\s*data|telusur/i.test(low)) {
          found.sumberData = c;
        } else if (/formula|penghitungan/i.test(low)) {
          found.formula = c;
        } else if (/bobot|weight/i.test(low)) {
          bobotCol = c;
          found.bobot = c;
        } else if (/^tol[oa]k\s*ukur(\s*\(b\))?$/i.test(low) && found.scaleNum === undefined && (bobotCol < 0 || c < bobotCol)) {
          // Left-side TOLOK UKUR (B): col c = scale number (5..1), col c+1 = criteria text
          found.scaleNum = c;
          found.scaleText = c + 1;
        } else if (/^tol[oa]k\s*ukur|^skor|^nilai\s*c$/i.test(low)) {
          // Right-side Tolak Ukur / Tolok Ukur (C) under Pencapaian
          found.scoreC = c;
        } else if (/total\s*pencapaian|^pencapaian|^actual|^realisasi/i.test(low)) {
          found.actual = c;
        } else if (/kendala|hambatan/i.test(low)) {
          found.kendala = c;
        } else if (/solusi|tindak\s*lanjut/i.test(low)) {
          found.solusi = c;
        }
      }

      if (progCol >= 0 && (targetCol >= 0 || bobotCol >= 0)) {
        // Re-check Tolok Ukur (B) vs Tolak Ukur (C) relative to bobotCol in case order varied
        if (found.bobot !== undefined) {
          for (let c = range.s.c; c <= range.e.c; c++) {
            const txt = getCellInfo(ws, XLSX, r, c).text.replace(/\s+/g, ' ').trim();
            if (/^tol[oa]k\s*ukur/i.test(txt) && !/[1-5]/.test(txt)) {
              if (c < found.bobot) {
                found.scaleNum = c;
                found.scaleText = c + 1;
              } else if (c > found.bobot) {
                found.scoreC = c;
              }
            }
          }
        }
        return { headerRowIdx: r, colMap: found, range };
      }
    }
    return null;
  };

  for (const sName of wb.SheetNames) {
    const hit = scanSheetForHeader(sName);
    if (hit) {
      chosenSheetName = sName;
      headerRowIdx = hit.headerRowIdx;
      colMap = hit.colMap;
      break;
    }
  }

  if (headerRowIdx < 0 || colMap.programKerja === undefined) {
    return { format: 'flat_template', sheetName: chosenSheetName, rows: [] };
  }

  const ws = wb.Sheets[chosenSheetName];
  const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');

  // Optional employee name hint from header area (rows before headerRowIdx)
  let employeeNameHint: string | undefined;
  for (let r = range.s.r; r < headerRowIdx; r++) {
    for (let c = range.s.c; c <= Math.min(range.e.c, 8); c++) {
      const txt = getCellInfo(ws, XLSX, r, c).text;
      if (/^nama$/i.test(txt)) {
        for (let cc = c + 1; cc <= Math.min(range.e.c, c + 4); cc++) {
          const val = getCellInfo(ws, XLSX, r, cc).text.replace(/^:\s*/, '').trim();
          if (val) {
            employeeNameHint = val;
            break;
          }
        }
      }
    }
  }

  const isFlatTemplate =
    colMap.s5 !== undefined || colMap.s4 !== undefined || colMap.s3 !== undefined;

  // In official Company Form KPI, column A (left of "No") holds vertical merged Group KPI
  const groupColIdx =
    colMap.group !== undefined
      ? colMap.group
      : colMap.no !== undefined && colMap.no > range.s.c
        ? colMap.no - 1
        : -1;

  const parsedRows: ParsedKpiImportRow[] = [];

  if (isFlatTemplate) {
    // Format B: 1 row per KPI
    let activeGroup: KpiMeasurementGroup = 'Functional Measurement';
    for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
      const groupCellText = groupColIdx >= 0 ? getCellInfo(ws, XLSX, r, groupColIdx).text : '';
      if (groupCellText && /(corp|func|indiv|measur)/i.test(groupCellText)) {
        activeGroup = normalizeKpiMeasurementGroup(groupCellText);
      }
      const progText = getCellInfo(ws, XLSX, r, colMap.programKerja).text;
      if (!progText || isFooterRowText(progText)) continue;

      const noVal =
        colMap.no !== undefined
          ? parseNullableNumberFromCell(getCellInfo(ws, XLSX, r, colMap.no))
          : null;
      const targetInfo =
        colMap.target !== undefined
          ? getCellInfo(ws, XLSX, r, colMap.target)
          : { raw: undefined, text: '', isPctFormat: false };
      const unitInfo =
        colMap.unit !== undefined ? getCellInfo(ws, XLSX, r, colMap.unit) : null;
      const parsedTarget = parseNullableNumberFromCell(targetInfo);
      const targetUnit = detectTargetUnitSmart(targetInfo, unitInfo, progText, parsedTarget);
      const targetValue =
        targetUnit === 'Text'
          ? 0
          : targetUnit === '%'
            ? parsedTarget ?? 0
            : Math.round(parsedTarget ?? 0);

      const defScales = defaultScaleCriteria();
      const tolokUkur: KpiScaleCriteria = {
        s5: (colMap.s5 !== undefined ? getCellInfo(ws, XLSX, r, colMap.s5).text : '') || defScales.s5,
        s4: (colMap.s4 !== undefined ? getCellInfo(ws, XLSX, r, colMap.s4).text : '') || defScales.s4,
        s3: (colMap.s3 !== undefined ? getCellInfo(ws, XLSX, r, colMap.s3).text : '') || defScales.s3,
        s2: (colMap.s2 !== undefined ? getCellInfo(ws, XLSX, r, colMap.s2).text : '') || defScales.s2,
        s1: (colMap.s1 !== undefined ? getCellInfo(ws, XLSX, r, colMap.s1).text : '') || defScales.s1,
      };

      const deskripsi =
        colMap.deskripsi !== undefined ? getCellInfo(ws, XLSX, r, colMap.deskripsi).text : '';
      const sumberData =
        colMap.sumberData !== undefined ? getCellInfo(ws, XLSX, r, colMap.sumberData).text : '';
      const formula =
        colMap.formula !== undefined ? getCellInfo(ws, XLSX, r, colMap.formula).text : '';
      const bobotPct =
        colMap.bobot !== undefined
          ? parseBobotFromCell(getCellInfo(ws, XLSX, r, colMap.bobot))
          : 0;

      const scoreC =
        colMap.scoreC !== undefined
          ? parseScoreFromCell(getCellInfo(ws, XLSX, r, colMap.scoreC))
          : null;
      const rawActualVal =
        colMap.actual !== undefined
          ? parseNullableNumberFromCell(getCellInfo(ws, XLSX, r, colMap.actual))
          : null;
      const actualVal =
        rawActualVal === null
          ? null
          : targetUnit === '%'
            ? rawActualVal
            : Math.round(rawActualVal);
      const kendala =
        colMap.kendala !== undefined ? getCellInfo(ws, XLSX, r, colMap.kendala).text : '';
      const solusi =
        colMap.solusi !== undefined ? getCellInfo(ws, XLSX, r, colMap.solusi).text : '';

      const base = createEmptyKpiItem(parsedRows.length + 1);
      parsedRows.push({
        no: noVal,
        item: {
          ...base,
          measurementGroup: activeGroup,
          programKerja: progText,
          targetValue,
          targetUnit,
          targetDisplay: formatTargetDisplayLocal(targetValue, targetUnit, targetInfo.text),
          tolokUkur,
          deskripsi,
          sumberData,
          formula,
          bobotPct,
        },
        monthlyEntry: {
          tolokUkurScore: scoreC,
          totalPencapaian: actualVal,
          kendala,
          solusi,
        },
        hasMonthlyData:
          scoreC !== null || actualVal !== null || kendala.length > 0 || solusi.length > 0,
      });
    }

    return {
      format: 'flat_template',
      sheetName: chosenSheetName,
      employeeNameHint,
      rows: parsedRows,
    };
  }

  // Format A: Official Company Form KPI (5-row vertical merged blocks)
  let current: ParsedKpiImportRow | null = null;
  let activeGroup: KpiMeasurementGroup = 'Functional Measurement';

  for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
    const groupCellText = groupColIdx >= 0 ? getCellInfo(ws, XLSX, r, groupColIdx).text : '';
    if (groupCellText && /(corp|func|indiv|measur)/i.test(groupCellText)) {
      activeGroup = normalizeKpiMeasurementGroup(groupCellText);
    }

    const noText = colMap.no !== undefined ? getCellInfo(ws, XLSX, r, colMap.no).text : '';
    const progText = getCellInfo(ws, XLSX, r, colMap.programKerja).text;

    // Detect footer section (Note :, Maksimal KPI..., KARYAWAN, Perencanaan...) -> stop parsing
    if (isFooterRowText(noText) || isFooterRowText(progText)) {
      break;
    }

    // Skip subheader row like "(B)" directly under header row
    if (r <= headerRowIdx + 2 && !progText) {
      const scaleCell =
        colMap.scaleNum !== undefined ? getCellInfo(ws, XLSX, r, colMap.scaleNum).text : '';
      if (/^\(?b\)?$/i.test(scaleCell) || !scaleCell) {
        continue;
      }
    }

    if (progText) {
      // Start of a new KPI item block
      const noVal =
        colMap.no !== undefined
          ? parseNullableNumberFromCell(getCellInfo(ws, XLSX, r, colMap.no))
          : null;
      const targetInfo =
        colMap.target !== undefined
          ? getCellInfo(ws, XLSX, r, colMap.target)
          : { raw: undefined, text: '', isPctFormat: false };
      const parsedTarget = parseNullableNumberFromCell(targetInfo);
      const targetUnit = detectTargetUnitSmart(targetInfo, null, progText, parsedTarget);
      const targetValue =
        targetUnit === 'Text'
          ? 0
          : targetUnit === '%'
            ? parsedTarget ?? 0
            : Math.round(parsedTarget ?? 0);

      const deskripsi =
        colMap.deskripsi !== undefined ? getCellInfo(ws, XLSX, r, colMap.deskripsi).text : '';
      const sumberData =
        colMap.sumberData !== undefined ? getCellInfo(ws, XLSX, r, colMap.sumberData).text : '';
      const formula =
        colMap.formula !== undefined ? getCellInfo(ws, XLSX, r, colMap.formula).text : '';
      const bobotPct =
        colMap.bobot !== undefined
          ? parseBobotFromCell(getCellInfo(ws, XLSX, r, colMap.bobot))
          : 0;

      const scoreC =
        colMap.scoreC !== undefined
          ? parseScoreFromCell(getCellInfo(ws, XLSX, r, colMap.scoreC))
          : null;
      const rawActualVal =
        colMap.actual !== undefined
          ? parseNullableNumberFromCell(getCellInfo(ws, XLSX, r, colMap.actual))
          : null;
      const actualVal =
        rawActualVal === null
          ? null
          : targetUnit === '%'
            ? rawActualVal
            : Math.round(rawActualVal);
      const kendala =
        colMap.kendala !== undefined ? getCellInfo(ws, XLSX, r, colMap.kendala).text : '';
      const solusi =
        colMap.solusi !== undefined ? getCellInfo(ws, XLSX, r, colMap.solusi).text : '';

      const base = createEmptyKpiItem(parsedRows.length + 1);
      current = {
        no: noVal,
        item: {
          ...base,
          measurementGroup: activeGroup,
          programKerja: progText,
          targetValue,
          targetUnit,
          targetDisplay: formatTargetDisplayLocal(targetValue, targetUnit, targetInfo.text),
          tolokUkur: defaultScaleCriteria(),
          deskripsi,
          sumberData,
          formula,
          bobotPct,
        },
        monthlyEntry: {
          tolokUkurScore: scoreC,
          totalPencapaian: actualVal,
          kendala,
          solusi,
        },
        hasMonthlyData:
          scoreC !== null || actualVal !== null || kendala.length > 0 || solusi.length > 0,
      };
      parsedRows.push(current);
    }

    // Collect vertical TOLOK UKUR (5..1) scale text for the active KPI block
    if (current && colMap.scaleNum !== undefined && colMap.scaleText !== undefined) {
      const sNumInfo = getCellInfo(ws, XLSX, r, colMap.scaleNum);
      const sTxt = getCellInfo(ws, XLSX, r, colMap.scaleText).text;
      const sNum = parseScoreFromCell(sNumInfo);
      if (sNum !== null && sTxt) {
        const key = `s${sNum}` as keyof KpiScaleCriteria;
        current.item.tolokUkur[key] = sTxt;
      }
    }
  }

  return {
    format: 'company_form',
    sheetName: chosenSheetName,
    employeeNameHint,
    rows: parsedRows,
  };
}
