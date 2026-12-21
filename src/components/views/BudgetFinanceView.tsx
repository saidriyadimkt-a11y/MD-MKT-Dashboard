import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  Banknote,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  ClipboardCheck,
  Download,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  Lock,
  Paperclip,
  Plus,
  Printer,
  Receipt,
  RotateCcw,
  Save,
  Trash2,
  Upload,
  Wallet,
  X,
  XCircle,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserEditData, canUserImportData } from '../../utils/permissionUtils';
import { formatIDR } from '../../utils/formatters';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { MONTH_CODES, MONTH_SHORT_EN, MonthCode } from '../../utils/masterTargetStorage';
import {
  BUDGET_ACCOUNT_TYPES,
  BUDGET_FINANCE_UPDATED_EVENT,
  BudgetAccountType,
  BudgetActivityRow,
  BudgetAnnualYearData,
  BudgetFinanceStoreData,
  BudgetMonthRecord,
  BudgetReceiptAttachment,
  BudgetWriteResult,
  DISBURSEMENT_METHOD_LABELS,
  DisbursementMethod,
  WEEKLY_STATUS_META,
  WeeklyBudgetItem,
  WeeklyBudgetRequest,
  WeeklyBudgetStatus,
  WeeklyRealizationDetailItem,
  createDefault2026BudgetData,
  downloadBudgetAnnualTemplateXLSX,
  hydrateBudgetFinanceFromApi,
  mutateBudgetFinanceStore,
  parseBudgetAnnualExcelFile,
  readBudgetFinanceStore,
  sumBudgetMonths,
} from '../../utils/budgetFinanceStorage';

export type BudgetFinanceSection =
  | 'master'
  | 'weekly'
  | 'disbursement'
  | 'lpj'
  | 'report';

interface BudgetFinanceViewProps {
  activeSection: BudgetFinanceSection;
}

const AVAILABLE_YEARS = [2025, 2026, 2027, 2028];
const MONTH_NAMES_ID = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

function formatNumID(n: number): string {
  return Math.round(n || 0).toLocaleString('id-ID');
}

function parseIntegerInput(raw: string): number {
  const digits = String(raw || '').replace(/[^\d]/g, '');
  if (!digits) return 0;
  return Number(digits) || 0;
}

function formatIntegerInput(n: number | undefined | null): string {
  const num = Math.round(n || 0);
  return num > 0 ? num.toLocaleString('id-ID') : '';
}

function buildWeeklyPeriodRange(
  year: number,
  monthCode: MonthCode,
  weekPeriod: number | 'insidentil'
): {
  weekLabel: string;
  startDateISO: string;
  endDateISO: string;
} {
  const mIdx = Number(monthCode) - 1;
  const maxDay = new Date(Date.UTC(year, mIdx + 1, 0)).getUTCDate();
  const monthName = MONTH_NAMES_ID[mIdx] ?? monthCode;
  if (weekPeriod === 'insidentil') {
    const startDateISO = `${year}-${monthCode}-01`;
    const endDateISO = `${year}-${monthCode}-${String(maxDay).padStart(2, '0')}`;
    return {
      weekLabel: `Insidentil ${monthName} ${year}`,
      startDateISO,
      endDateISO,
    };
  }
  const startDay = Math.min((weekPeriod - 1) * 7 + 1, maxDay);
  const endDay = weekPeriod >= 5 ? maxDay : Math.min(weekPeriod * 7, maxDay);
  const startDateISO = `${year}-${monthCode}-${String(startDay).padStart(2, '0')}`;
  const endDateISO = `${year}-${monthCode}-${String(endDay).padStart(2, '0')}`;
  return {
    weekLabel: `Minggu ${weekPeriod} ${monthName} ${year}`,
    startDateISO,
    endDateISO,
  };
}

async function readFileAsCompressedDataUrl(file: File): Promise<string> {
  if (!file.type.startsWith('image/')) {
    return await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }
  return await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const maxDim = 1280;
        let w = img.width;
        let h = img.height;
        if (w > maxDim || h > maxDim) {
          if (w >= h) {
            h = Math.round((h * maxDim) / w);
            w = maxDim;
          } else {
            w = Math.round((w * maxDim) / h);
            h = maxDim;
          }
        }
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(String(reader.result || ''));
          return;
        }
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/jpeg', 0.78));
      };
      img.onerror = () => resolve(String(reader.result || ''));
      img.src = String(reader.result || '');
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function formatRpCompact(n: number): string {
  return `Rp${Math.round(n || 0).toLocaleString('id-ID')}`;
}

function formatDateDdMmmYy(iso: string): string {
  const dt = new Date(`${iso.slice(0, 10)}T00:00:00Z`);
  if (Number.isNaN(dt.getTime())) return iso.slice(0, 10);
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  const mmm = months[dt.getUTCMonth()] ?? 'Jan';
  const yy = String(dt.getUTCFullYear()).slice(-2);
  return `${dd}-${mmm}-${yy}`;
}

function formatPeriodeAnggaranID(startISO: string, endISO: string): string {
  const s = startISO.split('-').map(Number);
  const e = endISO.split('-').map(Number);
  const mName = MONTH_NAMES_ID[(e[1] || s[1] || 1) - 1] ?? '';
  return `${s[2] || 1}-${e[2] || 7} ${mName} ${e[0] || s[0] || ''}`;
}

async function loadLawangAgungLogoDataUrl(): Promise<string | null> {
  try {
    const res = await fetch('/assets/lawang-agung-logo.png');
    if (!res.ok) return null;
    const blob = await res.blob();
    return await new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : null);
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}

const PDF_METHOD_LABELS: Record<DisbursementMethod, string> = {
  cash: 'Cash',
  transfer_vendor: 'TF ke Vendor',
  transfer_manager: 'TF Rek. Manager',
  reimburse: 'Reimburse',
};

async function generateWeeklyApprovalPDF(req: WeeklyBudgetRequest): Promise<void> {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = 12;
  const contentW = pageWidth - marginX * 2; // 186mm

  // 1. Top Header Banner (Uploaded Lawang Agung Logo on left + Navy "FORM ANGGARAN PEKANAN" on right)
  const bannerY = 12;
  const bannerH = 20;
  const leftW = 74;
  const rightW = contentW - leftW; // 112mm

  doc.setDrawColor(40, 40, 40);
  doc.setLineWidth(0.35);
  doc.rect(marginX, bannerY, leftW, bannerH);

  const logoDataUrl = await loadLawangAgungLogoDataUrl();
  if (logoDataUrl) {
    const logoH = 17.5;
    const logoW = 12.6;
    doc.addImage(
      logoDataUrl,
      'PNG',
      marginX + (leftW - logoW) / 2,
      bannerY + (bannerH - logoH) / 2,
      logoW,
      logoH
    );
  }

  doc.setFillColor(0, 32, 96);
  doc.rect(marginX + leftW, bannerY, rightW, bannerH, 'FD');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13.5);
  doc.text('FORM ANGGARAN PEKANAN', marginX + leftW + rightW / 2, bannerY + 12.2, {
    align: 'center',
  });

  // 2. Metadata Grid (wide enough so text never overlaps or overflows)
  const metaY = bannerY + bannerH;
  const rowH = 6.8;
  const c1 = 26;
  const c2 = 48; // 26 + 48 = 74 (matches leftW)
  const c3 = 26;
  const c4 = rightW - c3; // 86

  doc.setTextColor(15, 23, 42);
  doc.setFontSize(8.2);
  doc.setLineWidth(0.25);

  doc.rect(marginX, metaY, c1, rowH);
  doc.rect(marginX + c1, metaY, c2, rowH);
  doc.rect(marginX + c1 + c2, metaY, c3, rowH);
  doc.rect(marginX + c1 + c2 + c3, metaY, c4, rowH);
  doc.setFont('helvetica', 'normal');
  doc.text('No Dokumen :', marginX + 2, metaY + 4.6);
  doc.text(req.docNumber || 'FM-FN-01-001', marginX + c1 + c2 / 2, metaY + 4.6, {
    align: 'center',
  });
  doc.text('Tanggal :', marginX + c1 + c2 + 2, metaY + 4.6);
  doc.text(formatDateDdMmmYy(req.createdAtISO), marginX + c1 + c2 + c3 + c4 / 2, metaY + 4.6, {
    align: 'center',
  });

  const metaY2 = metaY + rowH;
  doc.rect(marginX, metaY2, c1, rowH);
  doc.rect(marginX + c1, metaY2, c2, rowH);
  doc.rect(marginX + c1 + c2, metaY2, c3, rowH);
  doc.rect(marginX + c1 + c2 + c3, metaY2, c4, rowH);
  doc.text('Rev :', marginX + 2, metaY2 + 4.6);
  doc.text('0', marginX + c1 + c2 / 2, metaY2 + 4.6, { align: 'center' });
  doc.text('Halaman :', marginX + c1 + c2 + 2, metaY2 + 4.6);
  doc.text('1', marginX + c1 + c2 + c3 + c4 / 2, metaY2 + 4.6, { align: 'center' });

  // 3. Department / PIC / Periode Anggaran
  const infoY = metaY2 + rowH + 6;
  const picName = req.managerApproval?.byName || req.requesterName || 'Said Riyadi';
  const periodeStr = formatPeriodeAnggaranID(req.startDateISO, req.endDateISO);

  doc.setFontSize(9);
  doc.setFont('helvetica', 'bold');
  doc.text('Departemen', marginX + 3, infoY);
  doc.text('Penanggung Jawab', marginX + 3, infoY + 5);
  doc.text('Periode Anggaran', marginX + 3, infoY + 10);

  doc.text(`:  ${req.division || 'Marketing'}`, marginX + 42, infoY);
  doc.text(`:  ${picName}`, marginX + 42, infoY + 5);
  doc.text(`:  ${periodeStr}`, marginX + 42, infoY + 10);

  // 4. Grouped Items Table (NO user name in Keterangan; ONLY payment method + Jenis Akun)
  const groups = new Map<string, WeeklyBudgetItem[]>();
  for (const it of req.items) {
    const gName = (it.groupName || it.category || 'Kebutuhan Operasional').trim();
    const list = groups.get(gName) ?? [];
    list.push(it);
    groups.set(gName, list);
  }

  type CellDef =
    | string
    | { content: string; rowSpan?: number; colSpan?: number; styles?: Record<string, unknown> };
  const bodyRows: CellDef[][] = [];

  let gIdx = 0;
  groups.forEach((list, gName) => {
    gIdx += 1;
    const groupRow: CellDef[] = [
      { content: String(gIdx), styles: { fontStyle: 'bold', halign: 'center' } },
      { content: gName, styles: { fontStyle: 'bold' } },
      '',
      '',
      '',
      '',
      '',
    ];
    bodyRows.push(groupRow);

    for (const it of list) {
      const qty = it.qty && it.qty > 0 ? it.qty : 1;
      const unitPrice =
        it.unitPrice && it.unitPrice > 0 ? it.unitPrice : Math.round(it.requestedAmount / qty);
      const payLabel = PDF_METHOD_LABELS[it.disbursementMethod] ?? 'TF';
      const accLabel = it.accountType || it.category || 'Promosi';
      const itemLabel = it.description || it.activityName || '-';
      bodyRows.push([
        '',
        itemLabel,
        formatRpCompact(unitPrice),
        String(qty),
        formatRpCompact(it.requestedAmount),
        { content: payLabel, styles: { fontStyle: 'bold', halign: 'center' } },
        { content: accLabel, styles: { fontStyle: 'bold', halign: 'center' } },
      ]);
    }
  });

  autoTable(doc, {
    startY: infoY + 15,
    margin: { left: marginX, right: marginX },
    head: [
      [
        { content: 'NO', styles: { halign: 'center' } },
        { content: 'Item', styles: { halign: 'center' } },
        { content: 'Harga', styles: { halign: 'center' } },
        { content: 'QTY', styles: { halign: 'center' } },
        { content: 'Biaya Total', styles: { halign: 'center' } },
        { content: 'Keterangan', colSpan: 2, styles: { halign: 'center' } },
      ],
    ],
    body: bodyRows,
    theme: 'grid',
    styles: {
      fontSize: 8,
      cellPadding: 2,
      overflow: 'linebreak',
      textColor: [15, 23, 42],
      lineColor: [40, 40, 40],
      lineWidth: 0.25,
    },
    headStyles: {
      fillColor: [255, 255, 255],
      textColor: [15, 23, 42],
      fontStyle: 'bold',
      lineColor: [40, 40, 40],
      lineWidth: 0.3,
    },
    columnStyles: {
      0: { cellWidth: 10, halign: 'center' },
      1: { cellWidth: 68 },
      2: { cellWidth: 26, halign: 'right' },
      3: { cellWidth: 11, halign: 'center' },
      4: { cellWidth: 27, halign: 'right' },
      5: { cellWidth: 24, halign: 'center' },
      6: { cellWidth: 20, halign: 'center' },
    },
  });

  const tableEndY =
    ((doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable?.finalY ?? 140) + 5;

  // Total row right below Biaya Total column (marginX + 10 + 68 + 26 + 11 + 27 = marginX + 142)
  doc.setFont('helvetica', 'bolditalic');
  doc.setFontSize(9.5);
  doc.text('Rp', marginX + 116, tableEndY);
  doc.text(Math.round(req.totalRequested).toLocaleString('id-ID'), marginX + 142, tableEndY, {
    align: 'right',
  });

  // 5. Signatures matching reference image
  const sigY = tableEndY + 14;
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);

  doc.text('Menyetujui,', marginX + 20, sigY, { align: 'center' });
  doc.text('Head of Finance', marginX + 20, sigY + 5, { align: 'center' });
  doc.setFont('helvetica', 'bold');
  doc.text('Mindralina', marginX + 20, sigY + 28, { align: 'center' });

  doc.setFont('helvetica', 'normal');
  doc.text('TTD,', pageWidth - marginX - 20, sigY, { align: 'center' });
  doc.text('Head of Marketing', pageWidth - marginX - 20, sigY + 5, { align: 'center' });
  doc.setFont('helvetica', 'bold');
  doc.text(picName, pageWidth - marginX - 20, sigY + 28, { align: 'center' });

  doc.setFont('helvetica', 'normal');
  doc.text('Mengetahui,', pageWidth / 2, sigY + 35, { align: 'center' });
  doc.text('Chief of Sales & Marketing', pageWidth / 2, sigY + 40, { align: 'center' });

  doc.save(`${req.docNumber || 'FM-FN-01-001'}_Form_Anggaran_Pekanan.pdf`);
}

function downloadWeeklyTemplateXLSX(activities: BudgetActivityRow[]): void {
  const header = [
    'Pos Aktivitas',
    'Kategori',
    'Uraian Kebutuhan',
    'Nominal Pengajuan (Rp)',
    'Metode Pencairan (transfer_vendor / transfer_manager / cash / reimburse)',
    'Penerima / Vendor',
    'Bank & No. Rekening',
  ];
  const sampleRows = activities.slice(0, 5).map((a) => [
    a.name,
    a.category,
    '',
    0,
    'transfer_vendor',
    '',
    '',
  ]);
  const ws = XLSX.utils.aoa_to_sheet([header, ...sampleRows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Template_Pengajuan_Mingguan');
  XLSX.writeFile(wb, 'Template_Form_Pengajuan_Mingguan.xlsx');
}

export const BudgetFinanceView: React.FC<BudgetFinanceViewProps> = ({ activeSection }) => {
  const { currentUser, pushToast } = useRetailStore();
  const sectionNavIdMap: Record<BudgetFinanceSection, string> = {
    master: 'bf-master',
    weekly: 'bf-weekly',
    disbursement: 'bf-disbursement',
    lpj: 'bf-lpj',
    report: 'bf-report',
  };
  const activeNavId = sectionNavIdMap[activeSection];
  const canEdit =
    canUserEditData(currentUser?.permissions, activeNavId) ||
    canUserImportData(currentUser?.permissions, activeNavId);
  const roleLower = (currentUser?.role || '').toLowerCase();
  const isManagerOrAdmin =
    roleLower.includes('super') || roleLower.includes('admin') || roleLower.includes('manager');
  const isFinanceOrAdmin =
    roleLower.includes('super') || roleLower.includes('admin') || roleLower.includes('finance');

  // Hak akses Report Realisasi Budget: 1. Full (Manager/Admin/explicit 'full'), 2. Mingguan & Realisasi saja ('weekly_only')
  const isFullReport =
    currentUser?.permissions?.budgetReportScope === 'full' ||
    (currentUser?.permissions?.budgetReportScope !== 'weekly_only' && isManagerOrAdmin);

  const [store, setStore] = useState<BudgetFinanceStoreData>(() => readBudgetFinanceStore());
  const [selectedYear, setSelectedYear] = useState<number>(2026);
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    let active = true;
    const syncFromServer = () => {
      void hydrateBudgetFinanceFromApi().then((loaded) => {
        if (active) setStore(loaded);
      });
    };
    syncFromServer();
    const onUpdate = () => setStore(readBudgetFinanceStore());
    window.addEventListener(BUDGET_FINANCE_UPDATED_EVENT, onUpdate);
    window.addEventListener('mdmkt:global-refresh', syncFromServer);
    window.addEventListener('mdmkt:remote-sync', syncFromServer);
    return () => {
      active = false;
      window.removeEventListener(BUDGET_FINANCE_UPDATED_EVENT, onUpdate);
      window.removeEventListener('mdmkt:global-refresh', syncFromServer);
      window.removeEventListener('mdmkt:remote-sync', syncFromServer);
    };
  }, [activeSection, currentUser?.id]);

  const applyStoreMutation = async (
    mutator: (latest: BudgetFinanceStoreData) => BudgetFinanceStoreData,
    msg?: string
  ): Promise<BudgetWriteResult> => {
    setSaving(true);
    try {
      const res = await mutateBudgetFinanceStore(mutator);
      setStore(res.data);
      if (!res.ok) {
        pushToast(res.error || 'Gagal menyimpan data ke database server.', 'warning');
        return res;
      }
      if (msg) {
        pushToast(res.syncedToDb ? `${msg} (tersinkron DB)` : msg, 'success');
      }
      return res;
    } finally {
      setSaving(false);
    }
  };

  const yearKey = String(selectedYear);
  const activeAnnual: BudgetAnnualYearData = useMemo(() => {
    return (
      store.annualByYear[yearKey] ?? {
        ...createDefault2026BudgetData(),
        year: selectedYear,
      }
    );
  }, [store.annualByYear, yearKey, selectedYear]);

  // Filter requests based on user/division unless Manager / Super Admin / Finance (for Finance queue)
  const scopedRequests = useMemo(() => {
    const yearReqs = store.weeklyRequests.filter((r) => r.year === selectedYear);
    if (isManagerOrAdmin) return yearReqs;
    if (activeSection === 'disbursement' && isFinanceOrAdmin) return yearReqs;
    const uid = currentUser?.id || '';
    const uFull = (currentUser?.fullName || '').toLowerCase();
    const uName = (currentUser?.username || '').toLowerCase();
    return yearReqs.filter((r) => {
      if (uid && r.requesterId === uid) return true;
      const rn = r.requesterName.toLowerCase();
      return (uFull && rn === uFull) || (uName && rn === uName);
    });
  }, [
    store.weeklyRequests,
    selectedYear,
    isManagerOrAdmin,
    isFinanceOrAdmin,
    activeSection,
    currentUser,
  ]);

  // Usage tracker per activityId (using scopedRequests for non-manager report, all requests for manager)
  const activityUsageMap = useMemo(() => {
    const map = new Map<
      string,
      {
        weeklyRequested: number;
        reserved: number;
        realized: number;
        byMonthWeekly: BudgetMonthRecord;
        byMonthRealized: BudgetMonthRecord;
      }
    >();
    const initEntry = () => {
      const recW = {} as BudgetMonthRecord;
      const recR = {} as BudgetMonthRecord;
      MONTH_CODES.forEach((mc) => {
        recW[mc] = 0;
        recR[mc] = 0;
      });
      return {
        weeklyRequested: 0,
        reserved: 0,
        realized: 0,
        byMonthWeekly: recW,
        byMonthRealized: recR,
      };
    };

    const sourceList = isFullReport ? store.weeklyRequests.filter((r) => r.year === selectedYear) : scopedRequests;
    for (const req of sourceList) {
      if (req.status === 'rejected') continue;
      for (const it of req.items) {
        const cur = map.get(it.activityId) ?? initEntry();
        cur.weeklyRequested += it.requestedAmount;
        cur.byMonthWeekly[req.monthCode] = (cur.byMonthWeekly[req.monthCode] || 0) + it.requestedAmount;
        if (req.status === 'closed') {
          const val = it.realizedAmount > 0 ? it.realizedAmount : it.requestedAmount;
          cur.realized += val;
          cur.byMonthRealized[req.monthCode] = (cur.byMonthRealized[req.monthCode] || 0) + val;
        } else if (req.status === 'lpj_submitted' || req.status === 'disbursed') {
          const val = it.realizedAmount > 0 ? it.realizedAmount : it.requestedAmount;
          cur.reserved += it.requestedAmount;
          cur.byMonthRealized[req.monthCode] = (cur.byMonthRealized[req.monthCode] || 0) + val;
        } else if (req.status === 'approved_manager' || req.status === 'pending_manager') {
          cur.reserved += it.requestedAmount;
        }
        map.set(it.activityId, cur);
      }
    }
    return map;
  }, [store.weeklyRequests, scopedRequests, selectedYear, isFullReport]);

  // ==================== MASTER BUDGET TAHUNAN (MANAGER ONLY) ====================
  const annualFileInputRef = useRef<HTMLInputElement | null>(null);
  const [newActModal, setNewActModal] = useState(false);
  const [newActCategory, setNewActCategory] = useState('Iklan');
  const [newActName, setNewActName] = useState('');
  const [editingCell, setEditingCell] = useState<{ actId: string; mc: MonthCode; val: string } | null>(null);

  const [expandedMasterCats, setExpandedMasterCats] = useState<Set<string>>(() => new Set());
  const toggleMasterCat = (cat: string) => {
    setExpandedMasterCats((prev) => {
      const next = new Set(prev);
      if (next.has(cat)) next.delete(cat);
      else next.add(cat);
      return next;
    });
  };

  const handleUploadAnnualExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }) as unknown[][];
      const { yearData, warnings } = parseBudgetAnnualExcelFile(rows, selectedYear);
      setSelectedYear(yearData.year);
      const res = await applyStoreMutation(
        (latest) => ({
          ...latest,
          annualByYear: {
            ...latest.annualByYear,
            [String(yearData.year)]: yearData,
          },
        }),
        `Budget Tahunan ${yearData.year} berhasil diimport (${yearData.activities.length} aktivitas).`
      );
      if (res.ok && warnings.length > 0) pushToast(warnings[0], 'warning');
    } catch (err) {
      pushToast(
        `Gagal import Budget Tahunan: ${err instanceof Error ? err.message : 'Format tidak valid'}`,
        'warning'
      );
    }
  };

  const handleSaveEditedCell = async () => {
    if (!editingCell) return;
    const parsed = parseIntegerInput(editingCell.val);
    const targetCell = editingCell;
    setEditingCell(null);
    await applyStoreMutation((latest) => {
      const curAnnual = latest.annualByYear[yearKey] ?? activeAnnual;
      const nextActivities = curAnnual.activities.map((a) =>
        a.id === targetCell.actId
          ? { ...a, months: { ...a.months, [targetCell.mc]: Math.max(0, parsed) } }
          : a
      );
      return {
        ...latest,
        annualByYear: {
          ...latest.annualByYear,
          [yearKey]: { ...curAnnual, activities: nextActivities },
        },
      };
    }, 'Perubahan angka budget tersimpan.');
  };

  const handleAddActivity = async () => {
    if (!newActName.trim()) return;
    const rec = {} as BudgetMonthRecord;
    MONTH_CODES.forEach((mc) => (rec[mc] = 0));
    const newRow: BudgetActivityRow = {
      id: `act-${Date.now()}`,
      category: newActCategory.trim() || 'Umum',
      name: newActName.trim(),
      months: rec,
    };
    const res = await applyStoreMutation((latest) => {
      const curAnnual = latest.annualByYear[yearKey] ?? activeAnnual;
      return {
        ...latest,
        annualByYear: {
          ...latest.annualByYear,
          [yearKey]: {
            ...curAnnual,
            activities: [...curAnnual.activities, newRow],
          },
        },
      };
    }, `Aktivitas "${newRow.name}" ditambahkan ke Budget ${selectedYear}.`);
    if (res.ok) {
      setNewActModal(false);
      setNewActName('');
    }
  };

  // ==================== FORM PENGAJUAN MINGGUAN (DIRECT TABLE FORM + DRAFT) ====================
  const [editingReqId, setEditingReqId] = useState<string | null>(null);
  const [reqMonthCode, setReqMonthCode] = useState<MonthCode>('12');
  const [reqWeekNum, setReqWeekNum] = useState<number | 'insidentil'>(1);
  const [reqDivision, setReqDivision] = useState<string>(() => currentUser?.role || 'Marketing');
  const [loadedDraftLabel, setLoadedDraftLabel] = useState<string | null>(null);

  const makeBlankWeeklyItem = (): WeeklyBudgetItem => {
    const firstAct = activeAnnual.activities[0];
    return {
      id: `item-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      accountType: 'Promosi',
      groupName: 'Kebutuhan Marketing',
      activityId: firstAct?.id ?? `custom-${Date.now()}`,
      category: firstAct?.category ?? 'Promosi',
      activityName: firstAct?.name ?? '',
      description: '',
      unitPrice: 0,
      qty: 1,
      requestedAmount: 0,
      realizedAmount: 0,
      disbursementMethod: 'transfer_vendor',
      recipientName: '',
      bankInfo: '',
    };
  };

  const [reqItems, setReqItems] = useState<WeeklyBudgetItem[]>(() => [
    {
      id: `item-${Date.now()}`,
      accountType: 'Promosi',
      groupName: 'Kebutuhan Marketing',
      activityId: '',
      category: 'Promosi',
      activityName: '',
      description: '',
      unitPrice: 0,
      qty: 1,
      requestedAmount: 0,
      realizedAmount: 0,
      disbursementMethod: 'transfer_vendor',
      recipientName: '',
      bankInfo: '',
    },
  ]);

  const [centerNotif, setCenterNotif] = useState<{
    type: 'success' | 'error' | 'info';
    title: string;
    message: string;
  } | null>(null);

  const [approvalModalReq, setApprovalModalReq] = useState<WeeklyBudgetRequest | null>(null);
  const [approvalNote, setApprovalNote] = useState('');

  const resetWeeklyFormBlank = () => {
    setEditingReqId(null);
    setLoadedDraftLabel(null);
    setReqDivision(currentUser?.role || 'Marketing');
    setReqItems([makeBlankWeeklyItem()]);
  };

  // Auto-load saved draft (or revision) for the logged-in user when opening Form Pengajuan
  useEffect(() => {
    if (activeSection !== 'weekly') return;
    const uid = currentUser?.id || '';
    const uFull = (currentUser?.fullName || '').toLowerCase();
    const uName = (currentUser?.username || '').toLowerCase();
    const saved = store.weeklyRequests.find((r) => {
      if (r.year !== selectedYear) return false;
      if (r.status !== 'draft' && r.status !== 'revision') return false;
      if (uid && r.requesterId === uid) return true;
      const rn = r.requesterName.toLowerCase();
      return (uFull && rn === uFull) || (uName && rn === uName);
    });
    if (saved) {
      setEditingReqId(saved.id);
      setReqMonthCode(saved.monthCode);
      if (/insidentil/i.test(saved.weekLabel)) {
        setReqWeekNum('insidentil');
      } else {
        const m = saved.weekLabel.match(/Minggu\s+(\d+)/i);
        setReqWeekNum(m ? Number(m[1]) : 1);
      }
      setReqDivision(saved.division);
      setReqItems(saved.items.map((it) => ({ ...it })));
      setLoadedDraftLabel(
        saved.status === 'revision'
          ? `Revisi dari Manager (${saved.docNumber})`
          : `Draft Tersimpan (${saved.docNumber})`
      );
    } else {
      resetWeeklyFormBlank();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeSection, selectedYear, currentUser?.id]);

  const handleWeeklyBatal = async () => {
    resetWeeklyFormBlank();
    setCenterNotif({
      type: 'info',
      title: 'Form Dikosongkan',
      message: 'Isian form pengajuan mingguan telah dibersihkan.',
    });
  };

  const handleWeeklySubmit = async (mode: 'draft' | 'ok') => {
    const validItems = reqItems.filter(
      (it) => (it.activityName.trim() || it.activityId) && it.requestedAmount > 0
    );
    if (validItems.length === 0) {
      setCenterNotif({
        type: 'error',
        title: 'Proses Gagal',
        message: 'Tambahkan minimal 1 baris rincian anggaran dengan Pos Aktivitas dan Nominal > 0.',
      });
      return;
    }

    try {
      const { weekLabel, startDateISO, endDateISO } = buildWeeklyPeriodRange(
        selectedYear,
        reqMonthCode,
        reqWeekNum
      );
      const totalRequested = validItems.reduce((s, it) => s + it.requestedAmount, 0);
      const nowISO = new Date().toISOString();
      const requesterName = currentUser?.fullName || currentUser?.username || 'SPV';
      const targetStatus: WeeklyBudgetStatus = mode === 'draft' ? 'draft' : 'pending_manager';

      const res = await applyStoreMutation((latest) => {
        let nextRequests: WeeklyBudgetRequest[];
        if (editingReqId) {
          const existsInLatest = latest.weeklyRequests.some((r) => r.id === editingReqId);
          if (existsInLatest) {
            nextRequests = latest.weeklyRequests.map((r) =>
              r.id === editingReqId
                ? {
                    ...r,
                    weekLabel,
                    startDateISO,
                    endDateISO,
                    monthCode: reqMonthCode,
                    division: reqDivision,
                    items: validItems,
                    totalRequested,
                    status: targetStatus,
                    auditLog: [
                      ...r.auditLog,
                      {
                        atISO: nowISO,
                        byName: requesterName,
                        action:
                          mode === 'draft'
                            ? 'Simpan Draft Pengajuan Mingguan'
                            : 'Submit OK ke Approval Manager',
                      },
                    ],
                    updatedAtISO: nowISO,
                  }
                : r
            );
          } else {
            const docNumber =
              reqWeekNum === 'insidentil'
                ? `${selectedYear}-${reqMonthCode}-INS`
                : `${selectedYear}-${reqMonthCode}-W${reqWeekNum}`;
            nextRequests = [
              {
                id: editingReqId,
                docNumber,
                year: selectedYear,
                monthCode: reqMonthCode,
                weekLabel,
                startDateISO,
                endDateISO,
                division: reqDivision,
                requesterId: currentUser?.id || 'spv',
                requesterName,
                items: validItems,
                totalRequested,
                status: targetStatus,
                auditLog: [
                  {
                    atISO: nowISO,
                    byName: requesterName,
                    action:
                      mode === 'draft'
                        ? 'Simpan Draft Pengajuan Mingguan'
                        : 'Submit OK ke Approval Manager',
                  },
                ],
                createdAtISO: nowISO,
                updatedAtISO: nowISO,
              },
              ...latest.weeklyRequests,
            ];
          }
        } else {
          let docNumber =
            reqWeekNum === 'insidentil'
              ? `${selectedYear}-${reqMonthCode}-INS`
              : `${selectedYear}-${reqMonthCode}-W${reqWeekNum}`;
          if (reqWeekNum === 'insidentil') {
            const existingInsCount = latest.weeklyRequests.filter(
              (r) =>
                r.year === selectedYear &&
                r.monthCode === reqMonthCode &&
                /-INS(-\d+)?$/i.test(r.docNumber)
            ).length;
            if (existingInsCount > 0) {
              docNumber = `${selectedYear}-${reqMonthCode}-INS-${existingInsCount + 1}`;
            }
          }
          const created: WeeklyBudgetRequest = {
            id: `req-${Date.now()}`,
            docNumber,
            year: selectedYear,
            monthCode: reqMonthCode,
            weekLabel,
            startDateISO,
            endDateISO,
            division: reqDivision,
            requesterId: currentUser?.id || 'spv',
            requesterName,
            items: validItems,
            totalRequested,
            status: targetStatus,
            auditLog: [
              {
                atISO: nowISO,
                byName: requesterName,
                action:
                  mode === 'draft'
                    ? 'Simpan Draft Pengajuan Mingguan'
                    : 'Submit OK ke Approval Manager',
              },
            ],
            createdAtISO: nowISO,
            updatedAtISO: nowISO,
          };
          nextRequests = [created, ...latest.weeklyRequests];
        }
        return { ...latest, weeklyRequests: nextRequests };
      });

      if (!res.ok) {
        setCenterNotif({
          type: 'error',
          title: 'Gagal Menyimpan ke Server',
          message:
            res.error ||
            'Pengajuan gagal disimpan ke database server. Pastikan hak akses user mengizinkan simpan data.',
        });
        return;
      }

      resetWeeklyFormBlank();
      setCenterNotif({
        type: 'success',
        title: mode === 'draft' ? 'Draft Berhasil Disimpan' : 'Pengajuan Berhasil Dikirim',
        message:
          mode === 'draft'
            ? `Draft pengajuan ${weekLabel} tersimpan. Saat Anda membuka menu Form Pengajuan kembali, data ini akan otomatis muncul.`
            : `Form pengajuan ${weekLabel} (${formatIDR(totalRequested)}) telah masuk ke proses Approval Manager.`,
      });
    } catch (err) {
      setCenterNotif({
        type: 'error',
        title: 'Proses Gagal',
        message: err instanceof Error ? err.message : 'Terjadi kesalahan saat menyimpan data.',
      });
    }
  };

  const handleClearAllBudgetData = async () => {
    if (!window.confirm('Kosongkan seluruh data Budget Tahunan & Pengajuan Mingguan saat ini?')) {
      return;
    }
    const emptyAnnual: BudgetAnnualYearData = {
      ...createDefault2026BudgetData(),
      year: selectedYear,
    };
    await applyStoreMutation(
      () => ({
        version: 1,
        annualByYear: { [String(selectedYear)]: emptyAnnual },
        weeklyRequests: [],
        updatedAtISO: new Date().toISOString(),
      }),
      'Seluruh data Budgeting & Finance berhasil dikosongkan.'
    );
  };

  const handleManagerDecision = async (decision: 'OK' | 'Revisi' | 'NOK') => {
    if (!approvalModalReq) return;
    if ((decision === 'Revisi' || decision === 'NOK') && !approvalNote.trim()) {
      pushToast(`Mohon isi catatan alasan ${decision}.`, 'warning');
      return;
    }
    const nowISO = new Date().toISOString();
    const managerName = currentUser?.fullName || currentUser?.username || 'Manager';
    const nextStatus: WeeklyBudgetStatus =
      decision === 'OK' ? 'approved_manager' : decision === 'Revisi' ? 'revision' : 'rejected';

    const targetReqId = approvalModalReq.id;
    const noteTrim = approvalNote.trim();
    const res = await applyStoreMutation(
      (latest) => ({
        ...latest,
        weeklyRequests: latest.weeklyRequests.map((r) =>
          r.id === targetReqId
            ? {
                ...r,
                status: nextStatus,
                managerApproval: {
                  decision,
                  byName: managerName,
                  atISO: nowISO,
                  note: noteTrim,
                },
                auditLog: [
                  ...r.auditLog,
                  {
                    atISO: nowISO,
                    byName: managerName,
                    action: `Approval Manager: ${decision}`,
                    detail: noteTrim || undefined,
                  },
                ],
                updatedAtISO: nowISO,
              }
            : r
        ),
      }),
      `Keputusan Manager (${decision}) berhasil disimpan.`
    );
    if (res.ok) {
      setApprovalModalReq(null);
      setApprovalNote('');
    }
  };

  // ==================== MONITORING ANGGARAN & PENCAIRAN ====================
  const [monitorStatusFilter, setMonitorStatusFilter] = useState<'all' | WeeklyBudgetStatus>('all');
  const [expandedMonitorIds, setExpandedMonitorIds] = useState<Set<string>>(() => new Set());
  const [expandedLpjIds, setExpandedLpjIds] = useState<Set<string>>(() => new Set());

  // ==================== LAPORAN PERTANGGUNG JAWABAN ANGGARAN (LPJ + NOTA PER ITEM) ====================
  const [lpjModalReq, setLpjModalReq] = useState<WeeklyBudgetRequest | null>(null);
  const [lpjFocusItemId, setLpjFocusItemId] = useState<string | null>(null);
  const [lpjItems, setLpjItems] = useState<WeeklyBudgetItem[]>([]);
  const [lpjReceipts, setLpjReceipts] = useState<BudgetReceiptAttachment[]>([]);
  const [previewDataUrl, setPreviewDataUrl] = useState<string | null>(null);

  const openLpjModal = (req: WeeklyBudgetRequest, focusItemId?: string) => {
    setLpjModalReq(req);
    setLpjFocusItemId(focusItemId ?? null);
    setLpjItems(
      req.items.map((it) => {
        const details = Array.isArray(it.realizationDetails)
          ? it.realizationDetails.map((d) => ({ ...d }))
          : [];
        const detailsTotal =
          details.length > 0
            ? details.reduce((s, d) => s + Math.round((d.price || 0) * (d.qty || 0)), 0)
            : it.realizedAmount > 0
            ? it.realizedAmount
            : it.requestedAmount;
        return {
          ...it,
          realizationDetails: details,
          realizedAmount: detailsTotal,
        };
      })
    );
    setLpjReceipts(req.lpj?.receipts ? [...req.lpj.receipts] : []);
  };

  const addLpjDetailRow = (itemId: string) => {
    const newRow: WeeklyRealizationDetailItem = {
      id: `rdet-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      description: '',
      price: 0,
      qty: 1,
    };
    setLpjItems((prev) =>
      prev.map((x) => {
        if (x.id !== itemId) return x;
        const nextDetails = [...(x.realizationDetails ?? []), newRow];
        const sumTotal = nextDetails.reduce(
          (s, d) => s + Math.round((d.price || 0) * (d.qty || 0)),
          0
        );
        return {
          ...x,
          realizationDetails: nextDetails,
          realizedAmount: sumTotal,
        };
      })
    );
  };

  const updateLpjDetailRow = (
    itemId: string,
    detailId: string,
    patch: Partial<WeeklyRealizationDetailItem>
  ) => {
    setLpjItems((prev) =>
      prev.map((x) => {
        if (x.id !== itemId) return x;
        const nextDetails = (x.realizationDetails ?? []).map((d) =>
          d.id === detailId ? { ...d, ...patch } : d
        );
        const sumTotal = nextDetails.reduce(
          (s, d) => s + Math.round((d.price || 0) * (d.qty || 0)),
          0
        );
        return {
          ...x,
          realizationDetails: nextDetails,
          realizedAmount: sumTotal,
        };
      })
    );
  };

  const removeLpjDetailRow = (itemId: string, detailId: string) => {
    setLpjItems((prev) =>
      prev.map((x) => {
        if (x.id !== itemId) return x;
        const nextDetails = (x.realizationDetails ?? []).filter((d) => d.id !== detailId);
        const sumTotal =
          nextDetails.length > 0
            ? nextDetails.reduce((s, d) => s + Math.round((d.price || 0) * (d.qty || 0)), 0)
            : 0;
        return {
          ...x,
          realizationDetails: nextDetails,
          realizedAmount: sumTotal,
        };
      })
    );
  };

  const handleUploadReceiptFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length === 0) return;
    const uploaded: BudgetReceiptAttachment[] = [];
    for (const f of files) {
      const dataUrl = await readFileAsCompressedDataUrl(f);
      uploaded.push({
        id: `rcp-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        fileName: f.name,
        fileType: f.type,
        dataUrl,
        uploadedAtISO: new Date().toISOString(),
      });
    }
    setLpjReceipts((prev) => [...prev, ...uploaded]);
  };

  const handleSaveLpj = async () => {
    if (!lpjModalReq) return;
    const paidAmount = lpjModalReq.totalRequested;
    const totalRealized = lpjItems.reduce((s, it) => s + (it.realizedAmount || 0), 0);
    const difference = paidAmount - totalRealized;
    const settlementAction: 'exact' | 'refund_to_finance' | 'reimburse_shortfall' =
      difference === 0 ? 'exact' : difference > 0 ? 'refund_to_finance' : 'reimburse_shortfall';
    const nowISO = new Date().toISOString();
    const actorName = currentUser?.fullName || currentUser?.username || 'MD / MKT';

    const targetReqId = lpjModalReq.id;
    const savedItems = lpjItems.map((it) => {
      const details = (it.realizationDetails ?? []).filter(
        (d) => d.description.trim() !== '' || d.price > 0
      );
      const calcTotal =
        details.length > 0
          ? details.reduce((s, d) => s + Math.round((d.price || 0) * (d.qty || 0)), 0)
          : Math.round(it.realizedAmount || 0);
      return {
        ...it,
        realizationDetails: details,
        realizedAmount: calcTotal,
      };
    });
    const finalTotalRealized = savedItems.reduce((s, it) => s + (it.realizedAmount || 0), 0);
    const finalDifference = paidAmount - finalTotalRealized;
    const finalSettlementAction: 'exact' | 'refund_to_finance' | 'reimburse_shortfall' =
      finalDifference === 0
        ? 'exact'
        : finalDifference > 0
        ? 'refund_to_finance'
        : 'reimburse_shortfall';

    const res = await applyStoreMutation(
      (latest) => ({
        ...latest,
        weeklyRequests: latest.weeklyRequests.map((r) =>
          r.id === targetReqId
            ? {
                ...r,
                items: savedItems,
                status: 'closed' as WeeklyBudgetStatus,
                lpj: {
                  submittedAtISO: r.lpj?.submittedAtISO ?? nowISO,
                  submittedByName: r.lpj?.submittedByName ?? actorName,
                  totalRealized: finalTotalRealized,
                  difference: finalDifference,
                  settlementAction: finalSettlementAction,
                  receipts: lpjReceipts,
                },
                auditLog: [
                  ...r.auditLog,
                  {
                    atISO: nowISO,
                    byName: actorName,
                    action: 'Simpan Realisasi Pertanggung Jawaban Anggaran',
                    detail: `Realisasi: ${formatIDR(finalTotalRealized)}${
                      lpjReceipts.length > 0 ? ` (${lpjReceipts.length} nota)` : ' (tanpa lampiran)'
                    }`,
                  },
                ],
                updatedAtISO: nowISO,
              }
            : r
        ),
      }),
      'Realisasi pertanggung jawaban anggaran berhasil disimpan & masuk ke Report Realisasi.'
    );
    if (res.ok) {
      setLpjModalReq(null);
      setLpjFocusItemId(null);
    }
  };

  const handlePrintAndMarkPrinted = async (req: WeeklyBudgetRequest) => {
    await generateWeeklyApprovalPDF(req);
    const nowISO = new Date().toISOString();
    await applyStoreMutation(
      (latest) => ({
        ...latest,
        weeklyRequests: latest.weeklyRequests.map((r) =>
          r.id === req.id
            ? {
                ...r,
                printedAtISO: nowISO,
                updatedAtISO: nowISO,
              }
            : r
        ),
      }),
      `Dokumen ${req.docNumber} dicetak & dipindahkan ke Laporan Pertanggung Jawaban Anggaran.`
    );
  };

  // ==================== REPORT REALISASI (2 VERSIONS) ====================
  const [reportMode, setReportMode] = useState<'compare' | 'realization' | 'budget'>('compare');
  const categories = useMemo(
    () => Array.from(new Set(activeAnnual.activities.map((a) => a.category))),
    [activeAnnual.activities]
  );
  const allMasterCatsExpanded =
    categories.length > 0 && categories.every((c) => expandedMasterCats.has(c));
  const toggleAllMasterCats = () => {
    if (allMasterCatsExpanded) {
      setExpandedMasterCats(new Set());
    } else {
      setExpandedMasterCats(new Set(categories));
    }
  };

  const reportSummary = useMemo(() => {
    let totalBudget = 0;
    for (const act of activeAnnual.activities) {
      if (isFullReport) totalBudget += sumBudgetMonths(act.months);
    }
    let totalWeekly = 0;
    let totalRealized = 0;
    let totalReserved = 0;
    const sourceReqs = (
      isFullReport ? store.weeklyRequests.filter((r) => r.year === selectedYear) : scopedRequests
    ).filter((r) => r.status !== 'draft' && r.status !== 'rejected');

    for (const req of sourceReqs) {
      totalWeekly += req.totalRequested;
      if (req.status === 'closed') {
        totalRealized += req.lpj?.totalRealized ?? req.totalRequested;
      } else if (req.status === 'lpj_submitted' || req.status === 'disbursed') {
        totalRealized += req.lpj?.totalRealized ?? 0;
        totalReserved += req.totalRequested;
      } else if (req.status === 'pending_manager' || req.status === 'approved_manager') {
        totalReserved += req.totalRequested;
      }
    }
    return {
      totalBudget,
      totalWeekly,
      totalRealized,
      totalReserved,
      remaining: isFullReport
        ? totalBudget - totalRealized - totalReserved
        : totalWeekly - totalRealized,
      pctAbsorption: isFullReport
        ? totalBudget > 0
          ? (totalRealized / totalBudget) * 100
          : 0
        : totalWeekly > 0
        ? (totalRealized / totalWeekly) * 100
        : 0,
    };
  }, [activeAnnual.activities, store.weeklyRequests, scopedRequests, selectedYear, isFullReport]);

  // SPV Expand/Collapse Hierarchical Tree (Tahun -> Bulan -> Week -> No. Dokumen -> Detail Anggaran)
  const [spvExpandDepth, setSpvExpandDepth] = useState<number>(2);
  const [spvExpandedIds, setSpvExpandedIds] = useState<Set<string>>(() => new Set());

  const spvReportTree = useMemo(() => {
    const validReqs = scopedRequests.filter((r) => r.status !== 'draft');
    const yearMap = new Map<number, Map<string, Map<string, WeeklyBudgetRequest[]>>>();
    for (const r of validReqs) {
      if (!yearMap.has(r.year)) yearMap.set(r.year, new Map());
      const mMap = yearMap.get(r.year)!;
      if (!mMap.has(r.monthCode)) mMap.set(r.monthCode, new Map());
      const wMap = mMap.get(r.monthCode)!;
      if (!wMap.has(r.weekLabel)) wMap.set(r.weekLabel, []);
      wMap.get(r.weekLabel)!.push(r);
    }

    const years = Array.from(yearMap.entries())
      .sort((a, b) => b[0] - a[0])
      .map(([yr, mMap]) => {
        const months = Array.from(mMap.entries())
          .sort((a, b) => b[0].localeCompare(a[0]))
          .map(([mc, wMap]) => {
            const mName = `${MONTH_NAMES_ID[Number(mc) - 1] ?? mc} ${yr}`;
            const weeks = Array.from(wMap.entries()).map(([wLabel, docs]) => {
              const wBudget = docs.reduce((s, d) => s + d.totalRequested, 0);
              const wReal = docs.reduce((s, d) => s + (d.lpj?.totalRealized ?? 0), 0);
              return {
                key: `w:${yr}:${mc}:${wLabel}`,
                label: wLabel,
                budget: wBudget,
                realized: wReal,
                docs,
              };
            });
            return {
              key: `m:${yr}:${mc}`,
              label: mName,
              budget: weeks.reduce((s, w) => s + w.budget, 0),
              realized: weeks.reduce((s, w) => s + w.realized, 0),
              weeks,
            };
          });
        return {
          key: `y:${yr}`,
          label: `Tahun ${yr}`,
          budget: months.reduce((s, m) => s + m.budget, 0),
          realized: months.reduce((s, m) => s + m.realized, 0),
          months,
        };
      });
    return years;
  }, [scopedRequests]);

  const handleSetSpvDepth = (depth: number) => {
    setSpvExpandDepth(depth);
    const next = new Set<string>();
    for (const y of spvReportTree) {
      if (depth >= 1) next.add(y.key);
      for (const m of y.months) {
        if (depth >= 2) next.add(m.key);
        for (const w of m.weeks) {
          if (depth >= 3) next.add(w.key);
          for (const d of w.docs) {
            if (depth >= 4) next.add(`d:${d.id}`);
          }
        }
      }
    }
    setSpvExpandedIds(next);
  };

  useEffect(() => {
    handleSetSpvDepth(spvExpandDepth);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [spvReportTree.length]);

  const handleExportReportExcel = () => {
    if (!isFullReport) {
      const header = [
        'Periode Minggu',
        'No. Dokumen',
        'Bagian / Pengaju',
        'Aktivitas',
        'Anggaran Mingguan (Rp)',
        'Dana Cair (Rp)',
        'Realisasi (Rp)',
        'Selisih (Rp)',
        'Status',
      ];
      const rows = scopedRequests.map((r) => {
        const paid = r.disbursement?.paidAmount ?? 0;
        const real = r.lpj?.totalRealized ?? 0;
        return [
          r.weekLabel,
          r.docNumber,
          `${r.division} (${r.requesterName})`,
          r.items.map((i) => i.activityName).join(', '),
          r.totalRequested,
          paid,
          real,
          r.totalRequested - real,
          WEEKLY_STATUS_META[r.status]?.label ?? r.status,
        ];
      });
      const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, `Realisasi_Mingguan_${selectedYear}`);
      XLSX.writeFile(wb, `Report_Realisasi_Mingguan_${selectedYear}.xlsx`);
      pushToast(`File Report_Realisasi_Mingguan_${selectedYear}.xlsx berhasil diunduh.`, 'success');
      return;
    }

    const yy = String(selectedYear).slice(-2);
    const header = [
      'Keterangan',
      ...MONTH_SHORT_EN.map((m) => `${m}-${yy}`),
      'TOTAL BUDGET TAHUNAN',
      'ANGGARAN MINGGUAN',
      'REALISASI',
      'SISA SALDO',
      'SERAPAN %',
    ];
    const rows: Array<Array<string | number>> = [header];
    rows.push([
      'Jumlah Toko',
      ...MONTH_CODES.map((mc) => activeAnnual.storeCounts[mc] || 6),
      activeAnnual.storeCounts['12'] || 6,
      '',
      '',
      '',
      '',
    ]);

    for (const cat of categories) {
      const items = activeAnnual.activities.filter((a) => a.category === cat);
      const catBudgetTotal = items.reduce((s, a) => s + sumBudgetMonths(a.months), 0);
      const catWeeklyTotal = items.reduce(
        (s, a) => s + (activityUsageMap.get(a.id)?.weeklyRequested ?? 0),
        0
      );
      const catRealTotal = items.reduce(
        (s, a) => s + (activityUsageMap.get(a.id)?.realized ?? 0),
        0
      );
      const catMonths = MONTH_CODES.map((mc) =>
        items.reduce((s, a) => {
          const val =
            reportMode === 'budget'
              ? a.months[mc] || 0
              : activityUsageMap.get(a.id)?.byMonthRealized[mc] || 0;
          return s + val;
        }, 0)
      );
      rows.push([
        cat,
        ...catMonths,
        catBudgetTotal,
        catWeeklyTotal,
        catRealTotal,
        catBudgetTotal - catRealTotal,
        catBudgetTotal > 0 ? Number(((catRealTotal / catBudgetTotal) * 100).toFixed(2)) : 0,
      ]);
      for (const act of items) {
        const bTotal = sumBudgetMonths(act.months);
        const wTotal = activityUsageMap.get(act.id)?.weeklyRequested ?? 0;
        const rTotal = activityUsageMap.get(act.id)?.realized ?? 0;
        rows.push([
          `- ${act.name}`,
          ...MONTH_CODES.map((mc) =>
            reportMode === 'budget'
              ? act.months[mc] || 0
              : activityUsageMap.get(act.id)?.byMonthRealized[mc] || 0
          ),
          bTotal,
          wTotal,
          rTotal,
          bTotal - rTotal,
          bTotal > 0 ? Number(((rTotal / bTotal) * 100).toFixed(2)) : 0,
        ]);
      }
      rows.push([]);
    }

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `Realisasi_${selectedYear}`);
    XLSX.writeFile(wb, `Report_Realisasi_Budget_Full_${selectedYear}.xlsx`);
    pushToast(`File Report_Realisasi_Budget_Full_${selectedYear}.xlsx berhasil diunduh.`, 'success');
  };

  const weeklyCounts = useMemo(() => {
    return {
      total: scopedRequests.length,
      pendingManager: scopedRequests.filter((r) => r.status === 'pending_manager').length,
      readyFinance: scopedRequests.filter((r) => r.status === 'approved_manager').length,
      waitingLpj: scopedRequests.filter((r) => r.status === 'disbursed' || r.status === 'lpj_submitted').length,
      closed: scopedRequests.filter((r) => r.status === 'closed').length,
    };
  }, [scopedRequests]);

  const sectionTitles: Record<BudgetFinanceSection, string> = {
    master: 'Master Budget Tahunan',
    weekly: 'Form Pengajuan',
    disbursement: 'Monitoring Anggaran',
    lpj: 'Laporan Pertanggung Jawaban Anggaran',
    report: 'Report Realisasi Budget',
  };

  // Enforce Master Budget Tahunan only for Manager / Super Admin
  if (activeSection === 'master' && !isManagerOrAdmin) {
    return (
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-10 text-center space-y-3">
        <div className="w-12 h-12 rounded-2xl bg-amber-100 dark:bg-amber-950/50 text-amber-700 dark:text-amber-300 mx-auto flex items-center justify-center">
          <Lock className="w-6 h-6" />
        </div>
        <h2 className="text-lg font-bold text-[#5C4E0E] dark:text-white">
          Akses Terbatas — Khusus Manager
        </h2>
        <p className="text-xs text-slate-500 dark:text-slate-400 max-w-md mx-auto">
          Menu Master Budget Tahunan hanya dapat dilihat dan dikelola oleh akun dengan hak akses Manager.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      <input
        ref={annualFileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleUploadAnnualExcel}
        className="hidden"
      />

      {/* Minimalist Clean Header (Icon + Title + Badge only, per AGENTS.md) */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-[#DDD5B8]/60 dark:bg-amber-950/50 border border-[#E8E2CC] dark:border-amber-800/50 flex items-center justify-center shrink-0">
            <Wallet className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />
          </div>
          <div className="flex items-center gap-2.5 flex-wrap">
            <h1 className="text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
              {sectionTitles[activeSection]}
            </h1>
            <span className="px-2.5 py-0.5 rounded-full text-xs font-bold bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-800 dark:text-amber-300">
              Tahun {selectedYear}
            </span>
            {activeSection === 'report' && (
              <span className="px-2.5 py-0.5 rounded-full text-xs font-bold bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300">
                {isFullReport ? 'Full Manager View' : 'Tim / User View'}
              </span>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <TableRefreshButton />
          <select
            value={selectedYear}
            onChange={(e) => setSelectedYear(Number(e.target.value))}
            className="px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-bold text-[#5C4E0E] dark:text-white"
          >
            {AVAILABLE_YEARS.map((y) => (
              <option key={y} value={y}>
                Tahun {y}
              </option>
            ))}
          </select>

          {activeSection === 'master' && (
            <>
              <button
                type="button"
                onClick={() => downloadBudgetAnnualTemplateXLSX(activeAnnual)}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC]"
              >
                <Download className="w-4 h-4" />
                <span>Template Excel</span>
              </button>
              {canEdit && (
                <>
                  <button
                    type="button"
                    onClick={() => annualFileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC]"
                  >
                    <Upload className="w-4 h-4 text-[#F9A602]" />
                    <span>Import Budget Tahunan</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setNewActModal(true)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#F9A602] hover:bg-[#e09502] text-slate-950 text-xs font-bold"
                  >
                    <Plus className="w-4 h-4" />
                    <span>Tambah Aktivitas</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleClearAllBudgetData}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-rose-200 dark:border-rose-800/60 bg-rose-50 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-xs font-semibold hover:bg-rose-100"
                  >
                    <Trash2 className="w-4 h-4" />
                    <span>Kosongkan Data</span>
                  </button>
                </>
              )}
            </>
          )}

          {activeSection === 'weekly' && (
            <button
              type="button"
              onClick={() => downloadWeeklyTemplateXLSX(activeAnnual.activities)}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC]"
            >
              <Download className="w-4 h-4" />
              <span>Template Excel</span>
            </button>
          )}

          {activeSection === 'report' && (
            <button
              type="button"
              onClick={handleExportReportExcel}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] hover:bg-[#e09502] text-slate-950 text-xs font-bold shadow-sm"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>Export Excel</span>
            </button>
          )}
        </div>
      </div>

      {/* 4 Summary KPI Cards (Respects isFullReport so non-manager never sees Annual Budget) */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            {isFullReport ? `Total Pagu Budget ${selectedYear}` : 'Total Anggaran Mingguan Diajukan'}
          </div>
          <div className="text-xl font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-1.5">
            {formatIDR(isFullReport ? reportSummary.totalBudget : reportSummary.totalWeekly)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1">
            {isFullReport
              ? `${activeAnnual.activities.length} pos aktivitas`
              : `${weeklyCounts.total} form pengajuan Anda`}
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Dana On-Process / Menunggu
          </div>
          <div className="text-xl font-bold font-mono-num text-amber-600 dark:text-amber-400 mt-1.5">
            {formatIDR(reportSummary.totalReserved)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1">
            {weeklyCounts.pendingManager} tunggu Manager · {weeklyCounts.readyFinance} siap Finance
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Realisasi Pertanggung Jawaban
          </div>
          <div className="text-xl font-bold font-mono-num text-emerald-600 dark:text-emerald-400 mt-1.5">
            {formatIDR(reportSummary.totalRealized)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1">
            Serapan {reportSummary.pctAbsorption.toFixed(1)}%
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            {isFullReport ? 'Sisa Saldo Tahunan' : 'Selisih Mingguan vs Realisasi'}
          </div>
          <div className="text-xl font-bold font-mono-num text-slate-900 dark:text-white mt-1.5">
            {formatIDR(reportSummary.remaining)}
          </div>
          <div className="text-[11px] text-slate-400 mt-1">
            {weeklyCounts.waitingLpj} menunggu LPJ/Nota
          </div>
        </div>
      </div>

      {/* SECTION 1: MASTER BUDGET TAHUNAN */}
      {activeSection === 'master' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
          <div className="overflow-auto max-h-[calc(100vh-220px)]">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-20">
                <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                  <th className="py-2.5 px-3 sticky left-0 top-0 bg-[#DDD5B8] dark:bg-slate-800 z-30 min-w-[230px] border-r border-[#C9BE98] dark:border-slate-700">
                    <div className="flex items-center justify-between gap-2">
                      <span>Keterangan</span>
                      {categories.length > 0 && (
                        <button
                          type="button"
                          onClick={toggleAllMasterCats}
                          title={allMasterCatsExpanded ? 'Collapse semua kategori' : 'Expand semua kategori'}
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white/70 dark:bg-slate-700 text-[10px] font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-white dark:hover:bg-slate-600 transition-colors"
                        >
                          {allMasterCatsExpanded ? (
                            <>
                              <ChevronDown className="w-3 h-3" />
                              <span>Collapse</span>
                            </>
                          ) : (
                            <>
                              <ChevronRight className="w-3 h-3" />
                              <span>Expand</span>
                            </>
                          )}
                        </button>
                      )}
                    </div>
                  </th>
                  {MONTH_SHORT_EN.map((m) => (
                    <th key={m} className="py-2.5 px-2.5 text-right whitespace-nowrap min-w-[100px] sticky top-0 bg-[#DDD5B8] dark:bg-slate-800 z-20">
                      {m}-{String(selectedYear).slice(-2)}
                    </th>
                  ))}
                  <th className="py-2.5 px-3 text-right whitespace-nowrap bg-[#C9BE98] dark:bg-slate-700 sticky top-0 z-20 min-w-[120px]">
                    TOTAL
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                <tr className="bg-[#FDF9EC] dark:bg-slate-800/50 font-semibold text-[#5C4E0E] dark:text-slate-200">
                  <td className="py-2 px-3 sticky left-0 bg-[#FDF9EC] dark:bg-slate-800 z-10 border-r border-[#E8E2CC] dark:border-slate-700">
                    Jumlah Toko
                  </td>
                  {MONTH_CODES.map((mc) => (
                    <td key={mc} className="py-2 px-2.5 text-right font-mono-num">
                      {activeAnnual.storeCounts[mc] || 6}
                    </td>
                  ))}
                  <td className="py-2 px-3 text-right font-mono-num font-bold">
                    {activeAnnual.storeCounts['12'] || 6}
                  </td>
                </tr>

                {categories.map((cat) => {
                  const items = activeAnnual.activities.filter((a) => a.category === cat);
                  const catMonthSums = MONTH_CODES.map((mc) =>
                    items.reduce((s, a) => s + (a.months[mc] || 0), 0)
                  );
                  const catTotal = catMonthSums.reduce((s, v) => s + v, 0);
                  const isCatExpanded = expandedMasterCats.has(cat);
                  return (
                    <React.Fragment key={cat}>
                      <tr
                        onClick={() => toggleMasterCat(cat)}
                        className="bg-[#FAF5E4] dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-amber-300 cursor-pointer hover:bg-[#EFE9D4]/80 dark:hover:bg-slate-800"
                      >
                        <td className="py-2 px-3 sticky left-0 bg-[#FAF5E4] dark:bg-slate-800 z-10 border-r border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            {isCatExpanded ? (
                              <ChevronDown className="w-3.5 h-3.5 shrink-0" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5 shrink-0" />
                            )}
                            <span>{cat}</span>
                            <span className="text-[10px] font-normal opacity-75">
                              ({items.length})
                            </span>
                          </div>
                        </td>
                        {catMonthSums.map((val, i) => (
                          <td key={MONTH_CODES[i]} className="py-2 px-2.5 text-right font-mono-num">
                            {formatNumID(val)}
                          </td>
                        ))}
                        <td className="py-2 px-3 text-right font-mono-num bg-[#EFE9D4]/70 dark:bg-slate-700/60">
                          {formatNumID(catTotal)}
                        </td>
                      </tr>
                      {isCatExpanded && items.map((act) => (
                        <tr
                          key={act.id}
                          className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 text-slate-700 dark:text-slate-200"
                        >
                          <td className="py-2 px-3 pl-6 sticky left-0 bg-white dark:bg-slate-900 z-10 border-r border-[#E8E2CC] dark:border-slate-800 whitespace-nowrap">
                            - {act.name}
                          </td>
                          {MONTH_CODES.map((mc) => {
                            const isEd = editingCell?.actId === act.id && editingCell.mc === mc;
                            const val = act.months[mc] || 0;
                            return (
                              <td key={mc} className="py-1.5 px-2 text-right font-mono-num">
                                {isEd ? (
                                  <input
                                    type="text"
                                    autoFocus
                                    value={editingCell.val}
                                    onChange={(e) =>
                                      setEditingCell({ ...editingCell, val: e.target.value })
                                    }
                                    onBlur={handleSaveEditedCell}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') void handleSaveEditedCell();
                                      if (e.key === 'Escape') setEditingCell(null);
                                    }}
                                    className="w-24 px-1.5 py-0.5 text-right rounded border border-[#5C4E0E] bg-white dark:bg-slate-800 text-xs"
                                  />
                                ) : (
                                  <button
                                    type="button"
                                    disabled={!canEdit}
                                    onClick={() =>
                                      setEditingCell({ actId: act.id, mc, val: String(val) })
                                    }
                                    className="w-full text-right hover:underline disabled:cursor-default"
                                  >
                                    {val > 0 ? formatNumID(val) : '0'}
                                  </button>
                                )}
                              </td>
                            );
                          })}
                          <td className="py-2 px-3 text-right font-mono-num font-bold bg-[#FDF9EC]/50 dark:bg-slate-800/40">
                            {formatNumID(sumBudgetMonths(act.months))}
                          </td>
                        </tr>
                      ))}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SECTION 2: FORM PENGAJUAN (LANGSUNG TABEL FORM PER MINGGU + BATAL / SIMPAN / OK) */}
      {activeSection === 'weekly' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4 shadow-xs">
          <div className="grid grid-cols-1 sm:grid-cols-4 gap-3 text-xs">
            <div>
              <label className="block font-semibold mb-1 text-[#5C4E0E] dark:text-slate-300">
                Bulan
              </label>
              <select
                value={reqMonthCode}
                onChange={(e) => setReqMonthCode(e.target.value as MonthCode)}
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                {MONTH_CODES.map((mc, idx) => (
                  <option key={mc} value={mc}>
                    {MONTH_NAMES_ID[idx]} {selectedYear}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block font-semibold mb-1 text-[#5C4E0E] dark:text-slate-300">
                Periode Minggu
              </label>
              <select
                value={String(reqWeekNum)}
                onChange={(e) =>
                  setReqWeekNum(e.target.value === 'insidentil' ? 'insidentil' : Number(e.target.value))
                }
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                {[1, 2, 3, 4, 5].map((w) => (
                  <option key={w} value={String(w)}>
                    Minggu {w}
                  </option>
                ))}
                <option value="insidentil">Insidentil</option>
              </select>
            </div>
            <div>
              <label className="block font-semibold mb-1 text-[#5C4E0E] dark:text-slate-300">
                Bagian / Divisi
              </label>
              <input
                type="text"
                value={reqDivision}
                onChange={(e) => setReqDivision(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
              />
            </div>
            <div className="flex flex-col justify-end">
              <div className="px-3 py-2 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 font-bold text-[#5C4E0E] dark:text-amber-300 flex items-center justify-between gap-2">
                <span>
                  {buildWeeklyPeriodRange(selectedYear, reqMonthCode, reqWeekNum).weekLabel}
                </span>
                {loadedDraftLabel && (
                  <span className="px-2 py-0.5 rounded-full text-[10px] bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                    {loadedDraftLabel}
                  </span>
                )}
              </div>
            </div>
          </div>

          <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold">
                  <th className="py-2.5 px-2.5 w-8 text-center">No</th>
                  <th className="py-2.5 px-2.5 min-w-[125px]">Jenis Akun</th>
                  <th className="py-2.5 px-2.5 min-w-[155px]">Kelompok / Pos</th>
                  <th className="py-2.5 px-2.5 min-w-[190px]">Item / Uraian Kebutuhan</th>
                  <th className="py-2.5 px-2.5 min-w-[120px]">Harga (Rp)</th>
                  <th className="py-2.5 px-2.5 min-w-[155px]">Metode (Tunai/TF)</th>
                  <th className="py-2.5 px-2.5 min-w-[130px]">Penerima / Vendor</th>
                  <th className="py-2.5 px-2.5 min-w-[130px]">Rekening / Info</th>
                  <th className="py-2.5 px-2 text-center w-10" />
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {reqItems.map((it, idx) => (
                  <tr key={it.id} className="bg-white dark:bg-slate-900">
                    <td className="py-2 px-2.5 text-center font-mono-num">{idx + 1}</td>
                    <td className="py-1.5 px-2">
                      <select
                        value={it.accountType || 'Promosi'}
                        onChange={(e) => {
                          const acc = e.target.value as BudgetAccountType;
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id ? { ...x, accountType: acc, category: acc } : x
                            )
                          );
                        }}
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 font-semibold"
                      >
                        {BUDGET_ACCOUNT_TYPES.map((acc) => (
                          <option key={acc} value={acc}>
                            {acc}
                          </option>
                        ))}
                      </select>
                    </td>
                    <td className="py-1.5 px-2">
                      {activeAnnual.activities.length > 0 ? (
                        <select
                          value={it.activityId}
                          onChange={(e) => {
                            const found = activeAnnual.activities.find(
                              (a) => a.id === e.target.value
                            );
                            if (!found) return;
                            setReqItems((p) =>
                              p.map((x) =>
                                x.id === it.id
                                  ? {
                                      ...x,
                                      activityId: found.id,
                                      groupName: found.name,
                                      activityName: found.name,
                                    }
                                  : x
                              )
                            );
                          }}
                          className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                        >
                          <option value="">-- Pilih Pos --</option>
                          {activeAnnual.activities.map((a) => (
                            <option key={a.id} value={a.id}>
                              {a.category} - {a.name}
                            </option>
                          ))}
                        </select>
                      ) : (
                        <input
                          type="text"
                          value={it.groupName ?? it.activityName}
                          onChange={(e) =>
                            setReqItems((p) =>
                              p.map((x) =>
                                x.id === it.id
                                  ? {
                                      ...x,
                                      activityId: `custom-${idx + 1}`,
                                      groupName: e.target.value,
                                      activityName: e.target.value,
                                    }
                                  : x
                              )
                            )
                          }
                          placeholder="Kebutuhan Outlet / Marketing..."
                          className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                        />
                      )}
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        value={it.description}
                        onChange={(e) =>
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id ? { ...x, description: e.target.value } : x
                            )
                          )
                        }
                        placeholder="Item / uraian kebutuhan..."
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        inputMode="numeric"
                        value={formatIntegerInput(it.unitPrice)}
                        onChange={(e) => {
                          const price = parseIntegerInput(e.target.value);
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id
                                ? { ...x, unitPrice: price, qty: 1, requestedAmount: price }
                                : x
                            )
                          );
                        }}
                        placeholder="0"
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 font-mono-num text-right"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <select
                        value={it.disbursementMethod}
                        onChange={(e) =>
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id
                                ? {
                                    ...x,
                                    disbursementMethod: e.target.value as DisbursementMethod,
                                  }
                                : x
                            )
                          )
                        }
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                      >
                        {Object.entries(DISBURSEMENT_METHOD_LABELS).map(([k, lbl]) => (
                          <option key={k} value={k}>
                            {lbl}
                          </option>
                        ))}
                      </select>
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        value={it.recipientName}
                        onChange={(e) =>
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id ? { ...x, recipientName: e.target.value } : x
                            )
                          )
                        }
                        placeholder="Nama..."
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        value={it.bankInfo}
                        onChange={(e) =>
                          setReqItems((p) =>
                            p.map((x) => (x.id === it.id ? { ...x, bankInfo: e.target.value } : x))
                          )
                        }
                        placeholder="Rekening / Cash"
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                      />
                    </td>
                    <td className="py-1.5 px-2 text-center">
                      {reqItems.length > 1 && (
                        <button
                          type="button"
                          onClick={() => setReqItems((p) => p.filter((x) => x.id !== it.id))}
                          className="text-rose-500 hover:text-rose-600"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
            <div className="flex flex-wrap items-center gap-4">
              <button
                type="button"
                onClick={() => setReqItems((p) => [...p, makeBlankWeeklyItem()])}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-dashed border-[#5C4E0E]/40 text-xs font-semibold text-[#5C4E0E] dark:text-amber-300"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah Baris Rincian</span>
              </button>
              <div className="text-sm font-bold font-mono-num text-[#5C4E0E] dark:text-white">
                Total Pengajuan:{' '}
                {formatIDR(reqItems.reduce((s, i) => s + (i.requestedAmount || 0), 0))}
              </div>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={saving}
                onClick={handleWeeklyBatal}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={saving}
                onClick={() => handleWeeklySubmit('draft')}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-100 hover:bg-amber-200 text-[#5C4E0E] text-xs font-bold"
              >
                <Save className="w-4 h-4" />
                <span>Simpan</span>
              </button>
              <button
                type="button"
                disabled={saving}
                onClick={() => handleWeeklySubmit('ok')}
                className="inline-flex items-center gap-1.5 px-5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-sm"
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>OK</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* SECTION 3: MONITORING ANGGARAN (PROSES APPROVAL & PENCAIRAN FINANCE) */}
      {activeSection === 'disbursement' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center gap-2 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 text-xs">
            <span className="font-bold text-[#5C4E0E] dark:text-slate-200">Filter Status:</span>
            {(
              [
                { id: 'all', label: 'Semua' },
                { id: 'pending_manager', label: 'Tunggu Manager' },
                { id: 'approved_manager', label: 'Siap Cair (Finance)' },
                { id: 'disbursed', label: 'Sudah Cair' },
                { id: 'lpj_submitted', label: 'LPJ Disubmit' },
                { id: 'closed', label: 'Selesai' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setMonitorStatusFilter(opt.id)}
                className={`px-3 py-1 rounded-xl font-semibold transition-colors ${
                  monitorStatusFilter === opt.id
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950'
                    : 'bg-[#FDF9EC] dark:bg-slate-800 text-slate-600 dark:text-slate-300'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                    <th className="py-2.5 px-3">No. Dokumen</th>
                    <th className="py-2.5 px-3">Periode Minggu</th>
                    <th className="py-2.5 px-3">Bagian / Pengaju</th>
                    <th className="py-2.5 px-3">Approval Manager</th>
                    <th className="py-2.5 px-3">Metode Pencairan</th>
                    <th className="py-2.5 px-3 text-right">Nominal</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {scopedRequests
                    .filter(
                      (r) =>
                        r.status !== 'draft' &&
                        r.status !== 'closed' &&
                        !r.printedAtISO &&
                        (monitorStatusFilter === 'all' || r.status === monitorStatusFilter)
                    )
                    .map((req) => {
                      const st = WEEKLY_STATUS_META[req.status];
                      const method =
                        req.disbursement?.method ??
                        req.items[0]?.disbursementMethod ??
                        'transfer_vendor';
                      const isExpanded = expandedMonitorIds.has(req.id);
                      const isApprovedOrLater = [
                        'approved_manager',
                        'disbursed',
                        'lpj_submitted',
                        'closed',
                      ].includes(req.status);
                      return (
                        <React.Fragment key={req.id}>
                          <tr className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                            <td className="py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() =>
                                  setExpandedMonitorIds((prev) => {
                                    const next = new Set(prev);
                                    if (next.has(req.id)) next.delete(req.id);
                                    else next.add(req.id);
                                    return next;
                                  })
                                }
                                className="inline-flex items-center gap-1.5 hover:underline"
                                title="Klik untuk lihat list detail anggaran"
                              >
                                {isExpanded ? (
                                  <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                ) : (
                                  <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                )}
                                <span>{req.docNumber}</span>
                                <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 font-normal">
                                  {req.items.length} item
                                </span>
                              </button>
                            </td>
                            <td className="py-2.5 px-3">{req.weekLabel}</td>
                            <td className="py-2.5 px-3">
                              {req.requesterName} ({req.division})
                            </td>
                            <td className="py-2.5 px-3">{req.managerApproval?.byName ?? '-'}</td>
                            <td className="py-2.5 px-3">
                              <div className="font-semibold">{DISBURSEMENT_METHOD_LABELS[method]}</div>
                              {req.disbursement?.recipientName && (
                                <div className="text-[11px] text-slate-400">
                                  Penerima: {req.disbursement.recipientName}
                                </div>
                              )}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-num font-bold">
                              {formatIDR(req.disbursement?.paidAmount ?? req.totalRequested)}
                            </td>
                            <td className="py-2.5 px-3">
                              <span className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${st.color}`}>
                                {st.label}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 text-center whitespace-nowrap">
                              <div className="inline-flex items-center gap-1.5">
                                {req.status === 'pending_manager' && isManagerOrAdmin && (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setApprovalModalReq(req);
                                      setApprovalNote('');
                                    }}
                                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-semibold"
                                  >
                                    <CheckCircle2 className="w-3.5 h-3.5" />
                                    <span>Approval Manager</span>
                                  </button>
                                )}
                                {isApprovedOrLater && (
                                  <button
                                    type="button"
                                    onClick={() => void handlePrintAndMarkPrinted(req)}
                                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#5C4E0E] hover:bg-[#463b09] dark:bg-[#F9A602] dark:hover:bg-[#e09502] text-white dark:text-slate-950 text-[11px] font-bold"
                                    title="Cetak Form Anggaran Pekanan (PDF)"
                                  >
                                    <Printer className="w-3.5 h-3.5" />
                                    <span>Cetak</span>
                                  </button>
                                )}
                              </div>
                            </td>
                          </tr>
                          {isExpanded && (
                            <tr className="bg-[#FDF9EC]/50 dark:bg-slate-950/40">
                              <td colSpan={8} className="px-6 py-3">
                                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden bg-white dark:bg-slate-900">
                                  <table className="w-full text-left border-collapse text-[11px]">
                                    <thead>
                                      <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700">
                                        <th className="py-1.5 px-2.5 w-8 text-center">No</th>
                                        <th className="py-1.5 px-2.5">Jenis Akun</th>
                                        <th className="py-1.5 px-2.5">Kelompok / Pos</th>
                                        <th className="py-1.5 px-2.5">Item / Uraian</th>
                                        <th className="py-1.5 px-2.5 text-right">Harga</th>
                                        <th className="py-1.5 px-2.5 text-center">QTY</th>
                                        <th className="py-1.5 px-2.5 text-right">Biaya Total</th>
                                        <th className="py-1.5 px-2.5">Metode</th>
                                        <th className="py-1.5 px-2.5">Penerima</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                                      {req.items.map((it, idx) => (
                                        <tr key={it.id}>
                                          <td className="py-1.5 px-2.5 text-center font-mono-num">
                                            {idx + 1}
                                          </td>
                                          <td className="py-1.5 px-2.5 font-semibold">
                                            {it.accountType || it.category || '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5">
                                            {it.groupName || it.activityName || '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5">{it.description || '-'}</td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-num">
                                            {formatIDR(it.unitPrice ?? it.requestedAmount)}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-center font-mono-num">
                                            {it.qty ?? 1}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-num font-bold">
                                            {formatIDR(it.requestedAmount)}
                                          </td>
                                          <td className="py-1.5 px-2.5">
                                            {it.disbursementMethod === 'cash' ? 'Tunai' : 'TF'}
                                          </td>
                                          <td className="py-1.5 px-2.5">
                                            {it.recipientName || '-'}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* SECTION 4: LAPORAN PERTANGGUNG JAWABAN ANGGARAN (LPJ + NOTA) */}
      {activeSection === 'lpj' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                  <th className="py-2.5 px-3">No. Dokumen</th>
                  <th className="py-2.5 px-3">Periode Minggu</th>
                  <th className="py-2.5 px-3">Bagian / Pengaju</th>
                  <th className="py-2.5 px-3 text-right">Dana Cair</th>
                  <th className="py-2.5 px-3 text-right">Realisasi Nota</th>
                  <th className="py-2.5 px-3 text-right">Selisih</th>
                  <th className="py-2.5 px-3 text-center">Lampiran Nota</th>
                  <th className="py-2.5 px-3">Status</th>
                  <th className="py-2.5 px-3 text-center">Aksi</th>
                  <th className="py-2.5 px-3 text-center">Cetak</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {scopedRequests
                  .filter((r) =>
                    ['approved_manager', 'disbursed', 'lpj_submitted'].includes(r.status)
                  )
                  .map((req) => {
                    const paid = req.disbursement?.paidAmount ?? req.totalRequested;
                    const realized = req.lpj?.totalRealized ?? 0;
                    const diff = paid - realized;
                    const st = WEEKLY_STATUS_META[req.status];
                    const isLpjOpen = expandedLpjIds.has(req.id);
                    return (
                      <React.Fragment key={req.id}>
                        <tr className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                          <td className="py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedLpjIds((prev) => {
                                  const next = new Set(prev);
                                  if (next.has(req.id)) next.delete(req.id);
                                  else next.add(req.id);
                                  return next;
                                })
                              }
                              className="inline-flex items-center gap-1.5 hover:underline"
                              title="Klik untuk lihat realisasi per list anggaran"
                            >
                              {isLpjOpen ? (
                                <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                              ) : (
                                <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                              )}
                              <span>{req.docNumber}</span>
                              <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 font-normal">
                                {req.items.length} item
                              </span>
                            </button>
                          </td>
                          <td className="py-2.5 px-3">{req.weekLabel}</td>
                          <td className="py-2.5 px-3">
                            {req.requesterName} ({req.division})
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                            {formatIDR(paid)}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                            {realized > 0 ? formatIDR(realized) : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono-num">
                            {req.lpj ? formatIDR(diff) : '-'}
                          </td>
                          <td className="py-2.5 px-3 text-center">
                            {req.lpj?.receipts.length ? `${req.lpj.receipts.length} Nota` : 'Belum ada'}
                          </td>
                          <td className="py-2.5 px-3">
                            <span className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${st.color}`}>
                              {st.label}
                            </span>
                          </td>
                          <td className="py-2.5 px-3 text-center">
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedLpjIds((prev) => {
                                  const next = new Set(prev);
                                  if (next.has(req.id)) next.delete(req.id);
                                  else next.add(req.id);
                                  return next;
                                })
                              }
                              className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 font-semibold text-[11px] hover:bg-[#FDF9EC]"
                            >
                              {isLpjOpen ? 'Tutup Detail' : 'Lihat Detail'}
                            </button>
                          </td>
                          <td className="py-2.5 px-3 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => void generateWeeklyApprovalPDF(req)}
                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#DDD5B8] hover:bg-[#cfc5a1] text-[#5C4E0E] dark:bg-amber-500/20 dark:hover:bg-amber-500/30 dark:text-amber-300 font-semibold text-[11px]"
                              title="Cetak / Print Form Anggaran Pekanan"
                            >
                              <Printer className="w-3.5 h-3.5" />
                              <span>Cetak</span>
                            </button>
                          </td>
                        </tr>
                        {isLpjOpen && (
                          <tr className="bg-[#FDF9EC]/50 dark:bg-slate-950/40">
                            <td colSpan={10} className="px-6 py-3">
                              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden bg-white dark:bg-slate-900">
                                <table className="w-full text-left border-collapse text-[11px]">
                                  <thead>
                                    <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700">
                                      <th className="py-1.5 px-2.5 w-8 text-center">No</th>
                                      <th className="py-1.5 px-2.5">Jenis Akun</th>
                                      <th className="py-1.5 px-2.5">Kelompok / Pos</th>
                                      <th className="py-1.5 px-2.5">Item / Uraian</th>
                                      <th className="py-1.5 px-2.5 text-right">Anggaran</th>
                                      <th className="py-1.5 px-2.5 text-right text-emerald-700 dark:text-emerald-400">
                                        Realisasi
                                      </th>
                                      <th className="py-1.5 px-2.5 text-right">Selisih</th>
                                      <th className="py-1.5 px-2.5 text-center">Aksi</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                                    {req.items.map((it, idx) => {
                                      const itemReal = it.realizedAmount || 0;
                                      const itemDiff = it.requestedAmount - itemReal;
                                      return (
                                        <tr key={it.id}>
                                          <td className="py-1.5 px-2.5 text-center font-mono-num">
                                            {idx + 1}
                                          </td>
                                          <td className="py-1.5 px-2.5 font-semibold">
                                            {it.accountType || it.category || '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5">
                                            {it.groupName || it.activityName || '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5">{it.description || '-'}</td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-num">
                                            {formatIDR(it.requestedAmount)}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                                            {itemReal > 0 ? formatIDR(itemReal) : '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-right font-mono-num">
                                            {req.lpj ? formatIDR(itemDiff) : '-'}
                                          </td>
                                          <td className="py-1.5 px-2.5 text-center whitespace-nowrap">
                                            <button
                                              type="button"
                                              onClick={() => openLpjModal(req, it.id)}
                                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#F9A602] hover:bg-[#e09502] text-slate-950 font-semibold text-[11px]"
                                            >
                                              <Receipt className="w-3 h-3" />
                                              <span>Input Realisasi &amp; Nota</span>
                                            </button>
                                          </td>
                                        </tr>
                                      );
                                    })}
                                  </tbody>
                                </table>
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* SECTION 5: REPORT REALISASI BUDGET (2 VERSI: FULL MANAGER VS MINGGUAN TIM/USER) */}
      {activeSection === 'report' && isFullReport && (
        <div className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3">
            <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
              Mode Tampilan Tabel (Full Manager):
            </div>
            <div className="inline-flex p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
              {(
                [
                  { id: 'compare', label: 'Tahunan & Mingguan vs Realisasi' },
                  { id: 'realization', label: 'Realisasi Bulanan' },
                  { id: 'budget', label: 'Budget Tahunan' },
                ] as const
              ).map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setReportMode(m.id)}
                  className={`px-3 py-1 rounded-lg font-semibold transition-colors ${
                    reportMode === m.id
                      ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950'
                      : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  {m.label}
                </button>
              ))}
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                    <th className="py-2.5 px-3 sticky left-0 bg-[#DDD5B8] dark:bg-slate-800 z-10 min-w-[200px] border-r border-[#C9BE98] dark:border-slate-700">
                      Keterangan
                    </th>
                    {MONTH_SHORT_EN.map((m) => (
                      <th key={m} className="py-2.5 px-2.5 text-right whitespace-nowrap min-w-[95px]">
                        {m}-{String(selectedYear).slice(-2)}
                      </th>
                    ))}
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">BUDGET TAHUNAN</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">ANGG. MINGGUAN</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">REALISASI</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">SISA</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">SERAPAN</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  <tr className="bg-[#FDF9EC] dark:bg-slate-800/50 font-semibold text-[#5C4E0E] dark:text-slate-200">
                    <td className="py-2 px-3 sticky left-0 bg-[#FDF9EC] dark:bg-slate-800 z-10 border-r border-[#E8E2CC] dark:border-slate-700">
                      Jumlah Toko
                    </td>
                    {MONTH_CODES.map((mc) => (
                      <td key={mc} className="py-2 px-2.5 text-right font-mono-num">
                        {activeAnnual.storeCounts[mc] || 6}
                      </td>
                    ))}
                    <td className="py-2 px-3 text-right font-mono-num font-bold">
                      {activeAnnual.storeCounts['12'] || 6}
                    </td>
                    <td colSpan={4} />
                  </tr>

                  {categories.map((cat) => {
                    const items = activeAnnual.activities.filter((a) => a.category === cat);
                    const catBudgetTotal = items.reduce((s, a) => s + sumBudgetMonths(a.months), 0);
                    const catWeeklyTotal = items.reduce(
                      (s, a) => s + (activityUsageMap.get(a.id)?.weeklyRequested ?? 0),
                      0
                    );
                    const catRealTotal = items.reduce(
                      (s, a) => s + (activityUsageMap.get(a.id)?.realized ?? 0),
                      0
                    );
                    const catPct = catBudgetTotal > 0 ? (catRealTotal / catBudgetTotal) * 100 : 0;

                    return (
                      <React.Fragment key={cat}>
                        <tr className="bg-[#FAF5E4] dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-amber-300">
                          <td className="py-2 px-3 sticky left-0 bg-[#FAF5E4] dark:bg-slate-800 z-10 border-r border-[#E8E2CC] dark:border-slate-700">
                            {cat}
                          </td>
                          {MONTH_CODES.map((mc) => {
                            const b = items.reduce((s, a) => s + (a.months[mc] || 0), 0);
                            const r = items.reduce(
                              (s, a) => s + (activityUsageMap.get(a.id)?.byMonthRealized[mc] || 0),
                              0
                            );
                            return (
                              <td key={mc} className="py-2 px-2.5 text-right font-mono-num">
                                {reportMode === 'budget'
                                  ? formatNumID(b)
                                  : reportMode === 'realization'
                                  ? formatNumID(r)
                                  : `${formatNumID(r)} / ${formatNumID(b)}`}
                              </td>
                            );
                          })}
                          <td className="py-2 px-3 text-right font-mono-num">
                            {formatNumID(catBudgetTotal)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-amber-700 dark:text-amber-300">
                            {formatNumID(catWeeklyTotal)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                            {formatNumID(catRealTotal)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num">
                            {formatNumID(catBudgetTotal - catRealTotal)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num">
                            {catPct.toFixed(1)}%
                          </td>
                        </tr>
                        {items.map((act) => {
                          const bTotal = sumBudgetMonths(act.months);
                          const u = activityUsageMap.get(act.id);
                          const wTotal = u?.weeklyRequested ?? 0;
                          const rTotal = u?.realized ?? 0;
                          const pct = bTotal > 0 ? (rTotal / bTotal) * 100 : 0;
                          return (
                            <tr
                              key={act.id}
                              className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 text-slate-700 dark:text-slate-200"
                            >
                              <td className="py-2 px-3 pl-6 sticky left-0 bg-white dark:bg-slate-900 z-10 border-r border-[#E8E2CC] dark:border-slate-800 whitespace-nowrap">
                                - {act.name}
                              </td>
                              {MONTH_CODES.map((mc) => {
                                const b = act.months[mc] || 0;
                                const r = u?.byMonthRealized[mc] || 0;
                                return (
                                  <td key={mc} className="py-2 px-2.5 text-right font-mono-num">
                                    {reportMode === 'budget'
                                      ? formatNumID(b)
                                      : reportMode === 'realization'
                                      ? formatNumID(r)
                                      : r > 0
                                      ? `${formatNumID(r)} / ${formatNumID(b)}`
                                      : formatNumID(b)}
                                  </td>
                                );
                              })}
                              <td className="py-2 px-3 text-right font-mono-num font-semibold">
                                {formatNumID(bTotal)}
                              </td>
                              <td className="py-2 px-3 text-right font-mono-num text-amber-700 dark:text-amber-300">
                                {formatNumID(wTotal)}
                              </td>
                              <td className="py-2 px-3 text-right font-mono-num font-semibold text-emerald-700 dark:text-emerald-400">
                                {formatNumID(rTotal)}
                              </td>
                              <td className="py-2 px-3 text-right font-mono-num">
                                {formatNumID(bTotal - rTotal)}
                              </td>
                              <td className="py-2 px-3 text-right font-mono-num">
                                {pct.toFixed(1)}%
                              </td>
                            </tr>
                          );
                        })}
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* LIST DETAIL PER NOMOR DOKUMEN (EXPAND/COLLAPSE: TAHUN -> BULAN -> WEEK -> NO. DOKUMEN -> DETAIL) */}
      {activeSection === 'report' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 text-xs">
            <span className="font-bold text-[#5C4E0E] dark:text-white">
              List Detail per Nomor Dokumen (Level SPV)
            </span>
            <div className="inline-flex flex-wrap items-center gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
              {(
                [
                  { depth: 0, label: 'Tahun' },
                  { depth: 1, label: 'Bulan' },
                  { depth: 2, label: 'Week' },
                  { depth: 4, label: 'Detail Anggaran' },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.label}
                  type="button"
                  onClick={() => handleSetSpvDepth(opt.depth)}
                  className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                    spvExpandDepth === opt.depth
                      ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-slate-950'
                      : 'text-slate-500 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                    <th className="py-2.5 px-3 min-w-[260px]">
                      Tahun / Bulan / Week / No. Dokumen
                    </th>
                    <th className="py-2.5 px-3">Bagian / Pengaju</th>
                    <th className="py-2.5 px-3 text-right">Anggaran Mingguan</th>
                    <th className="py-2.5 px-3 text-right">Realisasi</th>
                    <th className="py-2.5 px-3 text-right">Selisih</th>
                    <th className="py-2.5 px-3 text-right">Serapan</th>
                    <th className="py-2.5 px-3">Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                  {spvReportTree.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="py-8 text-center text-slate-400">
                        Belum ada data anggaran &amp; realisasi milik Anda pada tahun {selectedYear}.
                      </td>
                    </tr>
                  ) : (
                    spvReportTree.map((y) => {
                      const yOpen = spvExpandedIds.has(y.key);
                      const yDiff = y.budget - y.realized;
                      const yPct = y.budget > 0 ? (y.realized / y.budget) * 100 : 0;
                      const toggle = (k: string) =>
                        setSpvExpandedIds((prev) => {
                          const next = new Set(prev);
                          if (next.has(k)) next.delete(k);
                          else next.add(k);
                          return next;
                        });
                      return (
                        <React.Fragment key={y.key}>
                          <tr
                            onClick={() => toggle(y.key)}
                            className="bg-[#FAF5E4] dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-white cursor-pointer"
                          >
                            <td className="py-2.5 px-3">
                              <span className="inline-flex items-center gap-1.5">
                                {yOpen ? (
                                  <ChevronDown className="w-4 h-4 text-amber-500" />
                                ) : (
                                  <ChevronRight className="w-4 h-4 text-slate-400" />
                                )}
                                {y.label}
                              </span>
                            </td>
                            <td className="py-2.5 px-3">-</td>
                            <td className="py-2.5 px-3 text-right font-mono-num">
                              {formatIDR(y.budget)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                              {formatIDR(y.realized)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-num">
                              {formatIDR(yDiff)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono-num">
                              {yPct.toFixed(1)}%
                            </td>
                            <td className="py-2.5 px-3">-</td>
                          </tr>

                          {yOpen &&
                            y.months.map((m) => {
                              const mOpen = spvExpandedIds.has(m.key);
                              const mDiff = m.budget - m.realized;
                              const mPct = m.budget > 0 ? (m.realized / m.budget) * 100 : 0;
                              return (
                                <React.Fragment key={m.key}>
                                  <tr
                                    onClick={() => toggle(m.key)}
                                    className="bg-[#FDF9EC]/80 dark:bg-slate-900 font-semibold text-slate-800 dark:text-slate-100 cursor-pointer"
                                  >
                                    <td className="py-2 px-3 pl-7">
                                      <span className="inline-flex items-center gap-1.5">
                                        {mOpen ? (
                                          <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                        ) : (
                                          <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                        )}
                                        {m.label}
                                      </span>
                                    </td>
                                    <td className="py-2 px-3">-</td>
                                    <td className="py-2 px-3 text-right font-mono-num">
                                      {formatIDR(m.budget)}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                                      {formatIDR(m.realized)}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono-num">
                                      {formatIDR(mDiff)}
                                    </td>
                                    <td className="py-2 px-3 text-right font-mono-num">
                                      {mPct.toFixed(1)}%
                                    </td>
                                    <td className="py-2 px-3">-</td>
                                  </tr>

                                  {mOpen &&
                                    m.weeks.map((w) => {
                                      const wOpen = spvExpandedIds.has(w.key);
                                      const wDiff = w.budget - w.realized;
                                      const wPct = w.budget > 0 ? (w.realized / w.budget) * 100 : 0;
                                      return (
                                        <React.Fragment key={w.key}>
                                          <tr
                                            onClick={() => toggle(w.key)}
                                            className="bg-white dark:bg-slate-900/70 font-medium text-slate-700 dark:text-slate-200 cursor-pointer hover:bg-[#FDF9EC]/60"
                                          >
                                            <td className="py-2 px-3 pl-11">
                                              <span className="inline-flex items-center gap-1.5">
                                                {wOpen ? (
                                                  <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                                ) : (
                                                  <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                                )}
                                                {w.label}
                                              </span>
                                            </td>
                                            <td className="py-2 px-3">
                                              {w.docs.length} Dokumen
                                            </td>
                                            <td className="py-2 px-3 text-right font-mono-num">
                                              {formatIDR(w.budget)}
                                            </td>
                                            <td className="py-2 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                                              {formatIDR(w.realized)}
                                            </td>
                                            <td className="py-2 px-3 text-right font-mono-num">
                                              {formatIDR(wDiff)}
                                            </td>
                                            <td className="py-2 px-3 text-right font-mono-num">
                                              {wPct.toFixed(1)}%
                                            </td>
                                            <td className="py-2 px-3">-</td>
                                          </tr>

                                          {wOpen &&
                                            w.docs.map((doc) => {
                                              const dKey = `d:${doc.id}`;
                                              const dOpen = spvExpandedIds.has(dKey);
                                              const dReal = doc.lpj?.totalRealized ?? 0;
                                              const dDiff = doc.totalRequested - dReal;
                                              const dPct =
                                                doc.totalRequested > 0
                                                  ? (dReal / doc.totalRequested) * 100
                                                  : 0;
                                              const st = WEEKLY_STATUS_META[doc.status];
                                              return (
                                                <React.Fragment key={doc.id}>
                                                  <tr
                                                    onClick={() => toggle(dKey)}
                                                    className="bg-slate-50/70 dark:bg-slate-950/30 cursor-pointer hover:bg-[#FDF9EC]"
                                                  >
                                                    <td className="py-2 px-3 pl-16 font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300">
                                                      <span className="inline-flex items-center gap-1.5">
                                                        {dOpen ? (
                                                          <ChevronDown className="w-3.5 h-3.5 text-amber-500" />
                                                        ) : (
                                                          <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                                                        )}
                                                        <span>{doc.docNumber}</span>
                                                      </span>
                                                    </td>
                                                    <td className="py-2 px-3">
                                                      {doc.requesterName} ({doc.division})
                                                    </td>
                                                    <td className="py-2 px-3 text-right font-mono-num font-semibold">
                                                      {formatIDR(doc.totalRequested)}
                                                    </td>
                                                    <td className="py-2 px-3 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                                                      {dReal > 0 ? formatIDR(dReal) : '-'}
                                                    </td>
                                                    <td className="py-2 px-3 text-right font-mono-num">
                                                      {formatIDR(dDiff)}
                                                    </td>
                                                    <td className="py-2 px-3 text-right font-mono-num">
                                                      {dPct.toFixed(1)}%
                                                    </td>
                                                    <td className="py-2 px-3">
                                                      <span
                                                        className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${st.color}`}
                                                      >
                                                        {st.label}
                                                      </span>
                                                    </td>
                                                  </tr>

                                                  {dOpen && (
                                                    <tr className="bg-white dark:bg-slate-900">
                                                      <td colSpan={7} className="pl-20 pr-4 py-2.5">
                                                        <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
                                                          <table className="w-full text-left border-collapse text-[11px]">
                                                            <thead>
                                                              <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                                                                <th className="py-1.5 px-2.5 w-8 text-center">No</th>
                                                                <th className="py-1.5 px-2.5">Jenis Akun</th>
                                                                <th className="py-1.5 px-2.5">Kelompok / Pos</th>
                                                                <th className="py-1.5 px-2.5">Item / Uraian</th>
                                                                <th className="py-1.5 px-2.5">Metode</th>
                                                                <th className="py-1.5 px-2.5 text-right">Anggaran</th>
                                                                <th className="py-1.5 px-2.5 text-right text-emerald-700 dark:text-emerald-400">
                                                                  Realisasi
                                                                </th>
                                                                <th className="py-1.5 px-2.5 text-right">Selisih</th>
                                                              </tr>
                                                            </thead>
                                                            <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                                                              {doc.items.map((it, iIdx) => {
                                                                const iReal = it.realizedAmount || 0;
                                                                return (
                                                                  <tr key={it.id}>
                                                                    <td className="py-1.5 px-2.5 text-center font-mono-num">
                                                                      {iIdx + 1}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5 font-semibold">
                                                                      {it.accountType || it.category || '-'}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5">
                                                                      {it.groupName || it.activityName || '-'}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5">
                                                                      {it.description || '-'}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5">
                                                                      {PDF_METHOD_LABELS[it.disbursementMethod] ?? 'TF'}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5 text-right font-mono-num">
                                                                      {formatIDR(it.requestedAmount)}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                                                                      {iReal > 0 ? formatIDR(iReal) : '-'}
                                                                    </td>
                                                                    <td className="py-1.5 px-2.5 text-right font-mono-num">
                                                                      {formatIDR(it.requestedAmount - iReal)}
                                                                    </td>
                                                                  </tr>
                                                                );
                                                              })}
                                                            </tbody>
                                                          </table>
                                                        </div>
                                                      </td>
                                                    </tr>
                                                  )}
                                                </React.Fragment>
                                              );
                                            })}
                                        </React.Fragment>
                                      );
                                    })}
                                </React.Fragment>
                              );
                            })}
                        </React.Fragment>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: TAMBAH AKTIVITAS BUDGET TAHUNAN */}
      {newActModal && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="w-full max-w-md rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
                Tambah Aktivitas Budget {selectedYear}
              </h3>
              <button type="button" onClick={() => setNewActModal(false)}>
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div>
                <label className="block font-semibold mb-1">Kategori</label>
                <input
                  type="text"
                  value={newActCategory}
                  onChange={(e) => setNewActCategory(e.target.value)}
                  placeholder="Contoh: Iklan, Promosi, Reklame, Marcom"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                />
              </div>
              <div>
                <label className="block font-semibold mb-1">Nama Aktivitas</label>
                <input
                  type="text"
                  value={newActName}
                  onChange={(e) => setNewActName(e.target.value)}
                  placeholder="Contoh: Meta ADS"
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                />
              </div>
            </div>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setNewActModal(false)}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleAddActivity}
                className="px-4 py-2 rounded-xl bg-[#F9A602] text-slate-950 text-xs font-bold"
              >
                Simpan
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: APPROVAL MANAGER */}
      {approvalModalReq && (
        <div className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4">
          <div className="w-full max-w-lg rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
                Approval Manager — {approvalModalReq.docNumber}
              </h3>
              <button type="button" onClick={() => setApprovalModalReq(null)}>
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>
            <div className="text-xs space-y-1.5">
              <div>
                <strong>Periode:</strong> {approvalModalReq.weekLabel}
              </div>
              <div>
                <strong>Pengaju:</strong> {approvalModalReq.requesterName} ({approvalModalReq.division})
              </div>
              <div>
                <strong>Total Pengajuan:</strong>{' '}
                <span className="font-mono-num font-bold">
                  {formatIDR(approvalModalReq.totalRequested)}
                </span>
              </div>
              <div className="border-t border-[#E8E2CC] dark:border-slate-800 pt-2 space-y-1">
                {approvalModalReq.items.map((it) => (
                  <div key={it.id} className="flex justify-between">
                    <span>
                      {it.activityName} ({it.description || '-'})
                    </span>
                    <span className="font-mono-num font-semibold">
                      {formatIDR(it.requestedAmount)}
                    </span>
                  </div>
                ))}
              </div>
              <div className="pt-2">
                <label className="block font-semibold mb-1">Catatan Approval / Revisi</label>
                <textarea
                  rows={2}
                  value={approvalNote}
                  onChange={(e) => setApprovalNote(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                  placeholder="Catatan opsional untuk OK, wajib diisi untuk Revisi/NOK..."
                />
              </div>
            </div>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => handleManagerDecision('NOK')}
                className="inline-flex items-center gap-1 px-3 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold"
              >
                <XCircle className="w-4 h-4" />
                <span>NOK</span>
              </button>
              <button
                type="button"
                onClick={() => handleManagerDecision('Revisi')}
                className="inline-flex items-center gap-1 px-3 py-2 rounded-xl bg-amber-500 hover:bg-amber-600 text-slate-950 text-xs font-bold"
              >
                <RotateCcw className="w-4 h-4" />
                <span>Revisi</span>
              </button>
              <button
                type="button"
                onClick={() => handleManagerDecision('OK')}
                className="inline-flex items-center gap-1 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold"
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>OK (Approve)</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: LAPORAN PERTANGGUNG JAWABAN ANGGARAN (LPJ + NOTA OPSIONAL) */}
      {lpjModalReq && (
        <div className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4">
          <div className="w-full max-w-3xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 p-5 space-y-4 text-xs">
            <div className="flex items-center justify-between border-b border-[#E8E2CC] dark:border-slate-800 pb-3">
              <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
                Input Realisasi &amp; Nota (Opsional) — {lpjModalReq.docNumber}
              </h3>
              <button
                type="button"
                onClick={() => {
                  setLpjModalReq(null);
                  setLpjFocusItemId(null);
                }}
              >
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>

            <div className="space-y-3">
              {lpjItems
                .filter((it) => !lpjFocusItemId || it.id === lpjFocusItemId)
                .map((it) => {
                  const details = it.realizationDetails ?? [];
                  const hasDetails = details.length > 0;
                  const detailsSum = details.reduce(
                    (s, d) => s + Math.round((d.price || 0) * (d.qty || 0)),
                    0
                  );
                  return (
                    <div
                      key={it.id}
                      className="rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-800/60 border border-[#E8E2CC] dark:border-slate-800 overflow-hidden"
                    >
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 items-center p-2.5">
                        <div>
                          <div className="font-bold">{it.groupName || it.activityName}</div>
                          <div className="text-[11px] text-slate-400">{it.description}</div>
                        </div>
                        <div className="font-mono-num">
                          Anggaran: <strong>{formatIDR(it.requestedAmount)}</strong>
                        </div>
                        <div>
                          <label className="block text-[10px] font-semibold mb-0.5">
                            Realisasi Aktual (Rp)
                            {hasDetails ? (
                              <span className="ml-1 text-emerald-600 dark:text-emerald-400">
                                (otomatis dari rincian)
                              </span>
                            ) : null}
                          </label>
                          <input
                            type="text"
                            inputMode="numeric"
                            readOnly={hasDetails}
                            value={formatIntegerInput(hasDetails ? detailsSum : it.realizedAmount)}
                            onChange={(e) => {
                              if (hasDetails) return;
                              const val = parseIntegerInput(e.target.value);
                              setLpjItems((p) =>
                                p.map((x) =>
                                  x.id === it.id ? { ...x, realizedAmount: val } : x
                                )
                              );
                            }}
                            placeholder="0"
                            className={`w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 font-mono-num text-right ${
                              hasDetails
                                ? 'bg-slate-100/80 dark:bg-slate-800/90 text-emerald-700 dark:text-emerald-300 font-bold cursor-default'
                                : 'bg-white dark:bg-slate-900'
                            }`}
                          />
                        </div>
                      </div>

                      <div className="border-t border-[#E8E2CC] dark:border-slate-700/80 bg-white/80 dark:bg-slate-900/70 p-2.5 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-bold text-[#5C4E0E] dark:text-slate-200">
                            Rincian Realisasi ({details.length} item)
                          </span>
                          <button
                            type="button"
                            onClick={() => addLpjDetailRow(it.id)}
                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#DDD5B8] hover:bg-[#cfc5a1] text-[#5C4E0E] dark:bg-amber-500/20 dark:hover:bg-amber-500/30 dark:text-amber-300 font-bold text-[11px]"
                          >
                            <Plus className="w-3.5 h-3.5" />
                            <span>Tambah Rincian</span>
                          </button>
                        </div>

                        {details.length > 0 && (
                          <div className="overflow-x-auto rounded-lg border border-[#E8E2CC] dark:border-slate-800">
                            <table className="w-full text-left border-collapse text-[11px]">
                              <thead>
                                <tr className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700">
                                  <th className="py-1.5 px-2 w-8 text-center">No</th>
                                  <th className="py-1.5 px-2 min-w-[180px]">Description</th>
                                  <th className="py-1.5 px-2 text-right min-w-[110px]">Harga</th>
                                  <th className="py-1.5 px-2 text-right w-20">Qty</th>
                                  <th className="py-1.5 px-2 text-right min-w-[110px]">Total</th>
                                  <th className="py-1.5 px-2 w-8 text-center" />
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                                {details.map((det, dIdx) => {
                                  const rowTotal = Math.round((det.price || 0) * (det.qty || 0));
                                  return (
                                    <tr key={det.id} className="bg-white dark:bg-slate-900">
                                      <td className="py-1.5 px-2 text-center font-mono-num">
                                        {dIdx + 1}
                                      </td>
                                      <td className="py-1 px-2">
                                        <input
                                          type="text"
                                          value={det.description}
                                          onChange={(e) =>
                                            updateLpjDetailRow(it.id, det.id, {
                                              description: e.target.value,
                                            })
                                          }
                                          placeholder="Deskripsi pengeluaran..."
                                          className="w-full px-2 py-1 rounded border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                                        />
                                      </td>
                                      <td className="py-1 px-2">
                                        <input
                                          type="text"
                                          inputMode="numeric"
                                          value={formatIntegerInput(det.price)}
                                          onChange={(e) =>
                                            updateLpjDetailRow(it.id, det.id, {
                                              price: parseIntegerInput(e.target.value),
                                            })
                                          }
                                          placeholder="0"
                                          className="w-full px-2 py-1 rounded border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 font-mono-num text-right"
                                        />
                                      </td>
                                      <td className="py-1 px-2">
                                        <input
                                          type="text"
                                          inputMode="numeric"
                                          value={formatIntegerInput(det.qty)}
                                          onChange={(e) =>
                                            updateLpjDetailRow(it.id, det.id, {
                                              qty: parseIntegerInput(e.target.value),
                                            })
                                          }
                                          placeholder="1"
                                          className="w-full px-2 py-1 rounded border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 font-mono-num text-right"
                                        />
                                      </td>
                                      <td className="py-1.5 px-2 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                                        {formatNumID(rowTotal)}
                                      </td>
                                      <td className="py-1 px-2 text-center">
                                        <button
                                          type="button"
                                          onClick={() => removeLpjDetailRow(it.id, det.id)}
                                          className="text-rose-500 hover:text-rose-600"
                                          title="Hapus baris"
                                        >
                                          <Trash2 className="w-3.5 h-3.5" />
                                        </button>
                                      </td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                              <tfoot>
                                <tr className="bg-[#FAF5E4]/80 dark:bg-slate-800/80 font-bold border-t border-[#E8E2CC] dark:border-slate-700">
                                  <td colSpan={4} className="py-1.5 px-2 text-right">
                                    Total Rincian Realisasi
                                  </td>
                                  <td className="py-1.5 px-2 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                                    {formatNumID(detailsSum)}
                                  </td>
                                  <td />
                                </tr>
                              </tfoot>
                            </table>
                          </div>
                        )}
                      </div>
                    </div>
                  );
                })}
            </div>

            <div className="space-y-2">
              <label className="block font-bold">
                Lampiran Nota Pembelian / Pembayaran (Opsional)
              </label>
              <label className="inline-flex items-center gap-2 px-3 py-2 rounded-xl border border-dashed border-[#5C4E0E]/40 cursor-pointer hover:bg-[#FDF9EC]">
                <Paperclip className="w-4 h-4 text-[#F9A602]" />
                <span>Pilih / Tambah Foto Nota atau PDF (Opsional)</span>
                <input
                  type="file"
                  multiple
                  accept="image/*,.pdf"
                  onChange={handleUploadReceiptFiles}
                  className="hidden"
                />
              </label>
              <div className="flex flex-wrap gap-2">
                {lpjReceipts.map((rcp) => (
                  <div
                    key={rcp.id}
                    className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    <FileText className="w-3.5 h-3.5 text-[#5C4E0E] dark:text-amber-400" />
                    <button
                      type="button"
                      onClick={() => setPreviewDataUrl(rcp.dataUrl)}
                      className="underline text-left max-w-[160px] truncate"
                    >
                      {rcp.fileName}
                    </button>
                    <button
                      type="button"
                      onClick={() => setLpjReceipts((p) => p.filter((x) => x.id !== rcp.id))}
                      className="text-rose-500"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                onClick={() => {
                  setLpjModalReq(null);
                  setLpjFocusItemId(null);
                }}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 font-semibold"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleSaveLpj}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold"
              >
                <FileCheck2 className="w-4 h-4" />
                <span>Simpan &amp; Submit Realisasi</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* PREVIEW ATTACHMENT MODAL */}
      {previewDataUrl && (
        <div
          className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4"
          onClick={() => setPreviewDataUrl(null)}
        >
          <div
            className="max-w-3xl max-h-[90vh] bg-white dark:bg-slate-900 rounded-2xl p-3 overflow-auto"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex justify-end mb-2">
              <button type="button" onClick={() => setPreviewDataUrl(null)}>
                <X className="w-5 h-5 text-slate-500" />
              </button>
            </div>
            {previewDataUrl.startsWith('data:application/pdf') ? (
              <iframe src={previewDataUrl} title="Nota PDF" className="w-[700px] h-[520px]" />
            ) : (
              <img src={previewDataUrl} alt="Lampiran Nota" className="max-h-[75vh] rounded-lg" />
            )}
          </div>
        </div>
      )}
      {/* CENTER-SCREEN NOTIFICATION MODAL */}
      {centerNotif && (
        <div
          className="fixed inset-0 z-50 bg-black/45 backdrop-blur-[1px] flex items-center justify-center p-4"
          onClick={() => setCenterNotif(null)}
        >
          <div
            className="w-full max-w-sm rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-6 text-center space-y-3"
            onClick={(e) => e.stopPropagation()}
          >
            <div
              className={`w-12 h-12 rounded-full mx-auto flex items-center justify-center ${
                centerNotif.type === 'success'
                  ? 'bg-emerald-100 text-emerald-600 dark:bg-emerald-950/60 dark:text-emerald-400'
                  : centerNotif.type === 'error'
                  ? 'bg-rose-100 text-rose-600 dark:bg-rose-950/60 dark:text-rose-400'
                  : 'bg-amber-100 text-amber-600 dark:bg-amber-950/60 dark:text-amber-400'
              }`}
            >
              {centerNotif.type === 'success' ? (
                <CheckCircle2 className="w-6 h-6" />
              ) : centerNotif.type === 'error' ? (
                <XCircle className="w-6 h-6" />
              ) : (
                <Save className="w-6 h-6" />
              )}
            </div>
            <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
              {centerNotif.title}
            </h3>
            <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
              {centerNotif.message}
            </p>
            <button
              type="button"
              onClick={() => setCenterNotif(null)}
              className="w-full py-2 rounded-xl bg-[#F9A602] hover:bg-[#e09502] text-slate-950 text-xs font-bold"
            >
              Tutup
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
