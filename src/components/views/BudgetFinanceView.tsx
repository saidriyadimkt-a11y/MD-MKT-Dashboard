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
import { canUserImportData } from '../../utils/permissionUtils';
import { formatIDR } from '../../utils/formatters';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { MONTH_CODES, MONTH_SHORT_EN, MonthCode } from '../../utils/masterTargetStorage';
import {
  BUDGET_FINANCE_UPDATED_EVENT,
  BudgetActivityRow,
  BudgetAnnualYearData,
  BudgetFinanceStoreData,
  BudgetMonthRecord,
  BudgetReceiptAttachment,
  DISBURSEMENT_METHOD_LABELS,
  DisbursementMethod,
  WEEKLY_STATUS_META,
  WeeklyBudgetItem,
  WeeklyBudgetRequest,
  WeeklyBudgetStatus,
  createDefault2026BudgetData,
  downloadBudgetAnnualTemplateXLSX,
  hydrateBudgetFinanceFromApi,
  parseBudgetAnnualExcelFile,
  readBudgetFinanceStore,
  sumBudgetMonths,
  writeBudgetFinanceStore,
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

function buildWeeklyPeriodRange(year: number, monthCode: MonthCode, weekNum: number): {
  weekLabel: string;
  startDateISO: string;
  endDateISO: string;
} {
  const mIdx = Number(monthCode) - 1;
  const maxDay = new Date(Date.UTC(year, mIdx + 1, 0)).getUTCDate();
  const startDay = Math.min((weekNum - 1) * 7 + 1, maxDay);
  const endDay = weekNum >= 5 ? maxDay : Math.min(weekNum * 7, maxDay);
  const startDateISO = `${year}-${monthCode}-${String(startDay).padStart(2, '0')}`;
  const endDateISO = `${year}-${monthCode}-${String(endDay).padStart(2, '0')}`;
  const monthName = MONTH_NAMES_ID[mIdx] ?? monthCode;
  return {
    weekLabel: `Minggu ${weekNum} ${monthName} ${year}`,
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

function generateWeeklyApprovalPDF(req: WeeklyBudgetRequest): void {
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
  const pageWidth = doc.internal.pageSize.getWidth();

  doc.setFillColor(92, 78, 14);
  doc.rect(0, 0, pageWidth, 24, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFontSize(14);
  doc.setFont('helvetica', 'bold');
  doc.text('FORM PENGAJUAN & APPROVAL ANGGARAN MINGGUAN', 14, 11);
  doc.setFontSize(9);
  doc.setFont('helvetica', 'normal');
  doc.text('Dokumen Resmi Pencairan Dana Operasional untuk Tim Finance', 14, 18);

  doc.setTextColor(30, 41, 59);
  doc.setFontSize(9.5);
  const metaY = 32;
  doc.setFont('helvetica', 'bold');
  doc.text('No. Dokumen:', 14, metaY);
  doc.text('Periode Minggu:', 14, metaY + 6);
  doc.text('Bagian / Pengaju:', 14, metaY + 12);

  doc.setFont('helvetica', 'normal');
  doc.text(req.docNumber, 48, metaY);
  doc.text(`${req.weekLabel} (${req.startDateISO} s/d ${req.endDateISO})`, 48, metaY + 6);
  doc.text(`${req.division} — ${req.requesterName}`, 48, metaY + 12);

  doc.setFont('helvetica', 'bold');
  doc.text('Status:', 125, metaY);
  doc.text('Approval Manager:', 125, metaY + 6);
  doc.text('Total Pengajuan:', 125, metaY + 12);

  doc.setFont('helvetica', 'normal');
  doc.text(WEEKLY_STATUS_META[req.status]?.label ?? req.status, 158, metaY);
  doc.text(
    req.managerApproval
      ? `${req.managerApproval.decision} (${req.managerApproval.byName})`
      : '-',
    158,
    metaY + 6
  );
  doc.setFont('helvetica', 'bold');
  doc.text(formatIDR(req.totalRequested), 158, metaY + 12);

  const tableRows = req.items.map((it, idx) => [
    String(idx + 1),
    `${it.category} — ${it.activityName}`,
    it.description || '-',
    DISBURSEMENT_METHOD_LABELS[it.disbursementMethod],
    `${it.recipientName || '-'}${it.bankInfo ? `\n(${it.bankInfo})` : ''}`,
    formatIDR(it.requestedAmount),
  ]);

  autoTable(doc, {
    startY: metaY + 18,
    head: [['No', 'Pos Aktivitas', 'Uraian Kebutuhan', 'Metode Cair', 'Penerima / Rekening', 'Nominal (Rp)']],
    body: tableRows,
    foot: [['', '', '', '', 'TOTAL PENGAJUAN', formatIDR(req.totalRequested)]],
    theme: 'grid',
    styles: { fontSize: 8.5, cellPadding: 2.5, textColor: [30, 41, 59] },
    headStyles: { fillColor: [221, 213, 184], textColor: [92, 78, 14], fontStyle: 'bold' },
    footStyles: { fillColor: [253, 249, 236], textColor: [92, 78, 14], fontStyle: 'bold' },
    columnStyles: {
      0: { halign: 'center', cellWidth: 10 },
      5: { halign: 'right', cellWidth: 30 },
    },
  });

  const finalY =
    ((doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable?.finalY ?? 140) + 8;

  if (req.managerApproval?.note) {
    doc.setFontSize(8.5);
    doc.setFont('helvetica', 'bold');
    doc.text('Catatan Manager:', 14, finalY);
    doc.setFont('helvetica', 'normal');
    doc.text(req.managerApproval.note, 46, finalY);
  }

  const sigY = finalY + 14;
  const colW = (pageWidth - 28) / 4;
  const roles = [
    { title: 'Diajukan Oleh (SPV)', name: req.requesterName, date: req.createdAtISO.slice(0, 10) },
    {
      title: 'Disetujui Oleh (Manager)',
      name: req.managerApproval?.byName ?? '.........................',
      date: req.managerApproval?.atISO?.slice(0, 10) ?? '____/____/20__',
    },
    {
      title: 'Diproses Oleh (Finance)',
      name: req.disbursement?.paidByName ?? '.........................',
      date: req.disbursement?.paidAtISO?.slice(0, 10) ?? '____/____/20__',
    },
    {
      title: 'Diterima Oleh',
      name: req.disbursement?.recipientName ?? '.........................',
      date: '____/____/20__',
    },
  ];

  roles.forEach((r, idx) => {
    const x = 14 + idx * colW;
    doc.setDrawColor(203, 213, 225);
    doc.rect(x, sigY, colW - 2, 34);
    doc.setFontSize(8);
    doc.setFont('helvetica', 'bold');
    doc.text(r.title, x + (colW - 2) / 2, sigY + 5, { align: 'center' });
    doc.setFont('helvetica', 'normal');
    doc.text(`Tgl: ${r.date}`, x + (colW - 2) / 2, sigY + 10, { align: 'center' });
    doc.text('( .............................. )', x + (colW - 2) / 2, sigY + 27, { align: 'center' });
    doc.setFontSize(7.5);
    doc.text(r.name.slice(0, 24), x + (colW - 2) / 2, sigY + 32, { align: 'center' });
  });

  doc.save(`${req.docNumber}_Approval_Finance.pdf`);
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
  const canEdit = canUserImportData(currentUser?.permissions);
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
    hydrateBudgetFinanceFromApi().then((loaded) => {
      if (active) setStore(loaded);
    });
    const onUpdate = () => setStore(readBudgetFinanceStore());
    window.addEventListener(BUDGET_FINANCE_UPDATED_EVENT, onUpdate);
    return () => {
      active = false;
      window.removeEventListener(BUDGET_FINANCE_UPDATED_EVENT, onUpdate);
    };
  }, []);

  const persistStore = async (next: BudgetFinanceStoreData, msg?: string) => {
    setSaving(true);
    try {
      setStore(next);
      const res = await writeBudgetFinanceStore(next);
      if (msg) {
        pushToast(res.syncedToDb ? `${msg} (tersinkron DB)` : msg, 'success');
      }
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
      const next: BudgetFinanceStoreData = {
        ...store,
        annualByYear: {
          ...store.annualByYear,
          [String(yearData.year)]: yearData,
        },
      };
      setSelectedYear(yearData.year);
      await persistStore(
        next,
        `Budget Tahunan ${yearData.year} berhasil diimport (${yearData.activities.length} aktivitas).`
      );
      if (warnings.length > 0) pushToast(warnings[0], 'warning');
    } catch (err) {
      pushToast(
        `Gagal import Budget Tahunan: ${err instanceof Error ? err.message : 'Format tidak valid'}`,
        'warning'
      );
    }
  };

  const handleSaveEditedCell = async () => {
    if (!editingCell) return;
    const parsed = Number(editingCell.val.replace(/[^\d-]/g, '')) || 0;
    const nextActivities = activeAnnual.activities.map((a) =>
      a.id === editingCell.actId
        ? { ...a, months: { ...a.months, [editingCell.mc]: Math.max(0, parsed) } }
        : a
    );
    const next: BudgetFinanceStoreData = {
      ...store,
      annualByYear: {
        ...store.annualByYear,
        [yearKey]: { ...activeAnnual, activities: nextActivities },
      },
    };
    setEditingCell(null);
    await persistStore(next, 'Perubahan angka budget tersimpan.');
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
    const next: BudgetFinanceStoreData = {
      ...store,
      annualByYear: {
        ...store.annualByYear,
        [yearKey]: {
          ...activeAnnual,
          activities: [...activeAnnual.activities, newRow],
        },
      },
    };
    setNewActModal(false);
    setNewActName('');
    await persistStore(next, `Aktivitas "${newRow.name}" ditambahkan ke Budget ${selectedYear}.`);
  };

  // ==================== FORM PENGAJUAN MINGGUAN (DIRECT TABLE FORM + DRAFT) ====================
  const [editingReqId, setEditingReqId] = useState<string | null>(null);
  const [reqMonthCode, setReqMonthCode] = useState<MonthCode>('12');
  const [reqWeekNum, setReqWeekNum] = useState<number>(1);
  const [reqDivision, setReqDivision] = useState<string>(() => currentUser?.role || 'Marketing');
  const [loadedDraftLabel, setLoadedDraftLabel] = useState<string | null>(null);

  const makeBlankWeeklyItem = (): WeeklyBudgetItem => {
    const firstAct = activeAnnual.activities[0];
    return {
      id: `item-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      activityId: firstAct?.id ?? `custom-${Date.now()}`,
      category: firstAct?.category ?? 'Umum',
      activityName: firstAct?.name ?? '',
      description: '',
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
      activityId: '',
      category: 'Umum',
      activityName: '',
      description: '',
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
      const m = saved.weekLabel.match(/Minggu\s+(\d+)/i);
      setReqWeekNum(m ? Number(m[1]) : 1);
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

      let nextRequests: WeeklyBudgetRequest[];
      if (editingReqId) {
        nextRequests = store.weeklyRequests.map((r) =>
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
        const seq = String(store.weeklyRequests.length + 1).padStart(3, '0');
        const docNumber = `RAB-${selectedYear}-${reqMonthCode}-W${reqWeekNum}-${seq}`;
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
        nextRequests = [created, ...store.weeklyRequests];
      }

      await persistStore({ ...store, weeklyRequests: nextRequests });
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
    await persistStore(
      {
        version: 1,
        annualByYear: { [String(selectedYear)]: emptyAnnual },
        weeklyRequests: [],
        updatedAtISO: new Date().toISOString(),
      },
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

    const nextRequests = store.weeklyRequests.map((r) =>
      r.id === approvalModalReq.id
        ? {
            ...r,
            status: nextStatus,
            managerApproval: {
              decision,
              byName: managerName,
              atISO: nowISO,
              note: approvalNote.trim(),
            },
            auditLog: [
              ...r.auditLog,
              {
                atISO: nowISO,
                byName: managerName,
                action: `Approval Manager: ${decision}`,
                detail: approvalNote.trim() || undefined,
              },
            ],
            updatedAtISO: nowISO,
          }
        : r
    );
    setApprovalModalReq(null);
    setApprovalNote('');
    await persistStore(
      { ...store, weeklyRequests: nextRequests },
      `Keputusan Manager (${decision}) berhasil disimpan.`
    );
  };

  // ==================== MONITORING ANGGARAN & PENCAIRAN ====================
  const [monitorStatusFilter, setMonitorStatusFilter] = useState<'all' | WeeklyBudgetStatus>('all');
  const [disbModalReq, setDisbModalReq] = useState<WeeklyBudgetRequest | null>(null);
  const [disbMethod, setDisbMethod] = useState<DisbursementMethod>('transfer_vendor');
  const [disbAmount, setDisbAmount] = useState<number>(0);
  const [disbRecipient, setDisbRecipient] = useState<string>('');
  const [disbBank, setDisbBank] = useState<string>('');
  const [disbVoucher, setDisbVoucher] = useState<string>('');
  const [disbNotes, setDisbNotes] = useState<string>('');
  const [disbProofName, setDisbProofName] = useState<string>('');
  const [disbProofUrl, setDisbProofUrl] = useState<string>('');

  const openDisbursementModal = (req: WeeklyBudgetRequest) => {
    const defaultItem = req.items[0];
    setDisbModalReq(req);
    setDisbMethod(defaultItem?.disbursementMethod ?? 'transfer_vendor');
    setDisbAmount(req.totalRequested);
    setDisbRecipient(defaultItem?.recipientName ?? '');
    setDisbBank(defaultItem?.bankInfo ?? '');
    setDisbVoucher('');
    setDisbNotes('');
    setDisbProofName('');
    setDisbProofUrl('');
  };

  const handleConfirmDisbursement = async () => {
    if (!disbModalReq) return;
    if (disbAmount <= 0 || !disbRecipient.trim()) {
      pushToast('Nominal pencairan dan nama penerima wajib diisi.', 'warning');
      return;
    }
    const nowISO = new Date().toISOString();
    const financeName = currentUser?.fullName || currentUser?.username || 'Finance';
    const nextRequests = store.weeklyRequests.map((r) =>
      r.id === disbModalReq.id
        ? {
            ...r,
            status: 'disbursed' as WeeklyBudgetStatus,
            disbursement: {
              method: disbMethod,
              paidAmount: disbAmount,
              paidAtISO: nowISO,
              paidByName: financeName,
              recipientName: disbRecipient.trim(),
              bankAccount: disbBank.trim(),
              voucherNo: disbVoucher.trim(),
              proofFileName: disbProofName || undefined,
              proofDataUrl: disbProofUrl || undefined,
              notes: disbNotes.trim() || undefined,
            },
            auditLog: [
              ...r.auditLog,
              {
                atISO: nowISO,
                byName: financeName,
                action: `Pencairan Dana (${DISBURSEMENT_METHOD_LABELS[disbMethod]})`,
                detail: `${formatIDR(disbAmount)} ke ${disbRecipient.trim()}`,
              },
            ],
            updatedAtISO: nowISO,
          }
        : r
    );
    setDisbModalReq(null);
    await persistStore(
      { ...store, weeklyRequests: nextRequests },
      'Pencairan dana berhasil dikonfirmasi. Menunggu Laporan Pertanggung Jawaban Anggaran.'
    );
  };

  // ==================== LAPORAN PERTANGGUNG JAWABAN ANGGARAN (LPJ + NOTA) ====================
  const [lpjModalReq, setLpjModalReq] = useState<WeeklyBudgetRequest | null>(null);
  const [lpjItems, setLpjItems] = useState<WeeklyBudgetItem[]>([]);
  const [lpjReceipts, setLpjReceipts] = useState<BudgetReceiptAttachment[]>([]);
  const [lpjFinanceNote, setLpjFinanceNote] = useState('');
  const [previewDataUrl, setPreviewDataUrl] = useState<string | null>(null);

  const openLpjModal = (req: WeeklyBudgetRequest) => {
    setLpjModalReq(req);
    setLpjItems(
      req.items.map((it) => ({
        ...it,
        realizedAmount: it.realizedAmount > 0 ? it.realizedAmount : it.requestedAmount,
      }))
    );
    setLpjReceipts(req.lpj?.receipts ? [...req.lpj.receipts] : []);
    setLpjFinanceNote(req.lpj?.financeNote ?? '');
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

  const handleSaveLpj = async (finalizeByFinance: boolean) => {
    if (!lpjModalReq) return;
    const paidAmount = lpjModalReq.disbursement?.paidAmount ?? lpjModalReq.totalRequested;
    const totalRealized = lpjItems.reduce((s, it) => s + (it.realizedAmount || 0), 0);
    const difference = paidAmount - totalRealized;
    const settlementAction: 'exact' | 'refund_to_finance' | 'reimburse_shortfall' =
      difference === 0 ? 'exact' : difference > 0 ? 'refund_to_finance' : 'reimburse_shortfall';
    const nowISO = new Date().toISOString();
    const actorName =
      currentUser?.fullName || currentUser?.username || (finalizeByFinance ? 'Finance' : 'SPV');

    const nextStatus: WeeklyBudgetStatus = finalizeByFinance ? 'closed' : 'lpj_submitted';
    const nextRequests = store.weeklyRequests.map((r) =>
      r.id === lpjModalReq.id
        ? {
            ...r,
            items: lpjItems,
            status: nextStatus,
            lpj: {
              submittedAtISO: r.lpj?.submittedAtISO ?? nowISO,
              submittedByName: r.lpj?.submittedByName ?? actorName,
              totalRealized,
              difference,
              settlementAction,
              receipts: lpjReceipts,
              verifiedByFinanceName: finalizeByFinance ? actorName : undefined,
              verifiedAtISO: finalizeByFinance ? nowISO : undefined,
              financeNote: lpjFinanceNote.trim() || undefined,
            },
            auditLog: [
              ...r.auditLog,
              {
                atISO: nowISO,
                byName: actorName,
                action: finalizeByFinance
                  ? 'Verifikasi & Tutup Buku LPJ (Closed)'
                  : 'Submit Laporan Pertanggung Jawaban & Nota',
                detail: `Realisasi: ${formatIDR(totalRealized)} (${lpjReceipts.length} nota)`,
              },
            ],
            updatedAtISO: nowISO,
          }
        : r
    );
    setLpjModalReq(null);
    await persistStore(
      { ...store, weeklyRequests: nextRequests },
      finalizeByFinance
        ? 'Pertanggung jawaban telah diverifikasi Finance & masuk ke Report Realisasi.'
        : 'Laporan pertanggung jawaban & nota berhasil disubmit.'
    );
  };

  // ==================== REPORT REALISASI (2 VERSIONS) ====================
  const [reportMode, setReportMode] = useState<'compare' | 'realization' | 'budget'>('compare');
  const categories = useMemo(
    () => Array.from(new Set(activeAnnual.activities.map((a) => a.category))),
    [activeAnnual.activities]
  );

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
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                  <th className="py-2.5 px-3 sticky left-0 bg-[#DDD5B8] dark:bg-slate-800 z-10 min-w-[200px] border-r border-[#C9BE98] dark:border-slate-700">
                    Keterangan
                  </th>
                  {MONTH_SHORT_EN.map((m) => (
                    <th key={m} className="py-2.5 px-2.5 text-right whitespace-nowrap min-w-[100px]">
                      {m}-{String(selectedYear).slice(-2)}
                    </th>
                  ))}
                  <th className="py-2.5 px-3 text-right whitespace-nowrap bg-[#C9BE98]/60 dark:bg-slate-700 min-w-[120px]">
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
                  return (
                    <React.Fragment key={cat}>
                      <tr className="bg-[#FAF5E4] dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-amber-300">
                        <td className="py-2 px-3 sticky left-0 bg-[#FAF5E4] dark:bg-slate-800 z-10 border-r border-[#E8E2CC] dark:border-slate-700">
                          {cat}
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
                      {items.map((act) => (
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
                value={reqWeekNum}
                onChange={(e) => setReqWeekNum(Number(e.target.value))}
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                {[1, 2, 3, 4, 5].map((w) => (
                  <option key={w} value={w}>
                    Minggu {w}
                  </option>
                ))}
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
                  <th className="py-2.5 px-2.5 min-w-[180px]">Pos Aktivitas</th>
                  <th className="py-2.5 px-2.5 min-w-[180px]">Uraian Kebutuhan</th>
                  <th className="py-2.5 px-2.5 min-w-[130px]">Nominal (Rp)</th>
                  <th className="py-2.5 px-2.5 min-w-[170px]">Metode Pencairan</th>
                  <th className="py-2.5 px-2.5 min-w-[140px]">Penerima / Vendor</th>
                  <th className="py-2.5 px-2.5 min-w-[140px]">Rekening / Info</th>
                  <th className="py-2.5 px-2 text-center w-10" />
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {reqItems.map((it, idx) => (
                  <tr key={it.id} className="bg-white dark:bg-slate-900">
                    <td className="py-2 px-2.5 text-center font-mono-num">{idx + 1}</td>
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
                                      category: found.category,
                                      activityName: found.name,
                                    }
                                  : x
                              )
                            );
                          }}
                          className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                        >
                          <option value="">-- Pilih Pos Aktivitas --</option>
                          {activeAnnual.activities.map((a) => (
                            <option key={a.id} value={a.id}>
                              {a.category} - {a.name}
                            </option>
                          ))}
                        </select>
                      ) : (
                        <input
                          type="text"
                          value={it.activityName}
                          onChange={(e) =>
                            setReqItems((p) =>
                              p.map((x) =>
                                x.id === it.id
                                  ? {
                                      ...x,
                                      activityId: `custom-${idx + 1}`,
                                      activityName: e.target.value,
                                    }
                                  : x
                              )
                            )
                          }
                          placeholder="Nama aktivitas..."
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
                        placeholder="Uraian..."
                        className="w-full px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="number"
                        value={it.requestedAmount || ''}
                        onChange={(e) =>
                          setReqItems((p) =>
                            p.map((x) =>
                              x.id === it.id
                                ? { ...x, requestedAmount: Number(e.target.value) || 0 }
                                : x
                            )
                          )
                        }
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
                        (monitorStatusFilter === 'all' || r.status === monitorStatusFilter)
                    )
                    .map((req) => {
                      const st = WEEKLY_STATUS_META[req.status];
                      const method =
                        req.disbursement?.method ??
                        req.items[0]?.disbursementMethod ??
                        'transfer_vendor';
                      return (
                        <tr key={req.id} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                          <td className="py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                            {req.docNumber}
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
                              {['approved_manager', 'disbursed', 'lpj_submitted', 'closed'].includes(
                                req.status
                              ) && (
                                <button
                                  type="button"
                                  onClick={() => generateWeeklyApprovalPDF(req)}
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 text-[11px] font-semibold"
                                >
                                  <Printer className="w-3.5 h-3.5" />
                                  <span>PDF TTD</span>
                                </button>
                              )}
                              {req.status === 'approved_manager' && isFinanceOrAdmin && (
                                <button
                                  type="button"
                                  onClick={() => openDisbursementModal(req)}
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-semibold"
                                >
                                  <Banknote className="w-3.5 h-3.5" />
                                  <span>Proses Cair</span>
                                </button>
                              )}
                              {req.disbursement?.proofDataUrl && (
                                <button
                                  type="button"
                                  onClick={() => setPreviewDataUrl(req.disbursement!.proofDataUrl!)}
                                  className="px-2 py-1 rounded-lg bg-slate-100 dark:bg-slate-800 text-[11px] font-semibold"
                                >
                                  Lihat Bukti
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>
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
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {scopedRequests
                  .filter((r) => ['disbursed', 'lpj_submitted', 'closed'].includes(r.status))
                  .map((req) => {
                    const paid = req.disbursement?.paidAmount ?? req.totalRequested;
                    const realized = req.lpj?.totalRealized ?? 0;
                    const diff = paid - realized;
                    const st = WEEKLY_STATUS_META[req.status];
                    return (
                      <tr key={req.id} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                        <td className="py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                          {req.docNumber}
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
                            onClick={() => openLpjModal(req)}
                            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#F9A602] hover:bg-[#e09502] text-slate-950 font-semibold text-[11px]"
                          >
                            <Receipt className="w-3.5 h-3.5" />
                            <span>
                              {req.status === 'closed' ? 'Lihat LPJ' : 'Input Realisasi & Nota'}
                            </span>
                          </button>
                        </td>
                      </tr>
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

      {/* VERSI 2: REPORT REALISASI MINGGUAN VS REALISASI (KHUSUS TIM / NON-MANAGER) */}
      {activeSection === 'report' && !isFullReport && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden shadow-xs">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-white font-bold border-b border-[#C9BE98] dark:border-slate-700">
                  <th className="py-2.5 px-3">Periode Minggu</th>
                  <th className="py-2.5 px-3">No. Dokumen</th>
                  <th className="py-2.5 px-3">Bagian / Pengaju</th>
                  <th className="py-2.5 px-3">Rincian Aktivitas</th>
                  <th className="py-2.5 px-3 text-right">Anggaran Mingguan</th>
                  <th className="py-2.5 px-3 text-right">Dana Cair</th>
                  <th className="py-2.5 px-3 text-right">Realisasi (LPJ)</th>
                  <th className="py-2.5 px-3 text-right">Selisih</th>
                  <th className="py-2.5 px-3">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {scopedRequests.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="py-8 text-center text-slate-400">
                      Belum ada data anggaran mingguan &amp; realisasi milik Anda pada tahun {selectedYear}.
                    </td>
                  </tr>
                ) : (
                  scopedRequests.map((r) => {
                    const paid = r.disbursement?.paidAmount ?? 0;
                    const real = r.lpj?.totalRealized ?? 0;
                    const diff = r.totalRequested - real;
                    const st = WEEKLY_STATUS_META[r.status];
                    return (
                      <tr key={r.id} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                        <td className="py-2.5 px-3 font-semibold">{r.weekLabel}</td>
                        <td className="py-2.5 px-3 font-mono-num font-bold text-[#5C4E0E] dark:text-white">
                          {r.docNumber}
                        </td>
                        <td className="py-2.5 px-3">
                          {r.requesterName} ({r.division})
                        </td>
                        <td className="py-2.5 px-3">
                          {r.items.map((i) => i.activityName).join(', ')}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                          {formatIDR(r.totalRequested)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num">
                          {paid > 0 ? formatIDR(paid) : '-'}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                          {real > 0 ? formatIDR(real) : '-'}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num">
                          {formatIDR(diff)}
                        </td>
                        <td className="py-2.5 px-3">
                          <span className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${st.color}`}>
                            {st.label}
                          </span>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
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

      {/* MODAL: PROSES PENCAIRAN FINANCE */}
      {disbModalReq && (
        <div className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4">
          <div className="w-full max-w-lg rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 p-5 space-y-4 text-xs">
            <div className="flex items-center justify-between">
              <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
                Pencairan Finance — {disbModalReq.docNumber}
              </h3>
              <button type="button" onClick={() => setDisbModalReq(null)}>
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block font-semibold mb-1">Metode Pencairan</label>
                <select
                  value={disbMethod}
                  onChange={(e) => setDisbMethod(e.target.value as DisbursementMethod)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  {Object.entries(DISBURSEMENT_METHOD_LABELS).map(([k, lbl]) => (
                    <option key={k} value={k}>
                      {lbl}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block font-semibold mb-1">Nominal Cair (Rp)</label>
                <input
                  type="number"
                  value={disbAmount}
                  onChange={(e) => setDisbAmount(Number(e.target.value) || 0)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 font-mono-num"
                />
              </div>
              <div>
                <label className="block font-semibold mb-1">Nama Penerima / Vendor / Manager</label>
                <input
                  type="text"
                  value={disbRecipient}
                  onChange={(e) => setDisbRecipient(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                />
              </div>
              <div>
                <label className="block font-semibold mb-1">Rekening / No. Voucher Kas</label>
                <input
                  type="text"
                  value={disbMethod === 'cash' ? disbVoucher : disbBank}
                  onChange={(e) =>
                    disbMethod === 'cash' ? setDisbVoucher(e.target.value) : setDisbBank(e.target.value)
                  }
                  placeholder={disbMethod === 'cash' ? 'No. Voucher Kas' : 'BCA / Mandiri / VA'}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                />
              </div>
            </div>
            <div>
              <label className="block font-semibold mb-1">Upload Bukti Transfer / Tanda Terima</label>
              <input
                type="file"
                accept="image/*,.pdf"
                onChange={async (e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  setDisbProofName(f.name);
                  setDisbProofUrl(await readFileAsCompressedDataUrl(f));
                }}
                className="w-full text-xs"
              />
              {disbProofName && (
                <div className="text-[11px] text-emerald-600 mt-1">Terlampir: {disbProofName}</div>
              )}
            </div>
            <div>
              <label className="block font-semibold mb-1">Catatan Finance</label>
              <input
                type="text"
                value={disbNotes}
                onChange={(e) => setDisbNotes(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
              />
            </div>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setDisbModalReq(null)}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 font-semibold"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleConfirmDisbursement}
                className="px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold"
              >
                Konfirmasi Cair
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: LAPORAN PERTANGGUNG JAWABAN ANGGARAN (LPJ + NOTA) */}
      {lpjModalReq && (
        <div className="fixed inset-0 z-50 bg-black/55 flex items-center justify-center p-4">
          <div className="w-full max-w-3xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 p-5 space-y-4 text-xs">
            <div className="flex items-center justify-between border-b border-[#E8E2CC] dark:border-slate-800 pb-3">
              <h3 className="font-bold text-base text-[#5C4E0E] dark:text-white">
                Laporan Pertanggung Jawaban Anggaran — {lpjModalReq.docNumber}
              </h3>
              <button type="button" onClick={() => setLpjModalReq(null)}>
                <X className="w-4 h-4 text-slate-400" />
              </button>
            </div>

            <div className="space-y-2">
              {lpjItems.map((it) => (
                <div
                  key={it.id}
                  className="grid grid-cols-1 sm:grid-cols-3 gap-2 items-center p-2.5 rounded-xl bg-[#FDF9EC]/70 dark:bg-slate-800/60 border border-[#E8E2CC] dark:border-slate-800"
                >
                  <div>
                    <div className="font-bold">{it.activityName}</div>
                    <div className="text-[11px] text-slate-400">{it.description}</div>
                  </div>
                  <div className="font-mono-num">
                    Diajukan: <strong>{formatIDR(it.requestedAmount)}</strong>
                  </div>
                  <div>
                    <label className="block text-[10px] font-semibold mb-0.5">Realisasi Aktual (Rp)</label>
                    <input
                      type="number"
                      disabled={lpjModalReq.status === 'closed'}
                      value={it.realizedAmount}
                      onChange={(e) =>
                        setLpjItems((p) =>
                          p.map((x) =>
                            x.id === it.id
                              ? { ...x, realizedAmount: Number(e.target.value) || 0 }
                              : x
                          )
                        )
                      }
                      className="w-full px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num"
                    />
                  </div>
                </div>
              ))}
            </div>

            {(() => {
              const paid = lpjModalReq.disbursement?.paidAmount ?? lpjModalReq.totalRequested;
              const realTotal = lpjItems.reduce((s, i) => s + (i.realizedAmount || 0), 0);
              const diff = paid - realTotal;
              return (
                <div className="p-3 rounded-xl bg-slate-50 dark:bg-slate-800/80 flex flex-wrap justify-between gap-2 font-mono-num">
                  <span>Dana Cair: <strong>{formatIDR(paid)}</strong></span>
                  <span>Total Nota Realisasi: <strong>{formatIDR(realTotal)}</strong></span>
                  <span
                    className={
                      diff > 0
                        ? 'text-amber-600 font-bold'
                        : diff < 0
                        ? 'text-rose-600 font-bold'
                        : 'text-emerald-600 font-bold'
                    }
                  >
                    Selisih: {formatIDR(diff)}{' '}
                    {diff > 0
                      ? '(Sisa Lebih — Kembalikan ke Finance)'
                      : diff < 0
                      ? '(Kurang Bayar — Reimburse Selisih)'
                      : '(Pas)'}
                  </span>
                </div>
              );
            })()}

            <div className="space-y-2">
              <label className="block font-bold">Lampiran Nota Pembelian / Pembayaran</label>
              {lpjModalReq.status !== 'closed' && (
                <label className="inline-flex items-center gap-2 px-3 py-2 rounded-xl border border-dashed border-[#5C4E0E]/40 cursor-pointer hover:bg-[#FDF9EC]">
                  <Paperclip className="w-4 h-4 text-[#F9A602]" />
                  <span>Pilih / Tambah Foto Nota atau PDF</span>
                  <input
                    type="file"
                    multiple
                    accept="image/*,.pdf"
                    onChange={handleUploadReceiptFiles}
                    className="hidden"
                  />
                </label>
              )}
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
                    {lpjModalReq.status !== 'closed' && (
                      <button
                        type="button"
                        onClick={() => setLpjReceipts((p) => p.filter((x) => x.id !== rcp.id))}
                        className="text-rose-500"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>

            {isFinanceOrAdmin && lpjModalReq.status !== 'closed' && (
              <div>
                <label className="block font-semibold mb-1">Catatan Verifikasi Finance</label>
                <input
                  type="text"
                  value={lpjFinanceNote}
                  onChange={(e) => setLpjFinanceNote(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800"
                />
              </div>
            )}

            <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setLpjModalReq(null)}
                className="px-4 py-2 rounded-xl border border-slate-200 dark:border-slate-700 font-semibold"
              >
                Tutup
              </button>
              {lpjModalReq.status !== 'closed' && (
                <>
                  <button
                    type="button"
                    onClick={() => handleSaveLpj(false)}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] text-slate-950 font-bold"
                  >
                    <FileCheck2 className="w-4 h-4" />
                    <span>Simpan &amp; Submit LPJ</span>
                  </button>
                  {isFinanceOrAdmin && (
                    <button
                      type="button"
                      onClick={() => handleSaveLpj(true)}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold"
                    >
                      <ClipboardCheck className="w-4 h-4" />
                      <span>Verifikasi &amp; Tutup Buku (Finance)</span>
                    </button>
                  )}
                </>
              )}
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
