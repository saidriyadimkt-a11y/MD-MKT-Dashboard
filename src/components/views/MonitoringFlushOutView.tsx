import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowUpDown,
  Calendar,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Download,
  FileSpreadsheet,
  Gauge,
  Package,
  PackageCheck,
  Plus,
  RotateCcw,
  Search,
  ShoppingBag,
  Sparkles,
  Store,
  Tag,
  Trash2,
  TrendingUp,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canonicalizeSiteName } from '../../utils/branchFilter';
import {
  FLUSH_OUT_UPDATED_EVENT,
  FlushOutFoodItem,
  FlushOutNonFoodItem,
  FlushOutPromoSimRow,
  FlushOutStoreData,
  PromoMechanism,
  createDefaultPromoSims,
  hydrateFlushOutFromApi,
  readFlushOutStore,
  writeFlushOutStore,
} from '../../utils/flushOutStorage';
import { formatDateID } from '../../utils/formatters';
import { getTodayISO, getYesterdayISO } from '../../utils/currentDate';
import { TableRefreshButton } from '../common/TableRefreshButton';

export type FlushOutMode = 'food' | 'non-food';

interface MonitoringFlushOutViewProps {
  mode: FlushOutMode;
}

type FlushOutStatus = 'Behind' | 'On Track' | 'Achieved';
type ExpiredFilterKey = 'all' | 'expired' | 'le30' | '31to60' | '61to90' | 'gt90';

const PROMO_MECHANISMS: PromoMechanism[] = [
  'Diskon %',
  'Potongan Rp',
  'Buy X Get Y',
  'Harga Spesial / Clearance',
];

const MONTH_OPTIONS = [
  { value: '01', label: 'Januari' },
  { value: '02', label: 'Februari' },
  { value: '03', label: 'Maret' },
  { value: '04', label: 'April' },
  { value: '05', label: 'Mei' },
  { value: '06', label: 'Juni' },
  { value: '07', label: 'Juli' },
  { value: '08', label: 'Agustus' },
  { value: '09', label: 'September' },
  { value: '10', label: 'Oktober' },
  { value: '11', label: 'November' },
  { value: '12', label: 'Desember' },
];

function formatCommaInt(value: number): string {
  return Math.round(Number(value) || 0).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function formatWholeIDR(value: number): string {
  const rounded = Math.round(Number(value) || 0);
  if (rounded < 0) {
    return `-Rp ${Math.abs(rounded).toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
  }
  return `Rp ${rounded.toLocaleString('en-US', { maximumFractionDigits: 0 })}`;
}

function formatPct(value: number): string {
  return `${(Number(value) || 0).toFixed(1)}%`;
}

function calcPromoRowMetrics(row: FlushOutPromoSimRow) {
  const hpp = Math.max(0, Number(row.hpp) || 0);
  const normalPrice = Math.max(0, Number(row.normalPrice) || 0);
  const discVal = Math.max(0, Number(row.discountValue) || 0);

  let promoPrice = normalPrice;
  if (row.mechanism === 'Diskon %') {
    promoPrice = Math.max(0, Math.round(normalPrice * (1 - Math.min(99, discVal) / 100)));
  } else if (row.mechanism === 'Potongan Rp') {
    promoPrice = Math.max(0, Math.round(normalPrice - discVal));
  } else if (row.mechanism === 'Harga Spesial / Clearance') {
    promoPrice = discVal > 0 ? Math.round(discVal) : normalPrice;
  } else if (row.mechanism === 'Buy X Get Y') {
    // Effective unit price with bonus % (e.g. 25 => 25% effective discount)
    promoPrice = Math.max(0, Math.round(normalPrice * (1 - Math.min(80, discVal) / 100)));
  }

  const normalDpp = normalPrice / 1.11;
  const promoDpp = promoPrice / 1.11;
  const gmNormalPct = normalDpp > 0 ? ((normalDpp - hpp) / normalDpp) * 100 : 0;
  const gmPromoPct = promoDpp > 0 ? ((promoDpp - hpp) / promoDpp) * 100 : 0;

  const baseSold = Math.max(1, Number(row.baseSoldQty) || 0);
  const baseStock = Math.max(baseSold, Number(row.baseStock) || baseSold);
  const liftPct = Number(row.estQtyLiftPct) || 0;
  const projQtySold = Math.min(baseStock, Math.round(baseSold * (1 + liftPct / 100)));
  const projRemainingStock = Math.max(0, baseStock - projQtySold);
  const projGp = Math.round(projQtySold * (promoDpp - hpp));

  return {
    promoPrice,
    gmNormalPct,
    gmPromoPct,
    projQtySold,
    projRemainingStock,
    projGp,
  };
}

function diffDaysISO(targetISO: string, baseISO: string): number | null {
  if (!targetISO || !baseISO) return null;
  const t = new Date(`${targetISO}T00:00:00`);
  const b = new Date(`${baseISO}T00:00:00`);
  if (Number.isNaN(t.getTime()) || Number.isNaN(b.getTime())) return null;
  return Math.round((t.getTime() - b.getTime()) / 86400000);
}

function getExpiredMeta(daysLeft: number | null) {
  if (daysLeft === null) {
    return {
      bucket: 'gt90' as const,
      label: '-',
      cls: 'bg-slate-100 text-slate-700 border-slate-300 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700',
    };
  }
  if (daysLeft < 0) {
    return {
      bucket: 'expired' as const,
      label: 'Expired',
      cls: 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/70 dark:text-rose-300 dark:border-rose-700',
    };
  }
  if (daysLeft <= 30) {
    return {
      bucket: 'le30' as const,
      label: 'Kritis ≤ 30 Hari',
      cls: 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/70 dark:text-rose-300 dark:border-rose-700',
    };
  }
  if (daysLeft <= 60) {
    return {
      bucket: '31to60' as const,
      label: 'Warning 31–60 Hari',
      cls: 'bg-orange-100 text-orange-900 border-orange-300 dark:bg-orange-950/70 dark:text-orange-300 dark:border-orange-700',
    };
  }
  if (daysLeft <= 90) {
    return {
      bucket: '61to90' as const,
      label: 'Perhatian 61–90 Hari',
      cls: 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/70 dark:text-amber-300 dark:border-amber-700',
    };
  }
  return {
    bucket: 'gt90' as const,
    label: 'Aman > 90 Hari',
    cls: 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/70 dark:text-emerald-300 dark:border-emerald-700',
  };
}

function classifyFlushOutStatus(
  pctHabis: number,
  targetPct: number,
  remainingStock: number
): FlushOutStatus {
  if (remainingStock <= 0 || pctHabis >= 100) return 'Achieved';
  const gap = pctHabis - targetPct;
  if (gap >= 0) return 'Achieved';
  if (gap >= -5) return 'On Track';
  return 'Behind';
}

function getStatusBadgeClass(status: FlushOutStatus): string {
  switch (status) {
    case 'Achieved':
      return 'bg-emerald-100 text-emerald-900 border-emerald-300 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-700/70';
    case 'On Track':
      return 'bg-amber-100 text-amber-900 border-amber-300 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-700/70';
    case 'Behind':
      return 'bg-rose-100 text-rose-900 border-rose-300 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-700/70';
  }
}

function parseExcelDateISO(raw: unknown): string {
  const pad2 = (n: number) => String(n).padStart(2, '0');
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${raw.getFullYear()}-${pad2(raw.getMonth() + 1)}-${pad2(raw.getDate())}`;
  }
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 20000 && raw < 80000) {
    const p = XLSX.SSF.parse_date_code(raw);
    if (p && p.y && p.m && p.d) return `${p.y}-${pad2(p.m)}-${pad2(p.d)}`;
  }
  const s = String(raw ?? '').trim();
  if (!s || s === '-') return '';
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return `${iso[1]}-${pad2(Number(iso[2]))}-${pad2(Number(iso[3]))}`;
  const dmy = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (dmy) {
    let y = Number(dmy[3]);
    if (y < 100) y += 2000;
    return `${y}-${pad2(Number(dmy[2]))}-${pad2(Number(dmy[1]))}`;
  }
  return '';
}

export const MonitoringFlushOutView: React.FC<MonitoringFlushOutViewProps> = ({ mode }) => {
  const { pushToast } = useRetailStore();
  const todayISO = useMemo(() => getTodayISO(), []);
  const yesterdayISO = useMemo(() => getYesterdayISO(), []);
  const importInputRef = useRef<HTMLInputElement | null>(null);

  const [store, setStore] = useState<FlushOutStoreData>(() => readFlushOutStore());
  const [periodMonth, setPeriodMonth] = useState<string>(() => yesterdayISO.slice(5, 7));
  const [periodYear, setPeriodYear] = useState<string>(() => yesterdayISO.slice(0, 4));
  const [checkDateISO, setCheckDateISO] = useState<string>(() => yesterdayISO);

  // Filters
  const [siteFilter, setSiteFilter] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<'all' | FlushOutStatus>('all');
  const [expiredFilter, setExpiredFilter] = useState<ExpiredFilterKey>('all');
  const [poPeriodFilter, setPoPeriodFilter] = useState<string>('all');
  const [supplierFilter, setSupplierFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(25);

  // Add Promo Modal
  const [promoModalOpen, setPromoModalOpen] = useState(false);
  const [pmName, setPmName] = useState('');
  const [pmMechanism, setPmMechanism] = useState<PromoMechanism>('Diskon %');
  const [pmTarget, setPmTarget] = useState('');
  const [pmPeriod, setPmPeriod] = useState('16–31 Des 2026');
  const [pmHpp, setPmHpp] = useState('');
  const [pmNormalPrice, setPmNormalPrice] = useState('');
  const [pmDiscVal, setPmDiscVal] = useState('');
  const [pmLiftPct, setPmLiftPct] = useState('30');
  const [pmBaseStock, setPmBaseStock] = useState('100');
  const [pmBaseSold, setPmBaseSold] = useState('40');

  // Add Manual Item Modal
  const [itemModalOpen, setItemModalOpen] = useState(false);
  const [imSite, setImSite] = useState('GSI');
  const [imCode, setImCode] = useState('');
  const [imName, setImName] = useState('');
  const [imStock, setImStock] = useState('');
  const [imSold, setImSold] = useState('');
  const [imHpp, setImHpp] = useState('');
  const [imSellPrice, setImSellPrice] = useState('');
  const [imExpiredISO, setImExpiredISO] = useState('');
  const [imBatch, setImBatch] = useState('');
  const [imPoPeriod, setImPoPeriod] = useState(() => todayISO.slice(0, 7));
  const [imPoNo, setImPoNo] = useState('');
  const [imSupplier, setImSupplier] = useState('');
  const [imNotes, setImNotes] = useState('');

  useEffect(() => {
    setStore(readFlushOutStore());
    void hydrateFlushOutFromApi().then((loaded) => setStore(loaded));
    const onUpdated = () => setStore(readFlushOutStore());
    window.addEventListener(FLUSH_OUT_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(FLUSH_OUT_UPDATED_EVENT, onUpdated);
  }, []);

  // Period time parameters
  const periodMeta = useMemo(() => {
    const yearNum = Math.max(2020, Number(periodYear) || 2026);
    const monthNum = Math.min(12, Math.max(1, Number(periodMonth) || 12));
    const totalDays = new Date(yearNum, monthNum, 0).getDate();
    const monthLabel = MONTH_OPTIONS.find((m) => m.value === periodMonth)?.label || periodMonth;
    const pStart = `${yearNum}-${String(monthNum).padStart(2, '0')}-01`;
    const pEnd = `${yearNum}-${String(monthNum).padStart(2, '0')}-${String(totalDays).padStart(2, '0')}`;

    let dayOfPeriod = 1;
    if (checkDateISO) {
      if (checkDateISO < pStart) dayOfPeriod = 0;
      else if (checkDateISO > pEnd) dayOfPeriod = totalDays;
      else dayOfPeriod = Number(checkDateISO.slice(8, 10)) || 1;
    }
    const remainingDays = Math.max(0, totalDays - dayOfPeriod);
    const targetPct = totalDays > 0 ? (dayOfPeriod / totalDays) * 100 : 0;

    return {
      totalDays,
      dayOfPeriod,
      remainingDays,
      targetPct,
      periodLabel: `1–${totalDays} ${monthLabel} ${yearNum}`,
    };
  }, [periodMonth, periodYear, checkDateISO]);

  // Promo simulation rows for active mode
  const modePromoSims = useMemo(
    () => store.promoSims.filter((s) => s.mode === mode),
    [store.promoSims, mode]
  );

  const handlePromoFieldChange = (
    id: string,
    field: keyof FlushOutPromoSimRow,
    value: string | number
  ) => {
    const nextSims = store.promoSims.map((row) =>
      row.id === id ? { ...row, [field]: value } : row
    );
    void writeFlushOutStore({ ...store, promoSims: nextSims });
    setStore(readFlushOutStore());
  };

  const handleApplySimulations = async () => {
    const activeSims = modePromoSims;
    const nextSims = store.promoSims.map((s) =>
      s.mode === mode ? { ...s, applied: true } : s
    );
    if (mode === 'food') {
      const nextFood = store.foodItems.map((it) => {
        const match = activeSims.find(
          (s) =>
            it.itemName.toLowerCase().includes(s.targetLabel.toLowerCase()) ||
            s.targetLabel.toLowerCase().includes(it.itemName.toLowerCase())
        );
        return match ? { ...it, promoName: match.programName } : it;
      });
      await writeFlushOutStore({ ...store, promoSims: nextSims, foodItems: nextFood });
    } else {
      const nextNf = store.nonFoodItems.map((it) => {
        const match = activeSims.find(
          (s) =>
            it.itemName.toLowerCase().includes(s.targetLabel.toLowerCase()) ||
            s.targetLabel.toLowerCase().includes(it.itemName.toLowerCase())
        );
        return match ? { ...it, promoName: match.programName } : it;
      });
      await writeFlushOutStore({ ...store, promoSims: nextSims, nonFoodItems: nextNf });
    }
    setStore(readFlushOutStore());
    pushToast('Simulasi program promo diterapkan ke tabel Monitoring Flush Out.', 'success');
  };

  const handleResetSimulations = async () => {
    const defaults = createDefaultPromoSims().filter((s) => s.mode === mode);
    const others = store.promoSims.filter((s) => s.mode !== mode);
    await writeFlushOutStore({ ...store, promoSims: [...others, ...defaults] });
    setStore(readFlushOutStore());
    pushToast('Simulasi program promo dikembalikan ke setelan awal.', 'info');
  };

  const handleDeletePromoSim = async (id: string) => {
    await writeFlushOutStore({
      ...store,
      promoSims: store.promoSims.filter((s) => s.id !== id),
    });
    setStore(readFlushOutStore());
  };

  const handleSaveNewPromoSim = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pmName.trim() || !pmTarget.trim()) {
      pushToast('Nama Program Promo dan Target Item/Kategori wajib diisi.', 'warning');
      return;
    }
    const created: FlushOutPromoSimRow = {
      id: `sim-${mode}-${Date.now()}`,
      mode,
      programName: pmName.trim(),
      mechanism: pmMechanism,
      targetLabel: pmTarget.trim(),
      periodLabel: pmPeriod.trim() || periodMeta.periodLabel,
      hpp: Math.max(0, Number(pmHpp) || 0),
      normalPrice: Math.max(0, Number(pmNormalPrice) || 0),
      discountValue: Math.max(0, Number(pmDiscVal) || 0),
      estQtyLiftPct: Number(pmLiftPct) || 0,
      baseStock: Math.max(1, Number(pmBaseStock) || 100),
      baseSoldQty: Math.max(0, Number(pmBaseSold) || 40),
      applied: false,
    };
    await writeFlushOutStore({ ...store, promoSims: [created, ...store.promoSims] });
    setStore(readFlushOutStore());
    setPromoModalOpen(false);
    pushToast(`Program promo "${created.programName}" ditambahkan ke simulasi.`, 'success');
  };

  // ==================== FOOD COMPUTATIONS ====================
  const computedFoodItems = useMemo(() => {
    return store.foodItems.map((it) => {
      const site = canonicalizeSiteName(it.site) || it.site;
      const initialStock = Math.max(0, Math.round(it.initialStock));
      const soldQty = Math.min(initialStock, Math.max(0, Math.round(it.soldQty)));
      const remainingStock = Math.max(0, initialStock - soldQty);
      const pctHabis = initialStock > 0 ? (soldQty / initialStock) * 100 : 0;
      const targetPct = periodMeta.targetPct;
      const gapPct = pctHabis - targetPct;
      const remainingValue = remainingStock * Math.max(0, Math.round(it.hpp));
      const status = classifyFlushOutStatus(pctHabis, targetPct, remainingStock);
      const daysToExpired = diffDaysISO(it.expiredDateISO, checkDateISO);
      const expMeta = getExpiredMeta(daysToExpired);
      return {
        ...it,
        site,
        initialStock,
        soldQty,
        remainingStock,
        pctHabis,
        targetPct,
        gapPct,
        remainingValue,
        status,
        daysToExpired,
        expMeta,
      };
    });
  }, [store.foodItems, periodMeta.targetPct, checkDateISO]);

  // ==================== NON-FOOD COMPUTATIONS ====================
  const computedNonFoodItems = useMemo(() => {
    return store.nonFoodItems.map((it) => {
      const site = canonicalizeSiteName(it.site) || it.site;
      const qtyPo = Math.max(0, Math.round(it.qtyPo));
      const qtySold = Math.min(qtyPo, Math.max(0, Math.round(it.qtySold)));
      const remainingStock = Math.max(0, qtyPo - qtySold);
      const hpp = Math.max(0, Math.round(it.hpp));
      const sellPrice = Math.max(0, Math.round(it.sellPrice));
      const rpPo = qtyPo * hpp;
      const rpSoldNs = Math.round((qtySold * sellPrice) / 1.11);
      const gp = Math.round(rpSoldNs - qtySold * hpp);
      const gmPct = rpSoldNs > 0 ? (gp / rpSoldNs) * 100 : 0;
      const pctHabis = qtyPo > 0 ? (qtySold / qtyPo) * 100 : 0;
      const targetPct = periodMeta.targetPct;
      const gapPct = pctHabis - targetPct;
      const remainingValue = remainingStock * hpp;
      const status = classifyFlushOutStatus(pctHabis, targetPct, remainingStock);
      return {
        ...it,
        site,
        qtyPo,
        qtySold,
        remainingStock,
        hpp,
        sellPrice,
        rpPo,
        rpSoldNs,
        gp,
        gmPct,
        pctHabis,
        targetPct,
        gapPct,
        remainingValue,
        status,
      };
    });
  }, [store.nonFoodItems, periodMeta.targetPct]);

  const filterDropdownOptions = useMemo(() => {
    const sites = new Set<string>();
    const poPeriods = new Set<string>();
    const suppliers = new Set<string>();
    if (mode === 'food') {
      computedFoodItems.forEach((i) => sites.add(i.site));
    } else {
      computedNonFoodItems.forEach((i) => {
        sites.add(i.site);
        if (i.poPeriod) poPeriods.add(i.poPeriod);
        if (i.supplier) suppliers.add(i.supplier);
      });
    }
    return {
      sites: Array.from(sites).sort(),
      poPeriods: Array.from(poPeriods).sort().reverse(),
      suppliers: Array.from(suppliers).sort(),
    };
  }, [mode, computedFoodItems, computedNonFoodItems]);

  // Store Summary (Food or Non-Food)
  const storeSummary = useMemo(() => {
    const map = new Map<
      string,
      {
        site: string;
        qtyPo: number;
        rpPo: number;
        initialStock: number;
        soldQty: number;
        remainingStock: number;
        gp: number;
        behindCount: number;
        nearEdCount: number;
        soldOutCount: number;
        remainingValue: number;
      }
    >();

    if (mode === 'food') {
      for (const it of computedFoodItems) {
        const e = map.get(it.site) ?? {
          site: it.site,
          qtyPo: 0,
          rpPo: 0,
          initialStock: 0,
          soldQty: 0,
          remainingStock: 0,
          gp: 0,
          behindCount: 0,
          nearEdCount: 0,
          soldOutCount: 0,
          remainingValue: 0,
        };
        e.initialStock += it.initialStock;
        e.soldQty += it.soldQty;
        e.remainingStock += it.remainingStock;
        e.remainingValue += it.remainingValue;
        if (it.remainingStock <= 0) e.soldOutCount += 1;
        else if (it.status === 'Behind') e.behindCount += 1;
        if (it.remainingStock > 0 && it.daysToExpired !== null && it.daysToExpired <= 60) {
          e.nearEdCount += 1;
        }
        map.set(it.site, e);
      }
    } else {
      for (const it of computedNonFoodItems) {
        if (poPeriodFilter !== 'all' && it.poPeriod !== poPeriodFilter) continue;
        if (supplierFilter !== 'all' && it.supplier !== supplierFilter) continue;
        const e = map.get(it.site) ?? {
          site: it.site,
          qtyPo: 0,
          rpPo: 0,
          initialStock: 0,
          soldQty: 0,
          remainingStock: 0,
          gp: 0,
          behindCount: 0,
          nearEdCount: 0,
          soldOutCount: 0,
          remainingValue: 0,
        };
        e.qtyPo += it.qtyPo;
        e.rpPo += it.rpPo;
        e.initialStock += it.qtyPo;
        e.soldQty += it.qtySold;
        e.remainingStock += it.remainingStock;
        e.gp += it.gp;
        e.remainingValue += it.remainingValue;
        if (it.remainingStock <= 0) e.soldOutCount += 1;
        else if (it.status === 'Behind') e.behindCount += 1;
        map.set(it.site, e);
      }
    }

    const base = Array.from(map.values()).map((e) => {
      const pctHabis = e.initialStock > 0 ? (e.soldQty / e.initialStock) * 100 : 0;
      const gapPct = pctHabis - periodMeta.targetPct;
      return {
        ...e,
        pctHabis,
        targetPct: periodMeta.targetPct,
        gapPct,
        status: classifyFlushOutStatus(pctHabis, periodMeta.targetPct, e.remainingStock),
        rank: 0,
      };
    });
    const ranked = [...base].sort((a, b) => b.pctHabis - a.pctHabis);
    ranked.forEach((r, idx) => {
      r.rank = idx + 1;
    });
    const rows = [...ranked].sort((a, b) => a.site.localeCompare(b.site));

    const totals = rows.reduce(
      (acc, r) => ({
        qtyPo: acc.qtyPo + r.qtyPo,
        rpPo: acc.rpPo + r.rpPo,
        initialStock: acc.initialStock + r.initialStock,
        soldQty: acc.soldQty + r.soldQty,
        remainingStock: acc.remainingStock + r.remainingStock,
        gp: acc.gp + r.gp,
        behindCount: acc.behindCount + r.behindCount,
        nearEdCount: acc.nearEdCount + r.nearEdCount,
        soldOutCount: acc.soldOutCount + r.soldOutCount,
        remainingValue: acc.remainingValue + r.remainingValue,
      }),
      {
        qtyPo: 0,
        rpPo: 0,
        initialStock: 0,
        soldQty: 0,
        remainingStock: 0,
        gp: 0,
        behindCount: 0,
        nearEdCount: 0,
        soldOutCount: 0,
        remainingValue: 0,
      }
    );
    const totalPct = totals.initialStock > 0 ? (totals.soldQty / totals.initialStock) * 100 : 0;

    return {
      rows,
      totals: {
        ...totals,
        pctHabis: totalPct,
        targetPct: periodMeta.targetPct,
        gapPct: totalPct - periodMeta.targetPct,
        status: classifyFlushOutStatus(totalPct, periodMeta.targetPct, totals.remainingStock),
      },
    };
  }, [mode, computedFoodItems, computedNonFoodItems, poPeriodFilter, supplierFilter, periodMeta.targetPct]);

  // Filtered Food Detail Rows
  const filteredFoodRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return computedFoodItems.filter((it) => {
      if (siteFilter !== 'all' && it.site !== siteFilter) return false;
      if (statusFilter !== 'all' && it.status !== statusFilter) return false;
      if (expiredFilter !== 'all' && it.expMeta.bucket !== expiredFilter) return false;
      if (q) {
        const hit =
          it.itemCode.toLowerCase().includes(q) ||
          it.itemName.toLowerCase().includes(q) ||
          it.site.toLowerCase().includes(q) ||
          (it.promoName || '').toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [computedFoodItems, siteFilter, statusFilter, expiredFilter, searchQuery]);

  // Filtered Non-Food PO Rows & KPIs
  const filteredNonFoodRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return computedNonFoodItems.filter((it) => {
      if (poPeriodFilter !== 'all' && it.poPeriod !== poPeriodFilter) return false;
      if (siteFilter !== 'all' && it.site !== siteFilter) return false;
      if (supplierFilter !== 'all' && it.supplier !== supplierFilter) return false;
      if (statusFilter !== 'all' && it.status !== statusFilter) return false;
      if (q) {
        const hit =
          it.itemCode.toLowerCase().includes(q) ||
          it.itemName.toLowerCase().includes(q) ||
          (it.poNumber || '').toLowerCase().includes(q) ||
          it.supplier.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [computedNonFoodItems, poPeriodFilter, siteFilter, supplierFilter, statusFilter, searchQuery]);

  const nonFoodKpis = useMemo(() => {
    const poSet = new Set<string>();
    let totalQtyPo = 0;
    let totalRpPo = 0;
    let totalQtySold = 0;
    let totalRpSoldNs = 0;
    let totalGp = 0;
    let totalRemQty = 0;
    let totalRemVal = 0;

    for (const r of filteredNonFoodRows) {
      if (r.poNumber) poSet.add(r.poNumber);
      totalQtyPo += r.qtyPo;
      totalRpPo += r.rpPo;
      totalQtySold += r.qtySold;
      totalRpSoldNs += r.rpSoldNs;
      totalGp += r.gp;
      totalRemQty += r.remainingStock;
      totalRemVal += r.remainingValue;
    }

    const sellThroughPct = totalQtyPo > 0 ? (totalQtySold / totalQtyPo) * 100 : 0;
    const gmPct = totalRpSoldNs > 0 ? (totalGp / totalRpSoldNs) * 100 : 0;

    return {
      poCount: poSet.size || filteredNonFoodRows.length,
      totalQtyPo,
      totalRpPo,
      totalQtySold,
      totalRpSoldNs,
      sellThroughPct,
      totalGp,
      gmPct,
      totalRemQty,
      totalRemVal,
    };
  }, [filteredNonFoodRows]);

  const activeRowsCount = mode === 'food' ? filteredFoodRows.length : filteredNonFoodRows.length;
  const totalPages = Math.max(1, Math.ceil(activeRowsCount / pageSize));
  const safePage = Math.min(page, totalPages);

  // ==================== IMPORT / TEMPLATE / EXPORT / MANUAL INPUT ====================

  const handleDownloadTemplate = () => {
    const wb = XLSX.utils.book_new();
    const rows =
      mode === 'food'
        ? [
            {
              'Toko / Outlet': 'GSI',
              'Item Code / SKU': '2202156',
              'Nama Item': 'KURMA AJWA GRADE A 500 GR',
              'Stok Awal (pcs)': 120,
              'Terjual (pcs)': 45,
              HPP: 46069,
              'Harga Jual': 78000,
              'Tanggal Expired (ED)': '2027-01-15',
              'Batch / Lot': 'B-AJW-01',
              Catatan: 'Near-ED promo 20%',
            },
          ]
        : [
            {
              'Periode PO': '2026-12',
              'Nomor PO': 'PO-NF-2612-01',
              Supplier: 'CV AL-MANAR TEKSTIL',
              'Toko / Outlet': 'GSI',
              'Item Code / SKU': '3001101',
              'Nama Item': 'SAJADAH TRAVEL TURKI PREMIUM',
              'Qty PO (pcs)': 200,
              'Qty Terjual (pcs)': 95,
              HPP: 42000,
              'Harga Jual': 79000,
              Catatan: 'Display utama',
            },
          ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Template Flush Out');
    XLSX.writeFile(wb, `Template_FlushOut_${mode === 'food' ? 'Food' : 'NonFood'}.xlsx`);
    pushToast('Template import berhasil diunduh.', 'success');
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
      if (!rows.length) {
        pushToast('File kosong.', 'warning');
        return;
      }
      const pick = (row: Record<string, unknown>, aliases: string[]): unknown => {
        for (const a of aliases) {
          for (const [k, v] of Object.entries(row)) {
            if (k.toLowerCase().trim() === a.toLowerCase() && String(v ?? '').trim() !== '') return v;
          }
        }
        return '';
      };
      const num = (v: unknown) => Number(String(v ?? '').replace(/[^\d.-]/g, '')) || 0;

      if (mode === 'food') {
        const imported: FlushOutFoodItem[] = [];
        rows.forEach((row, i) => {
          const itemCode = String(pick(row, ['Item Code / SKU', 'Item Code', 'SKU'])).trim();
          const itemName = String(pick(row, ['Nama Item', 'Item Name'])).trim();
          if (!itemCode && !itemName) return;
          const siteRaw = String(pick(row, ['Toko / Outlet', 'Toko', 'Site'])).trim();
          imported.push({
            id: `fof-imp-${Date.now()}-${i}`,
            site: canonicalizeSiteName(siteRaw) || siteRaw || 'GSI',
            itemCode: itemCode || `SKU-${i + 1}`,
            itemName: itemName || itemCode,
            initialStock: Math.max(0, Math.round(num(pick(row, ['Stok Awal (pcs)', 'Stok Awal'])))),
            soldQty: Math.max(0, Math.round(num(pick(row, ['Terjual (pcs)', 'Terjual'])))),
            hpp: Math.max(0, Math.round(num(pick(row, ['HPP', 'COGS'])))),
            sellPrice: Math.max(0, Math.round(num(pick(row, ['Harga Jual', 'Price'])))),
            expiredDateISO: parseExcelDateISO(pick(row, ['Tanggal Expired (ED)', 'Tanggal Expired', 'ED'])),
            batchNo: String(pick(row, ['Batch / Lot', 'Batch'])).trim(),
            notes: String(pick(row, ['Catatan', 'Notes'])).trim(),
          });
        });
        if (!imported.length) {
          pushToast('Tidak ada baris Food yang valid.', 'warning');
          return;
        }
        await writeFlushOutStore({ ...store, seeded: false, foodItems: imported });
        setStore(readFlushOutStore());
        pushToast(`Berhasil import ${imported.length} item Flush Out Food.`, 'success');
      } else {
        const imported: FlushOutNonFoodItem[] = [];
        rows.forEach((row, i) => {
          const itemCode = String(pick(row, ['Item Code / SKU', 'Item Code', 'SKU'])).trim();
          const itemName = String(pick(row, ['Nama Item', 'Item Name'])).trim();
          if (!itemCode && !itemName) return;
          const siteRaw = String(pick(row, ['Toko / Outlet', 'Toko', 'Site'])).trim();
          imported.push({
            id: `fonf-imp-${Date.now()}-${i}`,
            poPeriod: String(pick(row, ['Periode PO', 'Period'])).trim() || todayISO.slice(0, 7),
            poNumber: String(pick(row, ['Nomor PO', 'No PO', 'PO Number'])).trim(),
            supplier: String(pick(row, ['Supplier'])).trim() || '-',
            site: canonicalizeSiteName(siteRaw) || siteRaw || 'GSI',
            itemCode: itemCode || `SKU-${i + 1}`,
            itemName: itemName || itemCode,
            qtyPo: Math.max(0, Math.round(num(pick(row, ['Qty PO (pcs)', 'Qty PO', 'Stok Awal'])))),
            qtySold: Math.max(0, Math.round(num(pick(row, ['Qty Terjual (pcs)', 'Terjual', 'Qty Terjual'])))),
            hpp: Math.max(0, Math.round(num(pick(row, ['HPP', 'COGS'])))),
            sellPrice: Math.max(0, Math.round(num(pick(row, ['Harga Jual', 'Price'])))),
            notes: String(pick(row, ['Catatan', 'Notes'])).trim(),
          });
        });
        if (!imported.length) {
          pushToast('Tidak ada baris Non-Food yang valid.', 'warning');
          return;
        }
        await writeFlushOutStore({ ...store, seeded: false, nonFoodItems: imported });
        setStore(readFlushOutStore());
        pushToast(`Berhasil import ${imported.length} item Flush Out Non-Food.`, 'success');
      }
    } catch (err) {
      console.error('[FlushOut] Import error:', err);
      pushToast('Gagal membaca file Excel/CSV.', 'warning');
    }
  };

  const handleSaveManualItem = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!imCode.trim() || !imName.trim()) {
      pushToast('Item Code dan Nama Item wajib diisi.', 'warning');
      return;
    }
    if (mode === 'food') {
      if (!imExpiredISO) {
        pushToast('Tanggal Expired (ED) wajib diisi untuk item Food.', 'warning');
        return;
      }
      const created: FlushOutFoodItem = {
        id: `fof-${Date.now()}`,
        site: canonicalizeSiteName(imSite) || imSite,
        itemCode: imCode.trim(),
        itemName: imName.trim(),
        initialStock: Math.max(0, Math.round(Number(imStock) || 0)),
        soldQty: Math.max(0, Math.round(Number(imSold) || 0)),
        hpp: Math.max(0, Math.round(Number(imHpp) || 0)),
        sellPrice: Math.max(0, Math.round(Number(imSellPrice) || 0)),
        expiredDateISO: imExpiredISO,
        batchNo: imBatch.trim(),
        notes: imNotes.trim(),
      };
      await writeFlushOutStore({ ...store, foodItems: [created, ...store.foodItems] });
    } else {
      const created: FlushOutNonFoodItem = {
        id: `fonf-${Date.now()}`,
        poPeriod: imPoPeriod || todayISO.slice(0, 7),
        poNumber: imPoNo.trim(),
        supplier: imSupplier.trim() || '-',
        site: canonicalizeSiteName(imSite) || imSite,
        itemCode: imCode.trim(),
        itemName: imName.trim(),
        qtyPo: Math.max(0, Math.round(Number(imStock) || 0)),
        qtySold: Math.max(0, Math.round(Number(imSold) || 0)),
        hpp: Math.max(0, Math.round(Number(imHpp) || 0)),
        sellPrice: Math.max(0, Math.round(Number(imSellPrice) || 0)),
        notes: imNotes.trim(),
      };
      await writeFlushOutStore({ ...store, nonFoodItems: [created, ...store.nonFoodItems] });
    }
    setStore(readFlushOutStore());
    setItemModalOpen(false);
    pushToast('Item Flush Out berhasil ditambahkan.', 'success');
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const summarySheet = storeSummary.rows.map((r) => ({
      Toko: r.site,
      ...(mode === 'non-food' ? { 'Qty PO': r.qtyPo, 'Rp PO': r.rpPo, 'GP (Rp)': r.gp } : {}),
      'Stok Awal (pcs)': r.initialStock,
      'Terjual (pcs)': r.soldQty,
      'Sisa Stok (pcs)': r.remainingStock,
      '% Habis': Number(r.pctHabis.toFixed(1)),
      'Target %': Number(r.targetPct.toFixed(1)),
      'Gap (%)': Number(r.gapPct.toFixed(1)),
      'Item Behind': r.behindCount,
      ...(mode === 'food' ? { 'Item Near-ED (<=60 Hr)': r.nearEdCount } : {}),
      'Item Sudah Habis': r.soldOutCount,
      'Nilai Sisa Stok (Rp)': r.remainingValue,
      Status: r.status,
      Peringkat: r.rank,
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summarySheet), 'Ringkasan Per Toko');

    if (mode === 'food') {
      const detail = filteredFoodRows.map((d, i) => ({
        No: i + 1,
        Toko: d.site,
        'Item Code': d.itemCode,
        'Nama Item': d.itemName,
        'Tanggal Expired': d.expiredDateISO,
        'Sisa Hari ED': d.daysToExpired ?? '-',
        'Status ED': d.expMeta.label,
        'Stok Awal': d.initialStock,
        Terjual: d.soldQty,
        'Sisa Stok': d.remainingStock,
        '% Habis': Number(d.pctHabis.toFixed(1)),
        'Gap (%)': Number(d.gapPct.toFixed(1)),
        'Nilai Sisa Stok (Rp)': d.remainingValue,
        'Program Promo': d.promoName || '-',
        Status: d.status,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detail), 'Detail Item Food');
    } else {
      const detail = filteredNonFoodRows.map((d, i) => ({
        No: i + 1,
        'Periode PO': d.poPeriod,
        'Nomor PO': d.poNumber || '-',
        Supplier: d.supplier,
        'Item Code': d.itemCode,
        'Nama Item': d.itemName,
        Toko: d.site,
        'Qty PO': d.qtyPo,
        'Rp PO': d.rpPo,
        'Qty Terjual': d.qtySold,
        'Rp Terjual (NS)': d.rpSoldNs,
        '% Terjual': Number(d.pctHabis.toFixed(1)),
        'GP (Rp)': d.gp,
        'GM%': Number(d.gmPct.toFixed(1)),
        'Sisa Stok': d.remainingStock,
        'Nilai Sisa Stok (Rp)': d.remainingValue,
        Status: d.status,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detail), 'Monitoring PO Non-Food');
    }

    XLSX.writeFile(
      wb,
      `Monitoring_FlushOut_${mode === 'food' ? 'Food' : 'NonFood'}_${periodYear}-${periodMonth}.xlsx`
    );
    pushToast('Data Monitoring Flush Out berhasil diekspor ke Excel (.xlsx).', 'success');
  };

  const yearOptions = useMemo(() => {
    const base = Number(todayISO.slice(0, 4)) || 2026;
    return [String(base - 1), String(base), String(base + 1)];
  }, [todayISO]);

  return (
    <div className="space-y-4 animate-fade-in">
      {/* Clean Minimalist Header */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3 sm:px-5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
            <Gauge className="w-5 h-5 text-[#5C4E0E] dark:text-[#F9A602]" />
          </div>
          <h1 className="font-display text-base sm:text-lg font-bold text-[#5C4E0E] dark:text-white tracking-tight truncate">
            REKAP MONITORING FLASHOUT PER TOKO — {mode === 'food' ? 'FOOD' : 'NON-FOOD'}
          </h1>
          <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-indigo-950/60 dark:text-indigo-300 border border-[#E8E2CC] dark:border-indigo-800/50 whitespace-nowrap">
            PT. Usaha Utama Bersaudara · {periodMeta.periodLabel}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input
            ref={importInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={(e) => void handleImportFile(e)}
            className="hidden"
          />
          <TableRefreshButton size="sm" />
          <button
            type="button"
            onClick={() => {
              setImSite('GSI');
              setImCode('');
              setImName('');
              setImStock('');
              setImSold('');
              setImHpp('');
              setImSellPrice('');
              setImExpiredISO(todayISO);
              setImBatch('');
              setImPoNo('');
              setImSupplier('');
              setImNotes('');
              setItemModalOpen(true);
            }}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>{mode === 'food' ? 'Input Item Flush Out' : 'Input Item Non-Food'}</span>
          </button>
          <button
            type="button"
            onClick={() => importInputRef.current?.click()}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-800 text-xs font-bold"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Import Excel/CSV</span>
          </button>
          <button
            type="button"
            onClick={handleDownloadTemplate}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-xs font-bold"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Template</span>
          </button>
          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-[#DDD5B8] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-[#F9A602] hover:bg-[#DDD5B8]/60 text-xs font-bold"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Export Excel</span>
          </button>
        </div>
      </div>

      {/* ==================== A. BAGIAN PALING ATAS: SIMULASI PROGRAM PROMO ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex items-center gap-2">
            <Sparkles className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              SIMULASI PROGRAM PROMO FLUSH OUT ({mode === 'food' ? 'FOOD' : 'NON-FOOD'})
            </h2>
            <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-amber-300">
              {modePromoSims.length} Program
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                setPmName('');
                setPmMechanism('Diskon %');
                setPmTarget('');
                setPmHpp('40000');
                setPmNormalPrice('70000');
                setPmDiscVal('20');
                setPmLiftPct('35');
                setPmBaseStock('100');
                setPmBaseSold('40');
                setPromoModalOpen(true);
              }}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#5C4E0E] hover:bg-[#463B0A] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Tambah Program Promo</span>
            </button>
            <button
              type="button"
              onClick={() => void handleApplySimulations()}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold"
            >
              <CheckCircle2 className="w-3.5 h-3.5" />
              <span>Terapkan Simulasi</span>
            </button>
            <button
              type="button"
              onClick={() => void handleResetSimulations()}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 text-xs font-bold"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Reset Simulasi</span>
            </button>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                <th className="py-2.5 px-3">Nama Program Promo</th>
                <th className="py-2.5 px-2.5">Mekanisme Promo</th>
                <th className="py-2.5 px-2.5">Target Item / Kategori</th>
                <th className="py-2.5 px-2.5">Periode Promo</th>
                <th className="py-2.5 px-2.5 text-right">HPP</th>
                <th className="py-2.5 px-2.5 text-right">Harga Normal</th>
                <th className="py-2.5 px-2.5 text-right">Diskon / Potongan</th>
                <th className="py-2.5 px-2.5 text-right">Harga Promo</th>
                <th className="py-2.5 px-2.5 text-right">GM% Normal</th>
                <th className="py-2.5 px-2.5 text-right">GM% Promo</th>
                <th className="py-2.5 px-2.5 text-right">Est. Naik Qty (%)</th>
                <th className="py-2.5 px-2.5 text-right">Proy. Qty Terjual</th>
                <th className="py-2.5 px-2.5 text-right">Proy. Sisa Stok</th>
                <th className="py-2.5 px-2.5 text-right">Proyeksi GP (Rp)</th>
                <th className="py-2.5 px-2.5 text-center">Hapus</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
              {modePromoSims.map((sim) => {
                const m = calcPromoRowMetrics(sim);
                return (
                  <tr key={sim.id} className="hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40">
                    <td className="py-2 px-3 min-w-[180px]">
                      <input
                        type="text"
                        value={sim.programName}
                        onChange={(e) => handlePromoFieldChange(sim.id, 'programName', e.target.value)}
                        className="w-full px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 font-bold text-[#5C4E0E] dark:text-white text-[11px]"
                      />
                    </td>
                    <td className="py-2 px-2.5 whitespace-nowrap">
                      <select
                        value={sim.mechanism}
                        onChange={(e) =>
                          handlePromoFieldChange(sim.id, 'mechanism', e.target.value as PromoMechanism)
                        }
                        className="px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 text-[11px] font-semibold"
                      >
                        {PROMO_MECHANISMS.map((mc) => (
                          <option key={mc} value={mc}>
                            {mc}
                          </option>
                        ))}
                      </select>
                    </td>
                    <td className="py-2 px-2.5 min-w-[170px] font-semibold text-slate-700 dark:text-slate-200">
                      {sim.targetLabel}
                    </td>
                    <td className="py-2 px-2.5 whitespace-nowrap text-slate-600 dark:text-slate-300">
                      {sim.periodLabel}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num whitespace-nowrap">
                      {formatWholeIDR(sim.hpp)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num whitespace-nowrap">
                      {formatWholeIDR(sim.normalPrice)}
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      <input
                        type="number"
                        min={0}
                        value={sim.discountValue}
                        onChange={(e) =>
                          handlePromoFieldChange(sim.id, 'discountValue', Number(e.target.value) || 0)
                        }
                        className="w-20 text-right px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 font-mono-num font-bold text-[#5C4E0E] dark:text-[#F9A602] text-[11px]"
                      />
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white whitespace-nowrap">
                      {formatWholeIDR(m.promoPrice)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num whitespace-nowrap">
                      {m.gmNormalPct.toFixed(1)}%
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold whitespace-nowrap">
                      <span
                        className={
                          m.gmPromoPct >= 0
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : 'text-rose-600 dark:text-rose-400'
                        }
                      >
                        {m.gmPromoPct.toFixed(1)}%
                      </span>
                    </td>
                    <td className="py-2 px-2.5 text-right whitespace-nowrap">
                      <input
                        type="number"
                        value={sim.estQtyLiftPct}
                        onChange={(e) =>
                          handlePromoFieldChange(sim.id, 'estQtyLiftPct', Number(e.target.value) || 0)
                        }
                        className="w-16 text-right px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 font-mono-num font-semibold text-[#5C4E0E] dark:text-white text-[11px]"
                      />
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                      {formatCommaInt(m.projQtySold)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num">
                      {formatCommaInt(m.projRemainingStock)}
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold whitespace-nowrap">
                      <span
                        className={
                          m.projGp >= 0
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : 'text-rose-600 dark:text-rose-400'
                        }
                      >
                        {formatWholeIDR(m.projGp)}
                      </span>
                    </td>
                    <td className="py-2 px-2.5 text-center">
                      <button
                        type="button"
                        onClick={() => void handleDeletePromoSim(sim.id)}
                        className="p-1 rounded-lg text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/50"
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
      </div>

      {/* ==================== NON-FOOD KPI CARDS (4 CARDS) ==================== */}
      {mode === 'non-food' && (
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          {[
            {
              label: 'Total PO',
              val: `${formatCommaInt(nonFoodKpis.poCount)} PO · ${formatCommaInt(nonFoodKpis.totalQtyPo)} pcs`,
              sub: `Nilai PO: ${formatWholeIDR(nonFoodKpis.totalRpPo)}`,
              icon: <ShoppingBag className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />,
            },
            {
              label: 'Total Sudah Terjual',
              val: `${formatCommaInt(nonFoodKpis.totalQtySold)} pcs (${nonFoodKpis.sellThroughPct.toFixed(1)}%)`,
              sub: `Net Sales: ${formatWholeIDR(nonFoodKpis.totalRpSoldNs)}`,
              icon: <TrendingUp className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />,
            },
            {
              label: 'Total Gross Profit (GP)',
              val: formatWholeIDR(nonFoodKpis.totalGp),
              sub: `GM%: ${nonFoodKpis.gmPct.toFixed(1)}%`,
              icon: <Tag className="w-4 h-4 text-sky-600 dark:text-sky-400" />,
            },
            {
              label: 'Total Sisa Stok',
              val: `${formatCommaInt(nonFoodKpis.totalRemQty)} pcs`,
              sub: `Nilai Sisa: ${formatWholeIDR(nonFoodKpis.totalRemVal)}`,
              icon: <Package className="w-4 h-4 text-amber-600 dark:text-amber-400" />,
            },
          ].map((c) => (
            <div
              key={c.label}
              className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 flex items-center justify-between gap-3"
            >
              <div className="min-w-0">
                <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 truncate">
                  {c.label}
                </div>
                <div className="text-sm sm:text-base font-bold font-mono-num text-[#5C4E0E] dark:text-white mt-0.5 truncate">
                  {c.val}
                </div>
                <div className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 truncate">
                  {c.sub}
                </div>
              </div>
              <div className="w-9 h-9 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 flex items-center justify-center shrink-0">
                {c.icon}
              </div>
            </div>
          ))}
        </div>
      )}

      {/* ==================== NON-FOOD: TABEL MONITORING PO & REALISASI ==================== */}
      {mode === 'non-food' && (
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex items-center gap-2">
              <ShoppingBag className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                MONITORING PO &amp; REALISASI FLUSH OUT NON-FOOD
              </h2>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
                {filteredNonFoodRows.length} Item
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="relative min-w-[180px]">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => {
                    setSearchQuery(e.target.value);
                    setPage(1);
                  }}
                  placeholder="Cari SKU, item, PO..."
                  className="w-full pl-8 pr-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100"
                />
              </div>
              <select
                value={poPeriodFilter}
                onChange={(e) => {
                  setPoPeriodFilter(e.target.value);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold"
              >
                <option value="all">Semua Periode PO</option>
                {filterDropdownOptions.poPeriods.map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
              <select
                value={supplierFilter}
                onChange={(e) => {
                  setSupplierFilter(e.target.value);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Semua Supplier</option>
                {filterDropdownOptions.suppliers.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
              <select
                value={siteFilter}
                onChange={(e) => {
                  setSiteFilter(e.target.value);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Semua Toko</option>
                {filterDropdownOptions.sites.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
              <select
                value={statusFilter}
                onChange={(e) => {
                  setStatusFilter(e.target.value as 'all' | FlushOutStatus);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Semua Status</option>
                <option value="Behind">Behind</option>
                <option value="On Track">On Track</option>
                <option value="Achieved">Habis / Achieved</option>
              </select>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                <tr>
                  <th className="py-2.5 px-3 text-center">No</th>
                  <th className="py-2.5 px-3">Periode PO</th>
                  <th className="py-2.5 px-3">Nomor PO / Batch</th>
                  <th className="py-2.5 px-3">Item Code</th>
                  <th className="py-2.5 px-3">Nama Item</th>
                  <th className="py-2.5 px-3">Toko</th>
                  <th className="py-2.5 px-3 text-right">Qty PO (pcs)</th>
                  <th className="py-2.5 px-3 text-right">Rp PO (HPP)</th>
                  <th className="py-2.5 px-3 text-right">Qty Terjual</th>
                  <th className="py-2.5 px-3 text-right">Rp Terjual (NS)</th>
                  <th className="py-2.5 px-3 text-right">% Terjual</th>
                  <th className="py-2.5 px-3 text-right">GP (Rp)</th>
                  <th className="py-2.5 px-3 text-right">GM%</th>
                  <th className="py-2.5 px-3 text-right">Sisa Stok</th>
                  <th className="py-2.5 px-3 text-right">Nilai Sisa Stok (Rp)</th>
                  <th className="py-2.5 px-3.5 text-center">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {filteredNonFoodRows
                  .slice((safePage - 1) * pageSize, safePage * pageSize)
                  .map((r, idx) => (
                    <tr
                      key={r.id}
                      className={
                        r.status === 'Behind'
                          ? 'bg-rose-50/35 dark:bg-rose-950/15 hover:bg-rose-50/70'
                          : 'hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40'
                      }
                    >
                      <td className="py-2 px-3 text-center font-mono-num">
                        {(safePage - 1) * pageSize + idx + 1}
                      </td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">{r.poPeriod}</td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">{r.poNumber || '-'}</td>
                      <td className="py-2 px-3 font-mono-num text-[#7A6A22] dark:text-amber-300">
                        {r.itemCode}
                      </td>
                      <td className="py-2 px-3 font-semibold text-[#5C4E0E] dark:text-white min-w-[190px]">
                        {r.itemName}
                      </td>
                      <td className="py-2 px-3 font-bold">{r.site}</td>
                      <td className="py-2 px-3 text-right font-mono-num">{formatCommaInt(r.qtyPo)}</td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {formatWholeIDR(r.rpPo)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        {formatCommaInt(r.qtySold)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {formatWholeIDR(r.rpSoldNs)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        {formatPct(r.pctHabis)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                        {formatWholeIDR(r.gp)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-semibold">
                        {formatPct(r.gmPct)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num">{formatCommaInt(r.remainingStock)}</td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {formatWholeIDR(r.remainingValue)}
                      </td>
                      <td className="py-2 px-3.5 text-center whitespace-nowrap">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${getStatusBadgeClass(r.status)}`}
                        >
                          {r.remainingStock <= 0 ? 'Habis' : r.status}
                        </span>
                      </td>
                    </tr>
                  ))}
              </tbody>
              <tfoot>
                <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                  <td colSpan={6} className="py-2.5 px-3.5">
                    TOTAL
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(nonFoodKpis.totalQtyPo)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(nonFoodKpis.totalRpPo)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(nonFoodKpis.totalQtySold)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(nonFoodKpis.totalRpSoldNs)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatPct(nonFoodKpis.sellThroughPct)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(nonFoodKpis.totalGp)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatPct(nonFoodKpis.gmPct)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(nonFoodKpis.totalRemQty)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(nonFoodKpis.totalRemVal)}
                  </td>
                  <td className="py-2.5 px-3.5 text-center">-</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

      {/* ==================== PARAMETER PERIODE (SHARED FOOD & NON-FOOD) ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-3.5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602]">
              <Calendar className="w-3.5 h-3.5" />
              <span>Parameter Periode</span>
            </div>
            <select
              value={periodMonth}
              onChange={(e) => setPeriodMonth(e.target.value)}
              className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
            >
              {MONTH_OPTIONS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
            <select
              value={periodYear}
              onChange={(e) => setPeriodYear(e.target.value)}
              className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold"
            >
              {yearOptions.map((y) => (
                <option key={y} value={y}>
                  {y}
                </option>
              ))}
            </select>
            <input
              type="date"
              value={checkDateISO}
              onChange={(e) => setCheckDateISO(e.target.value)}
              className="px-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold"
            />
          </div>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2.5">
          {[
            { label: 'Tanggal Cek', val: formatDateID(checkDateISO), highlight: false },
            { label: 'Hari ke-', val: `${periodMeta.dayOfPeriod}`, highlight: false },
            { label: 'Jumlah hari periode', val: `${periodMeta.totalDays} hari`, highlight: false },
            { label: 'Sisa hari', val: `${periodMeta.remainingDays} hari`, highlight: false },
            {
              label: 'Target % habis s/d hari ini',
              val: `${periodMeta.dayOfPeriod} / ${periodMeta.totalDays} = ${formatPct(periodMeta.targetPct)}`,
              highlight: true,
            },
          ].map((p) => (
            <div
              key={p.label}
              className={`rounded-xl border px-3 py-2 ${
                p.highlight
                  ? 'border-[#DDD5B8] bg-[#FDF9EC] dark:border-[#F9A602]/40 dark:bg-amber-950/25'
                  : 'border-[#E8E2CC] bg-[#FDF9EC]/60 dark:border-slate-800 dark:bg-slate-900/70'
              }`}
            >
              <div className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                {p.label}
              </div>
              <div
                className={`text-sm font-bold font-mono-num mt-0.5 ${
                  p.highlight ? 'text-[#5C4E0E] dark:text-[#F9A602]' : 'text-[#5C4E0E] dark:text-white'
                }`}
              >
                {p.val}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* ==================== RINGKASAN PER TOKO (FOOD & NON-FOOD) ==================== */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Store className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              RINGKASAN PER TOKO ({mode === 'food' ? 'FOOD' : 'NON-FOOD'})
            </h2>
            <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
              {storeSummary.rows.length} Toko
            </span>
          </div>
          {siteFilter !== 'all' && (
            <button
              type="button"
              onClick={() => setSiteFilter('all')}
              className="text-xs font-bold text-[#5C4E0E] dark:text-[#F9A602] hover:underline"
            >
              Reset Filter Toko ({siteFilter})
            </button>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead>
              <tr className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#E8E2CC] dark:border-slate-700 whitespace-nowrap">
                <th className="py-2.5 px-3.5">Toko</th>
                {mode === 'non-food' && (
                  <>
                    <th className="py-2.5 px-3 text-right">Qty PO</th>
                    <th className="py-2.5 px-3 text-right">Rp PO</th>
                  </>
                )}
                <th className="py-2.5 px-3 text-right">Stok Awal (pcs)</th>
                <th className="py-2.5 px-3 text-right">Terjual (pcs)</th>
                {mode === 'non-food' && <th className="py-2.5 px-3 text-right">GP (Rp)</th>}
                <th className="py-2.5 px-3 text-right">Sisa Stok (pcs)</th>
                <th className="py-2.5 px-3 text-right">% Habis</th>
                <th className="py-2.5 px-3 text-right">Target %</th>
                <th className="py-2.5 px-3 text-right">Gap</th>
                <th className="py-2.5 px-3 text-right">Item Behind</th>
                {mode === 'food' && (
                  <th className="py-2.5 px-3 text-right">Item Near-ED (≤ 60 Hr)</th>
                )}
                <th className="py-2.5 px-3 text-right">Item Sudah Habis</th>
                <th className="py-2.5 px-3 text-right">Nilai Sisa Stok (Rp)</th>
                <th className="py-2.5 px-3 text-center">Status</th>
                <th className="py-2.5 px-3.5 text-center">Peringkat</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
              {storeSummary.rows.map((r) => (
                <tr
                  key={r.site}
                  onClick={() => {
                    setSiteFilter((prev) => (prev === r.site ? 'all' : r.site));
                    setPage(1);
                  }}
                  className={`cursor-pointer transition-colors ${
                    siteFilter === r.site
                      ? 'bg-[#DDD5B8]/50 dark:bg-indigo-950/50'
                      : 'hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40'
                  }`}
                >
                  <td className="py-2.5 px-3.5 font-bold text-[#5C4E0E] dark:text-white">{r.site}</td>
                  {mode === 'non-food' && (
                    <>
                      <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(r.qtyPo)}</td>
                      <td className="py-2.5 px-3 text-right font-mono-num whitespace-nowrap">
                        {formatWholeIDR(r.rpPo)}
                      </td>
                    </>
                  )}
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(r.initialStock)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-semibold">
                    {formatCommaInt(r.soldQty)}
                  </td>
                  {mode === 'non-food' && (
                    <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-emerald-700 dark:text-emerald-400 whitespace-nowrap">
                      {formatWholeIDR(r.gp)}
                    </td>
                  )}
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatCommaInt(r.remainingStock)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-bold">{formatPct(r.pctHabis)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-[#7A6A22] dark:text-slate-400">
                    {formatPct(r.targetPct)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-bold">
                    <span className={r.gapPct < 0 ? 'text-rose-600 dark:text-rose-400' : 'text-emerald-700 dark:text-emerald-400'}>
                      {r.gapPct >= 0 ? `+${formatPct(r.gapPct)}` : formatPct(r.gapPct)}
                    </span>
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-rose-600 dark:text-rose-400">
                    {formatCommaInt(r.behindCount)}
                  </td>
                  {mode === 'food' && (
                    <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-orange-600 dark:text-orange-400">
                      {formatCommaInt(r.nearEdCount)}
                    </td>
                  )}
                  <td className="py-2.5 px-3 text-right font-mono-num text-emerald-700 dark:text-emerald-400">
                    {formatCommaInt(r.soldOutCount)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-semibold whitespace-nowrap">
                    {formatWholeIDR(r.remainingValue)}
                  </td>
                  <td className="py-2.5 px-3 text-center">
                    <span
                      className={`inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold border ${getStatusBadgeClass(r.status)}`}
                    >
                      {r.status}
                    </span>
                  </td>
                  <td className="py-2.5 px-3.5 text-center font-mono-num font-bold">#{r.rank}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="bg-[#DDD5B8]/80 dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white border-t-2 border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                <td className="py-2.5 px-3.5">TOTAL</td>
                {mode === 'non-food' && (
                  <>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatCommaInt(storeSummary.totals.qtyPo)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {formatWholeIDR(storeSummary.totals.rpPo)}
                    </td>
                  </>
                )}
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatCommaInt(storeSummary.totals.initialStock)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatCommaInt(storeSummary.totals.soldQty)}
                </td>
                {mode === 'non-food' && (
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatWholeIDR(storeSummary.totals.gp)}
                  </td>
                )}
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatCommaInt(storeSummary.totals.remainingStock)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatPct(storeSummary.totals.pctHabis)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatPct(storeSummary.totals.targetPct)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {storeSummary.totals.gapPct >= 0
                    ? `+${formatPct(storeSummary.totals.gapPct)}`
                    : formatPct(storeSummary.totals.gapPct)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatCommaInt(storeSummary.totals.behindCount)}
                </td>
                {mode === 'food' && (
                  <td className="py-2.5 px-3 text-right font-mono-num">
                    {formatCommaInt(storeSummary.totals.nearEdCount)}
                  </td>
                )}
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatCommaInt(storeSummary.totals.soldOutCount)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {formatWholeIDR(storeSummary.totals.remainingValue)}
                </td>
                <td className="py-2.5 px-3 text-center">
                  <span
                    className={`inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold border ${getStatusBadgeClass(storeSummary.totals.status)}`}
                  >
                    {storeSummary.totals.status}
                  </span>
                </td>
                <td className="py-2.5 px-3.5 text-center">-</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>

      {/* ==================== FOOD: DETAIL ITEM FLUSH OUT FOOD ==================== */}
      {mode === 'food' && (
        <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex items-center gap-2">
              <PackageCheck className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                DETAIL ITEM FLUSH OUT FOOD
              </h2>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-[#DDD5B8]/60 text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200">
                {filteredFoodRows.length} Item
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="relative min-w-[190px]">
                <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => {
                    setSearchQuery(e.target.value);
                    setPage(1);
                  }}
                  placeholder="Cari SKU, nama item, promo..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100"
                />
              </div>

              <select
                value={expiredFilter}
                onChange={(e) => {
                  setExpiredFilter(e.target.value as ExpiredFilterKey);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Status Expired: Semua</option>
                <option value="expired">Expired (&lt; 0 Hari)</option>
                <option value="le30">Kritis ≤ 30 Hari</option>
                <option value="31to60">Warning 31–60 Hari</option>
                <option value="61to90">Perhatian 61–90 Hari</option>
                <option value="gt90">Aman &gt; 90 Hari</option>
              </select>

              <select
                value={statusFilter}
                onChange={(e) => {
                  setStatusFilter(e.target.value as 'all' | FlushOutStatus);
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-semibold"
              >
                <option value="all">Status Flush: Semua</option>
                <option value="Behind">Behind</option>
                <option value="On Track">On Track</option>
                <option value="Achieved">Achieved</option>
              </select>

              <select
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setPage(1);
                }}
                className="px-2.5 py-1.5 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 font-mono-num"
              >
                <option value={25}>25 / hal</option>
                <option value={50}>50 / hal</option>
                <option value={100}>100 / hal</option>
              </select>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold border-b border-[#C8BE9B] dark:border-slate-700 whitespace-nowrap">
                <tr>
                  <th className="py-2.5 px-3 text-center">No</th>
                  <th className="py-2.5 px-3">Toko</th>
                  <th className="py-2.5 px-3">Item Code</th>
                  <th className="py-2.5 px-3">Nama Item</th>
                  <th className="py-2.5 px-3 whitespace-nowrap">Tanggal Expired</th>
                  <th className="py-2.5 px-3 text-right">Sisa Hari ED</th>
                  <th className="py-2.5 px-3 text-center">Status ED</th>
                  <th className="py-2.5 px-3 text-right">Stok Awal</th>
                  <th className="py-2.5 px-3 text-right">Terjual</th>
                  <th className="py-2.5 px-3 text-right">Sisa Stok</th>
                  <th className="py-2.5 px-3 text-right">% Habis</th>
                  <th className="py-2.5 px-3 text-right">Target %</th>
                  <th className="py-2.5 px-3 text-right">Gap</th>
                  <th className="py-2.5 px-3 text-right">Nilai Sisa Stok (Rp)</th>
                  <th className="py-2.5 px-3">Program Promo Terkait</th>
                  <th className="py-2.5 px-3.5 text-center">Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                {filteredFoodRows
                  .slice((safePage - 1) * pageSize, safePage * pageSize)
                  .map((d, idx) => (
                    <tr
                      key={d.id}
                      className={
                        d.status === 'Behind' || d.expMeta.bucket === 'expired' || d.expMeta.bucket === 'le30'
                          ? 'bg-rose-50/35 dark:bg-rose-950/15 hover:bg-rose-50/70'
                          : 'hover:bg-[#FDF9EC]/60 dark:hover:bg-slate-800/40'
                      }
                    >
                      <td className="py-2 px-3 text-center font-mono-num">
                        {(safePage - 1) * pageSize + idx + 1}
                      </td>
                      <td className="py-2 px-3 font-bold">{d.site}</td>
                      <td className="py-2 px-3 font-mono-num text-[#7A6A22] dark:text-amber-300">
                        {d.itemCode}
                      </td>
                      <td className="py-2 px-3 font-semibold text-[#5C4E0E] dark:text-white min-w-[190px]">
                        {d.itemName}
                      </td>
                      <td className="py-2 px-3 font-mono-num whitespace-nowrap">
                        {d.expiredDateISO ? formatDateID(d.expiredDateISO) : '-'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold whitespace-nowrap">
                        {d.daysToExpired !== null ? `${d.daysToExpired} hr` : '-'}
                      </td>
                      <td className="py-2 px-3 text-center whitespace-nowrap">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${d.expMeta.cls}`}
                        >
                          {d.expMeta.label}
                        </span>
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num">{formatCommaInt(d.initialStock)}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        {formatCommaInt(d.soldQty)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num">{formatCommaInt(d.remainingStock)}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">{formatPct(d.pctHabis)}</td>
                      <td className="py-2 px-3 text-right font-mono-num text-[#7A6A22] dark:text-slate-400">
                        {formatPct(d.targetPct)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-bold">
                        <span className={d.gapPct < 0 ? 'text-rose-600 dark:text-rose-400' : 'text-emerald-700 dark:text-emerald-400'}>
                          {d.gapPct >= 0 ? `+${formatPct(d.gapPct)}` : formatPct(d.gapPct)}
                        </span>
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num whitespace-nowrap">
                        {formatWholeIDR(d.remainingValue)}
                      </td>
                      <td className="py-2 px-3 min-w-[170px] text-[#5C4E0E] dark:text-amber-300 font-semibold">
                        {d.promoName || '-'}
                      </td>
                      <td className="py-2 px-3.5 text-center whitespace-nowrap">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold border ${getStatusBadgeClass(d.status)}`}
                        >
                          {d.status}
                        </span>
                      </td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>

          <div className="px-4 py-2.5 border-t border-[#E8E2CC] dark:border-slate-800 flex items-center justify-between text-xs text-[#7A6A22] dark:text-slate-400">
            <div className="font-mono-num">
              Halaman {safePage} dari {totalPages} · {formatCommaInt(filteredFoodRows.length)} item
            </div>
            <div className="inline-flex items-center gap-1.5">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 disabled:opacity-40"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL: + TAMBAH PROGRAM PROMO ==================== */}
      {promoModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-lg shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800">
              <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Tambah Program Promo Simulasi
              </h2>
              <button
                type="button"
                onClick={() => setPromoModalOpen(false)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={(e) => void handleSaveNewPromoSim(e)} className="p-5 space-y-3 text-xs">
              <div>
                <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                  Nama Program Promo *
                </label>
                <input
                  type="text"
                  value={pmName}
                  onChange={(e) => setPmName(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                />
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Mekanisme Promo
                  </label>
                  <select
                    value={pmMechanism}
                    onChange={(e) => setPmMechanism(e.target.value as PromoMechanism)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                  >
                    {PROMO_MECHANISMS.map((m) => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-bold text-[#5C4E0E] dark:text-slate-200 mb-1">
                    Target Item / Kategori *
                  </label>
                  <input
                    type="text"
                    value={pmTarget}
                    onChange={(e) => setPmTarget(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                  />
                </div>
              </div>
              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block font-bold mb-1">HPP (Rp)</label>
                  <input
                    type="number"
                    value={pmHpp}
                    onChange={(e) => setPmHpp(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Harga Normal (Rp)</label>
                  <input
                    type="number"
                    value={pmNormalPrice}
                    onChange={(e) => setPmNormalPrice(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Diskon / Nilai</label>
                  <input
                    type="number"
                    value={pmDiscVal}
                    onChange={(e) => setPmDiscVal(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
              </div>
              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block font-bold mb-1">Est. Naik Qty (%)</label>
                  <input
                    type="number"
                    value={pmLiftPct}
                    onChange={(e) => setPmLiftPct(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Stok Dasar</label>
                  <input
                    type="number"
                    value={pmBaseStock}
                    onChange={(e) => setPmBaseStock(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Terjual Dasar</label>
                  <input
                    type="number"
                    value={pmBaseSold}
                    onChange={(e) => setPmBaseSold(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
              </div>
              <div>
                <label className="block font-bold mb-1">Periode Promo</label>
                <input
                  type="text"
                  value={pmPeriod}
                  onChange={(e) => setPmPeriod(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setPromoModalOpen(false)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#5C4E0E] dark:bg-[#F9A602] text-white dark:text-slate-950 font-bold"
                >
                  Simpan Program
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== MODAL: + INPUT ITEM MANUAL ==================== */}
      {itemModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-700 w-full max-w-lg shadow-2xl">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800">
              <h2 className="font-display font-bold text-base text-[#5C4E0E] dark:text-white">
                Input Item Flush Out ({mode === 'food' ? 'Food' : 'Non-Food'})
              </h2>
              <button
                type="button"
                onClick={() => setItemModalOpen(false)}
                className="p-1.5 rounded-lg hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-slate-500"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={(e) => void handleSaveManualItem(e)} className="p-5 space-y-3 text-xs">
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold mb-1">Toko / Outlet *</label>
                  <input
                    type="text"
                    value={imSite}
                    onChange={(e) => setImSite(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Item Code / SKU *</label>
                  <input
                    type="text"
                    value={imCode}
                    onChange={(e) => setImCode(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                  />
                </div>
              </div>
              <div>
                <label className="block font-bold mb-1">Nama Item *</label>
                <input
                  type="text"
                  value={imName}
                  onChange={(e) => setImName(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                />
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                <div>
                  <label className="block font-bold mb-1">
                    {mode === 'food' ? 'Stok Awal' : 'Qty PO'}
                  </label>
                  <input
                    type="number"
                    value={imStock}
                    onChange={(e) => setImStock(e.target.value)}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Terjual</label>
                  <input
                    type="number"
                    value={imSold}
                    onChange={(e) => setImSold(e.target.value)}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">HPP (Rp)</label>
                  <input
                    type="number"
                    value={imHpp}
                    onChange={(e) => setImHpp(e.target.value)}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
                <div>
                  <label className="block font-bold mb-1">Harga Jual</label>
                  <input
                    type="number"
                    value={imSellPrice}
                    onChange={(e) => setImSellPrice(e.target.value)}
                    className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                  />
                </div>
              </div>
              {mode === 'food' ? (
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block font-bold mb-1">Tanggal Expired (ED) *</label>
                    <input
                      type="date"
                      value={imExpiredISO}
                      onChange={(e) => setImExpiredISO(e.target.value)}
                      className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                    />
                  </div>
                  <div>
                    <label className="block font-bold mb-1">Batch / Lot</label>
                    <input
                      type="text"
                      value={imBatch}
                      onChange={(e) => setImBatch(e.target.value)}
                      className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                    />
                  </div>
                </div>
              ) : (
                <div className="grid grid-cols-3 gap-2.5">
                  <div>
                    <label className="block font-bold mb-1">Periode PO</label>
                    <input
                      type="text"
                      value={imPoPeriod}
                      onChange={(e) => setImPoPeriod(e.target.value)}
                      placeholder="2026-12"
                      className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 font-mono-num"
                    />
                  </div>
                  <div>
                    <label className="block font-bold mb-1">Nomor PO</label>
                    <input
                      type="text"
                      value={imPoNo}
                      onChange={(e) => setImPoNo(e.target.value)}
                      className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                    />
                  </div>
                  <div>
                    <label className="block font-bold mb-1">Supplier</label>
                    <input
                      type="text"
                      value={imSupplier}
                      onChange={(e) => setImSupplier(e.target.value)}
                      className="w-full px-2.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                    />
                  </div>
                </div>
              )}
              <div>
                <label className="block font-bold mb-1">Catatan</label>
                <input
                  type="text"
                  value={imNotes}
                  onChange={(e) => setImNotes(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900"
                />
              </div>
              <div className="flex justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
                <button
                  type="button"
                  onClick={() => setItemModalOpen(false)}
                  className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 font-semibold"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#5C4E0E] dark:bg-[#F9A602] text-white dark:text-slate-950 font-bold"
                >
                  Simpan Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
