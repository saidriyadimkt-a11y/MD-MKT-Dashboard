import React, { useState } from 'react';
import { RotateCcw } from 'lucide-react';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { calcCrmGrowthPct } from '../../utils/crmComparisonHelper';
import { CrmGrowthCell } from '../common/CrmPeriodComparisonTable';
import {
  MemberExecutiveTablesResult,
  MemberReportOverrides,
} from '../../utils/memberAnalytics';

export type MemberExecutiveSlideSection =
  | 'all'
  | 'cont-mbr'
  | 'new-mbr-ot'
  | 'new-mbr-voucher'
  | 'freq-repeat'
  | 'freq-mom';

interface ReportMemberExecutiveTablesProps {
  data: MemberExecutiveTablesResult;
  overrides: MemberReportOverrides;
  onUpdateStdTarget: (site: string, value: number) => void;
  onUpdateDailyTarget: (site: string, value: number) => void;
  onUpdateVoucherCost: (value: number) => void;
  onResetOverrides: () => void;
  visibleSection?: MemberExecutiveSlideSection;
}

function fmtInt(n: number): string {
  return Math.round(n).toLocaleString('id-ID');
}

function fmtDec(n: number, decimals = 1): string {
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(n);
}

function fmtPct(n: number, decimals = 1): string {
  return `${fmtDec(n, decimals)}%`;
}

function fmtSignedIntPct(n: number | null, decimals = 0): string {
  if (n === null || !Number.isFinite(n)) return '-';
  return `${fmtDec(n, decimals)}%`;
}

function growthColorClass(n: number | null): string {
  if (n === null || !Number.isFinite(n)) return 'text-[#7A6A22] dark:text-slate-400';
  if (n > 0) return 'text-slate-900 dark:text-emerald-400 font-bold';
  if (n < 0) return 'text-red-600 dark:text-rose-400 font-bold';
  return 'text-slate-900 dark:text-slate-200 font-semibold';
}

function achColorClass(pct: number): string {
  if (pct >= 100) return 'text-slate-900 dark:text-emerald-400 font-bold';
  if (pct < 50) return 'text-red-600 dark:text-rose-400 font-bold';
  return 'text-slate-900 dark:text-slate-200 font-bold';
}

const TH_BASE =
  'border border-[#DED5B8] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800/95 text-[#5C4E0E] dark:text-slate-100 font-bold px-2.5 py-2 text-center align-middle whitespace-nowrap';

const TD_BASE =
  'border border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 font-mono-num tabular-nums whitespace-nowrap';

const TD_TINT =
  'bg-[#FAF5E4]/55 dark:bg-slate-800/40';

export const ReportMemberExecutiveTables: React.FC<ReportMemberExecutiveTablesProps> = ({
  data,
  overrides,
  onUpdateStdTarget,
  onUpdateDailyTarget,
  onUpdateVoucherCost,
  onResetOverrides,
  visibleSection = 'all',
}) => {
  const hasOverrides =
    Object.keys(overrides.stdTargetBySite).length > 0 ||
    Object.keys(overrides.dailyNewMemberTargetBySite).length > 0 ||
    overrides.voucherAmountActual !== 80000;

  const showContMbr = visibleSection === 'all' || visibleSection === 'cont-mbr';
  const showNewMbrOt = visibleSection === 'all' || visibleSection === 'new-mbr-ot';
  const showNewMbrVoucher = visibleSection === 'all' || visibleSection === 'new-mbr-voucher';
  const showFreqRepeat = visibleSection === 'all' || visibleSection === 'freq-repeat';
  const showFreqMom = visibleSection === 'all' || visibleSection === 'freq-mom';

  const [contViewMode, setContViewMode] = useState<'comparison' | 'detail'>('comparison');

  return (
    <div className="space-y-5">
      {/* 1. Cont. MBR Terhadap STD & NS */}
      {showContMbr && (
      <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Cont. MBR Terhadap STD &amp; NS ({data.currMonthShortLabel})
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Pembanding 3 bulan ({data.prev2MonthShortLabel} → {data.prevMonthShortLabel} → {data.currMonthShortLabel}) &amp; LY ({data.lyMonthShortLabel})
            </p>
          </div>
          <div className="flex items-center gap-2">
            <div className="inline-flex items-center rounded-xl border border-[#DED5B8] dark:border-slate-700 bg-[#FAF5E4]/60 dark:bg-slate-800 p-0.5 text-[11px]">
              <button
                type="button"
                onClick={() => setContViewMode('comparison')}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                  contViewMode === 'comparison'
                    ? 'bg-[#F9A602] text-slate-950 shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                Pembanding 3 Bln &amp; LY
              </button>
              <button
                type="button"
                onClick={() => setContViewMode('detail')}
                className={`px-2.5 py-1 rounded-lg font-semibold transition-colors ${
                  contViewMode === 'detail'
                    ? 'bg-[#F9A602] text-slate-950 shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                Breakdown Existing/New/Non
              </button>
            </div>
            <TableRefreshButton size="xs" />
          </div>
        </div>

        {contViewMode === 'comparison' ? (
          <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr>
                  <th rowSpan={2} className={`${TH_BASE} text-left min-w-[130px] sticky left-0 z-10`}>
                    TOKO
                  </th>
                  <th colSpan={6} className={TH_BASE}>
                    STD MEMBER (3 BLN &amp; LY)
                  </th>
                  <th colSpan={6} className={TH_BASE}>
                    NS MEMBER (3 BLN &amp; LY)
                  </th>
                </tr>
                <tr>
                  <th className={`${TH_BASE} text-[10px] text-amber-800 dark:text-amber-300`}>{data.lyMonthShortLabel} (LY)</th>
                  <th className={`${TH_BASE} text-[10px]`}>{data.prev2MonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px]`}>{data.prevMonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px] bg-amber-100/70 dark:bg-amber-950/50`}>{data.currMonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px]`}>Grt MoM</th>
                  <th className={`${TH_BASE} text-[10px]`}>Grt LY</th>
                  <th className={`${TH_BASE} text-[10px] text-amber-800 dark:text-amber-300`}>{data.lyMonthShortLabel} (LY)</th>
                  <th className={`${TH_BASE} text-[10px]`}>{data.prev2MonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px]`}>{data.prevMonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px] bg-amber-100/70 dark:bg-amber-950/50`}>{data.currMonthShortLabel}</th>
                  <th className={`${TH_BASE} text-[10px]`}>Grt MoM</th>
                  <th className={`${TH_BASE} text-[10px]`}>Grt LY</th>
                </tr>
              </thead>
              <tbody>
                {data.contMbrCompRows.length === 0 ? (
                  <tr>
                    <td colSpan={13} className="px-4 py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400">
                      Belum ada transaksi pada bulan {data.currMonthShortLabel} untuk outlet terpilih.
                    </td>
                  </tr>
                ) : (
                  <>
                    {data.contMbrCompRows.map((row) => (
                      <tr
                        key={row.site}
                        className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200"
                      >
                        <td className="border border-[#E8E2CC] dark:border-slate-800 px-3 py-1.5 font-bold whitespace-nowrap sticky left-0 bg-white dark:bg-slate-900 z-10">
                          {row.site}
                        </td>
                        <td className={`${TD_BASE} text-center`}>{fmtDec(row.stdMbrLy, 1)}</td>
                        <td className={`${TD_BASE} text-center`}>{fmtDec(row.stdMbrM2, 1)}</td>
                        <td className={`${TD_BASE} text-center`}>{fmtDec(row.stdMbrM1, 1)}</td>
                        <td className={`${TD_BASE} text-center font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtDec(row.stdMbrCurr, 1)}</td>
                        <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(row.stdMbrCurr, row.stdMbrM1)} /></td>
                        <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(row.stdMbrCurr, row.stdMbrLy)} /></td>
                        <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsMbrLy)}</td>
                        <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsMbrM2)}</td>
                        <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsMbrM1)}</td>
                        <td className={`${TD_BASE} text-right font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtInt(row.nsMbrCurr)}</td>
                        <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(row.nsMbrCurr, row.nsMbrM1)} /></td>
                        <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(row.nsMbrCurr, row.nsMbrLy)} /></td>
                      </tr>
                    ))}
                    <tr className="bg-[#FAF5E4]/80 dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-white">
                      <td className="border border-[#DED5B8] dark:border-slate-700 px-3 py-2 text-center sticky left-0 bg-[#FAF5E4] dark:bg-slate-800 z-10">
                        {data.contMbrCompTotalRow.site}
                      </td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(data.contMbrCompTotalRow.stdMbrLy, 1)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(data.contMbrCompTotalRow.stdMbrM2, 1)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(data.contMbrCompTotalRow.stdMbrM1, 1)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(data.contMbrCompTotalRow.stdMbrCurr, 1)}</td>
                      <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(data.contMbrCompTotalRow.stdMbrCurr, data.contMbrCompTotalRow.stdMbrM1)} /></td>
                      <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(data.contMbrCompTotalRow.stdMbrCurr, data.contMbrCompTotalRow.stdMbrLy)} /></td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrCompTotalRow.nsMbrLy)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrCompTotalRow.nsMbrM2)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrCompTotalRow.nsMbrM1)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrCompTotalRow.nsMbrCurr)}</td>
                      <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(data.contMbrCompTotalRow.nsMbrCurr, data.contMbrCompTotalRow.nsMbrM1)} /></td>
                      <td className={`${TD_BASE} text-center`}><CrmGrowthCell value={calcCrmGrowthPct(data.contMbrCompTotalRow.nsMbrCurr, data.contMbrCompTotalRow.nsMbrLy)} /></td>
                    </tr>
                  </>
                )}
              </tbody>
            </table>
          </div>
        ) : (
        <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr>
                <th rowSpan={2} className={`${TH_BASE} text-left min-w-[130px]`}>
                  TOKO
                </th>
                <th colSpan={7} className={TH_BASE}>
                  STD
                </th>
                <th colSpan={7} className={TH_BASE}>
                  NS
                </th>
              </tr>
              <tr>
                <th className={TH_BASE}>{data.currMonthShortLabel}</th>
                <th className={TH_BASE}>Existing MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>New MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>Non MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>{data.currMonthShortLabel}</th>
                <th className={TH_BASE}>Existing MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>New MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>Non MBR</th>
                <th className={TH_BASE}>Cont.%</th>
              </tr>
            </thead>
            <tbody>
              {data.contMbrRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={15}
                    className="px-4 py-8 text-center text-xs text-[#7A6A22] dark:text-slate-400"
                  >
                    Belum ada transaksi pada bulan {data.currMonthShortLabel} untuk outlet terpilih.
                  </td>
                </tr>
              ) : (
                <>
                  {data.contMbrRows.map((row) => (
                    <tr
                      key={row.site}
                      className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200"
                    >
                      <td className="border border-[#E8E2CC] dark:border-slate-800 px-3 py-1.5 font-bold whitespace-nowrap">
                        {row.site}
                      </td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdTotal)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdExisting)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.stdExistingContPct)}
                      </td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdNew)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.stdNewContPct)}
                      </td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdNonMbr)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.stdNonMbrContPct)}
                      </td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsTotal)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsExisting)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.nsExistingContPct)}
                      </td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsNew)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.nsNewContPct)}
                      </td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsNonMbr)}</td>
                      <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                        {fmtPct(row.nsNonMbrContPct)}
                      </td>
                    </tr>
                  ))}
                  {/* Total Row */}
                  <tr className="bg-[#FAF5E4]/80 dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-white">
                    <td className="border border-[#DED5B8] dark:border-slate-700 px-3 py-2 text-center">
                      {data.contMbrTotalRow.site}
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(data.contMbrTotalRow.stdTotal)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(data.contMbrTotalRow.stdExisting)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.stdExistingContPct)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(data.contMbrTotalRow.stdNew)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.stdNewContPct)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(data.contMbrTotalRow.stdNonMbr)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.stdNonMbrContPct)}
                    </td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrTotalRow.nsTotal)}</td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrTotalRow.nsExisting)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.nsExistingContPct)}
                    </td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrTotalRow.nsNew)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.nsNewContPct)}
                    </td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(data.contMbrTotalRow.nsNonMbr)}</td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.contMbrTotalRow.nsNonMbrContPct)}
                    </td>
                  </tr>
                </>
              )}
            </tbody>
          </table>
        </div>
        )}
      </section>
      )}

      {/* 2. Pertumbuhan New Member / OT & Pertumbuhan New Member by Voucher */}
      {(showNewMbrOt || showNewMbrVoucher) && (
      <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-5">
        {/* 2A: Pertumbuhan New Member/ OT */}
        {showNewMbrOt && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                Pertumbuhan New Member/ OT {data.currMonthShortLabel}
              </h2>
              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                Kolom <strong>Target</strong> dan <strong>JML VOC</strong> dapat diedit langsung di dalam sel tabel
              </p>
            </div>
            <div className="flex items-center gap-2">
              {hasOverrides && (
                <button
                  type="button"
                  onClick={onResetOverrides}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors"
                >
                  <RotateCcw className="w-3 h-3" />
                  Reset Target Default
                </button>
              )}
              <TableRefreshButton size="xs" />
            </div>
          </div>

          <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr>
                  <th rowSpan={3} className={`${TH_BASE} text-left min-w-[130px] sticky left-0 z-10`}>
                    TOKO
                  </th>
                  <th colSpan={14} className={TH_BASE}>
                    New Registered Member Vs. STD (3 Bln &amp; LY)
                  </th>
                  <th colSpan={3} className={TH_BASE}>
                    Vs. Target Harian
                  </th>
                </tr>
                <tr>
                  <th colSpan={8} className={TH_BASE}>
                    STD Growth
                  </th>
                  <th colSpan={6} className={TH_BASE}>
                    New Member Growth
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    Target
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    {data.currMonthShortLabel}
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    Ach %
                  </th>
                </tr>
                <tr>
                  <th className={TH_BASE}>Target</th>
                  <th className={`${TH_BASE} text-amber-800 dark:text-amber-300`}>{data.lyMonthShortLabel} (LY)</th>
                  <th className={TH_BASE}>{data.prev2MonthShortLabel}</th>
                  <th className={TH_BASE}>{data.prevMonthShortLabel}</th>
                  <th className={`${TH_BASE} bg-amber-100/70 dark:bg-amber-950/50`}>{data.currMonthShortLabel}</th>
                  <th className={TH_BASE}>Grt MoM</th>
                  <th className={TH_BASE}>Grt LY</th>
                  <th className={TH_BASE}>Ach.%</th>
                  <th className={`${TH_BASE} text-amber-800 dark:text-amber-300`}>{data.lyMonthShortLabel} (LY)</th>
                  <th className={TH_BASE}>{data.prev2MonthShortLabel}</th>
                  <th className={TH_BASE}>{data.prevMonthShortLabel}</th>
                  <th className={`${TH_BASE} bg-amber-100/70 dark:bg-amber-950/50`}>{data.currMonthShortLabel}</th>
                  <th className={TH_BASE}>Grt MoM</th>
                  <th className={TH_BASE}>Grt LY</th>
                </tr>
              </thead>
              <tbody>
                {data.growthOutletRows.map((row) => (
                  <tr
                    key={row.site}
                    className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200"
                  >
                    <td className="border border-[#E8E2CC] dark:border-slate-800 px-3 py-1.5 font-bold whitespace-nowrap sticky left-0 bg-white dark:bg-slate-900 z-10">
                      {row.site}
                    </td>
                    {/* Inline Editable Target STD */}
                    <td className={`${TD_BASE} text-center bg-[#FDF9EC]/70 dark:bg-slate-800/30`}>
                      <input
                        type="number"
                        min={1}
                        aria-label={`Target STD ${row.site}`}
                        value={Math.round(row.stdTarget)}
                        onChange={(e) => {
                          const val = Math.max(1, Number(e.target.value) || 1);
                          onUpdateStdTarget(row.site, val);
                        }}
                        className="w-14 text-center font-mono-num font-semibold bg-transparent border-b border-dashed border-[#B7A97A] dark:border-slate-600 focus:border-[#5C4E0E] dark:focus:border-indigo-400 outline-none py-0.5"
                      />
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdLy)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdM2)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.stdPrev)}</td>
                    <td className={`${TD_BASE} text-center font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtInt(row.stdCurr)}</td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.stdGrowthPct)}`}>
                      {fmtSignedIntPct(row.stdGrowthPct, 0)}
                    </td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.stdLyGrowthPct)}`}>
                      {fmtSignedIntPct(row.stdLyGrowthPct, 0)}
                    </td>
                    <td className={`${TD_BASE} text-center font-bold`}>{fmtPct(row.stdAchPct, 0)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.newMbrLy)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.newMbrM2)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.newMbrPrev)}</td>
                    <td className={`${TD_BASE} text-center font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtInt(row.newMbrCurr)}</td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.newMbrGrowthPct)}`}>
                      {fmtSignedIntPct(row.newMbrGrowthPct, 0)}
                    </td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.newMbrLyGrowthPct)}`}>
                      {fmtSignedIntPct(row.newMbrLyGrowthPct, 0)}
                    </td>
                    {/* Inline Editable Target Harian */}
                    <td className={`${TD_BASE} text-center bg-[#FDF9EC]/70 dark:bg-slate-800/30`}>
                      <input
                        type="number"
                        min={1}
                        aria-label={`Target Harian New Member ${row.site}`}
                        value={Math.round(row.dailyTarget)}
                        onChange={(e) => {
                          const val = Math.max(1, Number(e.target.value) || 1);
                          onUpdateDailyTarget(row.site, val);
                        }}
                        className="w-12 text-center font-mono-num font-semibold bg-transparent border-b border-dashed border-[#B7A97A] dark:border-slate-600 focus:border-[#5C4E0E] dark:focus:border-indigo-400 outline-none py-0.5"
                      />
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.dailyActual)}</td>
                    <td className={`${TD_BASE} text-center ${achColorClass(row.dailyAchPct)}`}>
                      {fmtPct(row.dailyAchPct, 0)}
                    </td>
                  </tr>
                ))}
                {/* Rata-Rata Row */}
                <tr className="bg-[#FAF5E4]/80 dark:bg-slate-800/80 font-bold text-[#5C4E0E] dark:text-white">
                  <td className="border border-[#DED5B8] dark:border-slate-700 px-3 py-2 text-center sticky left-0 bg-[#FAF5E4] dark:bg-slate-800 z-10">
                    {data.growthOutletAvgRow.site}
                  </td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.stdTarget)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.stdLy)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.stdM2)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.stdPrev)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.stdCurr)}</td>
                  <td className={`${TD_BASE} text-center ${growthColorClass(data.growthOutletAvgRow.stdGrowthPct)}`}>
                    {fmtSignedIntPct(data.growthOutletAvgRow.stdGrowthPct, 0)}
                  </td>
                  <td className={`${TD_BASE} text-center ${growthColorClass(data.growthOutletAvgRow.stdLyGrowthPct)}`}>
                    {fmtSignedIntPct(data.growthOutletAvgRow.stdLyGrowthPct, 0)}
                  </td>
                  <td className={`${TD_BASE} text-center`}>
                    {fmtPct(data.growthOutletAvgRow.stdAchPct, 0)}
                  </td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.newMbrLy)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.newMbrM2)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.newMbrPrev)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.newMbrCurr)}</td>
                  <td className={`${TD_BASE} text-center ${growthColorClass(data.growthOutletAvgRow.newMbrGrowthPct)}`}>
                    {fmtSignedIntPct(data.growthOutletAvgRow.newMbrGrowthPct, 0)}
                  </td>
                  <td className={`${TD_BASE} text-center ${growthColorClass(data.growthOutletAvgRow.newMbrLyGrowthPct)}`}>
                    {fmtSignedIntPct(data.growthOutletAvgRow.newMbrLyGrowthPct, 0)}
                  </td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.dailyTarget)}</td>
                  <td className={`${TD_BASE} text-center`}>{fmtInt(data.growthOutletAvgRow.dailyActual)}</td>
                  <td className={`${TD_BASE} text-center`}>
                    {fmtPct(data.growthOutletAvgRow.dailyAchPct, 0)}
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
        )}

        {/* 2B: Pertumbuhan New Member by Voucher */}
        {showNewMbrVoucher && (
        <div className="space-y-2.5">
          <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
            Pertumbuhan New Member by Voucher
          </h3>

          <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr>
                  <th rowSpan={2} className={`${TH_BASE} w-20`}>
                    &nbsp;
                  </th>
                  <th rowSpan={2} className={`${TH_BASE} min-w-[115px]`}>
                    PERIODE
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    TOTAL NEW MBR
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    STD
                  </th>
                  <th colSpan={3} className={TH_BASE}>
                    MBR 1ST TRSC
                  </th>
                  <th colSpan={3} className={TH_BASE}>
                    MBR 2ND TRSC
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    APC ALL
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    NS NEW MBR
                  </th>
                  <th rowSpan={2} className={TH_BASE}>
                    SPD
                  </th>
                </tr>
                <tr>
                  <th className={TH_BASE}>JML</th>
                  <th className={TH_BASE}>APC</th>
                  <th className={TH_BASE}>Cont.%</th>
                  <th className={TH_BASE}>JML</th>
                  <th className={TH_BASE}>APC</th>
                  <th className={TH_BASE}>Cont.%</th>
                </tr>
              </thead>
              <tbody>
                {data.voucherRows.map((row, idx) => {
                  const isLy = row.rowKind === 'ly';
                  const isAvg = row.rowKind === 'quarter-avg';
                  const isActual = row.rowKind === 'actual';
                  const rowHighlightClass = isLy
                    ? 'bg-amber-50/70 dark:bg-amber-950/35 text-[#5C4E0E] dark:text-amber-200 font-semibold'
                    : isAvg
                      ? 'bg-[#FEF08A] dark:bg-amber-900/55 text-[#3F3507] dark:text-amber-100 font-bold'
                      : isActual
                        ? 'bg-[#DBEAFE] dark:bg-sky-950/70 text-[#1E3A5F] dark:text-sky-100 font-bold'
                        : 'text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50';

                  return (
                    <tr key={`${row.rowKind}-${row.ym}`} className={rowHighlightClass}>
                      {isLy && (
                        <td className="border border-[#DED5B8] dark:border-slate-700 bg-amber-100/70 dark:bg-amber-950/55 text-center font-bold text-amber-800 dark:text-amber-300">
                          LY
                        </td>
                      )}
                      {idx === 1 && (
                        <td
                          rowSpan={4}
                          className="border border-[#DED5B8] dark:border-slate-700 bg-white dark:bg-slate-900 text-center font-bold text-[#5C4E0E] dark:text-slate-100 align-middle"
                        >
                          {data.voucherQuarterLabel}
                        </td>
                      )}
                      {isActual && (
                        <td className="border border-[#DED5B8] dark:border-slate-700 bg-[#DBEAFE] dark:bg-sky-950/70 text-center font-bold">
                          ACTUAL
                        </td>
                      )}
                      <td className={`${TD_BASE} text-center`}>{row.label}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.totalNewMbr)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(row.stdNewMbr, 1)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.firstTrscCount)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.firstTrscApc)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtPct(row.firstTrscContPct, isAvg || isActual ? 2 : 0)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.secondTrscCount)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.secondTrscApc)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtPct(row.secondTrscContPct, isAvg || isActual ? 2 : 0)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.apcAll)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.nsNewMbr)}</td>
                      <td className={`${TD_BASE} text-right`}>{fmtInt(row.spdNewMbr)}</td>
                    </tr>
                  );
                })}

                {/* JML VOC & NS Summary Footer Rows */}
                <tr className="text-[#5C4E0E] dark:text-slate-200">
                  <td colSpan={10} className="border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900" />
                  <td className="border border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 font-bold bg-[#FDE6D2] dark:bg-amber-950/60 text-[#5C4E0E] dark:text-amber-200 whitespace-nowrap">
                    JML VOC
                  </td>
                  <td className={`${TD_BASE} text-right font-bold bg-[#FDF9EC] dark:bg-slate-800/40`}>
                    <input
                      type="number"
                      min={0}
                      step={1000}
                      aria-label="Jumlah Voucher"
                      value={data.voucherCostActual}
                      onChange={(e) => onUpdateVoucherCost(Math.max(0, Number(e.target.value) || 0))}
                      className="w-24 text-right font-mono-num font-bold bg-transparent border-b border-dashed border-[#B7A97A] dark:border-slate-600 focus:border-[#5C4E0E] dark:focus:border-indigo-400 outline-none py-0.5"
                    />
                  </td>
                  <td className={`${TD_BASE} text-center text-[#7A6A22] dark:text-slate-300`}>
                    Growth SPD {fmtSignedIntPct(data.voucherGrowthSpdPct, 1)}
                  </td>
                </tr>
                <tr className="text-[#5C4E0E] dark:text-slate-200">
                  <td colSpan={10} className="border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900" />
                  <td className="border border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 font-bold bg-[#DCFCE7] dark:bg-emerald-950/60 text-[#14532D] dark:text-emerald-200 whitespace-nowrap">
                    NS
                  </td>
                  <td className={`${TD_BASE} text-right font-bold`}>
                    {fmtInt(data.voucherNsActual)}
                  </td>
                  <td className={`${TD_BASE} text-center font-semibold text-[#7A6A22] dark:text-slate-300`}>
                    CR {fmtPct(data.voucherCrPct, 2)}
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
        )}
      </section>
      )}

      {/* 3. Frekuensi Belanja / Bulan (3-Month Cohort + Monthly Repeat Trend + Insight Box) */}
      {showFreqRepeat && (
      <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-4">
        <div className="flex items-center justify-between gap-2">
          <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
            Frekuensi Belanja / Bulan — Existing vs. New Member &amp; Repeat Rate
          </h2>
          <TableRefreshButton size="xs" />
        </div>

        {/* 3A: 3-Month + LY Cohort Matrix */}
        <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr>
                <th rowSpan={2} className={`${TH_BASE} text-left min-w-[120px] sticky left-0 z-10`}>
                  Frekuensi Belanja/ Bulan
                </th>
                <th colSpan={data.cohortMonthLabels.length * 5} className={TH_BASE}>
                  JUMLAH MEMBER (3 BULAN &amp; LY)
                </th>
              </tr>
              <tr>
                {data.cohortMonthLabels.map((mLabel, mIdx) => (
                  <React.Fragment key={mLabel}>
                    <th className={`${TH_BASE} ${mIdx === 0 ? 'text-amber-800 dark:text-amber-300' : mIdx === data.cohortMonthLabels.length - 1 ? 'bg-amber-100/70 dark:bg-amber-950/50' : ''}`}>
                      {mLabel}
                    </th>
                    <th className={TH_BASE}>Existing MBR</th>
                    <th className={TH_BASE}>Cont.%</th>
                    <th className={TH_BASE}>New MBR</th>
                    <th className={TH_BASE}>Cont.%</th>
                  </React.Fragment>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.frequencyCohortRows.map((row) => {
                const isTotal = row.bucket === 'GRAND_TOTAL';
                return (
                  <tr
                    key={row.bucket}
                    className={
                      isTotal
                        ? 'bg-[#FAF5E4]/85 dark:bg-slate-800/85 font-bold text-[#5C4E0E] dark:text-white'
                        : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200'
                    }
                  >
                    <td className="border border-[#E8E2CC] dark:border-slate-800 px-3 py-1.5 font-bold whitespace-nowrap">
                      {row.label}
                    </td>
                    {row.months.map((mCell, mIdx) => (
                      <React.Fragment key={`${row.bucket}-${mIdx}`}>
                        <td className={`${TD_BASE} text-center font-semibold`}>
                          {fmtInt(mCell.total)}
                        </td>
                        <td className={`${TD_BASE} text-center`}>{fmtInt(mCell.existing)}</td>
                        <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                          {fmtPct(mCell.existingContPct, isTotal ? 1 : 2)}
                        </td>
                        <td className={`${TD_BASE} text-center`}>{fmtInt(mCell.newMbr)}</td>
                        <td className={`${TD_BASE} ${TD_TINT} text-center`}>
                          {fmtPct(mCell.newMbrContPct, isTotal ? 1 : 2)}
                        </td>
                      </React.Fragment>
                    ))}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {/* 3B: Monthly Repeat Trend (Full Width) + 3C: Keterangan / Analisa Below Table */}
        <div className="space-y-3.5">
          <div className="space-y-1.5">
            <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr>
                    <th className={`${TH_BASE} text-left`}>Frekuensi Belanja/ Bulan</th>
                    <th className={TH_BASE}>Total MBR Belanja</th>
                    <th className={TH_BASE}>AVG Frekuensi Belanja</th>
                    <th className={TH_BASE}>MBR Repeat (≥2x)</th>
                    <th className={TH_BASE}>Repeat Rate</th>
                    <th className={TH_BASE}>Growth vs Bulan Lalu</th>
                    <th className={`${TH_BASE} text-amber-800 dark:text-amber-300`}>Growth vs LY</th>
                  </tr>
                </thead>
                <tbody>
                  {data.monthlyRepeatRows.map((row) => (
                    <tr
                      key={row.ym}
                      className="hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200"
                    >
                      <td className="border border-[#E8E2CC] dark:border-slate-800 px-3 py-1.5 font-bold whitespace-nowrap">
                        {row.monthLabel}
                      </td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.totalMbrBelanja)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtDec(row.avgFrekuensi, 1)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtInt(row.mbrRepeat)}</td>
                      <td className={`${TD_BASE} text-center`}>{fmtPct(row.repeatRatePct, 0)}</td>
                      <td className={`${TD_BASE} text-center ${growthColorClass(row.growthVsPrevPct)}`}>
                        {fmtSignedIntPct(row.growthVsPrevPct, 0)}
                      </td>
                      <td className={`${TD_BASE} text-center ${growthColorClass(row.growthVsLyPct)}`}>
                        {fmtSignedIntPct(row.growthVsLyPct, 0)}
                      </td>
                    </tr>
                  ))}
                  <tr className="bg-[#FAF5E4]/85 dark:bg-slate-800/85 font-bold text-[#5C4E0E] dark:text-white">
                    <td className="border border-[#DED5B8] dark:border-slate-700 px-3 py-2 text-center">
                      {data.monthlyRepeatAvgRow.monthLabel}
                    </td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtInt(data.monthlyRepeatAvgRow.totalMbrBelanja)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtDec(data.monthlyRepeatAvgRow.avgFrekuensi, 1)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtInt(data.monthlyRepeatAvgRow.mbrRepeat)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>
                      {fmtPct(data.monthlyRepeatAvgRow.repeatRatePct, 0)}
                    </td>
                    <td className={`${TD_BASE} text-center`}>&nbsp;</td>
                    <td className={`${TD_BASE} text-center`}>&nbsp;</td>
                  </tr>
                </tbody>
              </table>
            </div>
            <p className="text-[11px] italic text-[#7A6A22] dark:text-slate-400">
              *Repeat Rate : Persentase MBR Repeat dibandingkan Total MBR
            </p>
          </div>

          {/* Keterangan / Insight Analisa ditempatkan di bawah tabel */}
          <div className="rounded-xl border border-[#DED5B8] dark:border-slate-700/90 bg-[#FDF9EC]/80 dark:bg-slate-800/45 p-4 space-y-2.5">
            <div className="flex items-center gap-2">
              <span className="w-1.5 h-4 rounded-full bg-[#7A6A22] dark:bg-indigo-400" />
              <h3 className="text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
                Keterangan &amp; Ringkasan Analisa
              </h3>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              {data.frequencyNarrativeBullets.map((bullet, idx) => (
                <div
                  key={idx}
                  className="flex items-start gap-2.5 rounded-lg border border-[#E8E2CC]/80 dark:border-slate-700/70 bg-white/80 dark:bg-slate-900/55 px-3.5 py-2.5 text-xs leading-relaxed text-[#5C4E0E] dark:text-slate-200"
                >
                  <span className="mt-1.5 w-1.5 h-1.5 rounded-full bg-[#7A6A22] dark:bg-indigo-400 shrink-0" />
                  <span>{bullet}</span>
                </div>
              ))}
            </div>
          </div>
        </div>
      </section>
      )}

      {/* 4. Frekuensi Belanja / Bulan (3-Month + LY Comparison & APC) */}
      {showFreqMom && (
      <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 space-y-3">
        <div className="flex items-center justify-between gap-2">
          <div>
            <h2 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Perbandingan Frekuensi Belanja &amp; APC ({data.lyMonthShortLabel} LY · {data.prev2MonthShortLabel} → {data.prevMonthShortLabel} → {data.currMonthShortLabel})
            </h2>
            <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
              Tren 3 bulan &amp; perbandingan tahun lalu (LY) untuk jumlah member aktif dan rata-rata belanja (APC)
            </p>
          </div>
          <TableRefreshButton size="xs" />
        </div>

        <div className="overflow-x-auto rounded-xl border border-[#DED5B8] dark:border-slate-700">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr>
                <th rowSpan={2} className={`${TH_BASE} text-left min-w-[140px] sticky left-0 z-10`}>
                  Frekuensi Belanja/ Bulan
                </th>
                <th colSpan={3} className={`${TH_BASE} text-amber-800 dark:text-amber-300`}>
                  {data.lyMonthShortLabel} (LY)
                </th>
                <th colSpan={3} className={TH_BASE}>
                  {data.prev2MonthShortLabel}
                </th>
                <th colSpan={3} className={TH_BASE}>
                  {data.prevMonthShortLabel}
                </th>
                <th colSpan={3} className={`${TH_BASE} bg-amber-100/70 dark:bg-amber-950/50`}>
                  {data.currMonthShortLabel}
                </th>
                <th rowSpan={2} className={TH_BASE}>
                  Grt MoM
                </th>
                <th rowSpan={2} className={`${TH_BASE} text-amber-800 dark:text-amber-300`}>
                  Grt LY
                </th>
              </tr>
              <tr>
                <th className={TH_BASE}>MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>APC</th>
                <th className={TH_BASE}>MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>APC</th>
                <th className={TH_BASE}>MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>APC</th>
                <th className={TH_BASE}>MBR</th>
                <th className={TH_BASE}>Cont.%</th>
                <th className={TH_BASE}>APC</th>
              </tr>
            </thead>
            <tbody>
              {data.frequencyMomRows.map((row) => {
                const isTotal = row.bucket === 'GRAND_TOTAL';
                return (
                  <tr
                    key={row.bucket}
                    className={
                      isTotal
                        ? 'bg-[#FAF5E4]/85 dark:bg-slate-800/85 font-bold text-[#5C4E0E] dark:text-white'
                        : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50 transition-colors text-[#5C4E0E] dark:text-slate-200'
                    }
                  >
                    <td className={`border border-[#E8E2CC] dark:border-slate-800 px-3 py-2 text-center font-bold whitespace-nowrap sticky left-0 z-10 ${isTotal ? 'bg-[#FAF5E4] dark:bg-slate-800' : 'bg-white dark:bg-slate-900'}`}>
                      {row.label}
                    </td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.lyCount)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtPct(row.lyContPct, 1)}</td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(row.lyApc)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.m2Count)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtPct(row.m2ContPct, 1)}</td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(row.m2Apc)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtInt(row.prevCount)}</td>
                    <td className={`${TD_BASE} text-center`}>{fmtPct(row.prevContPct, 1)}</td>
                    <td className={`${TD_BASE} text-right`}>{fmtInt(row.prevApc)}</td>
                    <td className={`${TD_BASE} text-center font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtInt(row.currCount)}</td>
                    <td className={`${TD_BASE} text-center bg-amber-50/40 dark:bg-amber-950/20`}>{fmtPct(row.currContPct, 1)}</td>
                    <td className={`${TD_BASE} text-right font-bold bg-amber-50/40 dark:bg-amber-950/20`}>{fmtInt(row.currApc)}</td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.growthPct)}`}>
                      {fmtSignedIntPct(row.growthPct, 0)}
                    </td>
                    <td className={`${TD_BASE} text-center ${growthColorClass(row.lyGrowthPct)}`}>
                      {fmtSignedIntPct(row.lyGrowthPct, 0)}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </section>
      )}
    </div>
  );
};
