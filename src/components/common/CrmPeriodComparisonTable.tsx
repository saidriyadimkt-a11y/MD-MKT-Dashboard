import React from 'react';
import { TrendingDown, TrendingUp } from 'lucide-react';
import {
  CrmComparisonPeriods,
  calcCrmGrowthPct,
  formatCrmGrowthPct,
} from '../../utils/crmComparisonHelper';
import { TableRefreshButton } from './TableRefreshButton';

export type CrmMetricFormat = 'int' | 'idr' | 'pct' | 'dec1' | 'sec';

export interface CrmComparisonMetricRow {
  id: string;
  label: string;
  subLabel?: string;
  format: CrmMetricFormat;
  ly: number;
  m2: number;
  m1: number;
  curr: number;
  /** True when higher value is undesirable (e.g., CPC / Cost) */
  inverseColor?: boolean;
  /** Emphasize row (e.g., Total Views, Net Sales) */
  highlight?: boolean;
}

export function formatCrmMetricValue(val: number, fmt: CrmMetricFormat): string {
  const n = Number(val) || 0;
  switch (fmt) {
    case 'idr':
      return `Rp ${Math.round(n).toLocaleString('id-ID')}`;
    case 'pct':
      return `${n.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}%`;
    case 'dec1':
      return n.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
    case 'sec':
      return `${n.toLocaleString('id-ID', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} dtk`;
    case 'int':
    default:
      return Math.round(n).toLocaleString('id-ID');
  }
}

export const CrmGrowthCell: React.FC<{
  value: number | null;
  inverseColor?: boolean;
  compact?: boolean;
}> = ({ value, inverseColor = false, compact = false }) => {
  if (value === null || !Number.isFinite(value)) {
    return <span className="text-slate-400 dark:text-slate-500 font-mono-num">-</span>;
  }
  const isPositive = value > 0.05;
  const isNegative = value < -0.05;
  const good = inverseColor ? isNegative : isPositive;
  const bad = inverseColor ? isPositive : isNegative;

  const colorClass = good
    ? 'text-emerald-700 dark:text-emerald-400'
    : bad
      ? 'text-rose-600 dark:text-rose-400'
      : 'text-slate-600 dark:text-slate-300';

  return (
    <span
      className={`inline-flex items-center justify-end gap-0.5 font-mono-num tabular-nums font-bold whitespace-nowrap ${
        compact ? 'text-[10.5px]' : 'text-xs'
      } ${colorClass}`}
    >
      {isPositive && <TrendingUp className="w-3 h-3 shrink-0" />}
      {isNegative && <TrendingDown className="w-3 h-3 shrink-0" />}
      <span>{formatCrmGrowthPct(value, 1)}</span>
    </span>
  );
};

export const CrmKpiDeltaStrip: React.FC<{
  curr: number;
  m1: number;
  ly: number;
  m1Label: string;
  lyLabel: string;
  inverseColor?: boolean;
}> = ({ curr, m1, ly, m1Label, lyLabel, inverseColor = false }) => {
  const mom = calcCrmGrowthPct(curr, m1);
  const yoy = calcCrmGrowthPct(curr, ly);

  const badgeClass = (v: number | null) => {
    if (v === null || !Number.isFinite(v)) {
      return 'bg-slate-100/80 dark:bg-slate-800/80 text-slate-500 dark:text-slate-400';
    }
    const isPos = v > 0.05;
    const isNeg = v < -0.05;
    const good = inverseColor ? isNeg : isPos;
    const bad = inverseColor ? isPos : isNeg;
    if (good) return 'bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300';
    if (bad) return 'bg-rose-50 dark:bg-rose-950/60 text-rose-700 dark:text-rose-300';
    return 'bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300';
  };

  return (
    <div className="flex flex-wrap items-center gap-1 pt-1 border-t border-[#F0E9D6] dark:border-slate-800/80">
      <span
        className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md text-[10px] font-mono-num font-semibold ${badgeClass(mom)}`}
        title={`Pertumbuhan vs ${m1Label}`}
      >
        <span className="font-sans opacity-80">MoM:</span>
        <span>{formatCrmGrowthPct(mom, 1)}</span>
      </span>
      <span
        className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md text-[10px] font-mono-num font-semibold ${badgeClass(yoy)}`}
        title={`Pertumbuhan vs ${lyLabel}`}
      >
        <span className="font-sans opacity-80">LY:</span>
        <span>{formatCrmGrowthPct(yoy, 1)}</span>
      </span>
    </div>
  );
};

interface CrmPeriodComparisonTableProps {
  title: string;
  subtitle?: string;
  periods: CrmComparisonPeriods;
  rows: CrmComparisonMetricRow[];
  onRefresh?: () => void | Promise<void>;
}

export const CrmPeriodComparisonTable: React.FC<CrmPeriodComparisonTableProps> = ({
  title,
  subtitle,
  periods,
  rows,
  onRefresh,
}) => {
  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
      <div className="px-5 py-3.5 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/70 dark:bg-slate-900 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
            {title}
          </h2>
          <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
            {subtitle ||
              `Perbandingan tren 3 bulan (${periods.m2Label} → ${periods.m1Label} → ${periods.currLabel}) & Tahun Lalu (${periods.lyLabel})`}
          </p>
        </div>
        <TableRefreshButton size="xs" onRefresh={onRefresh} />
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-xs border-collapse">
          <thead className="bg-[#DDD5B8]/60 dark:bg-slate-800/90 border-b border-[#E8E2CC] dark:border-slate-700">
            <tr>
              <th className="sticky left-0 z-10 bg-[#EDE6CC] dark:bg-slate-800 px-3.5 py-2.5 text-left text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200 border-r border-[#DED5B8] dark:border-slate-700 whitespace-nowrap min-w-[190px]">
                Metrik
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 border-r border-[#DED5B8]/70 dark:border-slate-700/70 whitespace-nowrap">
                {periods.lyLabel}
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                {periods.m2Label}
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                {periods.m1Label}
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/80 dark:bg-[#F9A602]/10 border-x border-[#DED5B8] dark:border-slate-700 whitespace-nowrap">
                {periods.currLabel}
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                Grt MoM
              </th>
              <th className="px-3 py-2.5 text-right text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300 whitespace-nowrap">
                Grt LY
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-[#F0E9D6] dark:divide-slate-800/80">
            {rows.map((r) => {
              const grtMom = calcCrmGrowthPct(r.curr, r.m1);
              const grtLy = calcCrmGrowthPct(r.curr, r.ly);
              return (
                <tr
                  key={r.id}
                  className={
                    r.highlight
                      ? 'bg-[#FAF5E4]/55 dark:bg-slate-800/45 font-semibold'
                      : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/40 transition-colors'
                  }
                >
                  <td className="sticky left-0 z-10 bg-inherit px-3.5 py-2.5 border-r border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                    <div className="font-semibold text-slate-900 dark:text-white">{r.label}</div>
                    {r.subLabel && (
                      <div className="text-[10.5px] font-normal text-slate-500 dark:text-slate-400">
                        {r.subLabel}
                      </div>
                    )}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 border-r border-[#F0E9D6] dark:border-slate-800/80 whitespace-nowrap">
                    {formatCrmMetricValue(r.ly, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 whitespace-nowrap">
                    {formatCrmMetricValue(r.m2, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-700 dark:text-slate-300 whitespace-nowrap">
                    {formatCrmMetricValue(r.m1, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/50 dark:bg-[#F9A602]/5 border-x border-[#EFE9D4] dark:border-slate-800 whitespace-nowrap">
                    {formatCrmMetricValue(r.curr, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right whitespace-nowrap">
                    <CrmGrowthCell value={grtMom} inverseColor={r.inverseColor} />
                  </td>
                  <td className="px-3 py-2.5 text-right whitespace-nowrap">
                    <CrmGrowthCell value={grtLy} inverseColor={r.inverseColor} />
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
};
