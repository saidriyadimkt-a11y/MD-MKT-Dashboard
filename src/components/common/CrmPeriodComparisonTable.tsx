import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { RotateCcw, TrendingDown, TrendingUp } from 'lucide-react';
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
      className={`inline-flex items-center justify-end gap-0.5 font-mono-num tabular-nums font-semibold whitespace-nowrap ${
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

type CompColKey = 'metric' | 'ly' | 'm2' | 'm1' | 'curr' | 'grtMom' | 'grtLy';

interface CrmPeriodComparisonTableProps {
  title: string;
  subtitle?: string;
  periods: CrmComparisonPeriods;
  rows: CrmComparisonMetricRow[];
  onRefresh?: () => void | Promise<void>;
}

function estimateColumnPx(maxChars: number, isMetric: boolean, isGrowth: boolean): number {
  if (isMetric) {
    return Math.min(360, Math.max(180, Math.ceil(maxChars * 7.2 + 34)));
  }
  if (isGrowth) {
    return Math.min(148, Math.max(88, Math.ceil(maxChars * 7.6 + 40)));
  }
  return Math.min(180, Math.max(86, Math.ceil(maxChars * 7.8 + 30)));
}

export const CrmPeriodComparisonTable: React.FC<CrmPeriodComparisonTableProps> = ({
  title,
  subtitle,
  periods,
  rows,
  onRefresh,
}) => {
  // Auto-fit column widths computed strictly from header + cell character counts
  const autoColWidths = useMemo<Record<CompColKey, number>>(() => {
    const maxLen: Record<CompColKey, number> = {
      metric: 'Metrik'.length,
      ly: periods.lyLabel.length,
      m2: periods.m2Label.length,
      m1: periods.m1Label.length,
      curr: periods.currLabel.length,
      grtMom: 'Grt MoM'.length,
      grtLy: 'Grt LY'.length,
    };

    for (const r of rows) {
      maxLen.metric = Math.max(maxLen.metric, r.label.length, (r.subLabel || '').length * 0.85);
      maxLen.ly = Math.max(maxLen.ly, formatCrmMetricValue(r.ly, r.format).length);
      maxLen.m2 = Math.max(maxLen.m2, formatCrmMetricValue(r.m2, r.format).length);
      maxLen.m1 = Math.max(maxLen.m1, formatCrmMetricValue(r.m1, r.format).length);
      maxLen.curr = Math.max(maxLen.curr, formatCrmMetricValue(r.curr, r.format).length);
      maxLen.grtMom = Math.max(
        maxLen.grtMom,
        formatCrmGrowthPct(calcCrmGrowthPct(r.curr, r.m1), 1).length
      );
      maxLen.grtLy = Math.max(
        maxLen.grtLy,
        formatCrmGrowthPct(calcCrmGrowthPct(r.curr, r.ly), 1).length
      );
    }

    return {
      metric: estimateColumnPx(maxLen.metric, true, false),
      ly: estimateColumnPx(maxLen.ly, false, false),
      m2: estimateColumnPx(maxLen.m2, false, false),
      m1: estimateColumnPx(maxLen.m1, false, false),
      curr: estimateColumnPx(maxLen.curr, false, false),
      grtMom: estimateColumnPx(maxLen.grtMom, false, true),
      grtLy: estimateColumnPx(maxLen.grtLy, false, true),
    };
  }, [periods, rows]);

  const [manualWidths, setManualWidths] = useState<Partial<Record<CompColKey, number>>>({});
  const [resizingCol, setResizingCol] = useState<CompColKey | null>(null);
  const dragStateRef = useRef<{ col: CompColKey; startX: number; startWidth: number } | null>(null);

  const effectiveWidths: Record<CompColKey, number> = {
    metric: manualWidths.metric ?? autoColWidths.metric,
    ly: manualWidths.ly ?? autoColWidths.ly,
    m2: manualWidths.m2 ?? autoColWidths.m2,
    m1: manualWidths.m1 ?? autoColWidths.m1,
    curr: manualWidths.curr ?? autoColWidths.curr,
    grtMom: manualWidths.grtMom ?? autoColWidths.grtMom,
    grtLy: manualWidths.grtLy ?? autoColWidths.grtLy,
  };

  const hasManualResize = Object.keys(manualWidths).length > 0;

  const startResize = useCallback(
    (col: CompColKey, e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      dragStateRef.current = {
        col,
        startX: e.clientX,
        startWidth: effectiveWidths[col],
      };
      setResizingCol(col);
    },
    [effectiveWidths]
  );

  useEffect(() => {
    if (!resizingCol) return;
    const prevCursor = document.body.style.cursor;
    const prevSelect = document.body.style.userSelect;
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';

    const handleMove = (ev: MouseEvent) => {
      const drag = dragStateRef.current;
      if (!drag) return;
      const delta = ev.clientX - drag.startX;
      const nextWidth = Math.max(64, Math.min(520, Math.round(drag.startWidth + delta)));
      setManualWidths((prev) => ({ ...prev, [drag.col]: nextWidth }));
    };

    const handleUp = () => {
      dragStateRef.current = null;
      setResizingCol(null);
    };

    window.addEventListener('mousemove', handleMove);
    window.addEventListener('mouseup', handleUp);
    return () => {
      document.body.style.cursor = prevCursor;
      document.body.style.userSelect = prevSelect;
      window.removeEventListener('mousemove', handleMove);
      window.removeEventListener('mouseup', handleUp);
    };
  }, [resizingCol]);

  const resetColumnWidth = (col: CompColKey) => {
    setManualWidths((prev) => {
      const next = { ...prev };
      delete next[col];
      return next;
    });
  };

  const columns: Array<{
    key: CompColKey;
    label: string;
    align: 'left' | 'right';
    headerClass: string;
  }> = [
    {
      key: 'metric',
      label: 'Metrik',
      align: 'left',
      headerClass:
        'sticky left-0 z-10 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300',
    },
    {
      key: 'ly',
      label: periods.lyLabel,
      align: 'right',
      headerClass: 'text-[#7A6A22] dark:text-slate-400',
    },
    {
      key: 'm2',
      label: periods.m2Label,
      align: 'right',
      headerClass: 'text-[#5C4E0E] dark:text-slate-300',
    },
    {
      key: 'm1',
      label: periods.m1Label,
      align: 'right',
      headerClass: 'text-[#5C4E0E] dark:text-slate-300',
    },
    {
      key: 'curr',
      label: periods.currLabel,
      align: 'right',
      headerClass: 'text-[#3B2314] dark:text-[#F9A602] bg-[#FAF5E4]/65 dark:bg-[#F9A602]/10',
    },
    {
      key: 'grtMom',
      label: 'Grt MoM',
      align: 'right',
      headerClass: 'text-[#5C4E0E] dark:text-slate-300',
    },
    {
      key: 'grtLy',
      label: 'Grt LY',
      align: 'right',
      headerClass: 'text-[#5C4E0E] dark:text-slate-300',
    },
  ];

  const totalTableWidth =
    effectiveWidths.metric +
    effectiveWidths.ly +
    effectiveWidths.m2 +
    effectiveWidths.m1 +
    effectiveWidths.curr +
    effectiveWidths.grtMom +
    effectiveWidths.grtLy;

  return (
    <div className="bg-white dark:bg-slate-900/95 rounded-2xl border border-[#E8E2CC]/90 dark:border-slate-800 overflow-hidden shadow-2xs">
      <div className="px-5 py-3.5 border-b border-[#EFE9D4] dark:border-slate-800/90 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 className="font-display text-sm sm:text-[15px] font-bold text-[#3B2314] dark:text-white tracking-tight">
            {title}
          </h2>
          <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-0.5">
            {subtitle ||
              `Perbandingan tren (${periods.m2Label} → ${periods.m1Label} → ${periods.currLabel}) & ${periods.lyLabel} · Geser batas kolom untuk mengatur lebar`}
          </p>
        </div>
        <div className="flex items-center gap-1.5" data-pdf-exclude="true">
          {hasManualResize && (
            <button
              type="button"
              onClick={() => setManualWidths({})}
              title="Kembalikan lebar kolom otomatis"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-medium text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Auto-Fit</span>
            </button>
          )}
          <TableRefreshButton size="xs" onRefresh={onRefresh} />
        </div>
      </div>

      <div className="overflow-x-auto">
        <table
          className="text-xs border-collapse table-fixed"
          style={{ width: `${totalTableWidth}px`, minWidth: '100%' }}
        >
          <colgroup>
            {columns.map((col) => (
              <col key={col.key} style={{ width: `${effectiveWidths[col.key]}px` }} />
            ))}
          </colgroup>
          <thead>
            <tr className="border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF7EE]/70 dark:bg-slate-900">
              {columns.map((col) => (
                <th
                  key={col.key}
                  className={`relative px-3 py-2.5 text-[10.5px] font-semibold uppercase tracking-wider whitespace-nowrap overflow-hidden text-ellipsis select-none ${
                    col.align === 'left' ? 'text-left' : 'text-right'
                  } ${col.headerClass}`}
                >
                  <span className="block truncate pr-1">{col.label}</span>
                  {/* Interactive Drag-to-Resize Column Handle */}
                  <span
                    role="separator"
                    aria-orientation="vertical"
                    aria-label={`Atur lebar kolom ${col.label}`}
                    title="Geser untuk ubah lebar kolom · Klik ganda untuk auto-fit"
                    onMouseDown={(e) => startResize(col.key, e)}
                    onDoubleClick={() => resetColumnWidth(col.key)}
                    className={`absolute top-1 bottom-1 right-0 w-2 cursor-col-resize group flex items-center justify-end`}
                  >
                    <span
                      className={`w-[2px] h-4 rounded-full transition-colors ${
                        resizingCol === col.key
                          ? 'bg-[#F9A602] h-full'
                          : 'bg-slate-300/60 dark:bg-slate-700/70 group-hover:bg-[#F9A602]'
                      }`}
                    />
                  </span>
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-[#F3EDE0] dark:divide-slate-800/70">
            {rows.map((r) => {
              const grtMom = calcCrmGrowthPct(r.curr, r.m1);
              const grtLy = calcCrmGrowthPct(r.curr, r.ly);
              return (
                <tr
                  key={r.id}
                  className={
                    r.highlight
                      ? 'bg-[#FAF5E4]/45 dark:bg-slate-800/40 font-semibold'
                      : 'hover:bg-[#FDF9EC]/80 dark:hover:bg-slate-800/35 transition-colors'
                  }
                >
                  <td className="sticky left-0 z-10 bg-white dark:bg-slate-900/95 px-3 py-2.5 whitespace-nowrap overflow-hidden text-ellipsis">
                    <div
                      className="font-medium text-slate-900 dark:text-slate-100 truncate"
                      title={r.label}
                    >
                      {r.label}
                    </div>
                    {r.subLabel && (
                      <div
                        className="text-[10px] font-normal text-slate-500 dark:text-slate-400 truncate"
                        title={r.subLabel}
                      >
                        {r.subLabel}
                      </div>
                    )}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-500 dark:text-slate-400 whitespace-nowrap overflow-hidden text-ellipsis">
                    {formatCrmMetricValue(r.ly, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 whitespace-nowrap overflow-hidden text-ellipsis">
                    {formatCrmMetricValue(r.m2, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums text-slate-600 dark:text-slate-300 whitespace-nowrap overflow-hidden text-ellipsis">
                    {formatCrmMetricValue(r.m1, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right font-mono-num tabular-nums font-bold text-slate-900 dark:text-[#F9A602] bg-[#FAF5E4]/35 dark:bg-[#F9A602]/5 whitespace-nowrap overflow-hidden text-ellipsis">
                    {formatCrmMetricValue(r.curr, r.format)}
                  </td>
                  <td className="px-3 py-2.5 text-right whitespace-nowrap overflow-hidden text-ellipsis">
                    <CrmGrowthCell value={grtMom} inverseColor={r.inverseColor} />
                  </td>
                  <td className="px-3 py-2.5 text-right whitespace-nowrap overflow-hidden text-ellipsis">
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
