import React, { useMemo, useState } from 'react';
import { DisplayUnit } from '../../types/retail';
import { formatCompactIDR, formatIDR } from '../../utils/formatters';

/* -------------------------------------------------------------------------- */
/* 1. Mini 4-Bar Sparkline inside KPI Cards                                   */
/* -------------------------------------------------------------------------- */
interface MiniSparkBarsProps {
  values: number[];
  labels?: string[];
  accentIndex?: number;
}

export const MiniSparkBars: React.FC<MiniSparkBarsProps> = ({
  values,
  labels,
  accentIndex = values.length - 1,
}) => {
  const [hovered, setHovered] = useState<number | null>(null);
  const max = Math.max(...values, 1);

  return (
    <div className="relative flex items-end gap-1.5 h-11 shrink-0 select-none">
      {values.map((v, idx) => {
        const pct = Math.max(22, Math.round((v / max) * 100));
        const isActive = hovered !== null ? hovered === idx : idx === accentIndex || idx === values.length - 2;
        return (
          <div
            key={idx}
            onMouseEnter={() => setHovered(idx)}
            onMouseLeave={() => setHovered(null)}
            className="relative flex flex-col items-center justify-end h-full w-3 cursor-pointer group"
          >
            <div
              style={{ height: `${pct}%` }}
              className={`w-full rounded-[4px] transition-all duration-150 ${
                isActive
                  ? 'bg-[#F9A602] dark:bg-indigo-500'
                  : 'bg-slate-200 dark:bg-slate-700 group-hover:bg-indigo-300 dark:group-hover:bg-indigo-600'
              }`}
            />
            {hovered === idx && labels?.[idx] && (
              <div className="absolute -top-7 left-1/2 -translate-x-1/2 whitespace-nowrap px-1.5 py-0.5 rounded bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-[10px] font-mono-num shadow-sm pointer-events-none z-20">
                {labels[idx]}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 2. Multi-Series Smooth Spline Chart with Column Backdrops                  */
/* -------------------------------------------------------------------------- */
export interface SplinePoint {
  label: string;
  actual: number;
  target: number;
  txCount?: number;
}

interface SplineSalesChartProps {
  data: SplinePoint[];
  actualLabel?: string;
  targetLabel?: string;
  height?: number;
}

function buildSmoothPath(points: Array<{ x: number; y: number }>): string {
  if (points.length === 0) return '';
  if (points.length === 1) return `M ${points[0].x} ${points[0].y}`;
  let d = `M ${points[0].x.toFixed(1)} ${points[0].y.toFixed(1)}`;
  for (let i = 0; i < points.length - 1; i++) {
    const p0 = points[i === 0 ? i : i - 1];
    const p1 = points[i];
    const p2 = points[i + 1];
    const p3 = points[i + 2 < points.length ? i + 2 : i + 1];

    const cp1x = p1.x + (p2.x - p0.x) / 6;
    const cp1y = p1.y + (p2.y - p0.y) / 6;
    const cp2x = p2.x - (p3.x - p1.x) / 6;
    const cp2y = p2.y - (p3.y - p1.y) / 6;

    d += ` C ${cp1x.toFixed(1)} ${cp1y.toFixed(1)}, ${cp2x.toFixed(1)} ${cp2y.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
  }
  return d;
}

export const SplineSalesChart: React.FC<SplineSalesChartProps> = ({
  data,
  actualLabel = 'Net Sales',
  targetLabel = 'Target',
  height = 250,
}) => {
  const [activeIdx, setActiveIdx] = useState<number>(() => Math.max(0, Math.floor(data.length * 0.6)));

  const safeIdx = Math.min(activeIdx, Math.max(0, data.length - 1));

  const viewWidth = 680;
  const viewHeight = height;
  const padLeft = 58;
  const padRight = 22;
  const padTop = 24;
  const padBottom = 34;

  const plotW = viewWidth - padLeft - padRight;
  const plotH = viewHeight - padTop - padBottom;

  const maxVal = useMemo(() => {
    const rawMax = Math.max(
      ...data.flatMap((d) => [d.actual, d.target]),
      100000
    );
    return rawMax * 1.18;
  }, [data]);

  const coords = useMemo(() => {
    if (data.length === 0) return [];
    const stepX = data.length > 1 ? plotW / (data.length - 1) : plotW / 2;
    return data.map((d, i) => {
      const x = data.length > 1 ? padLeft + i * stepX : padLeft + plotW / 2;
      const yActual = padTop + plotH - (d.actual / maxVal) * plotH;
      const yTarget = padTop + plotH - (d.target / maxVal) * plotH;
      return { ...d, x, yActual, yTarget };
    });
  }, [data, plotW, plotH, maxVal]);

  const actualPath = useMemo(
    () => buildSmoothPath(coords.map((c) => ({ x: c.x, y: c.yActual }))),
    [coords]
  );

  const targetPath = useMemo(
    () => buildSmoothPath(coords.map((c) => ({ x: c.x, y: c.yTarget }))),
    [coords]
  );

  const areaPath = useMemo(() => {
    if (coords.length < 2) return '';
    const last = coords[coords.length - 1];
    const first = coords[0];
    const bottomY = padTop + plotH;
    return `${actualPath} L ${last.x.toFixed(1)} ${bottomY} L ${first.x.toFixed(1)} ${bottomY} Z`;
  }, [actualPath, coords, plotH]);

  const yTicks = [0, 0.25, 0.5, 0.75, 1];
  const activePoint = coords[safeIdx];

  if (data.length === 0) {
    return (
      <div className="h-[250px] flex items-center justify-center text-sm text-slate-400">
        Tidak ada data grafik pada rentang ini.
      </div>
    );
  }

  // Determine floating tooltip position safely inside viewBox
  const tooltipLeftPct = activePoint ? (activePoint.x / viewWidth) * 100 : 50;
  const alignRight = tooltipLeftPct > 65;

  return (
    <div className="relative w-full select-none">
      <svg
        viewBox={`0 0 ${viewWidth} ${viewHeight}`}
        className="w-full h-auto overflow-visible"
        role="img"
        aria-label="Grafik Tren Penjualan"
      >
        <defs>
          <linearGradient id="splineAreaGrad" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor="#F9A602" stopOpacity="0.24" />
            <stop offset="100%" stopColor="#F9A602" stopOpacity="0.01" />
          </linearGradient>
          <linearGradient id="activeColGrad" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor="#F9A602" stopOpacity="0.32" />
            <stop offset="100%" stopColor="#F9A602" stopOpacity="0.04" />
          </linearGradient>
        </defs>

        {/* Horizontal subtle Y-axis ticks & labels */}
        {yTicks.map((ratio) => {
          const val = maxVal * ratio;
          const y = padTop + plotH - ratio * plotH;
          return (
            <g key={ratio}>
              <line
                x1={padLeft}
                x2={viewWidth - padRight}
                y1={y}
                y2={y}
                className="stroke-slate-100 dark:stroke-slate-800/80"
                strokeWidth="1"
              />
              <text
                x={padLeft - 10}
                y={y + 4}
                textAnchor="end"
                className="fill-slate-400 dark:fill-slate-500 text-[10px] font-mono-num"
              >
                {ratio === 0 ? '0' : formatCompactIDR(val).replace('Rp ', '')}
              </text>
            </g>
          );
        })}

        {/* Vertical soft rounded column guides matching reference aesthetic */}
        {coords.map((c, idx) => {
          const colW = Math.min(28, Math.max(12, plotW / Math.max(coords.length * 1.9, 6)));
          const isHovered = idx === safeIdx;
          return (
            <g key={`col-${idx}`}>
              <rect
                x={c.x - colW / 2}
                y={padTop}
                width={colW}
                height={plotH}
                rx={6}
                fill={isHovered ? 'url(#activeColGrad)' : undefined}
                className={
                  isHovered
                    ? 'transition-all duration-150'
                    : 'fill-slate-100/80 dark:fill-slate-800/45 transition-all duration-150'
                }
              />
            </g>
          );
        })}

        {/* Subtle Area Fill under Actual curve */}
        {areaPath && <path d={areaPath} fill="url(#splineAreaGrad)" />}

        {/* Target / Comparison Spline */}
        {targetPath && (
          <path
            d={targetPath}
            fill="none"
            stroke="#A855F7"
            strokeWidth="2.2"
            strokeLinecap="round"
            strokeOpacity="0.72"
          />
        )}

        {/* Primary Actual Sales Spline */}
        {actualPath && (
          <path
            d={actualPath}
            fill="none"
            stroke="#F9A602"
            strokeWidth="2.8"
            strokeLinecap="round"
          />
        )}

        {/* Active Hover Node Highlight */}
        {activePoint && (
          <g>
            <circle
              cx={activePoint.x}
              cy={activePoint.yActual}
              r="6"
              className="fill-white dark:fill-slate-900"
              stroke="#F9A602"
              strokeWidth="3"
            />
            <circle cx={activePoint.x} cy={activePoint.yTarget} r="4" fill="#A855F7" />
          </g>
        )}

        {/* X-Axis Labels */}
        {coords.map((c, idx) => {
          // Avoid overlapping labels when > 12 points
          const showLabel =
            coords.length <= 10 ||
            idx === 0 ||
            idx === coords.length - 1 ||
            idx % Math.ceil(coords.length / 7) === 0;
          if (!showLabel) return null;
          return (
            <text
              key={`lbl-${idx}`}
              x={c.x}
              y={viewHeight - 8}
              textAnchor="middle"
              className={`text-[11px] font-medium ${
                idx === safeIdx
                  ? 'fill-slate-900 dark:fill-white font-semibold'
                  : 'fill-slate-400 dark:fill-slate-500'
              }`}
            >
              {c.label}
            </text>
          );
        })}

        {/* Invisible wide hit areas for effortless hover & touch */}
        {coords.map((c, idx) => {
          const hitW = coords.length > 1 ? plotW / coords.length : plotW;
          return (
            <rect
              key={`hit-${idx}`}
              x={c.x - hitW / 2}
              y={padTop}
              width={hitW}
              height={plotH + padBottom}
              fill="transparent"
              className="cursor-pointer"
              onMouseEnter={() => setActiveIdx(idx)}
              onClick={() => setActiveIdx(idx)}
            />
          );
        })}
      </svg>

      {/* Floating Tooltip Card like Reference Image */}
      {activePoint && (
        <div
          style={{
            left: alignRight ? undefined : `${Math.min(72, Math.max(12, tooltipLeftPct + 2))}%`,
            right: alignRight ? `${Math.max(4, 100 - tooltipLeftPct + 2)}%` : undefined,
            top: '14%',
          }}
          className="absolute z-10 pointer-events-none bg-white dark:bg-slate-800 border border-slate-200/90 dark:border-slate-700 rounded-xl px-3.5 py-2.5 shadow-lg min-w-[156px] transition-all duration-150"
        >
          <div className="text-[11px] font-medium text-slate-400 dark:text-slate-400 mb-0.5">
            {activePoint.label}
          </div>
          <div className="text-sm font-bold text-slate-900 dark:text-white font-mono-num">
            {formatIDR(activePoint.actual)}
          </div>
          <div className="text-[11px] text-slate-500 dark:text-slate-400 flex items-center justify-between gap-3 mt-1 pt-1 border-t border-slate-100 dark:border-slate-700/80">
            <span>{actualLabel}</span>
            <span className="font-mono-num text-purple-600 dark:text-purple-400 font-medium">
              {targetLabel}: {formatCompactIDR(activePoint.target)}
            </span>
          </div>
        </div>
      )}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 3. Interactive Donut Chart (Category / Channel Breakdown)                  */
/* -------------------------------------------------------------------------- */
export interface DonutSlice {
  label: string;
  value: number;
  color: string;
}

interface DonutSalesChartProps {
  slices: DonutSlice[];
  centerCaption?: string;
}

export const DonutSalesChart: React.FC<DonutSalesChartProps> = ({
  slices,
  centerCaption = 'Kontribusi',
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const total = useMemo(() => slices.reduce((sum, s) => sum + s.value, 0), [slices]);

  const radius = 64;
  const strokeWidth = 22;
  const circumference = 2 * Math.PI * radius;

  let cumulativeOffset = 0;
  const arcs = slices.map((slice, idx) => {
    const pct = total > 0 ? slice.value / total : 0;
    const dashLen = Math.max(0, pct * circumference - (slices.length > 1 ? 3 : 0));
    const dashOffset = -cumulativeOffset;
    cumulativeOffset += pct * circumference;
    return {
      ...slice,
      idx,
      pct: Math.round(pct * 100),
      dashLen,
      dashOffset,
    };
  });

  const activeSlice = hoveredIdx !== null ? arcs[hoveredIdx] : arcs[0];

  return (
    <div className="flex flex-col items-center">
      <div className="relative w-48 h-48 flex items-center justify-center">
        <svg viewBox="0 0 180 180" className="w-full h-full -rotate-90">
          {/* Background track */}
          <circle
            cx="90"
            cy="90"
            r={radius}
            fill="none"
            className="stroke-slate-100 dark:stroke-slate-800"
            strokeWidth={strokeWidth}
          />
          {arcs.map((arc) => {
            const isHovered = hoveredIdx === arc.idx;
            return (
              <circle
                key={arc.label}
                cx="90"
                cy="90"
                r={radius}
                fill="none"
                stroke={arc.color}
                strokeWidth={isHovered ? strokeWidth + 5 : strokeWidth}
                strokeDasharray={`${arc.dashLen} ${circumference}`}
                strokeDashoffset={arc.dashOffset}
                strokeLinecap="butt"
                className="cursor-pointer transition-all duration-150"
                style={{ opacity: hoveredIdx !== null && !isHovered ? 0.45 : 1 }}
                onMouseEnter={() => setHoveredIdx(arc.idx)}
                onMouseLeave={() => setHoveredIdx(null)}
              />
            );
          })}
        </svg>

        {/* Center Callout */}
        <div className="absolute inset-0 flex flex-col items-center justify-center text-center pointer-events-none px-4">
          <span className="text-[11px] font-medium text-slate-400 dark:text-slate-400 truncate max-w-[100px]">
            {activeSlice ? activeSlice.label : centerCaption}
          </span>
          <span className="text-xl font-bold text-slate-900 dark:text-white font-mono-num mt-0.5">
            {activeSlice ? `${activeSlice.pct}%` : '0%'}
          </span>
          {activeSlice && (
            <span className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
              {formatCompactIDR(activeSlice.value)}
            </span>
          )}
        </div>
      </div>

      {/* Clean Legend */}
      <div className="w-full grid grid-cols-2 gap-x-4 gap-y-2 mt-3">
        {arcs.map((arc) => (
          <button
            key={arc.label}
            type="button"
            onMouseEnter={() => setHoveredIdx(arc.idx)}
            onMouseLeave={() => setHoveredIdx(null)}
            className={`flex items-center justify-between gap-2 text-left px-2 py-1 rounded-lg transition-colors ${
              hoveredIdx === arc.idx
                ? 'bg-slate-100 dark:bg-slate-800'
                : 'hover:bg-slate-50 dark:hover:bg-slate-800/50'
            }`}
          >
            <div className="flex items-center gap-2 min-w-0">
              <span
                className="w-2.5 h-2.5 rounded-full shrink-0"
                style={{ backgroundColor: arc.color }}
              />
              <span className="text-xs text-slate-600 dark:text-slate-300 truncate">
                {arc.label}
              </span>
            </div>
            <span className="text-xs font-semibold text-slate-800 dark:text-slate-100 font-mono-num shrink-0">
              {arc.pct}%
            </span>
          </button>
        ))}
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 4. Weekly Capsule Bar Chart (matching reference Weekly Summary)            */
/* -------------------------------------------------------------------------- */
export interface CapsuleDayItem {
  label: string;
  fullDate: string;
  sales: number;
  txCount: number;
  apc: number;
}

interface WeeklyCapsuleChartProps {
  days: CapsuleDayItem[];
}

export const WeeklyCapsuleChart: React.FC<WeeklyCapsuleChartProps> = ({ days }) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const maxSales = Math.max(...days.map((d) => d.sales), 1);

  return (
    <div className="relative pt-2">
      <div className="flex items-end justify-between gap-2.5 h-48 px-1">
        {days.map((day, idx) => {
          const totalPct = Math.max(22, Math.round((day.sales / maxSales) * 100));
          const primarySeg = Math.max(14, Math.round(totalPct * 0.56));
          const secondarySeg = Math.max(10, totalPct - primarySeg);
          const isHovered = hoveredIdx === idx;

          return (
            <div
              key={day.fullDate}
              onMouseEnter={() => setHoveredIdx(idx)}
              onMouseLeave={() => setHoveredIdx(null)}
              className="relative flex-1 flex flex-col items-center h-full justify-end cursor-pointer group"
            >
              {/* Floating Tooltip */}
              {isHovered && (
                <div className="absolute -top-14 left-1/2 -translate-x-1/2 z-20 pointer-events-none bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 rounded-lg px-2.5 py-1.5 shadow-lg whitespace-nowrap text-[11px]">
                  <div className="font-semibold">{day.fullDate}</div>
                  <div className="font-mono-num">{formatIDR(day.sales)}</div>
                  <div className="text-[10px] opacity-80 font-mono-num">
                    {day.txCount} struk · APC {formatCompactIDR(day.apc)}
                  </div>
                </div>
              )}

              {/* Capsule Track */}
              <div className="relative w-3.5 sm:w-4 h-36 rounded-full bg-slate-100 dark:bg-slate-800 flex flex-col justify-end overflow-hidden p-0.5 transition-transform duration-150 group-hover:scale-105">
                <div
                  style={{ height: `${secondarySeg}%` }}
                  className="w-full rounded-t-full bg-indigo-300 dark:bg-indigo-400/70 transition-all duration-200"
                />
                <div
                  style={{ height: `${primarySeg}%` }}
                  className="w-full rounded-b-full bg-[#F9A602] dark:bg-indigo-500 mt-0.5 transition-all duration-200"
                />
              </div>

              <span
                className={`mt-2.5 text-[11px] whitespace-nowrap ${
                  isHovered
                    ? 'text-[#F9A602] dark:text-indigo-400 font-semibold'
                    : 'text-slate-400 dark:text-slate-500'
                }`}
              >
                {day.label}
              </span>
            </div>
          );
        })}
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 5. Outlet Comparison Grouped Bar Chart (LY, LM, Act, Trgt) + Numeric Table */
/* -------------------------------------------------------------------------- */
export type OutletComparisonMetric = 'spd' | 'tcd' | 'std' | 'apc';

export interface SpdComparisonItem {
  id?: string;
  label: string;
  fullName?: string;
  ly: number;
  lm: number;
  act: number;
  trgt: number;
  spd: number;
  targetSpd: number;
  std: number;
  apc: number;
  isSummary?: boolean;
}

interface SpdStdApcComboChartProps {
  items: SpdComparisonItem[];
  metric?: OutletComparisonMetric;
  periodLabel?: string;
  lyModeLabel?: string;
}

function formatMetricCell(val: number, metric: OutletComparisonMetric): string {
  if (!Number.isFinite(val) || val <= 0) return '-';
  if (metric === 'std') {
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    }).format(val);
  }
  if (metric === 'tcd') {
    return new Intl.NumberFormat('id-ID', {
      maximumFractionDigits: 0,
    }).format(val);
  }
  return formatIDR(val);
}

function formatMetricAxisTick(val: number, metric: OutletComparisonMetric): string {
  if (!Number.isFinite(val) || val <= 0) return '0';
  if (metric === 'std') {
    return new Intl.NumberFormat('id-ID', {
      maximumFractionDigits: val < 10 ? 1 : 0,
    }).format(val);
  }
  if (metric === 'tcd') {
    if (val >= 1_000_000) return `${(val / 1_000_000).toFixed(1)}Jt`;
    if (val >= 1_000) return `${(val / 1_000).toFixed(1)}Rb`;
    return new Intl.NumberFormat('id-ID', { maximumFractionDigits: 0 }).format(val);
  }
  return formatCompactIDR(val).replace('Rp ', '');
}

function formatDeltaPct(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return '-';
  const formatted = new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  }).format(val);
  return `${val > 0 ? '+' : ''}${formatted}%`;
}

function formatAchPct(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return '-';
  return `${new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  }).format(val)}%`;
}

export const SpdStdApcComboChart: React.FC<SpdStdApcComboChartProps> = ({
  items,
  metric = 'spd',
  periodLabel,
  lyModeLabel,
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  const metricMeta = useMemo(() => {
    if (metric === 'std') {
      return { code: 'STD', unit: 'Struk/Hari', name: 'Struk Per Day' };
    }
    if (metric === 'apc') {
      return { code: 'APC', unit: 'Rp/Struk', name: 'Average Purchase' };
    }
    return { code: 'SPD', unit: 'Rp/Hari', name: 'Sales Per Day' };
  }, [metric]);

  const computedItems = useMemo(() => {
    return items.map((item) => {
      const achPct = item.trgt > 0 ? (item.act / item.trgt) * 100 : null;
      const grtLmPct = item.lm > 0 ? ((item.act - item.lm) / item.lm) * 100 : null;
      const grtLyPct = item.ly > 0 ? ((item.act - item.ly) / item.ly) * 100 : null;
      return {
        ...item,
        achPct,
        grtLmPct,
        grtLyPct,
      };
    });
  }, [items]);

  const maxVal = useMemo(() => {
    const rawMax = Math.max(
      ...computedItems.flatMap((i) => [i.ly, i.lm, i.act, i.trgt]),
      metric === 'std' ? 10 : 100_000
    );
    return rawMax * 1.16;
  }, [computedItems, metric]);

  const yTicks = useMemo(() => [1, 0.75, 0.5, 0.25, 0], []);

  if (computedItems.length === 0) {
    return (
      <div className="h-60 flex items-center justify-center text-sm text-slate-400">
        Tidak ada data cabang untuk ditampilkan pada periode ini.
      </div>
    );
  }

  const labelColPx = 112;
  const minContainerWidth = Math.max(660, labelColPx + computedItems.length * 116);

  const barHeightPct = (val: number) => {
    if (val <= 0 || maxVal <= 0) return 2;
    return Math.max(4, Math.min(100, (val / maxVal) * 100));
  };

  return (
    <div className="w-full select-none">
      {/* Synchronized Horizontal Scroll Container for Bar Chart + Bottom Numeric Matrix */}
      <div className="overflow-x-auto pb-1">
        <div style={{ minWidth: `${minContainerWidth}px` }}>
          {/* Grouped 4-Bar Chart (Aligned Column-for-Column with Table Below) */}
          <div className="relative flex items-stretch pt-4 pb-1">
            {/* Left Y-Axis Scale Gutter aligned with Column 1 of Table */}
            <div
              style={{ width: `${labelColPx}px` }}
              className="shrink-0 relative h-72 pr-2.5 flex flex-col justify-between text-right"
            >
              {yTicks.map((ratio) => (
                <span
                  key={ratio}
                  className="text-[10px] leading-none font-mono-num text-slate-400 dark:text-slate-500"
                >
                  {formatMetricAxisTick(maxVal * ratio, metric)}
                </span>
              ))}
            </div>

            {/* Plot Area */}
            <div className="relative flex-1 h-72">
              {/* Horizontal Reference Gridlines */}
              <div className="absolute inset-0 flex flex-col justify-between pointer-events-none">
                {yTicks.map((ratio) => (
                  <div
                    key={ratio}
                    className={`w-full border-t ${
                      ratio === 0
                        ? 'border-slate-300 dark:border-slate-700'
                        : 'border-slate-100 dark:border-slate-800/80'
                    }`}
                  />
                ))}
              </div>

              {/* Outlet Columns */}
              <div
                className="relative z-10 grid h-full"
                style={{ gridTemplateColumns: `repeat(${computedItems.length}, minmax(0, 1fr))` }}
              >
                {computedItems.map((item, idx) => {
                  const isHovered = hoveredIdx === idx;
                  const isRightEdge = idx >= computedItems.length - 1 && computedItems.length > 2;
                  const isLeftEdge = idx === 0 && computedItems.length > 2;

                  const lyH = barHeightPct(item.ly);
                  const lmH = barHeightPct(item.lm);
                  const actH = barHeightPct(item.act);
                  const trgtH = barHeightPct(item.trgt);

                  const achDisplay = item.achPct !== null ? `${Math.round(item.achPct)}%` : '-';
                  const isHit = item.achPct !== null && item.achPct >= 100;

                  return (
                    <div
                      key={item.id ?? item.label}
                      onMouseEnter={() => setHoveredIdx(idx)}
                      onMouseLeave={() => setHoveredIdx(null)}
                      className={`relative flex flex-col items-center justify-end h-full px-1.5 cursor-pointer transition-colors rounded-t-lg ${
                        item.isSummary
                          ? 'border-l border-dashed border-slate-300 dark:border-slate-600/80'
                          : ''
                      } ${
                        isHovered
                          ? 'bg-indigo-50/70 dark:bg-indigo-950/35'
                          : item.isSummary
                            ? 'bg-amber-50/40 dark:bg-amber-950/15'
                            : ''
                      }`}
                    >
                      {/* Floating Interactive Tooltip positioned safely inside taller plot area */}
                      {isHovered && (
                        <div
                          className={`absolute top-1.5 z-30 pointer-events-none bg-white/95 dark:bg-slate-800/95 backdrop-blur-xs border border-slate-200 dark:border-slate-700 rounded-xl px-3 py-2.5 shadow-xl whitespace-nowrap text-xs min-w-[205px] ${
                            isRightEdge
                              ? 'right-1'
                              : isLeftEdge
                                ? 'left-1'
                                : 'left-1/2 -translate-x-1/2'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-3 mb-1.5 pb-1 border-b border-slate-100 dark:border-slate-700">
                            <span className="font-bold text-slate-900 dark:text-white">
                              {item.fullName || item.label}
                            </span>
                            {periodLabel && (
                              <span className="text-[10px] font-medium text-slate-400 dark:text-slate-400">
                                {periodLabel}
                              </span>
                            )}
                          </div>

                          <div className="space-y-1">
                            <div className="flex items-center justify-between gap-4 text-slate-600 dark:text-slate-300">
                              <span className="inline-flex items-center gap-1.5">
                                <span className="w-2 h-2 rounded-sm bg-sky-500 inline-block" />
                                LY {lyModeLabel ? `(${lyModeLabel})` : ''}
                              </span>
                              <span className="font-mono-num font-medium">
                                {formatMetricCell(item.ly, metric)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-4 text-slate-600 dark:text-slate-300">
                              <span className="inline-flex items-center gap-1.5">
                                <span className="w-2 h-2 rounded-sm bg-amber-400 inline-block" />
                                LM
                              </span>
                              <span className="font-mono-num font-medium">
                                {formatMetricCell(item.lm, metric)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-4 text-slate-900 dark:text-white">
                              <span className="inline-flex items-center gap-1.5 font-semibold">
                                <span className="w-2 h-2 rounded-sm bg-[#F9A602] inline-block" />
                                Act ({metricMeta.code})
                              </span>
                              <span className="font-mono-num font-bold text-[#F9A602] dark:text-indigo-400">
                                {formatMetricCell(item.act, metric)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-4 text-slate-500 dark:text-slate-400">
                              <span className="inline-flex items-center gap-1.5">
                                <span className="w-2 h-2 rounded-sm bg-slate-300 dark:bg-slate-600 inline-block" />
                                Trgt
                              </span>
                              <span className="font-mono-num">
                                {formatMetricCell(item.trgt, metric)}
                              </span>
                            </div>
                          </div>

                          <div className="flex items-center justify-between gap-3 mt-1.5 pt-1.5 border-t border-slate-100 dark:border-slate-700 text-[11px]">
                            <span className="text-slate-500 dark:text-slate-400">Ach / LM / LY</span>
                            <span className="font-mono-num font-semibold flex items-center gap-1.5">
                              <span
                                className={
                                  item.achPct === null
                                    ? 'text-slate-400'
                                    : isHit
                                      ? 'text-emerald-600 dark:text-emerald-400'
                                      : 'text-amber-600 dark:text-amber-400'
                                }
                              >
                                {formatAchPct(item.achPct)}
                              </span>
                              <span className="text-slate-300 dark:text-slate-600">·</span>
                              <span
                                className={
                                  item.grtLmPct === null
                                    ? 'text-slate-400'
                                    : item.grtLmPct >= 0
                                      ? 'text-emerald-600 dark:text-emerald-400'
                                      : 'text-rose-600 dark:text-rose-400'
                                }
                              >
                                {formatDeltaPct(item.grtLmPct)}
                              </span>
                              <span className="text-slate-300 dark:text-slate-600">·</span>
                              <span
                                className={
                                  item.grtLyPct === null
                                    ? 'text-slate-400'
                                    : item.grtLyPct >= 0
                                      ? 'text-emerald-600 dark:text-emerald-400'
                                      : 'text-rose-600 dark:text-rose-400'
                                }
                              >
                                {formatDeltaPct(item.grtLyPct)}
                              </span>
                            </span>
                          </div>

                          <div className="flex items-center justify-between gap-3 mt-1 pt-1 border-t border-slate-100 dark:border-slate-700 text-[10px] text-slate-400 dark:text-slate-400">
                            <span>SPD / STD / APC</span>
                            <span className="font-mono-num">
                              {formatCompactIDR(item.spd)} · {item.std.toFixed(1)} ·{' '}
                              {formatCompactIDR(item.apc)}
                            </span>
                          </div>
                        </div>
                      )}

                      {/* Top Achievement % Label above 4-bar cluster */}
                      <div
                        className={`text-[11px] font-mono-num font-bold mb-1.5 transition-colors ${
                          item.achPct === null
                            ? 'text-slate-400 dark:text-slate-500'
                            : isHit
                              ? 'text-emerald-600 dark:text-emerald-400'
                              : 'text-slate-800 dark:text-slate-100'
                        }`}
                      >
                        {achDisplay}
                      </div>

                      {/* 4 Grouped Vertical Bars in Strict Order: LY, LM, Act, Trgt */}
                      <div className="w-full max-w-[92px] flex-1 flex items-end justify-center gap-1 sm:gap-1.5">
                        {/* 1. LY */}
                        <div
                          style={{ height: `${lyH}%` }}
                          className={`flex-1 max-w-[16px] rounded-t-md bg-sky-500 dark:bg-sky-500/90 transition-all duration-200 ${
                            item.ly <= 0 ? 'opacity-25' : isHovered ? 'brightness-110' : ''
                          }`}
                        />
                        {/* 2. LM */}
                        <div
                          style={{ height: `${lmH}%` }}
                          className={`flex-1 max-w-[16px] rounded-t-md bg-amber-400 dark:bg-amber-400/90 transition-all duration-200 ${
                            item.lm <= 0 ? 'opacity-25' : isHovered ? 'brightness-110' : ''
                          }`}
                        />
                        {/* 3. Act */}
                        <div
                          style={{ height: `${actH}%` }}
                          className={`flex-1 max-w-[16px] rounded-t-md transition-all duration-200 ${
                            isHit
                              ? 'bg-[#F9A602] dark:bg-indigo-500'
                              : 'bg-[#F9A602]/90 dark:bg-indigo-400'
                          } ${item.act <= 0 ? 'opacity-25' : isHovered ? 'brightness-115' : ''}`}
                        />
                        {/* 4. Trgt */}
                        <div
                          style={{ height: `${trgtH}%` }}
                          className={`flex-1 max-w-[16px] rounded-t-md bg-slate-300 dark:bg-slate-600 transition-all duration-200 ${
                            item.trgt <= 0 ? 'opacity-25' : isHovered ? 'brightness-110' : ''
                          }`}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Attached Numeric Matrix Directly Beneath Chart (File 2 Format) */}
          <table className="w-full table-fixed border-collapse text-[11px] border border-slate-200 dark:border-slate-700">
            <colgroup>
              <col style={{ width: `${labelColPx}px` }} />
              {computedItems.map((item) => (
                <col
                  key={item.id ?? item.label}
                  style={{
                    width: `calc((100% - ${labelColPx}px) / ${computedItems.length})`,
                  }}
                />
              ))}
            </colgroup>
            <thead>
              <tr className="bg-slate-50 dark:bg-slate-800/80 border-b border-slate-200 dark:border-slate-700">
                <th className="py-2 px-2.5 text-left font-semibold text-slate-500 dark:text-slate-400 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  Periode ({metricMeta.code})
                </th>
                {computedItems.map((item, idx) => (
                  <th
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-2 px-1.5 text-center font-bold tracking-wide uppercase border-r last:border-r-0 border-slate-200 dark:border-slate-700 cursor-pointer transition-colors truncate ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300'
                        : item.isSummary
                          ? 'bg-amber-50/80 dark:bg-amber-950/35 text-amber-800 dark:text-amber-300'
                          : 'text-slate-700 dark:text-slate-200'
                    }`}
                    title={item.fullName || item.label}
                  >
                    {item.label}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 dark:divide-slate-700/80 font-mono-num">
              {/* Row 1: LY */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-sky-500 inline-block shrink-0" />
                    LY
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/40 dark:bg-amber-950/15 font-semibold'
                          : ''
                    } text-slate-700 dark:text-slate-200`}
                  >
                    {formatMetricCell(item.ly, metric)}
                  </td>
                ))}
              </tr>

              {/* Row 2: LM */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-amber-400 inline-block shrink-0" />
                    LM
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/40 dark:bg-amber-950/15 font-semibold'
                          : ''
                    } text-slate-700 dark:text-slate-200`}
                  >
                    {formatMetricCell(item.lm, metric)}
                  </td>
                ))}
              </tr>

              {/* Row 3: Act */}
              <tr className="bg-indigo-50/30 dark:bg-indigo-950/20 hover:bg-indigo-50/60 dark:hover:bg-indigo-950/35">
                <td className="py-1.5 px-2.5 font-sans font-bold text-slate-900 dark:text-white border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-[#F9A602] inline-block shrink-0" />
                    Act
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right font-bold border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/80 dark:bg-indigo-950/45'
                        : item.isSummary
                          ? 'bg-amber-50/70 dark:bg-amber-950/30'
                          : ''
                    } text-slate-900 dark:text-white`}
                  >
                    {formatMetricCell(item.act, metric)}
                  </td>
                ))}
              </tr>

              {/* Row 4: Trgt */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-600 dark:text-slate-300 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-slate-400 dark:bg-slate-500 inline-block shrink-0" />
                    Trgt
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/40 dark:bg-amber-950/15 font-semibold'
                          : ''
                    } text-slate-500 dark:text-slate-400`}
                  >
                    {formatMetricCell(item.trgt, metric)}
                  </td>
                ))}
              </tr>

              {/* Row 5: Ach % */}
              <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-100/60 dark:hover:bg-slate-800/50">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-emerald-500 inline-block shrink-0" />
                    ACH %
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right font-semibold border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/50 dark:bg-amber-950/20'
                          : ''
                    } ${
                      item.achPct === null
                        ? 'text-slate-400'
                        : item.achPct >= 100
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : item.achPct >= 75
                            ? 'text-amber-600 dark:text-amber-400'
                            : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {formatAchPct(item.achPct)}
                  </td>
                ))}
              </tr>

              {/* Row 6: GRWTH LM */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-purple-500 inline-block shrink-0" />
                    GRWTH LM
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right font-medium border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/40 dark:bg-amber-950/15 font-semibold'
                          : ''
                    } ${
                      item.grtLmPct === null
                        ? 'text-slate-400'
                        : item.grtLmPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    {formatDeltaPct(item.grtLmPct)}
                  </td>
                ))}
              </tr>

              {/* Row 7: GRWTH LY */}
              <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-100/60 dark:hover:bg-slate-800/50">
                <td className="py-1.5 px-2.5 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-cyan-500 inline-block shrink-0" />
                    GRWTH LY
                  </span>
                </td>
                {computedItems.map((item, idx) => (
                  <td
                    key={item.id ?? item.label}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-2 text-right font-semibold border-r last:border-r-0 border-slate-200 dark:border-slate-700 whitespace-nowrap ${
                      item.isSummary ? 'border-l-2 border-l-slate-300 dark:border-l-slate-600' : ''
                    } ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50/60 dark:bg-indigo-950/30'
                        : item.isSummary
                          ? 'bg-amber-50/50 dark:bg-amber-950/20'
                          : ''
                    } ${
                      item.grtLyPct === null
                        ? 'text-slate-400'
                        : item.grtLyPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    {formatDeltaPct(item.grtLyPct)}
                  </td>
                ))}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* Legend in Strict Order: LY, LM, Act, Trgt */}
      <div className="flex flex-wrap items-center justify-center gap-x-6 gap-y-2 mt-3 pt-3 border-t border-slate-100 dark:border-slate-800 text-xs text-slate-500 dark:text-slate-400">
        <div className="flex items-center gap-2">
          <span className="w-3 h-3 rounded-sm bg-sky-500 inline-block" />
          <span>LY (Last Year{lyModeLabel ? ` · ${lyModeLabel}` : ''})</span>
        </div>
        <div className="flex items-center gap-2">
          <span className="w-3 h-3 rounded-sm bg-amber-400 inline-block" />
          <span>LM (Last Month)</span>
        </div>
        <div className="flex items-center gap-2">
          <span className="w-3 h-3 rounded-sm bg-[#F9A602] inline-block" />
          <span>
            Act ({metricMeta.code} · {metricMeta.unit})
          </span>
        </div>
        <div className="flex items-center gap-2">
          <span className="w-3 h-3 rounded-sm bg-slate-300 dark:bg-slate-600 inline-block" />
          <span>Trgt (Target {metricMeta.code})</span>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 6. Annual 12-Month Comparison Chart + Attached Data Table (NS Prev VS Curr)*/
/* -------------------------------------------------------------------------- */
export interface AnnualMonthPoint {
  monthIndex: number; // 1..12
  code: string; // '01_JAN' .. '12_DES'
  shortLabel: string; // 'Jan' .. 'Des'
  prevYearSales: number;
  currYearSales: number | null;
  targetNs?: number | null;
  mtmPrevPct: number | null;
  mtmCurrPct: number | null;
  ytyPct: number | null;
  achvPct?: number | null;
}

interface AnnualSalesComparisonChartProps {
  data: AnnualMonthPoint[];
  prevYearLabel: string;
  currYearLabel: string;
  displayUnit: DisplayUnit;
  activeMonthNumber?: number;
  periodBadgeText?: string;
}

function formatChartNodeVal(val: number, unit: DisplayUnit): string {
  if (unit === 'full') {
    return formatCompactIDR(val).replace('Rp ', '');
  }
  if (unit === 'billion') {
    const inBillions = val / 1_000_000_000;
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(inBillions);
  }
  const inMillions = val / 1_000_000;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: Math.abs(inMillions) >= 100 ? 0 : 1,
    maximumFractionDigits: Math.abs(inMillions) >= 100 ? 0 : 1,
  }).format(inMillions);
}

function formatTableCellVal(val: number, unit: DisplayUnit): string {
  if (unit === 'full') {
    return formatIDR(Math.round(val));
  }
  if (unit === 'billion') {
    const inBillions = val / 1_000_000_000;
    return new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(inBillions);
  }
  const inMillions = val / 1_000_000;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: Math.abs(inMillions) >= 100 ? 0 : 1,
    maximumFractionDigits: Math.abs(inMillions) >= 100 ? 0 : 1,
  }).format(inMillions);
}

function formatChartPct(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return '';
  return `${new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(val)}%`;
}

export const AnnualSalesComparisonChart: React.FC<AnnualSalesComparisonChartProps> = ({
  data,
  prevYearLabel,
  currYearLabel,
  displayUnit,
  activeMonthNumber,
  periodBadgeText,
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  const viewWidth = 960;
  const viewHeight = 256;
  // Align SVG left padding with the first table column (132px of 960px = 13.75%)
  const labelColWidth = 132;
  const padLeft = labelColWidth;
  const padRight = 0;
  const padTop = 36;
  const padBottom = 18;
  const plotW = viewWidth - padLeft - padRight;
  const plotH = viewHeight - padTop - padBottom;
  const slotW = plotW / Math.max(1, data.length);

  const maxVal = useMemo(() => {
    const rawMax = Math.max(
      ...data.flatMap((d) => [d.prevYearSales, d.currYearSales ?? 0, d.targetNs ?? 0]),
      100_000
    );
    return rawMax * 1.24;
  }, [data]);

  const coords = useMemo(() => {
    return data.map((d, idx) => {
      const x = padLeft + (idx + 0.5) * slotW;
      const yPrev = padTop + plotH - (d.prevYearSales / maxVal) * plotH;
      const yCurr =
        d.currYearSales !== null
          ? padTop + plotH - (d.currYearSales / maxVal) * plotH
          : null;
      const yTarget =
        d.targetNs !== undefined && d.targetNs !== null && d.targetNs > 0
          ? padTop + plotH - (d.targetNs / maxVal) * plotH
          : null;
      return { ...d, idx, x, yPrev, yCurr, yTarget };
    });
  }, [data, padLeft, slotW, padTop, plotH, maxVal]);

  const prevPolyline = useMemo(
    () => coords.map((c) => `${c.x.toFixed(1)},${c.yPrev.toFixed(1)}`).join(' '),
    [coords]
  );

  const targetPoints = useMemo(
    () => coords.filter((c): c is typeof c & { yTarget: number } => c.yTarget !== null),
    [coords]
  );

  const targetPolyline = useMemo(
    () => targetPoints.map((c) => `${c.x.toFixed(1)},${c.yTarget.toFixed(1)}`).join(' '),
    [targetPoints]
  );

  const currPoints = useMemo(
    () => coords.filter((c): c is typeof c & { yCurr: number } => c.yCurr !== null),
    [coords]
  );

  const currPolyline = useMemo(
    () => currPoints.map((c) => `${c.x.toFixed(1)},${c.yCurr.toFixed(1)}`).join(' '),
    [currPoints]
  );

  const activePoint = hoveredIdx !== null ? coords[hoveredIdx] : null;
  const lastCurrPoint = currPoints.length > 0 ? currPoints[currPoints.length - 1] : null;

  const hasAnyData = data.some(
    (d) => d.prevYearSales > 0 || (d.currYearSales !== null && d.currYearSales > 0)
  );

  if (!hasAnyData) {
    return (
      <div className="py-12 text-center text-sm text-slate-400">
        Belum ada data penjualan tahunan untuk perbandingan Januari s.d. Desember.
      </div>
    );
  }

  return (
    <div className="w-full select-none">
      {/* Chart Title */}
      <div className="text-center mb-2">
        <div className="text-sm sm:text-base font-bold text-slate-800 dark:text-slate-100 tracking-wide">
          NS {prevYearLabel} VS {currYearLabel}
        </div>
        <div className="text-[11px] text-slate-400 dark:text-slate-500">
          Perbandingan Bulanan Januari – Desember (
          {displayUnit === 'billion'
            ? 'dalam Miliyaran Rp'
            : displayUnit === 'million'
              ? 'dalam Jutaan Rp'
              : 'Rupiah Penuh'}
          )
        </div>
      </div>

      {/* Synchronized Horizontal Scroll Container for Chart + Aligned 12-Month Matrix */}
      <div className="overflow-x-auto pb-1">
        <div className="min-w-[860px]">
          {/* Interactive SVG Line Chart */}
          <div className="relative">
            <svg
              viewBox={`0 0 ${viewWidth} ${viewHeight}`}
              className="w-full h-auto block overflow-visible"
              role="img"
              aria-label={`Grafik perbandingan Net Sales ${prevYearLabel} vs ${currYearLabel}`}
            >
              {/* Subtle horizontal reference gridlines */}
              {[0, 0.25, 0.5, 0.75, 1].map((ratio) => {
                const y = padTop + plotH - ratio * plotH;
                return (
                  <line
                    key={ratio}
                    x1={padLeft}
                    x2={viewWidth}
                    y1={y}
                    y2={y}
                    className={
                      ratio === 0
                        ? 'stroke-slate-300 dark:stroke-slate-700'
                        : 'stroke-slate-100 dark:stroke-slate-800/80'
                    }
                    strokeWidth="1"
                  />
                );
              })}

              {/* Column hover/active backdrop */}
              {coords.map((c) => {
                const isHov = hoveredIdx === c.idx;
                const isCurrentPeriodMonth = activeMonthNumber === c.monthIndex;
                return (
                  <rect
                    key={`bg-${c.code}`}
                    x={padLeft + c.idx * slotW}
                    y={padTop - 8}
                    width={slotW}
                    height={plotH + 14}
                    className={
                      isHov
                        ? 'fill-indigo-50/70 dark:fill-indigo-950/35 transition-colors'
                        : isCurrentPeriodMonth
                          ? 'fill-amber-50/50 dark:fill-amber-950/15 transition-colors'
                          : 'fill-transparent'
                    }
                  />
                );
              })}

              {/* Previous Year Polyline (Blue) */}
              {prevPolyline && (
                <polyline
                  points={prevPolyline}
                  fill="none"
                  stroke="#3B82F6"
                  strokeWidth="2.4"
                  strokeLinejoin="round"
                  strokeLinecap="round"
                />
              )}

              {/* Target NS Polyline (Amber Dashed) */}
              {targetPolyline && (
                <polyline
                  points={targetPolyline}
                  fill="none"
                  stroke="#F59E0B"
                  strokeWidth="2"
                  strokeDasharray="5 4"
                  strokeLinejoin="round"
                  strokeLinecap="round"
                />
              )}

              {/* Current Year Polyline (Coral Red) */}
              {currPolyline && (
                <polyline
                  points={currPolyline}
                  fill="none"
                  stroke="#DC2626"
                  strokeWidth="2.6"
                  strokeLinejoin="round"
                  strokeLinecap="round"
                />
              )}

              {/* Data Nodes + Anti-Collision Value Labels */}
              {coords.map((c) => {
                const prevText =
                  c.prevYearSales > 0 ? formatChartNodeVal(c.prevYearSales, displayUnit) : '';
                const currText =
                  c.currYearSales !== null && c.currYearSales > 0
                    ? formatChartNodeVal(c.currYearSales, displayUnit)
                    : '';

                // Prevent vertical label overlap when both values are close
                let yPrevLabel = c.yPrev - 10;
                let yCurrLabel = c.yCurr !== null ? c.yCurr - 10 : 0;

                if (c.yCurr !== null && prevText && currText) {
                  if (Math.abs(yCurrLabel - yPrevLabel) < 16) {
                    if (c.yCurr <= c.yPrev) {
                      // Current year is higher (smaller y) -> put curr on top, prev slightly lower or higher gap
                      yCurrLabel = c.yCurr - 18;
                      yPrevLabel = c.yPrev - 4;
                      if (Math.abs(yCurrLabel - yPrevLabel) < 13) {
                        yPrevLabel = c.yPrev + 14;
                      }
                    } else {
                      yPrevLabel = c.yPrev - 18;
                      yCurrLabel = c.yCurr - 4;
                      if (Math.abs(yPrevLabel - yCurrLabel) < 13) {
                        yCurrLabel = c.yCurr + 14;
                      }
                    }
                  }
                }

                const isHov = hoveredIdx === c.idx;

                return (
                  <g key={c.code}>
                    {c.prevYearSales > 0 && (
                      <>
                        <circle
                          cx={c.x}
                          cy={c.yPrev}
                          r={isHov ? 5 : 3.2}
                          fill="#3B82F6"
                          className="transition-all"
                        />
                        {prevText && (
                          <text
                            x={c.x}
                            y={Math.max(12, yPrevLabel)}
                            textAnchor="middle"
                            className="fill-rose-600 dark:fill-rose-400 text-[10px] font-bold font-mono-num"
                          >
                            {prevText}
                          </text>
                        )}
                      </>
                    )}

                    {c.yTarget !== null && c.targetNs !== undefined && c.targetNs !== null && c.targetNs > 0 && (
                      <>
                        <circle
                          cx={c.x}
                          cy={c.yTarget}
                          r={isHov ? 4.8 : 2.8}
                          fill="#F59E0B"
                          stroke="#FFFFFF"
                          strokeWidth="1"
                          className="transition-all"
                        />
                        {isHov && (
                          <text
                            x={c.x}
                            y={Math.max(12, c.yTarget - 10)}
                            textAnchor="middle"
                            className="fill-amber-600 dark:fill-amber-400 text-[10px] font-bold font-mono-num"
                          >
                            {formatChartNodeVal(c.targetNs, displayUnit)}
                          </text>
                        )}
                      </>
                    )}

                    {c.yCurr !== null && c.currYearSales !== null && c.currYearSales > 0 && (
                      <>
                        <circle
                          cx={c.x}
                          cy={c.yCurr}
                          r={isHov ? 5.5 : 3.5}
                          fill="#DC2626"
                          stroke="#FFFFFF"
                          strokeWidth="1.2"
                          className="transition-all"
                        />
                        {currText && (
                          <text
                            x={c.x}
                            y={Math.max(12, yCurrLabel)}
                            textAnchor="middle"
                            className="fill-slate-900 dark:fill-white text-[10px] font-bold font-mono-num"
                          >
                            {currText}
                          </text>
                        )}
                      </>
                    )}
                  </g>
                );
              })}

              {/* Period Callout Badge on Last Active Month */}
              {lastCurrPoint && periodBadgeText && (
                <g>
                  <line
                    x1={lastCurrPoint.x}
                    x2={lastCurrPoint.x}
                    y1={Math.max(16, lastCurrPoint.yCurr - 34)}
                    y2={lastCurrPoint.yCurr - 6}
                    stroke="#64748B"
                    strokeWidth="1"
                    strokeDasharray="2,2"
                  />
                  <text
                    x={lastCurrPoint.x}
                    y={Math.max(11, lastCurrPoint.yCurr - 38)}
                    textAnchor="middle"
                    className="fill-slate-600 dark:fill-slate-300 text-[9.5px] font-semibold"
                  >
                    {periodBadgeText}
                  </text>
                </g>
              )}

              {/* Hover Hit Areas */}
              {coords.map((c) => (
                <rect
                  key={`hit-${c.code}`}
                  x={padLeft + c.idx * slotW}
                  y={0}
                  width={slotW}
                  height={viewHeight}
                  fill="transparent"
                  className="cursor-pointer"
                  onMouseEnter={() => setHoveredIdx(c.idx)}
                  onMouseLeave={() => setHoveredIdx(null)}
                />
              ))}
            </svg>

            {/* Floating Interactive Tooltip */}
            {activePoint && (
              <div
                style={{
                  left:
                    activePoint.idx > 7
                      ? undefined
                      : `${((activePoint.x + 12) / viewWidth) * 100}%`,
                  right:
                    activePoint.idx > 7
                      ? `${((viewWidth - activePoint.x + 12) / viewWidth) * 100}%`
                      : undefined,
                  top: '12%',
                }}
                className="absolute z-20 pointer-events-none bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-xl px-3.5 py-2.5 shadow-lg min-w-[190px] text-xs"
              >
                <div className="font-bold text-slate-900 dark:text-white mb-1.5">
                  {activePoint.code} ({activePoint.shortLabel})
                </div>
                <div className="flex items-center justify-between gap-4 text-slate-600 dark:text-slate-300">
                  <span className="flex items-center gap-1.5">
                    <span className="w-2.5 h-0.5 bg-blue-500 inline-block" />
                    {prevYearLabel}
                  </span>
                  <span className="font-mono-num font-semibold">
                    {formatIDR(activePoint.prevYearSales)}
                  </span>
                </div>
                <div className="flex items-center justify-between gap-4 text-slate-800 dark:text-slate-100 mt-0.5">
                  <span className="flex items-center gap-1.5">
                    <span className="w-2.5 h-0.5 bg-red-600 inline-block" />
                    {currYearLabel}
                  </span>
                  <span className="font-mono-num font-semibold">
                    {activePoint.currYearSales !== null ? formatIDR(activePoint.currYearSales) : '-'}
                  </span>
                </div>
                {activePoint.ytyPct !== null && (
                  <div className="flex items-center justify-between gap-4 mt-1.5 pt-1.5 border-t border-slate-100 dark:border-slate-700">
                    <span className="text-slate-500 dark:text-slate-400">Growth YTY</span>
                    <span
                      className={`font-mono-num font-bold ${
                        activePoint.ytyPct >= 0
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-rose-600 dark:text-rose-400'
                      }`}
                    >
                      {activePoint.ytyPct > 0 ? '+' : ''}
                      {formatChartPct(activePoint.ytyPct)}
                    </span>
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Attached 12-Month Numeric & Growth Table Directly Beneath Chart */}
          <table
            className={`w-full ${
              displayUnit === 'full' ? 'table-auto' : 'table-fixed'
            } border-collapse text-[11px] border border-slate-200 dark:border-slate-700`}
          >
            {displayUnit !== 'full' && (
              <colgroup>
                <col style={{ width: `${(labelColWidth / viewWidth) * 100}%` }} />
                {data.map((d) => (
                  <col key={d.code} style={{ width: `${((viewWidth - labelColWidth) / viewWidth / data.length) * 100}%` }} />
                ))}
              </colgroup>
            )}
            <thead>
              <tr className="bg-slate-50 dark:bg-slate-800/80 border-b border-slate-200 dark:border-slate-700">
                <th className="py-1.5 px-2 text-left font-semibold text-slate-500 dark:text-slate-400 border-r border-slate-200 dark:border-slate-700">
                  Bulan
                </th>
                {data.map((d, idx) => (
                  <th
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-center font-semibold border-r last:border-r-0 border-slate-200 dark:border-slate-700 cursor-pointer transition-colors ${
                      hoveredIdx === idx
                        ? 'bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-300'
                        : activeMonthNumber === d.monthIndex
                          ? 'bg-amber-50/70 dark:bg-amber-950/30 text-slate-900 dark:text-white'
                          : 'text-slate-700 dark:text-slate-200'
                    }`}
                  >
                    {d.code}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 dark:divide-slate-700/80 font-mono-num">
              {/* Row 1: Prev Year */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-blue-500 inline-block" />
                    {prevYearLabel}
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right whitespace-nowrap border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } text-slate-700 dark:text-slate-200`}
                  >
                    {d.prevYearSales > 0 ? formatTableCellVal(d.prevYearSales, displayUnit) : ''}
                  </td>
                ))}
              </tr>

              {/* Row 2: Curr Year */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-800 dark:text-white border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-red-600 inline-block" />
                    {currYearLabel}
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right font-semibold whitespace-nowrap border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } text-slate-900 dark:text-white`}
                  >
                    {d.currYearSales !== null && d.currYearSales > 0
                      ? formatTableCellVal(d.currYearSales, displayUnit)
                      : ''}
                  </td>
                ))}
              </tr>

              {/* Row 3: TARGET NS */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-amber-700 dark:text-amber-400 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 border-b-2 border-dashed border-amber-500 inline-block" />
                    TARGET NS
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right font-semibold whitespace-nowrap border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } text-amber-700 dark:text-amber-400`}
                  >
                    {d.targetNs !== undefined && d.targetNs !== null && d.targetNs > 0
                      ? formatTableCellVal(d.targetNs, displayUnit)
                      : ''}
                  </td>
                ))}
              </tr>

              {/* Row 3: GRWTH MTM Prev Year */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-600 dark:text-slate-300 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-emerald-500 inline-block" />
                    GRWTH MTM {prevYearLabel.slice(-2)}
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } ${
                      d.mtmPrevPct === null
                        ? 'text-slate-400'
                        : d.mtmPrevPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    {formatChartPct(d.mtmPrevPct)}
                  </td>
                ))}
              </tr>

              {/* Row 4: GRWTH MTM Curr Year */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-600 dark:text-slate-300 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-purple-500 inline-block" />
                    GRWTH MTM {currYearLabel.slice(-2)}
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } ${
                      d.mtmCurrPct === null
                        ? 'text-slate-400'
                        : d.mtmCurrPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    {formatChartPct(d.mtmCurrPct)}
                  </td>
                ))}
              </tr>

              {/* Row 5: GRWTH YTY */}
              <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-100/60 dark:hover:bg-slate-800/50">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-cyan-500 inline-block" />
                    GRWTH YTY
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right font-semibold border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } ${
                      d.ytyPct === null
                        ? 'text-slate-400'
                        : d.ytyPct < 0
                          ? 'text-rose-600 dark:text-rose-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                    }`}
                  >
                    {formatChartPct(d.ytyPct)}
                  </td>
                ))}
              </tr>

              {/* Row 7: ACHV. */}
              <tr className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                <td className="py-1.5 px-2 font-sans font-semibold text-slate-700 dark:text-slate-200 border-r border-slate-200 dark:border-slate-700 whitespace-nowrap">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-3 h-0.5 bg-amber-500 inline-block" />
                    ACHV.
                  </span>
                </td>
                {data.map((d, idx) => (
                  <td
                    key={d.code}
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`py-1.5 px-1 text-right font-semibold border-r last:border-r-0 border-slate-200 dark:border-slate-700 ${
                      hoveredIdx === idx ? 'bg-indigo-50/60 dark:bg-indigo-950/30' : ''
                    } ${
                      d.achvPct === null || d.achvPct === undefined
                        ? 'text-slate-400'
                        : d.achvPct >= 100
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {d.achvPct !== undefined && d.achvPct !== null ? formatChartPct(d.achvPct) : ''}
                  </td>
                ))}
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

