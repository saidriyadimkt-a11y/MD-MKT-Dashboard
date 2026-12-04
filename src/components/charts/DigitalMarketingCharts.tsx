import React, { useState } from 'react';
import { formatCompactNum, formatIntId } from '../../utils/digitalMarketingEngine';

export interface DualTrendPoint {
  label: string;
  primary: number;
  secondary: number;
  tertiary?: number;
}

interface DualAxisTrendChartProps {
  data: DualTrendPoint[];
  primaryLabel: string;
  secondaryLabel: string;
  tertiaryLabel?: string;
  primaryColor?: string;
  secondaryColor?: string;
  tertiaryColor?: string;
  height?: number;
  emptyText?: string;
}

export const DualAxisTrendChart: React.FC<DualAxisTrendChartProps> = ({
  data,
  primaryLabel,
  secondaryLabel,
  tertiaryLabel,
  primaryColor = '#7A6A22',
  secondaryColor = '#F9A602',
  tertiaryColor = '#10B981',
  height = 240,
  emptyText = 'Belum ada data tren untuk periode ini.',
}) => {
  const [hoverIdx, setHoverIdx] = useState<number | null>(null);

  if (data.length === 0) {
    return (
      <div className="h-[220px] flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400">
        {emptyText}
      </div>
    );
  }

  const width = 640;
  const padL = 52;
  const padR = 52;
  const padT = 18;
  const padB = 34;
  const chartW = width - padL - padR;
  const chartH = height - padT - padB;

  const maxPrimary = Math.max(
    1,
    ...data.map((d) => Math.max(d.primary, tertiaryLabel ? d.tertiary ?? 0 : 0))
  );
  const maxSecondary = Math.max(1, ...data.map((d) => d.secondary));

  const xFor = (i: number) =>
    data.length === 1 ? padL + chartW / 2 : padL + (i / (data.length - 1)) * chartW;
  const yPrimary = (v: number) => padT + chartH - (v / maxPrimary) * chartH;
  const ySecondary = (v: number) => padT + chartH - (v / maxSecondary) * chartH;

  const barWidth = Math.max(10, Math.min(34, (chartW / Math.max(data.length, 1)) * 0.46));

  const secondaryLinePath = data
    .map((d, i) => `${i === 0 ? 'M' : 'L'} ${xFor(i).toFixed(1)} ${ySecondary(d.secondary).toFixed(1)}`)
    .join(' ');

  const tertiaryLinePath = tertiaryLabel
    ? data
        .map(
          (d, i) =>
            `${i === 0 ? 'M' : 'L'} ${xFor(i).toFixed(1)} ${yPrimary(d.tertiary ?? 0).toFixed(1)}`
        )
        .join(' ')
    : '';

  const hovered = hoverIdx !== null ? data[hoverIdx] : null;
  const yTicks = [0, 0.25, 0.5, 0.75, 1];

  return (
    <div className="space-y-2.5">
      {/* Legend & Live Hover Readout */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
        <div className="flex flex-wrap items-center gap-3.5 text-[#5C4E0E] dark:text-slate-300">
          <span className="inline-flex items-center gap-1.5 font-medium">
            <span
              className="w-2.5 h-2.5 rounded-xs shrink-0"
              style={{ backgroundColor: primaryColor }}
            />
            {primaryLabel}
          </span>
          <span className="inline-flex items-center gap-1.5 font-medium">
            <span
              className="w-3 h-0.5 rounded-full shrink-0"
              style={{ backgroundColor: secondaryColor }}
            />
            {secondaryLabel}
          </span>
          {tertiaryLabel && (
            <span className="inline-flex items-center gap-1.5 font-medium">
              <span
                className="w-3 h-0.5 rounded-full shrink-0"
                style={{ backgroundColor: tertiaryColor }}
              />
              {tertiaryLabel}
            </span>
          )}
        </div>

        {hovered && (
          <div className="flex flex-wrap items-center gap-3 font-mono-num text-[11px] text-[#5C4E0E] dark:text-slate-200">
            <span className="font-semibold">{hovered.label}:</span>
            <span>
              {primaryLabel}: <strong>{formatIntId(hovered.primary)}</strong>
            </span>
            <span>
              {secondaryLabel}: <strong>{formatIntId(hovered.secondary)}</strong>
            </span>
            {tertiaryLabel && hovered.tertiary !== undefined && (
              <span>
                {tertiaryLabel}: <strong>{formatIntId(hovered.tertiary)}</strong>
              </span>
            )}
          </div>
        )}
      </div>

      {/* Responsive SVG Canvas */}
      <div className="w-full overflow-x-auto">
        <svg
          viewBox={`0 0 ${width} ${height}`}
          className="w-full min-w-[420px] h-auto select-none"
          role="img"
          aria-label={`Grafik ${primaryLabel} vs ${secondaryLabel}`}
          onMouseLeave={() => setHoverIdx(null)}
        >
          {/* Horizontal gridlines */}
          {yTicks.map((t) => {
            const y = padT + chartH - t * chartH;
            return (
              <g key={t}>
                <line
                  x1={padL}
                  y1={y}
                  x2={width - padR}
                  y2={y}
                  className="stroke-[#E8E2CC] dark:stroke-slate-800"
                  strokeWidth={1}
                  strokeDasharray={t === 0 ? undefined : '3 3'}
                />
                <text
                  x={padL - 8}
                  y={y + 3}
                  textAnchor="end"
                  className="fill-[#7A6A22] dark:fill-slate-400 text-[9.5px] font-mono-num"
                >
                  {formatCompactNum(maxPrimary * t)}
                </text>
                <text
                  x={width - padR + 8}
                  y={y + 3}
                  textAnchor="start"
                  className="fill-indigo-600 dark:fill-indigo-400 text-[9.5px] font-mono-num"
                >
                  {formatCompactNum(maxSecondary * t)}
                </text>
              </g>
            );
          })}

          {/* Primary Bars */}
          {data.map((d, i) => {
            const cx = xFor(i);
            const y = yPrimary(d.primary);
            const h = Math.max(2, padT + chartH - y);
            const isActive = hoverIdx === i;
            return (
              <g key={`${d.label}-${i}`}>
                <rect
                  x={cx - barWidth / 2}
                  y={y}
                  width={barWidth}
                  height={h}
                  rx={4}
                  fill={primaryColor}
                  opacity={isActive ? 0.95 : 0.72}
                />
              </g>
            );
          })}

          {/* Tertiary Line (optional) */}
          {tertiaryLabel && data.length > 1 && (
            <path
              d={tertiaryLinePath}
              fill="none"
              stroke={tertiaryColor}
              strokeWidth={2}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          )}

          {/* Secondary Line */}
          {data.length > 1 && (
            <path
              d={secondaryLinePath}
              fill="none"
              stroke={secondaryColor}
              strokeWidth={2.5}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          )}

          {/* Points & Interactive Hit Targets */}
          {data.map((d, i) => {
            const cx = xFor(i);
            const cy2 = ySecondary(d.secondary);
            const isActive = hoverIdx === i;
            const stepLabel = data.length > 10 ? Math.ceil(data.length / 8) : 1;
            const showLabel = i % stepLabel === 0 || i === data.length - 1;
            const slotW = chartW / Math.max(data.length, 1);

            return (
              <g
                key={`pt-${d.label}-${i}`}
                onMouseEnter={() => setHoverIdx(i)}
                className="cursor-pointer"
              >
                <rect
                  x={cx - slotW / 2}
                  y={padT}
                  width={Math.max(slotW, 20)}
                  height={chartH + padB}
                  fill="transparent"
                />
                {isActive && (
                  <line
                    x1={cx}
                    y1={padT}
                    x2={cx}
                    y2={padT + chartH}
                    className="stroke-[#7A6A22]/50 dark:stroke-indigo-400/50"
                    strokeWidth={1}
                    strokeDasharray="2 2"
                  />
                )}
                <circle
                  cx={cx}
                  cy={cy2}
                  r={isActive ? 5 : 3.2}
                  fill={secondaryColor}
                  className="stroke-white dark:stroke-slate-900"
                  strokeWidth={1.5}
                />
                {tertiaryLabel && d.tertiary !== undefined && (
                  <circle
                    cx={cx}
                    cy={yPrimary(d.tertiary)}
                    r={isActive ? 4.5 : 2.8}
                    fill={tertiaryColor}
                    className="stroke-white dark:stroke-slate-900"
                    strokeWidth={1.2}
                  />
                )}
                {showLabel && (
                  <text
                    x={cx}
                    y={height - 10}
                    textAnchor="middle"
                    className="fill-[#7A6A22] dark:fill-slate-400 text-[9.5px] font-mono-num"
                  >
                    {d.label}
                  </text>
                )}
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
};

export interface RankBarItem {
  label: string;
  value: number;
  valueText: string;
  subText?: string;
  accentHex?: string;
}

interface HorizontalRankBarChartProps {
  items: RankBarItem[];
  defaultBarColorClass?: string;
  emptyText?: string;
}

export const HorizontalRankBarChart: React.FC<HorizontalRankBarChartProps> = ({
  items,
  defaultBarColorClass = 'bg-[#7A6A22] dark:bg-[#F9A602]',
  emptyText = 'Belum ada data perbandingan untuk periode ini.',
}) => {
  if (items.length === 0) {
    return (
      <div className="py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400">
        {emptyText}
      </div>
    );
  }

  const maxVal = Math.max(1, ...items.map((it) => it.value));

  return (
    <div className="space-y-3">
      {items.map((it) => {
        const pct = Math.max(2, Math.min(100, (it.value / maxVal) * 100));
        return (
          <div key={it.label} className="space-y-1">
            <div className="flex items-baseline justify-between gap-2 text-xs">
              <span
                className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate"
                title={it.label}
              >
                {it.label}
              </span>
              <span className="shrink-0 font-mono-num text-[11px] text-[#5C4E0E] dark:text-slate-200">
                <strong>{it.valueText}</strong>
                {it.subText ? (
                  <span className="text-[#7A6A22] dark:text-slate-400 ml-1.5">· {it.subText}</span>
                ) : null}
              </span>
            </div>
            <div className="h-2.5 w-full rounded-full bg-[#F4EEDB] dark:bg-slate-800 overflow-hidden">
              <div
                className={`h-full rounded-full transition-all duration-300 ${
                  it.accentHex ? '' : defaultBarColorClass
                }`}
                style={{
                  width: `${pct}%`,
                  ...(it.accentHex ? { backgroundColor: it.accentHex } : {}),
                }}
              />
            </div>
          </div>
        );
      })}
    </div>
  );
};
