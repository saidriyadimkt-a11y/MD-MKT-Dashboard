import React, { useState } from 'react';
import { formatCompactNum, formatIntId } from '../../utils/digitalMarketingEngine';

export interface DualTrendPoint {
  label: string;
  primary: number;
  primaryLy?: number;
  secondary: number;
  secondaryLy?: number;
  tertiary?: number;
}

interface DualAxisTrendChartProps {
  data: DualTrendPoint[];
  primaryLabel: string;
  secondaryLabel: string;
  primaryLyLabel?: string;
  secondaryLyLabel?: string;
  tertiaryLabel?: string;
  primaryColor?: string;
  primaryLyColor?: string;
  secondaryColor?: string;
  secondaryLyColor?: string;
  tertiaryColor?: string;
  showLyComparison?: boolean;
  height?: number;
  emptyText?: string;
}

export const DualAxisTrendChart: React.FC<DualAxisTrendChartProps> = ({
  data,
  primaryLabel,
  secondaryLabel,
  primaryLyLabel,
  secondaryLyLabel,
  tertiaryLabel,
  primaryColor = '#7A6A22',
  primaryLyColor = '#64748B',
  secondaryColor = '#F9A602',
  secondaryLyColor = '#38BDF8',
  tertiaryColor = '#10B981',
  showLyComparison = false,
  height = 250,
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

  const width = 660;
  const padL = 54;
  const padR = 54;
  const padT = 20;
  const padB = 36;
  const chartW = width - padL - padR;
  const chartH = height - padT - padB;

  const hasLyBars = showLyComparison;
  const maxPrimary = Math.max(
    1,
    ...data.map((d) =>
      Math.max(
        d.primary,
        hasLyBars ? d.primaryLy ?? 0 : 0,
        tertiaryLabel ? d.tertiary ?? 0 : 0
      )
    )
  );
  const maxSecondary = Math.max(
    1,
    ...data.map((d) => Math.max(d.secondary, hasLyBars ? d.secondaryLy ?? 0 : 0))
  );

  const slotW = chartW / Math.max(data.length, 1);
  const xFor = (i: number) =>
    hasLyBars
      ? padL + slotW * i + slotW / 2
      : data.length === 1
        ? padL + chartW / 2
        : padL + (i / (data.length - 1)) * chartW;

  const yPrimary = (v: number) => padT + chartH - (Math.max(0, v) / maxPrimary) * chartH;
  const ySecondary = (v: number) => padT + chartH - (Math.max(0, v) / maxSecondary) * chartH;

  const singleBarWidth = Math.max(10, Math.min(34, slotW * 0.46));
  const clusterGap = 3;
  const pairBarWidth = Math.max(8, Math.min(26, (slotW * 0.64 - clusterGap) / 2));

  const secondaryLinePath = data
    .map((d, i) => `${i === 0 ? 'M' : 'L'} ${xFor(i).toFixed(1)} ${ySecondary(d.secondary).toFixed(1)}`)
    .join(' ');

  const secondaryLyLinePath = hasLyBars
    ? data
        .map(
          (d, i) =>
            `${i === 0 ? 'M' : 'L'} ${xFor(i).toFixed(1)} ${ySecondary(d.secondaryLy ?? 0).toFixed(1)}`
        )
        .join(' ')
    : '';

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
  const resolvedPrimaryLyLabel = primaryLyLabel || `${primaryLabel} (LY)`;
  const resolvedSecondaryLyLabel = secondaryLyLabel || `${secondaryLabel} (LY)`;

  return (
    <div className="space-y-2.5">
      {/* Legend & Live Hover Readout */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
        <div className="flex flex-wrap items-center gap-x-3.5 gap-y-1 text-[#5C4E0E] dark:text-slate-300">
          {hasLyBars && (
            <span className="inline-flex items-center gap-1.5 font-medium">
              <span
                className="w-2.5 h-2.5 rounded-xs shrink-0"
                style={{ backgroundColor: primaryLyColor, opacity: 0.78 }}
              />
              {resolvedPrimaryLyLabel}
            </span>
          )}
          <span className="inline-flex items-center gap-1.5 font-medium">
            <span
              className="w-2.5 h-2.5 rounded-xs shrink-0"
              style={{ backgroundColor: primaryColor }}
            />
            {primaryLabel}
          </span>
          {hasLyBars && (
            <span className="inline-flex items-center gap-1.5 font-medium">
              <span
                className="w-3.5 border-t-2 border-dashed shrink-0"
                style={{ borderColor: secondaryLyColor }}
              />
              {resolvedSecondaryLyLabel}
            </span>
          )}
          <span className="inline-flex items-center gap-1.5 font-medium">
            <span
              className="w-3.5 h-0.5 rounded-full shrink-0"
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
          <div className="flex flex-wrap items-center gap-x-3 gap-y-0.5 font-mono-num text-[11px] text-[#5C4E0E] dark:text-slate-200 bg-[#FAF5E4]/80 dark:bg-slate-800/80 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700/80">
            <span className="font-semibold">{hovered.label}:</span>
            {hasLyBars ? (
              <>
                <span className="text-slate-500 dark:text-slate-400">
                  Search LY: <strong className="text-slate-700 dark:text-slate-200">{formatIntId(hovered.primaryLy ?? 0)}</strong>
                </span>
                <span>
                  TY: <strong>{formatIntId(hovered.primary)}</strong>
                </span>
                <span className="text-sky-600 dark:text-sky-400">
                  Maps LY: <strong>{formatIntId(hovered.secondaryLy ?? 0)}</strong>
                </span>
                <span className="text-amber-700 dark:text-amber-300">
                  TY: <strong>{formatIntId(hovered.secondary)}</strong>
                </span>
              </>
            ) : (
              <>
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
              </>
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

          {/* Primary Bars: Side-by-Side LY (Left) & TY (Right) when showLyComparison=true */}
          {data.map((d, i) => {
            const cx = xFor(i);
            const isActive = hoverIdx === i;

            if (hasLyBars) {
              const lyVal = d.primaryLy ?? 0;
              const tyVal = d.primary;
              const lyY = yPrimary(lyVal);
              const tyY = yPrimary(tyVal);
              const lyH = lyVal > 0 ? Math.max(2, padT + chartH - lyY) : 0;
              const tyH = tyVal > 0 ? Math.max(2, padT + chartH - tyY) : 0;
              const leftX = cx - clusterGap / 2 - pairBarWidth;
              const rightX = cx + clusterGap / 2;

              return (
                <g key={`${d.label}-${i}`}>
                  {lyH > 0 && (
                    <rect
                      x={leftX}
                      y={lyY}
                      width={pairBarWidth}
                      height={lyH}
                      rx={3.5}
                      fill={primaryLyColor}
                      opacity={isActive ? 0.92 : 0.65}
                    />
                  )}
                  {tyH > 0 && (
                    <rect
                      x={rightX}
                      y={tyY}
                      width={pairBarWidth}
                      height={tyH}
                      rx={3.5}
                      fill={primaryColor}
                      opacity={isActive ? 1 : 0.82}
                    />
                  )}
                </g>
              );
            }

            const y = yPrimary(d.primary);
            const h = Math.max(2, padT + chartH - y);
            return (
              <g key={`${d.label}-${i}`}>
                <rect
                  x={cx - singleBarWidth / 2}
                  y={y}
                  width={singleBarWidth}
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

          {/* Secondary LY Line (dashed) when LY comparison is enabled */}
          {hasLyBars && data.length > 1 && (
            <path
              d={secondaryLyLinePath}
              fill="none"
              stroke={secondaryLyColor}
              strokeWidth={1.9}
              strokeDasharray="5 4"
              strokeLinecap="round"
              strokeLinejoin="round"
              opacity={0.85}
            />
          )}

          {/* Secondary TY (Actual) Line */}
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
            const cy2Ly = ySecondary(d.secondaryLy ?? 0);
            const isActive = hoverIdx === i;
            const stepLabel = data.length > 10 ? Math.ceil(data.length / 8) : 1;
            const showLabel = i % stepLabel === 0 || i === data.length - 1;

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
                    className="stroke-[#7A6A22]/45 dark:stroke-indigo-400/45"
                    strokeWidth={1}
                    strokeDasharray="2 2"
                  />
                )}
                {hasLyBars && (
                  <circle
                    cx={cx}
                    cy={cy2Ly}
                    r={isActive ? 4.2 : 2.8}
                    fill={secondaryLyColor}
                    className="stroke-white dark:stroke-slate-900"
                    strokeWidth={1.3}
                  />
                )}
                <circle
                  cx={cx}
                  cy={cy2}
                  r={isActive ? 5 : 3.4}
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
                    y={height - 11}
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
