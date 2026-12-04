import React, { useMemo, useState } from 'react';
import { BarChart3, LineChart as LineChartIcon, PieChart, Percent, Tags } from 'lucide-react';
import {
  CategoryRankItem,
  DiscountSensitivitySummary,
  MemberTrendPoint,
  RfmSegmentId,
  RfmSegmentSummary,
  resolveSegmentMeta,
} from '../../utils/memberAnalytics';
import { formatCompactIDR, formatIDR } from '../../utils/formatters';

/* -------------------------------------------------------------------------- */
/* Grafik 1 — Segmentasi RFM Member (Interactive Donut + Segment Bars)        */
/* -------------------------------------------------------------------------- */

interface RfmSegmentationChartProps {
  breakdown: RfmSegmentSummary[];
  activeSegments: string[];
  onToggleSegment: (segment: string | null) => void;
}

export const RfmSegmentationChart: React.FC<RfmSegmentationChartProps> = ({
  breakdown,
  activeSegments,
  onToggleSegment,
}) => {
  const [hoveredSegment, setHoveredSegment] = useState<RfmSegmentId | null>(null);
  const activeSet = useMemo(() => new Set(activeSegments), [activeSegments]);
  const hasActiveFilter = activeSegments.length > 0;
  const totalMembers = useMemo(
    () => breakdown.reduce((sum, item) => sum + item.count, 0),
    [breakdown]
  );

  const radius = 56;
  const circumference = 2 * Math.PI * radius;

  const arcs = useMemo(() => {
    let cumulative = 0;
    return breakdown.map((item) => {
      const fraction = totalMembers > 0 ? item.count / totalMembers : 0;
      const dashLength = fraction * circumference;
      const offset = -cumulative * circumference;
      cumulative += fraction;
      return {
        ...item,
        dashLength,
        offset,
      };
    });
  }, [breakdown, totalMembers, circumference]);

  const focusItem = useMemo(() => {
    const key = hoveredSegment ?? (activeSegments.length === 1 ? activeSegments[0] : null);
    if (!key) return null;
    return breakdown.find((b) => b.segment === key) ?? null;
  }, [hoveredSegment, activeSegments, breakdown]);

  return (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-4">
      <div className="flex flex-wrap items-start justify-between gap-2">
        <div>
          <div className="flex items-center gap-2">
            <PieChart className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
            <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Segmentasi Member (Master Segment)
            </h3>
          </div>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Otomatis berdasarkan kriteria Master Segment — klik segmen untuk memfilter daftar member
          </p>
        </div>

        {hasActiveFilter && (
          <button
            type="button"
            onClick={() => onToggleSegment(null)}
            className="text-[11px] font-semibold px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
          >
            Reset Segmen
          </button>
        )}
      </div>

      {totalMembers === 0 ? (
        <div className="h-52 flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400 border border-dashed border-[#E8E2CC] dark:border-slate-800 rounded-xl">
          Belum ada data member terdaftar pada outlet terpilih.
        </div>
      ) : (
        <div className="grid grid-cols-1 sm:grid-cols-[176px_1fr] gap-5 items-center">
          {/* Interactive Donut */}
          <div className="relative w-44 h-44 mx-auto shrink-0">
            <svg viewBox="0 0 150 150" className="w-full h-full -rotate-90">
              <circle
                cx="75"
                cy="75"
                r={radius}
                fill="none"
                stroke="currentColor"
                strokeWidth="22"
                className="text-[#F5EED8] dark:text-slate-800"
              />
              {arcs.map((arc) => {
                if (arc.dashLength <= 0) return null;
                const isSelected = activeSet.has(arc.segment) || hoveredSegment === arc.segment;
                const dimmed =
                  (hasActiveFilter && !activeSet.has(arc.segment)) ||
                  (hoveredSegment !== null && hoveredSegment !== arc.segment);
                return (
                  <circle
                    key={arc.segment}
                    cx="75"
                    cy="75"
                    r={radius}
                    fill="none"
                    stroke={arc.colorHex}
                    strokeWidth={isSelected ? 25 : 22}
                    strokeDasharray={`${Math.max(0, arc.dashLength - 1.5)} ${circumference}`}
                    strokeDashoffset={arc.offset}
                    opacity={dimmed ? 0.35 : 1}
                    className="cursor-pointer transition-all duration-200"
                    onMouseEnter={() => setHoveredSegment(arc.segment)}
                    onMouseLeave={() => setHoveredSegment(null)}
                    onClick={() => onToggleSegment(arc.segment)}
                  />
                );
              })}
            </svg>

            <div className="absolute inset-0 flex flex-col items-center justify-center text-center pointer-events-none px-4">
              <span className="text-[10px] font-semibold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 truncate max-w-full">
                {focusItem ? resolveSegmentMeta(focusItem.segment).shortLabel : 'Total Member'}
              </span>
              <span className="font-mono-num tabular-nums text-2xl font-bold text-[#5C4E0E] dark:text-white leading-tight">
                {focusItem ? focusItem.count.toLocaleString('id-ID') : totalMembers.toLocaleString('id-ID')}
              </span>
              <span className="font-mono-num tabular-nums text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                {focusItem ? `${focusItem.sharePct.toFixed(1)}%` : `${breakdown.length} Segmen`}
              </span>
            </div>
          </div>

          {/* Clickable Dynamic Segment Breakdown */}
          <div className="space-y-2 max-h-60 overflow-y-auto pr-0.5">
            {breakdown.map((item) => {
              const isSelected = activeSet.has(item.segment);
              return (
                <button
                  key={item.segment}
                  type="button"
                  onMouseEnter={() => setHoveredSegment(item.segment)}
                  onMouseLeave={() => setHoveredSegment(null)}
                  onClick={() => onToggleSegment(item.segment)}
                  className={`w-full text-left px-3 py-2 rounded-xl border transition-colors ${
                    isSelected
                      ? 'bg-[#FAF5E4] dark:bg-indigo-950/40 border-[#7A6A22] dark:border-indigo-500'
                      : 'bg-[#FDF9EC]/60 dark:bg-slate-800/40 border-[#E8E2CC]/80 dark:border-slate-800 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <div className="flex items-center gap-2 min-w-0">
                      <span
                        className="w-2.5 h-2.5 rounded-sm shrink-0"
                        style={{ backgroundColor: item.colorHex }}
                      />
                      <span className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate">
                        {item.label}
                      </span>
                    </div>
                    <div className="flex items-center gap-2 shrink-0 font-mono-num tabular-nums">
                      <span className="font-bold text-[#5C4E0E] dark:text-white">
                        {item.count.toLocaleString('id-ID')}
                      </span>
                      <span className="text-[11px] text-[#7A6A22] dark:text-slate-400 w-11 text-right">
                        {item.sharePct.toFixed(1)}%
                      </span>
                    </div>
                  </div>
                  <div className="mt-1.5 flex items-center gap-2">
                    <div className="flex-1 h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden">
                      <div
                        className="h-full rounded-full transition-all duration-300"
                        style={{
                          width: `${Math.min(100, item.sharePct)}%`,
                          backgroundColor: item.colorHex,
                        }}
                      />
                    </div>
                    <span className="text-[10px] font-mono-num tabular-nums text-[#7A6A22] dark:text-slate-400 shrink-0">
                      {formatCompactIDR(item.totalSpend)}
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </div>
      )}
    </section>
  );
};

/* -------------------------------------------------------------------------- */
/* Grafik 2 — Member vs. Non-Member Sales Trend (Stacked Bar / Line Chart)    */
/* -------------------------------------------------------------------------- */

interface MemberTrendChartProps {
  trend: MemberTrendPoint[];
  granularity: 'daily' | 'monthly';
}

export const MemberTrendChart: React.FC<MemberTrendChartProps> = ({ trend, granularity }) => {
  const [chartMode, setChartMode] = useState<'stacked' | 'line'>('stacked');
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  const visiblePoints = useMemo(() => {
    if (trend.length <= 24) return trend;
    return trend.slice(-24);
  }, [trend]);

  const maxVal = useMemo(() => {
    if (visiblePoints.length === 0) return 1000000;
    const rawMax =
      chartMode === 'stacked'
        ? Math.max(...visiblePoints.map((p) => p.memberSales + p.nonMemberSales))
        : Math.max(...visiblePoints.map((p) => Math.max(p.memberSales, p.nonMemberSales)));
    return Math.max(100000, rawMax * 1.12);
  }, [visiblePoints, chartMode]);

  const width = 560;
  const height = 220;
  const padL = 54;
  const padR = 14;
  const padT = 16;
  const padB = 34;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;

  const yTicks = [0, 0.25, 0.5, 0.75, 1];
  const hoveredPoint = hoveredIdx !== null ? visiblePoints[hoveredIdx] ?? null : null;

  const memberLinePoints = useMemo(() => {
    if (visiblePoints.length === 0) return '';
    return visiblePoints
      .map((p, idx) => {
        const x =
          visiblePoints.length === 1
            ? padL + plotW / 2
            : padL + (idx / (visiblePoints.length - 1)) * plotW;
        const y = padT + plotH - (p.memberSales / maxVal) * plotH;
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      })
      .join(' ');
  }, [visiblePoints, maxVal, plotW, plotH]);

  const nonMemberLinePoints = useMemo(() => {
    if (visiblePoints.length === 0) return '';
    return visiblePoints
      .map((p, idx) => {
        const x =
          visiblePoints.length === 1
            ? padL + plotW / 2
            : padL + (idx / (visiblePoints.length - 1)) * plotW;
        const y = padT + plotH - (p.nonMemberSales / maxVal) * plotH;
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      })
      .join(' ');
  }, [visiblePoints, maxVal, plotW, plotH]);

  return (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-3.5">
      <div className="flex flex-wrap items-start justify-between gap-2">
        <div>
          <div className="flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
            <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Tren Omzet Member vs. Non-Member
            </h3>
          </div>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Agregasi {granularity === 'daily' ? 'harian' : 'bulanan'} — memantau konversi belanja member
          </p>
        </div>

        <div className="inline-flex items-center rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 p-0.5 text-[11px] font-semibold">
          <button
            type="button"
            onClick={() => setChartMode('stacked')}
            className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg transition-colors whitespace-nowrap ${
              chartMode === 'stacked'
                ? 'bg-white dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white shadow-xs'
                : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
            }`}
          >
            <BarChart3 className="w-3 h-3" />
            Stacked Bar
          </button>
          <button
            type="button"
            onClick={() => setChartMode('line')}
            className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg transition-colors whitespace-nowrap ${
              chartMode === 'line'
                ? 'bg-white dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white shadow-xs'
                : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
            }`}
          >
            <LineChartIcon className="w-3 h-3" />
            Line Chart
          </button>
        </div>
      </div>

      {/* Legend + Hover Readout */}
      <div className="flex flex-wrap items-center justify-between gap-2 text-xs min-h-[26px]">
        <div className="flex items-center gap-4">
          <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200 font-medium">
            <span className="w-2.5 h-2.5 rounded-xs bg-[#10B981]" />
            Member
          </span>
          <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200 font-medium">
            <span className="w-2.5 h-2.5 rounded-xs bg-[#D97706]" />
            Non-Member
          </span>
        </div>

        {hoveredPoint ? (
          <div className="font-mono-num tabular-nums text-[11px] px-2.5 py-1 rounded-lg bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
            <span className="font-bold">{hoveredPoint.label}:</span>{' '}
            <span className="text-emerald-700 dark:text-emerald-400 font-semibold">
              {formatCompactIDR(hoveredPoint.memberSales)}
            </span>{' '}
            ({hoveredPoint.memberSharePct.toFixed(1)}%) · Non-Member{' '}
            <span className="text-amber-700 dark:text-amber-400 font-semibold">
              {formatCompactIDR(hoveredPoint.nonMemberSales)}
            </span>
          </div>
        ) : (
          <span className="text-[11px] text-[#7A6A22] dark:text-slate-400">
            Arahkan kursor ke titik/batang untuk detail nominal
          </span>
        )}
      </div>

      {visiblePoints.length === 0 ? (
        <div className="h-52 flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400 border border-dashed border-[#E8E2CC] dark:border-slate-800 rounded-xl">
          Tidak ada transaksi pada rentang tanggal &amp; outlet ini.
        </div>
      ) : (
        <div className="w-full overflow-x-auto">
          <svg viewBox={`0 0 ${width} ${height}`} className="w-full min-w-[440px] h-52 select-none">
            {yTicks.map((ratio) => {
              const y = padT + plotH - ratio * plotH;
              const val = ratio * maxVal;
              return (
                <g key={ratio}>
                  <line
                    x1={padL}
                    x2={width - padR}
                    y1={y}
                    y2={y}
                    stroke="currentColor"
                    strokeDasharray={ratio === 0 ? undefined : '3 3'}
                    className={
                      ratio === 0
                        ? 'text-[#D6CEB2] dark:text-slate-700'
                        : 'text-[#EFE9D4] dark:text-slate-800'
                    }
                  />
                  <text
                    x={padL - 6}
                    y={y + 3}
                    textAnchor="end"
                    fontSize="10"
                    className="fill-[#7A6A22] dark:fill-slate-400 font-mono-num"
                  >
                    {val === 0 ? '0' : formatCompactIDR(val).replace('Rp ', '')}
                  </text>
                </g>
              );
            })}

            {chartMode === 'stacked' ? (
              visiblePoints.map((p, idx) => {
                const slotW = plotW / visiblePoints.length;
                const barW = Math.min(30, Math.max(8, slotW * 0.56));
                const cx = padL + slotW * idx + slotW / 2;
                const x = cx - barW / 2;
                const hMember = (p.memberSales / maxVal) * plotH;
                const hNonMember = (p.nonMemberSales / maxVal) * plotH;
                const yMember = padT + plotH - hMember;
                const yNonMember = yMember - hNonMember;
                const isHover = hoveredIdx === idx;
                const showLabel =
                  visiblePoints.length <= 10 || idx % Math.ceil(visiblePoints.length / 8) === 0;

                return (
                  <g
                    key={p.key}
                    className="cursor-pointer"
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                  >
                    <rect
                      x={padL + slotW * idx}
                      y={padT}
                      width={slotW}
                      height={plotH}
                      fill={isHover ? 'rgba(122,106,34,0.08)' : 'transparent'}
                    />
                    <rect
                      x={x}
                      y={yMember}
                      width={barW}
                      height={Math.max(0, hMember)}
                      rx={hNonMember <= 0 ? 3 : 0}
                      fill="#10B981"
                      opacity={hoveredIdx !== null && !isHover ? 0.55 : 1}
                    />
                    <rect
                      x={x}
                      y={yNonMember}
                      width={barW}
                      height={Math.max(0, hNonMember)}
                      rx={3}
                      fill="#D97706"
                      opacity={hoveredIdx !== null && !isHover ? 0.55 : 0.92}
                    />
                    {showLabel && (
                      <text
                        x={cx}
                        y={height - 10}
                        textAnchor="middle"
                        fontSize="10"
                        className="fill-[#7A6A22] dark:fill-slate-400 font-mono-num"
                      >
                        {p.label}
                      </text>
                    )}
                  </g>
                );
              })
            ) : (
              <>
                <polyline
                  fill="none"
                  stroke="#10B981"
                  strokeWidth="2.5"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  points={memberLinePoints}
                />
                <polyline
                  fill="none"
                  stroke="#D97706"
                  strokeWidth="2.5"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  strokeDasharray="5 3"
                  points={nonMemberLinePoints}
                />
                {visiblePoints.map((p, idx) => {
                  const x =
                    visiblePoints.length === 1
                      ? padL + plotW / 2
                      : padL + (idx / (visiblePoints.length - 1)) * plotW;
                  const yM = padT + plotH - (p.memberSales / maxVal) * plotH;
                  const yN = padT + plotH - (p.nonMemberSales / maxVal) * plotH;
                  const isHover = hoveredIdx === idx;
                  const showLabel =
                    visiblePoints.length <= 10 || idx % Math.ceil(visiblePoints.length / 8) === 0;
                  return (
                    <g
                      key={p.key}
                      className="cursor-pointer"
                      onMouseEnter={() => setHoveredIdx(idx)}
                      onMouseLeave={() => setHoveredIdx(null)}
                    >
                      {isHover && (
                        <line
                          x1={x}
                          x2={x}
                          y1={padT}
                          y2={padT + plotH}
                          stroke="#7A6A22"
                          strokeDasharray="2 2"
                          opacity={0.5}
                        />
                      )}
                      <circle cx={x} cy={yM} r={isHover ? 5 : 3.5} fill="#10B981" />
                      <circle cx={x} cy={yN} r={isHover ? 5 : 3.5} fill="#D97706" />
                      <rect
                        x={x - 14}
                        y={padT}
                        width={28}
                        height={plotH}
                        fill="transparent"
                      />
                      {showLabel && (
                        <text
                          x={x}
                          y={height - 10}
                          textAnchor="middle"
                          fontSize="10"
                          className="fill-[#7A6A22] dark:fill-slate-400 font-mono-num"
                        >
                          {p.label}
                        </text>
                      )}
                    </g>
                  );
                })}
              </>
            )}
          </svg>
        </div>
      )}
    </section>
  );
};

/* -------------------------------------------------------------------------- */
/* Grafik 3 — Top Item Department / Family per Segmen (Horizontal Bar Chart)  */
/* -------------------------------------------------------------------------- */

interface TopDepartmentFamilyChartProps {
  topDepartmentsBySegment: Record<string, CategoryRankItem[]>;
  topFamiliesBySegment: Record<string, CategoryRankItem[]>;
  globalSegments: string[];
  availableSegments: string[];
}

export const TopDepartmentFamilyChart: React.FC<TopDepartmentFamilyChartProps> = ({
  topDepartmentsBySegment,
  topFamiliesBySegment,
  globalSegments,
  availableSegments,
}) => {
  const [dimension, setDimension] = useState<'family' | 'department'>('family');
  const [localSegment, setLocalSegment] = useState<string>('follow');

  const globalEffective = globalSegments.length === 1 ? globalSegments[0] : 'all';
  const effectiveSegment: string =
    localSegment === 'follow' ? globalEffective : localSegment;

  const rows = useMemo(() => {
    const map = dimension === 'family' ? topFamiliesBySegment : topDepartmentsBySegment;
    return map[effectiveSegment] ?? [];
  }, [dimension, effectiveSegment, topFamiliesBySegment, topDepartmentsBySegment]);

  const maxSpend = useMemo(
    () => Math.max(1, ...rows.map((r) => r.totalSpend)),
    [rows]
  );

  return (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-4">
      <div className="flex flex-wrap items-start justify-between gap-2">
        <div>
          <div className="flex items-center gap-2">
            <Tags className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
            <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Top Item Department / Family per Segmen
            </h3>
          </div>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Kategori produk terlaris — menuntun penawaran promo sesuai selera segmen
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex items-center rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 p-0.5 text-[11px] font-semibold">
            <button
              type="button"
              onClick={() => setDimension('family')}
              className={`px-2.5 py-1 rounded-lg transition-colors whitespace-nowrap ${
                dimension === 'family'
                  ? 'bg-white dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white shadow-xs'
                  : 'text-[#7A6A22] dark:text-slate-400'
              }`}
            >
              Item Family
            </button>
            <button
              type="button"
              onClick={() => setDimension('department')}
              className={`px-2.5 py-1 rounded-lg transition-colors whitespace-nowrap ${
                dimension === 'department'
                  ? 'bg-white dark:bg-[#F9A602] text-[#5C4E0E] dark:text-white shadow-xs'
                  : 'text-[#7A6A22] dark:text-slate-400'
              }`}
            >
              Department
            </button>
          </div>

          <select
            value={localSegment}
            onChange={(e) => setLocalSegment(e.target.value)}
            aria-label="Filter Segmen Top Kategori"
            className="text-[11px] font-semibold rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 px-2.5 py-1.5 outline-none"
          >
            <option value="follow">
              Ikuti Filter ({effectiveSegment === 'all' ? 'Semua' : resolveSegmentMeta(effectiveSegment).shortLabel})
            </option>
            <option value="all">Semua Member</option>
            {availableSegments.map((seg) => (
              <option key={seg} value={seg}>
                {seg}
              </option>
            ))}
          </select>
        </div>
      </div>

      {rows.length === 0 ? (
        <div className="h-52 flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400 border border-dashed border-[#E8E2CC] dark:border-slate-800 rounded-xl">
          Belum ada pembelian pada segmen{' '}
          <strong className="mx-1">
            {effectiveSegment === 'all' ? 'terpilih' : resolveSegmentMeta(effectiveSegment).label}
          </strong>
          .
        </div>
      ) : (
        <div className="space-y-3">
          {rows.map((item, idx) => {
            const widthPct = Math.max(4, (item.totalSpend / maxSpend) * 100);
            const barColor =
              effectiveSegment === 'all'
                ? idx === 0
                  ? '#7A6A22'
                  : idx === 1
                    ? '#9A852D'
                    : '#F9A602'
                : resolveSegmentMeta(effectiveSegment).colorHex;
            return (
              <div key={item.name} className="space-y-1">
                <div className="flex items-center justify-between gap-3 text-xs">
                  <div className="flex items-center gap-2 min-w-0">
                    <span className="font-mono-num text-[11px] font-bold text-[#7A6A22] dark:text-slate-400 w-4 shrink-0">
                      #{idx + 1}
                    </span>
                    <span className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate">
                      {item.name}
                    </span>
                  </div>
                  <div className="flex items-center gap-2.5 shrink-0 font-mono-num tabular-nums text-[11px]">
                    <span className="text-[#7A6A22] dark:text-slate-400">
                      {item.qty.toLocaleString('id-ID')} pcs
                    </span>
                    <span className="font-bold text-[#5C4E0E] dark:text-white">
                      {formatCompactIDR(item.totalSpend)}
                    </span>
                    <span className="w-11 text-right text-[#7A6A22] dark:text-slate-400">
                      {item.sharePct.toFixed(1)}%
                    </span>
                  </div>
                </div>
                <div className="h-2 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden">
                  <div
                    className="h-full rounded-full transition-all duration-300"
                    style={{ width: `${widthPct}%`, backgroundColor: barColor }}
                  />
                </div>
              </div>
            );
          })}
        </div>
      )}
    </section>
  );
};

/* -------------------------------------------------------------------------- */
/* Grafik 4 — Discount Sensitivity Analysis                                   */
/* -------------------------------------------------------------------------- */

interface DiscountSensitivityChartProps {
  tiers: DiscountSensitivitySummary[];
}

export const DiscountSensitivityChart: React.FC<DiscountSensitivityChartProps> = ({ tiers }) => {
  const totalActiveMembers = useMemo(
    () => tiers.reduce((s, t) => s + t.memberCount, 0),
    [tiers]
  );
  const totalTierSpend = useMemo(
    () => tiers.reduce((s, t) => s + t.totalSpend, 0),
    [tiers]
  );

  return (
    <section className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-4">
      <div className="flex flex-wrap items-start justify-between gap-2">
        <div>
          <div className="flex items-center gap-2">
            <Percent className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
            <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              Discount Sensitivity Analysis
            </h3>
          </div>
          <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
            Rasio <code className="font-mono-num">Discount / Amount</code> membedakan Full-Price Buyer vs. Promo Hunter
          </p>
        </div>
        <span className="font-mono-num tabular-nums text-[11px] font-semibold px-2.5 py-1 rounded-lg bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300">
          {totalActiveMembers.toLocaleString('id-ID')} Member Aktif
        </span>
      </div>

      {totalActiveMembers === 0 ? (
        <div className="h-52 flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400 border border-dashed border-[#E8E2CC] dark:border-slate-800 rounded-xl">
          Belum ada member dengan transaksi pada periode terpilih.
        </div>
      ) : (
        <div className="space-y-4">
          {/* Proportional Composition Bar */}
          <div>
            <div className="flex items-center justify-between text-[11px] text-[#7A6A22] dark:text-slate-400 mb-1.5">
              <span>Proporsi Member Berdasarkan Sensitivitas Diskon</span>
              <span className="font-mono-num tabular-nums font-semibold text-[#5C4E0E] dark:text-slate-200">
                Total Spend: {formatCompactIDR(totalTierSpend)}
              </span>
            </div>
            <div className="h-4 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden flex">
              {tiers.map((t) =>
                t.sharePct > 0 ? (
                  <div
                    key={t.tier}
                    style={{ width: `${t.sharePct}%`, backgroundColor: t.colorHex }}
                    title={`${t.label}: ${t.memberCount} member (${t.sharePct.toFixed(1)}%)`}
                    className="h-full transition-all duration-300 first:rounded-l-full last:rounded-r-full"
                  />
                ) : null
              )}
            </div>
          </div>

          {/* 3-Tier Cards */}
          <div className="grid grid-cols-1 gap-2.5">
            {tiers.map((tier) => {
              const spendSharePct =
                totalTierSpend > 0 ? (tier.totalSpend / totalTierSpend) * 100 : 0;
              return (
                <div
                  key={tier.tier}
                  className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/70 dark:bg-slate-800/40"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <span
                        className="w-3 h-3 rounded-xs shrink-0"
                        style={{ backgroundColor: tier.colorHex }}
                      />
                      <div>
                        <p className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                          {tier.label}
                        </p>
                        <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                          {tier.ruleLabel} · Rata-rata diskon{' '}
                          <span className="font-mono-num font-semibold">
                            {tier.avgDiscountPct.toFixed(1)}%
                          </span>
                        </p>
                      </div>
                    </div>

                    <div className="text-right font-mono-num tabular-nums">
                      <p className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                        {tier.memberCount.toLocaleString('id-ID')} member ({tier.sharePct.toFixed(1)}%)
                      </p>
                      <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Omzet {formatIDR(tier.totalSpend)} ({spendSharePct.toFixed(1)}%)
                      </p>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </section>
  );
};
