import React, { useMemo, useState } from 'react';
import { BarChart3, PieChart, TrendingUp } from 'lucide-react';
import {
  MarketplaceTrendMode,
  MarketplaceTrendPoint,
} from '../../utils/marketplaceSalesEngine';
import { formatCompactIDR } from '../../utils/formatters';

interface MarketplaceSalesChartsProps {
  trendPoints: MarketplaceTrendPoint[];
  trendPointsMtM?: MarketplaceTrendPoint[];
  trendPointsDtD?: MarketplaceTrendPoint[];
  trendMtMSubtitle?: string;
  trendDtDSubtitle?: string;
  trendMode?: MarketplaceTrendMode;
  onTrendModeChange?: (mode: MarketplaceTrendMode) => void;
  sourceBreakdown: Array<{ key: string; label: string; value: number; sharePct: number; colorHex: string }>;
  costBreakdown: Array<{ key: string; label: string; value: number; sharePct: number; colorHex: string }>;
  totalNetSalesTy: number;
  totalCostTy: number;
  totalSettlementTy: number;
  periodSubtitle: string;
  language: 'id' | 'en';
}

export const MarketplaceSalesCharts: React.FC<MarketplaceSalesChartsProps> = ({
  trendPoints,
  trendPointsMtM,
  trendPointsDtD,
  trendMtMSubtitle,
  trendDtDSubtitle,
  trendMode: controlledTrendMode,
  onTrendModeChange,
  sourceBreakdown,
  costBreakdown,
  totalNetSalesTy,
  totalCostTy,
  totalSettlementTy,
  periodSubtitle,
  language,
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const [compositionTab, setCompositionTab] = useState<'both' | 'source' | 'cost'>('both');
  const [localTrendMode, setLocalTrendMode] = useState<MarketplaceTrendMode>('mtm');

  const activeTrendMode = controlledTrendMode ?? localTrendMode;
  const setTrendMode = (next: MarketplaceTrendMode) => {
    setHoveredIdx(null);
    setLocalTrendMode(next);
    onTrendModeChange?.(next);
  };

  const isEn = language === 'en';
  const activeSeries = useMemo(() => {
    if (activeTrendMode === 'mtm' && trendPointsMtM) return trendPointsMtM;
    if (activeTrendMode === 'dtd' && trendPointsDtD) return trendPointsDtD;
    return trendPoints;
  }, [activeTrendMode, trendPointsMtM, trendPointsDtD, trendPoints]);

  const visiblePoints = useMemo(() => {
    if (activeSeries.length <= 31) return activeSeries;
    return activeSeries.slice(-31);
  }, [activeSeries]);

  const activeTrendSubtitle =
    activeTrendMode === 'mtm'
      ? trendMtMSubtitle
        ? `MtM (${trendMtMSubtitle})`
        : periodSubtitle
      : trendDtDSubtitle
        ? `DtD (${trendDtDSubtitle})`
        : periodSubtitle;

  const maxVal = useMemo(() => {
    if (visiblePoints.length === 0) return 1_000_000;
    const rawMax = Math.max(
      ...visiblePoints.map((p) => Math.max(p.totalTy, p.totalLy))
    );
    return Math.max(100_000, rawMax * 1.15);
  }, [visiblePoints]);

  const width = 620;
  const height = 240;
  const padL = 56;
  const padR = 16;
  const padT = 16;
  const padB = 38;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const yTicks = [0, 0.25, 0.5, 0.75, 1];

  const hoveredPoint = hoveredIdx !== null ? visiblePoints[hoveredIdx] ?? null : null;

  const lyLinePoints = useMemo(() => {
    if (visiblePoints.length === 0) return '';
    const slotW = plotW / Math.max(1, visiblePoints.length);
    return visiblePoints
      .map((p, idx) => {
        const cx = padL + idx * slotW + slotW / 2;
        const cy = padT + plotH - (p.totalLy / maxVal) * plotH;
        return `${cx.toFixed(1)},${cy.toFixed(1)}`;
      })
      .join(' ');
  }, [visiblePoints, plotW, plotH, maxVal]);

  const costRatioPct = totalNetSalesTy > 0 ? (totalCostTy / totalNetSalesTy) * 100 : 0;
  const settlementPct = totalNetSalesTy > 0 ? (totalSettlementTy / totalNetSalesTy) * 100 : 0;

  return (
    <div className="grid grid-cols-1 xl:grid-cols-2 gap-5">
      {/* Grafik 1 — Tren Penjualan TY vs LY (Per Channel / Periode) */}
      <section className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-3.5 shadow-xs">
        <div className="flex flex-wrap items-start justify-between gap-2">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <BarChart3 className="w-4 h-4 text-[#D4A017] dark:text-[#F9A602] shrink-0" />
              <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
                {isEn
                  ? 'Sales Trend TY vs LY (By Channel / Period)'
                  : 'Tren Penjualan TY vs LY (Per Channel / Periode)'}
              </h3>
            </div>
            <p className="text-[11px] font-mono-num text-[#7A6A22] dark:text-slate-400 mt-0.5">
              {activeTrendSubtitle}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {/* Compact MtM (Per Bulan) & DtD (Per Tanggal) Toggle */}
            <div
              className="inline-flex items-center rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 p-0.5 text-[10.5px] font-bold"
              role="group"
              aria-label="Mode Grafik Tren"
            >
              <button
                type="button"
                onClick={() => setTrendMode('mtm')}
                title={isEn ? 'Month-to-Month (Monthly)' : 'Tampilan Per Bulan (MtM)'}
                className={`px-2 py-1 rounded-md transition-colors cursor-pointer ${
                  activeTrendMode === 'mtm'
                    ? 'bg-[#3B2314] text-white dark:bg-[#F9A602] dark:text-[#111111] shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                MtM
              </button>
              <button
                type="button"
                onClick={() => setTrendMode('dtd')}
                title={isEn ? 'Day-to-Day (Daily)' : 'Tampilan Per Tanggal (DtD)'}
                className={`px-2 py-1 rounded-md transition-colors cursor-pointer ${
                  activeTrendMode === 'dtd'
                    ? 'bg-[#3B2314] text-white dark:bg-[#F9A602] dark:text-[#111111] shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                }`}
              >
                DtD
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-2.5 text-[11px] font-semibold">
              <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-slate-200">
                <span className="w-2.5 h-2.5 rounded-xs bg-[#EE4D2D]" />
                Shopee
              </span>
              <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-slate-200">
                <span className="w-2.5 h-2.5 rounded-xs bg-[#10B981]" />
                Tokopedia
              </span>
              <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-slate-200">
                <span className="w-2.5 h-2.5 rounded-xs bg-[#0EA5E9]" />
                TikTok
              </span>
              <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-slate-200">
                <span className="w-3 h-0.5 border-t-2 border-dashed border-[#D4A017] dark:border-amber-400" />
                LY
              </span>
            </div>
          </div>
        </div>

        {/* Live Hover Readout Strip */}
        <div className="min-h-[30px] flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 text-[11px]">
          {hoveredPoint ? (
            <>
              <div className="flex items-center gap-2">
                <span className="font-bold text-[#3B2314] dark:text-white">
                  {hoveredPoint.label}
                </span>
                {hoveredPoint.lyRangeLabel && (
                  <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-amber-400/90">
                    (LY: {hoveredPoint.lyRangeLabel})
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-2.5 font-mono-num tabular-nums">
                <span className="text-[#EE4D2D] font-semibold">
                  S: {formatCompactIDR(hoveredPoint.shopeeTy)}
                </span>
                <span className="text-emerald-700 dark:text-emerald-400 font-semibold">
                  TP: {formatCompactIDR(hoveredPoint.tokopediaTy)}
                </span>
                <span className="text-sky-700 dark:text-sky-400 font-semibold">
                  TT: {formatCompactIDR(hoveredPoint.tiktokTy)}
                </span>
                <span className="font-bold text-[#5C4E0E] dark:text-white">
                  TY: {formatCompactIDR(hoveredPoint.totalTy)}
                </span>
                <span className="text-[#7A6A22] dark:text-slate-400">
                  LY: {formatCompactIDR(hoveredPoint.totalLy)}
                </span>
                {hoveredPoint.yoyPct !== null && (
                  <span
                    className={`font-bold ${
                      hoveredPoint.yoyPct >= 0
                        ? 'text-emerald-700 dark:text-emerald-400'
                        : 'text-rose-600 dark:text-rose-400'
                    }`}
                  >
                    {hoveredPoint.yoyPct >= 0 ? '+' : ''}
                    {hoveredPoint.yoyPct.toFixed(1)}%
                  </span>
                )}
              </div>
            </>
          ) : (
            <span className="text-[#7A6A22] dark:text-slate-400 inline-flex items-center gap-1.5">
              <TrendingUp className="w-3.5 h-3.5" />
              {isEn
                ? 'Hover any bar/point to inspect channel breakdown, TY vs LY, and YoY growth'
                : 'Arahkan kursor ke batang/titik grafik untuk melihat rincian per channel, TY vs LY, dan Growth YoY'}
            </span>
          )}
        </div>

        {visiblePoints.length === 0 ? (
          <div className="h-56 flex items-center justify-center text-xs text-[#7A6A22] dark:text-slate-400 border border-dashed border-[#E8E2CC] dark:border-slate-800 rounded-xl">
            {isEn ? 'No sales data for selected period.' : 'Belum ada data penjualan pada periode terpilih.'}
          </div>
        ) : (
          <div className="w-full overflow-x-auto">
            <svg viewBox={`0 0 ${width} ${height}`} className="w-full min-w-[460px] h-60 select-none">
              {/* Y Gridlines */}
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
                      fontSize="9.5"
                      className="fill-[#7A6A22] dark:fill-slate-400 font-mono-num"
                    >
                      {val === 0 ? '0' : formatCompactIDR(val).replace('Rp ', '')}
                    </text>
                  </g>
                );
              })}

              {/* Stacked Bars (TY) */}
              {visiblePoints.map((p, idx) => {
                const slotW = plotW / Math.max(1, visiblePoints.length);
                const barW = Math.max(6, Math.min(28, slotW * 0.62));
                const bx = padL + idx * slotW + (slotW - barW) / 2;
                const hShopee = (p.shopeeTy / maxVal) * plotH;
                const hTokped = (p.tokopediaTy / maxVal) * plotH;
                const hTiktok = (p.tiktokTy / maxVal) * plotH;

                const yShopee = padT + plotH - hShopee;
                const yTokped = yShopee - hTokped;
                const yTiktok = yTokped - hTiktok;
                const isHover = hoveredIdx === idx;
                const maxTicks = activeTrendMode === 'mtm' ? 12 : 9;
                const stride = Math.max(1, Math.ceil(visiblePoints.length / maxTicks));
                const showLabel =
                  visiblePoints.length <= maxTicks ||
                  idx % stride === 0 ||
                  (idx === visiblePoints.length - 1 && (visiblePoints.length - 1) % stride >= Math.ceil(stride / 2));
                const shortX =
                  p.shortLabel ||
                  (p.label.length > 7 ? p.label.slice(0, 6) : p.label);

                return (
                  <g
                    key={p.key}
                    className="cursor-pointer"
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                  >
                    {isHover && (
                      <rect
                        x={padL + idx * slotW}
                        y={padT}
                        width={slotW}
                        height={plotH}
                        fill="currentColor"
                        className="text-[#DDD5B8]/30 dark:text-indigo-500/15"
                      />
                    )}
                    {hShopee > 0 && (
                      <rect
                        x={bx}
                        y={yShopee}
                        width={barW}
                        height={hShopee}
                        rx={1.5}
                        fill="#EE4D2D"
                        opacity={hoveredIdx !== null && !isHover ? 0.5 : 0.92}
                      />
                    )}
                    {hTokped > 0 && (
                      <rect
                        x={bx}
                        y={yTokped}
                        width={barW}
                        height={hTokped}
                        rx={1.5}
                        fill="#10B981"
                        opacity={hoveredIdx !== null && !isHover ? 0.5 : 0.92}
                      />
                    )}
                    {hTiktok > 0 && (
                      <rect
                        x={bx}
                        y={yTiktok}
                        width={barW}
                        height={hTiktok}
                        rx={1.5}
                        fill="#0EA5E9"
                        opacity={hoveredIdx !== null && !isHover ? 0.5 : 0.92}
                      />
                    )}
                    {showLabel && (
                      <text
                        x={bx + barW / 2}
                        y={height - 12}
                        textAnchor="middle"
                        fontSize="9.5"
                        className="fill-[#7A6A22] dark:fill-slate-400 font-mono-num"
                      >
                        {shortX}
                      </text>
                    )}
                  </g>
                );
              })}

              {/* LY Comparison Line Overlay */}
              {visiblePoints.length > 1 && (
                <polyline
                  fill="none"
                  stroke="#D4A017"
                  strokeWidth="2.4"
                  strokeDasharray="5 3"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  points={lyLinePoints}
                  pointerEvents="none"
                />
              )}
              {visiblePoints.map((p, idx) => {
                const slotW = plotW / Math.max(1, visiblePoints.length);
                const cx = padL + idx * slotW + slotW / 2;
                const cy = padT + plotH - (p.totalLy / maxVal) * plotH;
                const isHover = hoveredIdx === idx;
                return (
                  <circle
                    key={`ly-${p.key}`}
                    cx={cx}
                    cy={cy}
                    r={isHover ? 4.8 : 3}
                    fill="#D4A017"
                    stroke="#FFFFFF"
                    strokeWidth="1.2"
                    pointerEvents="none"
                  />
                );
              })}
            </svg>
          </div>
        )}
      </section>

      {/* Grafik 2 — Komposisi Sumber Penjualan & Beban Biaya Marketplace */}
      <section className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 flex flex-col gap-4 shadow-xs">
        <div className="flex flex-wrap items-start justify-between gap-2">
          <div className="flex items-center gap-2">
            <PieChart className="w-4 h-4 text-[#D4A017] dark:text-[#F9A602] shrink-0" />
            <h3 className="font-display text-sm font-bold text-[#5C4E0E] dark:text-white">
              {isEn
                ? 'Sales Source & Marketplace Cost Composition'
                : 'Komposisi Sumber Penjualan & Beban Biaya Marketplace'}
            </h3>
          </div>

          <div className="inline-flex items-center rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 p-0.5 text-[11px] font-semibold">
            {(
              [
                { id: 'both', label: isEn ? 'Split View' : 'Gabungan' },
                { id: 'source', label: isEn ? 'Sources' : 'Sumber' },
                { id: 'cost', label: isEn ? 'Fees' : 'Biaya' },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setCompositionTab(tab.id)}
                className={`px-2.5 py-1 rounded-lg transition-colors ${
                  compositionTab === tab.id
                    ? 'bg-[#DDD5B8] text-[#3B2314] dark:bg-[#F9A602] dark:text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>
        </div>

        {/* Settlement vs Cost Summary Bar */}
        <div className="space-y-1.5 rounded-xl bg-[#FAF6EF] dark:bg-slate-900/70 border border-[#E8E2CC] dark:border-slate-800 p-3">
          <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] font-semibold">
            <span className="text-emerald-700 dark:text-emerald-400">
              {isEn ? 'Net Settlement' : 'Dana Cair Bersih'}: {formatCompactIDR(totalSettlementTy)} (
              {settlementPct.toFixed(1)}%)
            </span>
            <span className="text-rose-600 dark:text-rose-400">
              {isEn ? 'Total Fees' : 'Total Biaya'}: {formatCompactIDR(totalCostTy)} (
              {costRatioPct.toFixed(1)}%)
            </span>
          </div>
          <div className="w-full h-2.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden flex">
            <div
              className="h-full bg-emerald-500 transition-all duration-300"
              style={{ width: `${Math.min(100, Math.max(0, settlementPct))}%` }}
            />
            <div
              className="h-full bg-rose-500 transition-all duration-300"
              style={{ width: `${Math.min(100, Math.max(0, costRatioPct))}%` }}
            />
          </div>
        </div>

        <div
          className={`grid gap-4 ${
            compositionTab === 'both' ? 'grid-cols-1 sm:grid-cols-2' : 'grid-cols-1'
          }`}
        >
          {/* Sales Sources */}
          {(compositionTab === 'both' || compositionTab === 'source') && (
            <div className="space-y-2.5">
              <div className="text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300">
                {isEn ? 'Sales Sources' : 'Sumber Penjualan'}
              </div>
              <div className="space-y-2">
                {sourceBreakdown.map((item) => (
                  <div key={item.key} className="space-y-1">
                    <div className="flex items-center justify-between gap-2 text-xs">
                      <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200 font-medium truncate">
                        <span
                          className="w-2.5 h-2.5 rounded-full shrink-0"
                          style={{ backgroundColor: item.colorHex }}
                        />
                        <span className="truncate">{item.label}</span>
                      </span>
                      <span className="font-mono-num tabular-nums text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 shrink-0">
                        {formatCompactIDR(item.value)}{' '}
                        <span className="text-[#7A6A22] dark:text-slate-400">
                          ({item.sharePct.toFixed(1)}%)
                        </span>
                      </span>
                    </div>
                    <div className="h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden">
                      <div
                        className="h-full rounded-full transition-all duration-300"
                        style={{
                          width: `${Math.min(100, item.sharePct)}%`,
                          backgroundColor: item.colorHex,
                        }}
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Marketplace Cost Breakdown */}
          {(compositionTab === 'both' || compositionTab === 'cost') && (
            <div className="space-y-2.5">
              <div className="text-[11px] font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-300">
                {isEn ? 'Marketplace Fee Structure' : 'Beban Biaya Marketplace'}
              </div>
              <div className="space-y-2">
                {costBreakdown.map((item) => (
                  <div key={item.key} className="space-y-1">
                    <div className="flex items-center justify-between gap-2 text-xs">
                      <span className="inline-flex items-center gap-1.5 text-[#5C4E0E] dark:text-slate-200 font-medium truncate">
                        <span
                          className="w-2.5 h-2.5 rounded-full shrink-0"
                          style={{ backgroundColor: item.colorHex }}
                        />
                        <span className="truncate">{item.label}</span>
                      </span>
                      <span className="font-mono-num tabular-nums text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-100 shrink-0">
                        {formatCompactIDR(item.value)}{' '}
                        <span className="text-[#7A6A22] dark:text-slate-400">
                          ({item.sharePct.toFixed(1)}%)
                        </span>
                      </span>
                    </div>
                    <div className="h-1.5 rounded-full bg-[#EFE9D4] dark:bg-slate-800 overflow-hidden">
                      <div
                        className="h-full rounded-full transition-all duration-300"
                        style={{
                          width: `${Math.min(100, item.sharePct)}%`,
                          backgroundColor: item.colorHex,
                        }}
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </section>
    </div>
  );
};
