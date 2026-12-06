import React, { useEffect, useState } from 'react';
import { globalLoading, GlobalLoadingSnapshot } from '../../utils/globalLoading';

const RADAR_BLIPS = [
  { top: '24%', left: '64%', delay: '0.15s', size: 'w-2 h-2' },
  { top: '38%', left: '28%', delay: '0.75s', size: 'w-1.5 h-1.5' },
  { top: '67%', left: '70%', delay: '1.15s', size: 'w-2 h-2' },
  { top: '72%', left: '34%', delay: '1.65s', size: 'w-1.5 h-1.5' },
  { top: '30%', left: '46%', delay: '0.45s', size: 'w-1.5 h-1.5' },
] as const;

export interface RadarLoadingCardProps {
  open: boolean;
  title: string;
  percent: number;
  onMinimize?: () => void;
}

export const RadarLoadingOverlay: React.FC<RadarLoadingCardProps> = ({
  open,
  title,
  percent,
  onMinimize,
}) => {
  if (!open) return null;

  const clampedPct = Math.min(100, Math.max(0, Math.round(percent)));

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-live="polite"
      aria-label={title}
      className="fixed inset-0 z-[120] flex items-center justify-center p-4 bg-[#1A1608]/45 dark:bg-[#050814]/75 backdrop-blur-sm animate-fade-in"
    >
      <div className="relative w-full max-w-[340px] rounded-2xl border border-[#F9A602]/45 dark:border-[#F9A602]/45 bg-white/94 dark:bg-[#151C2C]/94 backdrop-blur-md shadow-[0_24px_60px_-15px_rgba(249,166,2,0.28)] dark:shadow-[0_0_55px_-10px_rgba(249,166,2,0.45)] overflow-hidden">
        {/* Top ambient accent strip — Lawang Agung Gold (#F9A602) */}
        <div className="h-1 w-full bg-gradient-to-r from-[#D98E00] via-[#F9A602] to-[#FCD34D] dark:from-[#D98E00] dark:via-[#F9A602] dark:to-[#FCD34D]" />

        <div className="px-6 py-7 flex flex-col items-center text-center space-y-5">
          {/* Animated Target Radar Scanner */}
          <div className="relative w-32 h-32 flex items-center justify-center select-none">
            {/* Ambient halo */}
            <div className="absolute inset-0 rounded-full bg-[#F9A602]/25 dark:bg-[#F9A602]/22 blur-xl" />

            {/* Radar circular housing */}
            <div className="relative w-28 h-28 rounded-full border-2 border-[#F9A602]/65 dark:border-[#F9A602]/65 bg-[#FDF9EC] dark:bg-[#0B1021] shadow-inner overflow-hidden">
              {/* Concentric rings & crosshairs */}
              <svg
                viewBox="0 0 120 120"
                className="absolute inset-0 w-full h-full text-[#F9A602]/40 dark:text-[#F9A602]/40"
                aria-hidden="true"
              >
                <circle cx="60" cy="60" r="46" fill="none" stroke="currentColor" strokeWidth="1" />
                <circle
                  cx="60"
                  cy="60"
                  r="31"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="1"
                  strokeDasharray="3 3"
                />
                <circle cx="60" cy="60" r="16" fill="none" stroke="currentColor" strokeWidth="1" />
                <line x1="60" y1="4" x2="60" y2="116" stroke="currentColor" strokeWidth="1" />
                <line x1="4" y1="60" x2="116" y2="60" stroke="currentColor" strokeWidth="1" />
                <line
                  x1="18"
                  y1="18"
                  x2="102"
                  y2="102"
                  stroke="currentColor"
                  strokeWidth="0.6"
                  strokeOpacity="0.45"
                />
                <line
                  x1="102"
                  y1="18"
                  x2="18"
                  y2="102"
                  stroke="currentColor"
                  strokeWidth="0.6"
                  strokeOpacity="0.45"
                />
              </svg>

              {/* Rotating Conic-Gradient Radar Sweep Beam (Light Mode) */}
              <div
                className="absolute inset-0 rounded-full animate-radar-sweep dark:hidden"
                style={{
                  background:
                    'conic-gradient(from 0deg, rgba(249,166,2,0.52) 0deg, rgba(251,191,36,0.22) 52deg, rgba(249,166,2,0) 115deg, transparent 360deg)',
                }}
              />
              {/* Rotating Conic-Gradient Radar Sweep Beam (Dark Mode) */}
              <div
                className="hidden dark:block absolute inset-0 rounded-full animate-radar-sweep"
                style={{
                  background:
                    'conic-gradient(from 0deg, rgba(249,166,2,0.65) 0deg, rgba(252,211,77,0.24) 55deg, rgba(249,166,2,0) 118deg, transparent 360deg)',
                }}
              />

              {/* Leading radar sweep needle */}
              <div className="absolute inset-0 animate-radar-sweep">
                <div className="absolute left-1/2 top-1/2 -translate-x-1/2 -translate-y-full w-[1.5px] h-1/2 bg-gradient-to-t from-[#B47200] to-[#F9A602] dark:from-[#FCD34D] dark:to-[#F9A602]" />
              </div>

              {/* Scanning data blips */}
              {RADAR_BLIPS.map((blip, i) => (
                <span
                  key={i}
                  className={`absolute rounded-full ${blip.size} bg-[#F9A602] dark:bg-[#FCD34D] shadow-[0_0_8px_rgba(249,166,2,0.75)] dark:shadow-[0_0_10px_rgba(252,211,77,0.95)] animate-radar-blip`}
                  style={{
                    top: blip.top,
                    left: blip.left,
                    animationDelay: blip.delay,
                  }}
                />
              ))}

              {/* Pulsing center target beacon */}
              <span className="absolute left-1/2 top-1/2 -translate-x-1/2 -translate-y-1/2 w-5 h-5 rounded-full bg-[#F9A602]/35 dark:bg-[#F9A602]/45 animate-radar-ping" />
              <span className="absolute left-1/2 top-1/2 -translate-x-1/2 -translate-y-1/2 w-2.5 h-2.5 rounded-full bg-[#F9A602] dark:bg-[#FCD34D] ring-2 ring-[#FDF9EC] dark:ring-[#0B1021] shadow-xs" />
            </div>
          </div>

          {/* Concise Title */}
          <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            {title}
          </h3>

          {/* Smooth Progress Bar + Percentage */}
          <div className="w-full space-y-2">
            <div className="w-full h-2.5 rounded-full bg-[#FAF5E4] dark:bg-[#0B1021] border border-[#E8E2CC] dark:border-slate-700/80 overflow-hidden p-[1px]">
              <div
                className="h-full rounded-full bg-gradient-to-r from-[#D98E00] via-[#F9A602] to-[#FCD34D] dark:from-[#D98E00] dark:via-[#F9A602] dark:to-[#FCD34D] transition-all duration-300 ease-out shadow-[0_0_10px_rgba(249,166,2,0.45)] dark:shadow-[0_0_12px_rgba(249,166,2,0.8)]"
                style={{ width: `${clampedPct}%` }}
              />
            </div>
            <div className="text-xs font-mono-num font-bold text-[#B47200] dark:text-[#F9A602]">
              {clampedPct}%
            </div>
          </div>

          {onMinimize && (
            <button
              type="button"
              onClick={onMinimize}
              className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4]/80 hover:bg-[#EFE8CE] dark:bg-slate-800/80 dark:hover:bg-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors cursor-pointer"
            >
              Jalankan di Balik Layar
            </button>
          )}
        </div>
      </div>
    </div>
  );
};

export const GlobalRadarLoadingModal: React.FC = () => {
  const [snap, setSnap] = useState<GlobalLoadingSnapshot>(() => globalLoading.getSnapshot());

  useEffect(() => {
    return globalLoading.subscribe(setSnap);
  }, []);

  return (
    <>
      <RadarLoadingOverlay
        open={snap.open}
        title={snap.title}
        percent={snap.percent}
        onMinimize={() => globalLoading.minimizeCurrent()}
      />

      {snap.showBackgroundPill && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-4 right-4 z-[90] flex items-center gap-2.5 px-3.5 py-2 rounded-2xl border border-[#F9A602]/45 bg-white/95 dark:bg-[#151C2C]/95 backdrop-blur-md shadow-lg text-xs text-[#3B2314] dark:text-slate-100 animate-fade-in"
        >
          <span className="w-3.5 h-3.5 rounded-full border-2 border-[#F9A602] border-t-transparent animate-spin shrink-0" />
          <span className="font-semibold max-w-[200px] truncate">{snap.title}</span>
          <span className="font-mono-num font-bold text-[#B47200] dark:text-[#F9A602]">
            {snap.percent}%
          </span>
        </div>
      )}
    </>
  );
};
