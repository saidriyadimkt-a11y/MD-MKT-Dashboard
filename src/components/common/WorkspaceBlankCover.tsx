import React from 'react';
import {
  ErpNavNode,
  MainModuleId,
  findNavTrailById,
} from '../../data/erpNavigation';
import { useLanguage } from '../../context/LanguageContext';
import { ErpBrandLogo } from './ModuleIcons';

interface WorkspaceBlankCoverProps {
  moduleId: MainModuleId;
  node?: ErpNavNode | null;
}

/**
 * Elegant Blank Cover displayed whenever a parent menu (menu induk / accordion)
 * is clicked in the sidebar — Kurma-Emas geometric gradient in Light Mode,
 * refined Navy-Indigo geometric gradient in Dark Mode.
 */
export const WorkspaceBlankCover: React.FC<WorkspaceBlankCoverProps> = ({
  moduleId,
  node,
}) => {
  const { t, tModule, tNav } = useLanguage();
  const modText = tModule(moduleId);
  const trail = node ? findNavTrailById(moduleId, node.id) : [];

  return (
    <div className="relative w-full min-h-[calc(100vh-112px)] rounded-3xl overflow-hidden flex items-center justify-center border border-[#E6DCC6] dark:border-slate-800/90 bg-gradient-to-br from-[#FAF6EF] via-[#F4ECDC] to-[#EBDAB8] dark:from-[#0B1021] dark:via-[#111932] dark:to-[#182144] shadow-xs select-none">
      {/* Subtle Geometric Pattern & Radial Accents */}
      <svg
        className="absolute inset-0 w-full h-full pointer-events-none"
        viewBox="0 0 1200 720"
        preserveAspectRatio="xMidYMid slice"
        aria-hidden="true"
      >
        <defs>
          <pattern
            id="cover-grid-light"
            width="64"
            height="64"
            patternUnits="userSpaceOnUse"
          >
            <path
              d="M 64 0 L 0 0 0 64"
              fill="none"
              stroke="currentColor"
              strokeWidth="0.75"
            />
          </pattern>
          <radialGradient id="cover-glow-gold" cx="50%" cy="48%" r="55%">
            <stop offset="0%" stopColor="#D4A017" stopOpacity="0.22" />
            <stop offset="60%" stopColor="#D4A017" stopOpacity="0.06" />
            <stop offset="100%" stopColor="#D4A017" stopOpacity="0" />
          </radialGradient>
          <radialGradient id="cover-glow-indigo" cx="50%" cy="48%" r="55%">
            <stop offset="0%" stopColor="#F9A602" stopOpacity="0.26" />
            <stop offset="60%" stopColor="#F9A602" stopOpacity="0.08" />
            <stop offset="100%" stopColor="#F9A602" stopOpacity="0" />
          </radialGradient>
        </defs>

        {/* Subtle Architectural Grid */}
        <rect
          width="1200"
          height="720"
          fill="url(#cover-grid-light)"
          className="text-[#3B2314]/[0.05] dark:text-indigo-400/[0.07]"
        />

        {/* Center Ambient Glow */}
        <rect
          width="1200"
          height="720"
          fill="url(#cover-glow-gold)"
          className="dark:hidden"
        />
        <rect
          width="1200"
          height="720"
          fill="url(#cover-glow-indigo)"
          className="hidden dark:block"
        />

        {/* Decorative Geometric Rings */}
        <circle
          cx="600"
          cy="360"
          r="210"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.25"
          strokeDasharray="6 8"
          className="text-[#D4A017]/35 dark:text-indigo-400/25"
        />
        <circle
          cx="600"
          cy="360"
          r="320"
          fill="none"
          stroke="currentColor"
          strokeWidth="1"
          className="text-[#3B2314]/10 dark:text-indigo-300/12"
        />

        {/* Corner Geometric Diamonds */}
        <g className="text-[#D4A017]/25 dark:text-indigo-400/20">
          <rect
            x="84"
            y="84"
            width="92"
            height="92"
            rx="14"
            transform="rotate(45 130 130)"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.25"
          />
          <rect
            x="1024"
            y="540"
            width="112"
            height="112"
            rx="16"
            transform="rotate(45 1080 596)"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.25"
          />
        </g>
      </svg>

      {/* Center Foreground Brand Statement */}
      <div className="relative z-10 flex flex-col items-center text-center px-6 py-12 max-w-xl">
        <ErpBrandLogo className="w-16 h-16 text-2xl mb-5 shadow-md" />

        {trail.length > 0 && (
          <div className="inline-flex items-center gap-1.5 px-3.5 py-1 rounded-full bg-white/80 dark:bg-slate-900/75 border border-[#D4A017]/35 dark:border-indigo-500/35 text-[11px] font-semibold tracking-wide text-[#5A3A22] dark:text-indigo-300 mb-4 backdrop-blur-xs">
            <span>{modText.title}</span>
            {trail.map((item) => (
              <React.Fragment key={item.id}>
                <span className="opacity-50" aria-hidden="true">
                  /
                </span>
                <span>{tNav(item.id, item.label)}</span>
              </React.Fragment>
            ))}
          </div>
        )}

        <h1 className="font-display text-3xl sm:text-4xl lg:text-[42px] font-extrabold tracking-tight text-[#3B2314] dark:text-white leading-tight">
          {t('brandTitle')}
        </h1>

        <div className="mt-4 w-20 h-1 rounded-full bg-gradient-to-r from-transparent via-[#D4A017] to-transparent dark:via-[#F9A602]" />

        <p className="mt-4 text-xs sm:text-sm font-medium text-[#6B4E31] dark:text-slate-400 leading-relaxed">
          {t('blankCoverHint')}
        </p>
      </div>
    </div>
  );
};
