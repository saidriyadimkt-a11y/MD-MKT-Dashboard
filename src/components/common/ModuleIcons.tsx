import React from 'react';
import { MainModuleId } from '../../data/erpNavigation';

/**
 * Clean LA Monogram Emblem (Kurma-Emas on Light Mode, Navy-Indigo on Dark Mode)
 */
export const ErpBrandLogo: React.FC<{
  className?: string;
  variant?: 'default' | 'sidebar-dark';
}> = ({ className = 'w-8 h-8', variant = 'default' }) => {
  if (variant === 'sidebar-dark') {
    return (
      <div
        className={`${className} rounded-xl bg-gradient-to-br from-[#F9A602] to-[#D98E00] dark:from-[#F9A602] dark:to-[#D98E00] text-[#1A1200] dark:text-[#1A1200] font-display font-extrabold tracking-tight flex items-center justify-center shadow-sm ring-1 ring-[#FCD34D]/40 select-none shrink-0`}
        aria-hidden="true"
      >
        <span className="text-[0.82em] leading-none">LA</span>
      </div>
    );
  }
  return (
    <div
      className={`${className} rounded-xl bg-gradient-to-br from-[#3B2314] to-[#5A3A22] dark:from-[#F9A602] dark:to-[#D98E00] text-[#F9A602] dark:text-[#1A1200] font-display font-extrabold tracking-tight flex items-center justify-center shadow-xs ring-1 ring-[#F9A602]/60 dark:ring-[#FCD34D]/45 select-none shrink-0`}
      aria-hidden="true"
    >
      <span className="text-[0.82em] leading-none">LA</span>
    </div>
  );
};

/**
 * Modern Floating Icons for the 8 Main Modules (no card container)
 */
export const ModuleLauncherIcon: React.FC<{
  moduleId: MainModuleId;
  className?: string;
}> = ({ moduleId, className = 'w-20 h-20' }) => {
  switch (moduleId) {
    case 'merchandising':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="28" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Stacked warm amber/emerald inventory crates + pricing target emblem */}
          <rect x="16" y="42" width="26" height="26" rx="5" fill="#D97706" />
          <rect x="24" y="42" width="10" height="8" rx="1.5" fill="#FDE68A" />
          <rect x="46" y="42" width="26" height="26" rx="5" fill="#0F766E" />
          <rect x="54" y="42" width="10" height="8" rx="1.5" fill="#99F6E4" />
          <rect x="31" y="16" width="26" height="26" rx="5" fill="#D4A017" />
          <rect x="39" y="16" width="10" height="8" rx="1.5" fill="#FEF3C7" />
          <circle cx="66" cy="22" r="10" fill="#DC2626" />
          <circle cx="66" cy="22" r="6" fill="#FFFFFF" />
          <circle cx="66" cy="22" r="2.8" fill="#FBBF24" />
          <path d="M22 61H32M52 61H62" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" opacity="0.7" />
        </svg>
      );

    case 'marketing':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="28" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Left & Right Community / Audience Members */}
          <circle cx="24" cy="34" r="9" fill="#0EA5E9" />
          <path d="M12 62C12 53.2 17.4 47 24 47C30.6 47 36 53.2 36 62V66H12V62Z" fill="#0284C7" />
          <circle cx="64" cy="34" r="9" fill="#F59E0B" />
          <path d="M52 62C52 53.2 57.4 47 64 47C70.6 47 76 53.2 76 62V66H52V62Z" fill="#D97706" />
          {/* Center Leader Member + Growth Spark */}
          <circle cx="44" cy="27" r="11" fill="#F9A602" />
          <path d="M28 65C28 53.8 35.2 46 44 46C52.8 46 60 53.8 60 65V68H28V65Z" fill="#D98E00" />
          <circle cx="66" cy="18" r="8" fill="#10B981" />
          <path d="M62.5 18.2L65 20.6L69.8 15.6" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      );

    case 'customer-service':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="27" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Headset Arc */}
          <path
            d="M22 45V41C22 28.8 31.8 19 44 19C56.2 19 66 28.8 66 41V45"
            stroke="#0284C7"
            strokeWidth="6.5"
            strokeLinecap="round"
          />
          {/* Left & Right Ear Cups */}
          <rect x="14" y="40" width="12" height="20" rx="5" fill="#0EA5E9" />
          <rect x="62" y="40" width="12" height="20" rx="5" fill="#0EA5E9" />
          {/* Agent Face / Center Chat Badge */}
          <circle cx="44" cy="44" r="14" fill="#F9A602" />
          <path
            d="M38 43.5C38 41.6 39.6 40 41.5 40H46.5C48.4 40 50 41.6 50 43.5C50 45.4 48.4 47 46.5 47H43L39.5 50V46.6C38.6 45.9 38 44.8 38 43.5Z"
            fill="#FFFFFF"
          />
          {/* Microphone Boom */}
          <path
            d="M64 58C62 64 55 67 47 67"
            stroke="#0369A1"
            strokeWidth="4"
            strokeLinecap="round"
          />
          <circle cx="45" cy="67" r="3.5" fill="#10B981" />
          {/* Live AI Support Indicator */}
          <circle cx="67" cy="21" r="7.5" fill="#10B981" />
          <path
            d="M64 21.2L66.2 23.4L70.4 18.8"
            stroke="#FFFFFF"
            strokeWidth="2.2"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      );

    case 'master':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="27" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Layered Database Cylinders (Kurma-Gold & Royal Blue) */}
          <path d="M18 52V62C18 66.4 29.6 70 44 70C58.4 70 70 66.4 70 62V52H18Z" fill="#3B2314" />
          <ellipse cx="44" cy="52" rx="26" ry="8" fill="#5A3A22" />
          <path d="M18 36V46C18 50.4 29.6 54 44 54C58.4 54 70 50.4 70 46V36H18Z" fill="#B45309" />
          <ellipse cx="44" cy="36" rx="26" ry="8" fill="#D97706" />
          <path d="M18 20V30C18 34.4 29.6 38 44 38C58.4 38 70 34.4 70 30V20H18Z" fill="#D4A017" />
          <ellipse cx="44" cy="20" rx="26" ry="8" fill="#F5D061" />
        </svg>
      );

    case 'marketplace':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="28" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Modern Storefront + Shopping Bag */}
          <rect x="18" y="34" width="52" height="35" rx="5" fill="#14B8A6" />
          <path d="M14 24C14 20.7 16.7 18 20 18H68C71.3 18 74 20.7 74 24L72 36H16L14 24Z" fill="#0F766E" />
          <path d="M26 18H38L37 36H25L26 18Z" fill="#FBBF24" />
          <path d="M50 18H62L63 36H51L50 18Z" fill="#FBBF24" />
          <rect x="35" y="47" width="18" height="22" rx="3" fill="#FFFFFF" opacity="0.92" />
          <circle cx="48" cy="58" r="2" fill="#0F766E" />
        </svg>
      );

    case 'kpi':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="27" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Clipboard / Scorecard */}
          <rect x="20" y="18" width="42" height="50" rx="6" fill="#5C4E0E" />
          <rect x="24" y="24" width="34" height="40" rx="3.5" fill="#FDF9EC" />
          <rect x="33" y="14" width="16" height="8" rx="3" fill="#D4A017" />
          {/* KPI Bars & Checklines */}
          <rect x="29" y="33" width="14" height="3.5" rx="1.75" fill="#B8860B" />
          <rect x="29" y="42" width="18" height="3.5" rx="1.75" fill="#D4A017" />
          <rect x="29" y="51" width="12" height="3.5" rx="1.75" fill="#9A7B4F" />
          {/* Gold Medal / Achievement Badge */}
          <circle cx="62" cy="52" r="13" fill="#F9A602" />
          <circle cx="62" cy="52" r="9.5" fill="#FDE68A" />
          <path
            d="M57.8 52.2L60.8 55.2L66.6 49.2"
            stroke="#5C4E0E"
            strokeWidth="2.8"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      );

    case 'analytic-report':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="28" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Ascending Analytics Bars + Golden Trend Line */}
          <rect x="16" y="44" width="15" height="25" rx="4" fill="#D98E00" />
          <rect x="36.5" y="32" width="15" height="37" rx="4" fill="#F9A602" />
          <rect x="57" y="19" width="15" height="50" rx="4" fill="#10B981" />
          <path
            d="M21 36L42 23L65 12"
            stroke="#D4A017"
            strokeWidth="4"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
          <circle cx="21" cy="36" r="4" fill="#FBBF24" />
          <circle cx="42" cy="23" r="4" fill="#FBBF24" />
          <circle cx="65" cy="12" r="4.5" fill="#D4A017" />
        </svg>
      );

    case 'budget-finance':
      return (
        <svg viewBox="0 0 88 88" className={className} fill="none" aria-hidden="true">
          <ellipse cx="44" cy="73" rx="28" ry="5" fill="#3B2314" opacity="0.14" />
          {/* Back Paper / Budget Sheet */}
          <rect x="20" y="16" width="38" height="44" rx="5" fill="#FEF3C7" stroke="#D4A017" strokeWidth="2" />
          <rect x="26" y="23" width="22" height="3.5" rx="1.75" fill="#B8860B" />
          <rect x="26" y="30" width="16" height="3.5" rx="1.75" fill="#D97706" />
          {/* Emerald & Gold Wallet / Cash Box */}
          <rect x="16" y="34" width="52" height="34" rx="7" fill="#0F766E" />
          <rect x="16" y="34" width="52" height="10" rx="5" fill="#14B8A6" />
          <rect x="48" y="45" width="22" height="14" rx="4" fill="#0D9488" stroke="#99F6E4" strokeWidth="1.5" />
          <circle cx="55" cy="52" r="3" fill="#FEF3C7" />
          {/* Gold Coin Badge */}
          <circle cx="64" cy="24" r="12" fill="#F9A602" />
          <circle cx="64" cy="24" r="8.5" fill="#FDE68A" />
          <text
            x="64"
            y="28"
            textAnchor="middle"
            fill="#5C4E0E"
            fontSize="11"
            fontWeight="800"
            fontFamily="sans-serif"
          >
            Rp
          </text>
        </svg>
      );
  }
};
