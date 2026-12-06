import React, { useState } from 'react';
import { Loader2 } from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useChatbot } from '../../context/ChatbotContext';
import { useLanguage } from '../../context/LanguageContext';
import { ERP_MODULES, MainModuleId, isModuleAccessible } from '../../data/erpNavigation';
import { ModuleLauncherIcon } from '../common/ModuleIcons';

export const MenuUtamaView: React.FC = () => {
  const { currentUser, openModule, isNavigating, pendingNavTarget } = useRetailStore();
  const { totalChatbotBadgeCount } = useChatbot();
  const { t, tModule } = useLanguage();
  const [clickedModuleId, setClickedModuleId] = useState<MainModuleId | null>(null);
  const allowedMenus = currentUser?.permissions.allowedMenus ?? [];
  const allowedNavIds = currentUser?.permissions.allowedNavIds;

  const accessibleModules = ERP_MODULES.filter((mod) =>
    isModuleAccessible(mod.id, allowedMenus, allowedNavIds)
  );

  const handleOpenModule = (moduleId: MainModuleId) => {
    setClickedModuleId(moduleId);
    openModule(moduleId);
  };

  return (
    <div className="relative flex-1 min-h-[calc(100vh-52px)] w-full overflow-hidden flex flex-col justify-center bg-[#FAF6EF] dark:bg-[#0B1021]">
      {/* Ultra-Clean Centered 8-Module Floating Launcher (No Card Boxes, No KPI Strip, No Right Sidebar) */}
      <div className="relative z-10 w-full max-w-5xl mx-auto px-6 py-12 sm:py-16">
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-x-8 gap-y-10 sm:gap-x-12 sm:gap-y-12 place-items-center">
          {accessibleModules.map((mod) => {
            const modText = tModule(mod.id);
            const isOpening =
              clickedModuleId === mod.id ||
              (isNavigating && pendingNavTarget?.moduleId === mod.id);
            const badgeCount =
              mod.id === 'customer-service' ? totalChatbotBadgeCount : 0;

            return (
              <button
                key={mod.id}
                type="button"
                onClick={() => handleOpenModule(mod.id)}
                disabled={Boolean(clickedModuleId && clickedModuleId !== mod.id)}
                title={modText.subtitle}
                className={`group relative flex flex-col items-center text-center w-32 sm:w-36 py-2 rounded-2xl transition-all duration-150 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#D4A017] dark:focus-visible:ring-[#F9A602] ${
                  isOpening ? 'scale-[0.97] opacity-90' : 'hover:-translate-y-1.5'
                }`}
              >
                <div className="relative transition-transform duration-200 group-hover:scale-105">
                  <ModuleLauncherIcon moduleId={mod.id} className="w-20 h-20 sm:w-[88px] sm:h-[88px]" />
                  {badgeCount > 0 && !isOpening && (
                    <span
                      className="absolute -top-1 -right-1 inline-flex items-center justify-center min-w-[22px] h-[22px] px-1.5 rounded-full bg-rose-600 text-white text-[11px] font-mono-num font-bold shadow-md ring-2 ring-[#FAF6EF] dark:ring-[#0B1021]"
                      aria-label={`${badgeCount} unread messages`}
                    >
                      {badgeCount > 99 ? '99+' : badgeCount}
                    </span>
                  )}
                  {isOpening && (
                    <span
                      className="absolute -bottom-1 -right-1 w-7 h-7 rounded-full bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-md flex items-center justify-center"
                      aria-hidden="true"
                    >
                      <Loader2 className="w-4 h-4 animate-spin text-[#D4A017] dark:text-[#F9A602]" />
                    </span>
                  )}
                </div>

                <span className="mt-3 font-display text-sm sm:text-[15px] font-semibold tracking-tight text-[#3B2314] dark:text-slate-100 group-hover:text-[#5A3A22] dark:group-hover:text-white transition-colors leading-snug">
                  {modText.title}
                </span>

                {isOpening && (
                  <span className="mt-1 inline-flex items-center gap-1 text-[11px] font-medium text-[#B8860B] dark:text-indigo-300">
                    <span>{t('opening')}</span>
                  </span>
                )}
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
};
