import React, { useState } from 'react';
import { ArrowLeft, ChevronDown, ChevronRight, LayoutGrid } from 'lucide-react';
import {
  ERP_MODULES,
  ErpNavNode,
  MainModuleId,
  findNavTrailById,
  isModuleAccessible,
} from '../../data/erpNavigation';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useLanguage } from '../../context/LanguageContext';
import { ReportSlideDeck, SlideshowTriggerButton } from '../common/ReportSlideshow';
import { ModuleLauncherIcon } from '../common/ModuleIcons';

interface ModulePlaceholderViewProps {
  moduleId: MainModuleId;
  node: ErpNavNode;
}

export const ModulePlaceholderView: React.FC<ModulePlaceholderViewProps> = ({
  moduleId,
  node,
}) => {
  const { openModule, returnToLauncher, currentUser } = useRetailStore();
  const { t, tModule, tNav } = useLanguage();
  const [slideshowOpen, setSlideshowOpen] = useState(false);
  const [mainMenuOpen, setMainMenuOpen] = useState(false);
  const modText = tModule(moduleId);
  const nodeLabel = tNav(node.id, node.label);
  const trail = findNavTrailById(moduleId, node.id);
  const Icon = node.icon;

  const accessibleModules = ERP_MODULES.filter((mod) =>
    isModuleAccessible(
      mod.id,
      currentUser?.permissions.allowedMenus ?? [],
      currentUser?.permissions.allowedNavIds
    )
  );

  const isReportMenu =
    moduleId === 'analytic-report' ||
    node.id.toLowerCase().includes('report') ||
    node.label.toLowerCase().includes('report') ||
    trail.some((tr) => tr.id.toLowerCase().includes('report') || tr.label.toLowerCase().includes('report'));

  const cardContent = (
    <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-8 sm:p-12 shadow-xs">
      <div className="max-w-xl mx-auto text-center space-y-5">
        <div className="w-16 h-16 rounded-2xl bg-[#FAF6EF] dark:bg-slate-800 border border-[#E6DCC6] dark:border-slate-700 flex items-center justify-center mx-auto text-[#B8860B] dark:text-[#F9A602]">
          <Icon className="w-7 h-7" />
        </div>

        <div className="space-y-2">
          <div className="inline-flex items-center gap-1.5 px-3 py-0.5 rounded-full bg-[#FAF6EF] dark:bg-indigo-950/50 border border-[#E6DCC6] dark:border-indigo-800/50 text-[11px] font-semibold text-[#5A3A22] dark:text-indigo-300">
            {t('placeholderStatusBadge')}
          </div>

          <div className="text-xs font-medium text-[#7A6A22] dark:text-slate-400">
            <span>{modText.title}</span>
            {trail.length === 1 && (trail[0].sectionBreadcrumb || trail[0].section) && (
              <>
                <span className="mx-1.5" aria-hidden="true">
                  /
                </span>
                <span>{trail[0].sectionBreadcrumb || trail[0].section}</span>
              </>
            )}
            {trail.map((item) => (
              <React.Fragment key={item.id}>
                <span className="mx-1.5" aria-hidden="true">
                  /
                </span>
                <span className={item.id === node.id ? 'font-semibold text-[#3B2314] dark:text-white' : ''}>
                  {tNav(item.id, item.label)}
                </span>
              </React.Fragment>
            ))}
          </div>

          <h1 className="font-display text-2xl font-bold text-[#3B2314] dark:text-white tracking-tight text-balance">
            {nodeLabel}
          </h1>

          <p className="text-sm text-[#6B4E31] dark:text-slate-400 leading-relaxed">
            {node.placeholderDescription || t('placeholderDefaultDesc')}
          </p>
        </div>

        <div className="pt-2 flex flex-wrap items-center justify-center gap-3">
          {isReportMenu && !slideshowOpen && (
            <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
          )}

          <div className="relative inline-block text-left">
            <button
              type="button"
              onClick={() => setMainMenuOpen((v) => !v)}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl border border-[#DFD2B8] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-xs font-semibold text-[#3B2314] dark:text-slate-200 hover:bg-[#EFE5D1] dark:hover:bg-slate-700 transition-colors whitespace-nowrap"
            >
              <LayoutGrid className="w-3.5 h-3.5 text-[#D4A017] dark:text-indigo-400" />
              <span>{t('selectMainMenu')}</span>
              <ChevronDown className="w-3.5 h-3.5" />
            </button>

            {mainMenuOpen && (
              <div className="absolute left-0 mt-2 w-64 rounded-2xl bg-white dark:bg-slate-900 border border-[#E6DCC6] dark:border-slate-700 shadow-xl py-1.5 z-40">
                <div className="px-3 py-1.5 text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800">
                  {t('appSwitcherTitle')}
                </div>
                <div className="p-1 space-y-0.5 max-h-72 overflow-y-auto">
                  {accessibleModules.map((mod) => {
                    const mt = tModule(mod.id);
                    return (
                      <button
                        key={mod.id}
                        type="button"
                        onClick={() => {
                          setMainMenuOpen(false);
                          openModule(mod.id);
                        }}
                        className="w-full flex items-center gap-2.5 px-2.5 py-2 rounded-xl hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors text-left"
                      >
                        <ModuleLauncherIcon moduleId={mod.id} className="w-7 h-7 shrink-0" />
                        <span className="text-xs font-bold text-[#3B2314] dark:text-slate-200 truncate flex-1">
                          {mt.title}
                        </span>
                        <ChevronRight className="w-3.5 h-3.5 text-[#8C6D46] dark:text-slate-500 shrink-0" />
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={() => returnToLauncher()}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold transition-colors whitespace-nowrap"
          >
            <ArrowLeft className="w-3.5 h-3.5 text-[#D4A017] dark:text-white" />
            <span>{t('backToMainMenu')}</span>
          </button>
        </div>
      </div>
    </div>
  );

  return (
    <div className="space-y-5">
      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle={nodeLabel}
        reportSubtitle={`${modText.title} · ${trail.map((tr) => tNav(tr.id, tr.label)).join(' / ')}`}
        presentationSlides={[
          {
            id: `placeholder-${node.id}`,
            title: nodeLabel,
            subtitle: node.placeholderDescription || t('placeholderDefaultDesc'),
            content: cardContent,
          },
        ]}
      >
        {cardContent}
      </ReportSlideDeck>
    </div>
  );
};
