import React, { useEffect, useMemo, useState } from 'react';
import { ChevronDown, ChevronRight, Loader2, Settings, X } from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useMasterCache, MasterSubmenuCacheKey } from '../../context/MasterCacheContext';
import { useChatbot } from '../../context/ChatbotContext';
import { useLanguage } from '../../context/LanguageContext';
import {
  ERP_MODULE_MAP,
  ErpNavNode,
  findAncestorIds,
  getEffectiveAllowedNavSet,
  isNavNodeAllowed,
} from '../../data/erpNavigation';
import { ErpBrandLogo } from '../common/ModuleIcons';

interface SidebarProps {
  desktopOpen: boolean;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

export const Sidebar: React.FC<SidebarProps> = ({
  desktopOpen,
  mobileOpen,
  onCloseMobile,
}) => {
  const {
    activeMenu,
    activeModule,
    activeNavId,
    isNavigating,
    pendingNavTarget,
    selectNavNode,
    returnToLauncher,
    setActiveMenu,
    currentUser,
  } = useRetailStore();
  const { activeLoadingKeys, suspenseLoadingCount } = useMasterCache();
  const { channelBadgeCounts, totalChatbotBadgeCount } = useChatbot();
  const { t, tModule, tNav } = useLanguage();
  const [clickedNodeId, setClickedNodeId] = useState<string | null>(null);

  const currentModuleId = activeModule ?? 'analytic-report';
  const moduleConfig = ERP_MODULE_MAP[currentModuleId];
  const modText = tModule(currentModuleId);

  const allowedSet = useMemo(
    () => new Set(currentUser?.permissions.allowedMenus ?? []),
    [currentUser]
  );
  const allowedNavSet = useMemo(
    () => getEffectiveAllowedNavSet(currentUser?.permissions),
    [currentUser]
  );

  const [expandedIds, setExpandedIds] = useState<Set<string>>(() => {
    const ancestors = findAncestorIds(currentModuleId, activeNavId);
    const initial = new Set<string>(ancestors);
    if (activeNavId) {
      initial.add(activeNavId);
    }
    return initial;
  });

  useEffect(() => {
    const ancestors = findAncestorIds(currentModuleId, activeNavId);
    setExpandedIds((prev) => {
      const next = new Set(prev);
      ancestors.forEach((id) => next.add(id));
      return next;
    });
  }, [currentModuleId, activeNavId]);

  useEffect(() => {
    if (!isNavigating && suspenseLoadingCount === 0 && activeLoadingKeys.length === 0) {
      setClickedNodeId(null);
    }
  }, [isNavigating, suspenseLoadingCount, activeLoadingKeys.length, activeNavId]);

  /**
   * Clicking a Parent Menu (accordion) BOTH toggles its submenu AND displays the Blank Cover
   * ("MD & MKT Dashboard") on the right workspace.
   */
  const handleParentClick = (node: ErpNavNode) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(node.id)) {
        next.delete(node.id);
      } else {
        next.add(node.id);
      }
      return next;
    });
    selectNavNode(currentModuleId, node.id);
  };

  const handleLeafSelect = (nodeId: string) => {
    setClickedNodeId(nodeId);
    selectNavNode(currentModuleId, nodeId);
    onCloseMobile();
  };

  const renderNavTree = (nodes: ErpNavNode[], depth: 1 | 2 | 3 = 1): React.ReactNode => {
    const visibleNodes = nodes.filter((node) => isNavNodeAllowed(node, allowedSet, allowedNavSet));
    let lastSection: string | undefined;

    return visibleNodes.map((node, idx) => {
      const showSectionHeader =
        depth === 1 && Boolean(node.section) && node.section !== lastSection;
      if (depth === 1 && node.section) {
        lastSection = node.section;
      }

      const sectionHeaderEl = showSectionHeader ? (
        <div
          className={`px-3.5 ${
            idx === 0 ? 'pt-1' : 'pt-3.5 mt-2 border-t border-[#5A3A22]/60 dark:border-slate-800/80'
          } pb-1 text-[10px] font-bold uppercase tracking-wider text-[#D4A017]/85 dark:text-slate-400 select-none truncate`}
        >
          {node.section}
        </div>
      ) : null;

      const Icon = node.icon;
      const hasChildren = Boolean(node.children && node.children.length > 0);
      const isExpanded = expandedIds.has(node.id);
      const isActive = activeNavId === node.id && activeMenu !== 'seting';
      const labelText = tNav(node.id, node.label);

      const paddingLeftClass =
        depth === 1 ? 'pl-4' : depth === 2 ? 'pl-8' : 'pl-11';

      if (hasChildren) {
        const parentBadgeCount =
          (node.id === 'crm-cs-chatbot' || node.id === 'crm-cs') && !isExpanded
            ? totalChatbotBadgeCount
            : 0;

        return (
          <React.Fragment key={node.id}>
            {sectionHeaderEl}
            <div className="space-y-0.5">
              <button
                type="button"
                onClick={() => handleParentClick(node)}
                aria-expanded={isExpanded}
                className={`relative w-full flex items-center justify-between gap-2 ${paddingLeftClass} pr-3.5 py-2.5 text-[13px] transition-all duration-150 rounded-xl ${
                  isActive
                    ? 'bg-[#5A3A22] text-white font-semibold dark:bg-[#F9A602]/25 dark:text-white'
                    : 'font-medium text-[#F5ECD9] hover:bg-[#5A3A22]/75 hover:text-white dark:text-slate-300 dark:hover:bg-slate-800/75 dark:hover:text-white'
                }`}
              >
                {isActive && (
                  <span
                    className="absolute left-0 top-2 bottom-2 w-[3px] rounded-r-full bg-[#D4A017] dark:bg-[#F9A602]"
                    aria-hidden="true"
                  />
                )}
                <span className="flex items-center gap-2.5 min-w-0">
                  <Icon
                    className={`w-4 h-4 shrink-0 ${
                      isActive
                        ? 'text-[#D4A017] dark:text-[#F9A602]'
                        : 'text-[#D4A017]/80 dark:text-slate-400'
                    }`}
                  />
                  <span className="truncate">{labelText}</span>
                </span>
                <span className="flex items-center gap-1.5 shrink-0">
                  {parentBadgeCount > 0 && (
                    <span className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1 rounded-full text-[10px] font-mono-num font-bold bg-rose-600 text-white">
                      {parentBadgeCount}
                    </span>
                  )}
                  {isExpanded ? (
                    <ChevronDown className="w-3.5 h-3.5 text-[#D4A017] dark:text-slate-400" />
                  ) : (
                    <ChevronRight className="w-3.5 h-3.5 text-[#E5D3B3]/70 dark:text-slate-500" />
                  )}
                </span>
              </button>

              {isExpanded && node.children && (
                <div className="space-y-0.5 mt-0.5">
                  {renderNavTree(node.children, Math.min(depth + 1, 3) as 1 | 2 | 3)}
                </div>
              )}
            </div>
          </React.Fragment>
        );
      }

      const isNodePending =
        clickedNodeId === node.id ||
        (isNavigating && pendingNavTarget?.nodeId === node.id) ||
        (isActive &&
          (suspenseLoadingCount > 0 ||
            activeLoadingKeys.includes(node.id as MasterSubmenuCacheKey)));

      const channelBadgeCount = node.chatbotChannel
        ? channelBadgeCounts[node.chatbotChannel]
        : 0;

      const iconColorClass = isActive
        ? 'text-[#F9A602] dark:text-[#1A1200]'
        : node.chatbotChannel
          ? node.chatbotChannel === 'whatsapp'
            ? 'text-emerald-400'
            : node.chatbotChannel === 'instagram'
              ? 'text-pink-400'
              : node.chatbotChannel === 'facebook'
                ? 'text-sky-400'
                : 'text-cyan-300'
          : 'text-[#E5D3B3]/80 dark:text-slate-400';

      return (
        <React.Fragment key={node.id}>
          {sectionHeaderEl}
          <button
            type="button"
            onClick={() => handleLeafSelect(node.id)}
            className={`relative w-full flex items-center justify-between gap-2 ${paddingLeftClass} pr-3.5 py-2.5 text-[13px] transition-all duration-150 rounded-xl ${
              isActive
                ? 'bg-[#5A3A22] text-white font-semibold shadow-xs dark:bg-[#F9A602] dark:text-[#1A1200] dark:shadow-sm dark:shadow-indigo-500/25'
                : 'font-medium text-[#F5ECD9]/90 hover:bg-[#5A3A22]/70 hover:text-white dark:text-slate-300 dark:hover:bg-slate-800/75 dark:hover:text-white'
            }`}
          >
            {isActive && (
              <span
                className="absolute left-0 top-2 bottom-2 w-[3.5px] rounded-r-full bg-[#F9A602] dark:bg-[#1A1200]/75"
                aria-hidden="true"
              />
            )}
            <span className="flex items-center gap-2.5 min-w-0">
              <Icon className={`w-4 h-4 shrink-0 ${iconColorClass}`} />
              <span className="truncate">{labelText}</span>
            </span>
            <span className="flex items-center gap-1.5 shrink-0">
              {channelBadgeCount > 0 && (
                <span
                  className={`inline-flex items-center justify-center min-w-[19px] h-[19px] px-1.5 rounded-full text-[10px] font-mono-num font-bold ${
                    isActive
                      ? 'bg-[#F9A602] text-[#1A1200] dark:bg-[#1A1200] dark:text-[#F9A602]'
                      : 'bg-rose-600 text-white'
                  }`}
                >
                  {channelBadgeCount}
                </span>
              )}
              {isNodePending && (
                <Loader2
                  className="w-3.5 h-3.5 animate-spin shrink-0 text-[#F9A602] dark:text-[#1A1200]"
                  aria-label={t('loading')}
                />
              )}
            </span>
          </button>
        </React.Fragment>
      );
    });
  };

  const sidebarContent = (
    <div className="flex flex-col h-full bg-[#3B2314] dark:bg-[#0F172A] border-r border-[#2B190E] dark:border-slate-800 text-[#FAF6EF] dark:text-slate-100">
      {/* Clean Top Brand Logo Only — Click returns to Main Menu */}
      <div className="flex items-center justify-between gap-2 px-4 py-4 border-b border-[#5A3A22]/80 dark:border-slate-800">
        <button
          type="button"
          onClick={() => {
            returnToLauncher();
            onCloseMobile();
          }}
          title={t('openMainMenu')}
          className="flex items-center gap-2.5 min-w-0 text-left group focus:outline-none"
        >
          <ErpBrandLogo variant="sidebar-dark" className="w-9 h-9 text-sm" />
          <div className="min-w-0">
            <div className="font-display text-sm font-bold tracking-tight text-[#FAF6EF] dark:text-white group-hover:text-[#F5D061] dark:group-hover:text-indigo-300 transition-colors truncate">
              {t('brandTitle')}
            </div>
            <div className="text-[10px] font-semibold uppercase tracking-wider text-[#D4A017] dark:text-indigo-400 truncate mt-0.5">
              {modText.title}
            </div>
          </div>
        </button>

        <button
          type="button"
          onClick={onCloseMobile}
          className="p-1.5 rounded-lg lg:hidden text-[#E5D3B3] hover:bg-[#5A3A22] dark:text-slate-400 dark:hover:bg-slate-800"
          aria-label="Close sidebar"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Contextual Active Module Submenu Tree */}
      <nav
        className="flex-1 overflow-y-auto px-2.5 py-3 space-y-1"
        aria-label={modText.title}
      >
        {renderNavTree(moduleConfig.nodes, 1)}

        {activeMenu === 'seting' && (
          <div className="pt-2 mt-2 border-t border-[#5A3A22]/80 dark:border-slate-800">
            <button
              type="button"
              onClick={() => {
                setActiveMenu('seting');
                onCloseMobile();
              }}
              className="relative w-full flex items-center gap-2.5 pl-4 pr-3.5 py-2.5 text-[13px] rounded-xl bg-[#5A3A22] text-white font-semibold dark:bg-[#F9A602] dark:text-white"
            >
              <span
                className="absolute left-0 top-2 bottom-2 w-[3.5px] rounded-r-full bg-[#D4A017] dark:bg-white/90"
                aria-hidden="true"
              />
              <Settings className="w-4 h-4 shrink-0 text-[#D4A017] dark:text-white" />
              <span className="truncate">{t('settingsAccess')}</span>
            </button>
          </div>
        )}
      </nav>
    </div>
  );

  return (
    <>
      {/* Desktop Contextual Sticky Sidebar with smooth slide/width transition */}
      <aside
        className={`hidden lg:block shrink-0 lg:sticky lg:top-[53px] lg:h-[calc(100vh-53px)] z-20 no-print transition-all duration-200 ease-out overflow-hidden ${
          desktopOpen ? 'w-[252px] opacity-100' : 'w-0 opacity-0 pointer-events-none'
        }`}
      >
        <div className="w-[252px] h-full">{sidebarContent}</div>
      </aside>

      {/* Mobile Drawer Overlay */}
      {mobileOpen && (
        <div className="fixed inset-0 z-40 lg:hidden flex no-print">
          <div
            className="fixed inset-0 bg-slate-950/50 backdrop-blur-[1px]"
            onClick={onCloseMobile}
          />
          <div className="relative z-50 w-[264px] max-w-[82vw] h-full shadow-2xl">
            {sidebarContent}
          </div>
        </div>
      )}
    </>
  );
};
