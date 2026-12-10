import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Menu,
  Store,
  Settings,
  LogOut,
  ChevronDown,
  Sun,
  Moon,
  CalendarRange,
  Maximize2,
  Minimize2,
  Loader2,
  RefreshCw,
  LayoutGrid,
  ChevronRight,
  Check,
  Bell,
  AlertTriangle,
  MessageCircle,
  CheckCircle2,
  CloudUpload,
  Eye,
} from 'lucide-react';
import { isViewOnlyPermissions } from '../../utils/permissionUtils';
import {
  encodeSelectedBranchIds,
  formatBranchSelectionLabel,
  isAllBranchesSelected,
  parseSelectedBranchIds,
} from '../../utils/branchFilter';
import { hydrateTagProductRulesFromApi } from '../../utils/tagProductRules';
import { globalLoading, GlobalLoaderMode } from '../../utils/globalLoading';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useMasterCache } from '../../context/MasterCacheContext';
import { useChatbot } from '../../context/ChatbotContext';
import { useLanguage } from '../../context/LanguageContext';
import { AvatarThumb } from '../common/ProductThumb';
import { MANAGER_AVATAR_PATH } from '../../data/seedData';
import {
  ERP_MODULES,
  ErpNavNode,
  MainModuleId,
  findNavNodeById,
  findNavTrailById,
  getEffectiveAllowedNavSet,
  isModuleAccessible,
  isNavNodeAllowed,
} from '../../data/erpNavigation';
import { SingleCalendarRangePicker } from '../common/SingleCalendarRangePicker';
import { ErpBrandLogo, ModuleLauncherIcon } from '../common/ModuleIcons';

interface TopBarProps {
  onToggleSidebar: () => void;
  sidebarVisible: boolean;
  isLauncher: boolean;
}

const NineDotsGridIcon: React.FC<{ className?: string }> = ({ className = 'w-4 h-4' }) => (
  <svg viewBox="0 0 16 16" fill="currentColor" className={className} aria-hidden="true">
    <circle cx="2.5" cy="2.5" r="1.4" />
    <circle cx="8" cy="2.5" r="1.4" />
    <circle cx="13.5" cy="2.5" r="1.4" />
    <circle cx="2.5" cy="8" r="1.4" />
    <circle cx="8" cy="8" r="1.4" />
    <circle cx="13.5" cy="8" r="1.4" />
    <circle cx="2.5" cy="13.5" r="1.4" />
    <circle cx="8" cy="13.5" r="1.4" />
    <circle cx="13.5" cy="13.5" r="1.4" />
  </svg>
);

export const TopBar: React.FC<TopBarProps> = ({
  onToggleSidebar,
  sidebarVisible,
  isLauncher,
}) => {
  const {
    activeMenu,
    activeModule,
    activeNavId,
    isNavigating,
    isSyncingToServer,
    accessibleBranches,
    products,
    currentUser,
    getRoleLabel,
    logoutAppUser,
    filters,
    dateBounds,
    settings,
    calendarComparisonMode,
    setCalendarComparisonMode,
    updateSettings,
    setSelectedBranchId,
    setCustomDateRange,
    setActiveMenu,
    openModule,
    selectNavNode,
    returnToLauncher,
    pushToast,
    isRefreshingWorkspace,
    refreshWorkspaceData,
  } = useRetailStore();
  const { isAnyMasterLoading, suspenseLoadingCount } = useMasterCache();
  const { totalChatbotBadgeCount } = useChatbot();
  const { language, setLanguage, t, tModule, tNav } = useLanguage();
  const isGlobalViewLoading = isNavigating || isAnyMasterLoading || suspenseLoadingCount > 0;

  const [userMenuOpen, setUserMenuOpen] = useState(false);
  const [launcherSwitcherOpen, setLauncherSwitcherOpen] = useState(false);
  const [switcherExpandedIds, setSwitcherExpandedIds] = useState<Set<string>>(() => new Set());
  const [alertsOpen, setAlertsOpen] = useState(false);
  const [branchMenuOpen, setBranchMenuOpen] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [isGlobalRefreshing, setIsGlobalRefreshing] = useState(false);
  const [loaderMode, setLoaderMode] = useState<GlobalLoaderMode>(() => globalLoading.getMode());

  useEffect(() => {
    return globalLoading.subscribe((snap) => {
      setLoaderMode(snap.mode);
    });
  }, []);
  const userMenuRef = useRef<HTMLDivElement | null>(null);
  const switcherRef = useRef<HTMLDivElement | null>(null);
  const alertsRef = useRef<HTMLDivElement | null>(null);
  const branchMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    const syncFullscreen = () => {
      setIsFullscreen(Boolean(document.fullscreenElement));
    };
    syncFullscreen();
    document.addEventListener('fullscreenchange', syncFullscreen);
    return () => document.removeEventListener('fullscreenchange', syncFullscreen);
  }, []);

  useEffect(() => {
    if (!userMenuOpen && !launcherSwitcherOpen && !branchMenuOpen && !alertsOpen) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (userMenuRef.current && !userMenuRef.current.contains(target)) {
        setUserMenuOpen(false);
      }
      if (switcherRef.current && !switcherRef.current.contains(target)) {
        setLauncherSwitcherOpen(false);
      }
      if (alertsRef.current && !alertsRef.current.contains(target)) {
        setAlertsOpen(false);
      }
      if (branchMenuRef.current && !branchMenuRef.current.contains(target)) {
        setBranchMenuOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setUserMenuOpen(false);
        setLauncherSwitcherOpen(false);
        setAlertsOpen(false);
        setBranchMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [userMenuOpen, launcherSwitcherOpen, branchMenuOpen, alertsOpen]);

  const handleToggleFullscreen = async () => {
    try {
      if (!document.fullscreenElement) {
        await document.documentElement.requestFullscreen();
      } else {
        await document.exitFullscreen();
      }
    } catch {
      // Ignore browser fullscreen permission restrictions cleanly
    }
  };

  // Smart Alerts calculation
  const lowStockCount = useMemo(() => {
    const threshold = settings.lowStockThreshold || 15;
    let cnt = 0;
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      if (p.status === 'Inactive') continue;
      const vals = Object.values(p.stockByBranch ?? {});
      if (vals.length === 0) continue;
      const total = vals.reduce((s, v) => s + (Number(v) || 0), 0);
      if (total > 0 && total <= (p.minStock || threshold)) cnt++;
    }
    return cnt;
  }, [products, settings.lowStockThreshold]);

  const totalAlertCount =
    (totalChatbotBadgeCount > 0 ? 1 : 0) +
    (lowStockCount > 0 ? 1 : 0) +
    (isSyncingToServer ? 1 : 0);

  const displayName = currentUser?.fullName || 'Pengguna';
  const usernameTag = currentUser ? `@${currentUser.username}` : '';
  const roleTitle = currentUser ? getRoleLabel(currentUser.role) : '';
  const allowedMenus = currentUser?.permissions.allowedMenus ?? [];
  const allowedNavIds = currentUser?.permissions.allowedNavIds;
  const canOpenSeting =
    allowedMenus.includes('seting') ||
    (Array.isArray(allowedNavIds) && allowedNavIds.includes('seting'));
  const isSingleBranchRestricted =
    Boolean(currentUser?.permissions?.allowedBranchIds?.length) &&
    accessibleBranches.length === 1;

  const accessibleBranchIds = accessibleBranches.map((b) => b.id);
  const allBranchesLabel = currentUser?.permissions?.allowedBranchIds?.length
    ? `${t('allAccessStores')} (${accessibleBranches.length})`
    : t('allStores');
  const isAllBranchChecked = isAllBranchesSelected(filters.selectedBranchId);
  const selectedBranchIdSet = new Set(
    isAllBranchChecked
      ? accessibleBranchIds
      : parseSelectedBranchIds(filters.selectedBranchId)
  );
  const selectedBranchCount = isAllBranchChecked
    ? accessibleBranches.length
    : accessibleBranches.filter((b) => selectedBranchIdSet.has(b.id)).length;
  const branchButtonLabel = formatBranchSelectionLabel(
    accessibleBranches,
    filters.selectedBranchId,
    { allLabel: allBranchesLabel, compact: true }
  );
  const branchButtonTitle = formatBranchSelectionLabel(
    accessibleBranches,
    filters.selectedBranchId,
    { allLabel: allBranchesLabel, compact: false, maxNames: 10 }
  );

  const handleToggleBranchItem = (branchId: string) => {
    if (isSingleBranchRestricted) return;
    const nextIds = new Set(
      isAllBranchChecked
        ? accessibleBranchIds
        : parseSelectedBranchIds(filters.selectedBranchId)
    );
    if (nextIds.has(branchId)) {
      nextIds.delete(branchId);
    } else {
      nextIds.add(branchId);
    }
    setSelectedBranchId(encodeSelectedBranchIds(Array.from(nextIds), accessibleBranchIds));
  };

  const handleSelectOnlyBranch = (branchId: string) => {
    if (isSingleBranchRestricted) return;
    setSelectedBranchId(encodeSelectedBranchIds([branchId], accessibleBranchIds));
  };

  const handleSelectAllBranches = () => {
    if (isSingleBranchRestricted) return;
    setSelectedBranchId('all');
  };

  // Breadcrumb segments
  const activeNode =
    activeModule && activeNavId ? findNavNodeById(activeModule, activeNavId) : null;
  const activeTrail =
    activeModule && activeNavId ? findNavTrailById(activeModule, activeNavId) : [];

  const breadcrumbItems = useMemo<
    Array<{ key: string; label: string; onClick: () => void }>
  >(() => {
    if (isLauncher) {
      return [{ key: 'launcher', label: t('mainMenu'), onClick: returnToLauncher }];
    }
    if (activeMenu === 'seting') {
      return [
        {
          key: 'mod-master',
          label: tModule('master').title,
          onClick: () => openModule('master'),
        },
        {
          key: 'seting',
          label: t('settingsAccess'),
          onClick: () => setActiveMenu('seting'),
        },
      ];
    }
    if (activeModule) {
      const items: Array<{ key: string; label: string; onClick: () => void }> = [
        {
          key: `mod-${activeModule}`,
          label: tModule(activeModule).title,
          onClick: () => openModule(activeModule),
        },
      ];
      if (activeTrail.length === 1) {
        const secLabel = activeTrail[0].sectionBreadcrumb || activeTrail[0].section;
        if (secLabel) {
          items.push({
            key: `sec-${activeModule}-${secLabel}`,
            label: secLabel,
            onClick: () => openModule(activeModule),
          });
        }
      }
      for (const tr of activeTrail) {
        items.push({
          key: `nav-${tr.id}`,
          label: tNav(tr.id, tr.label),
          onClick: () => selectNavNode(activeModule, tr.id),
        });
      }
      return items;
    }
    return [{ key: 'launcher', label: t('mainMenu'), onClick: returnToLauncher }];
  }, [
    isLauncher,
    activeMenu,
    activeModule,
    activeTrail,
    t,
    tModule,
    tNav,
    returnToLauncher,
    openModule,
    selectNavNode,
    setActiveMenu,
  ]);

  const showDataFilters =
    !isLauncher &&
    (!activeNode || (!activeNode.children?.length && Boolean(activeNode.targetMenu))) &&
    (activeMenu === 'sales-perform' ||
      activeMenu === 'report-spd-std-apc' ||
      activeMenu === 'report-gm' ||
      activeMenu === 'report-stok' ||
      activeMenu === 'monitoring-upload' ||
      activeMenu === 'ai-analisis');

  const handleGlobalRefresh = async () => {
    if (isGlobalRefreshing || isRefreshingWorkspace) return;
    setIsGlobalRefreshing(true);
    try {
      await globalLoading.track(t('loading'), async (setProgress) => {
        setProgress(25);
        await refreshWorkspaceData({ silent: true });
        setProgress(75);
        await hydrateTagProductRulesFromApi();
        setProgress(96);
      });
      pushToast(language === 'en' ? 'Dashboard data refreshed' : 'Data dashboard diperbarui');
    } finally {
      window.setTimeout(() => setIsGlobalRefreshing(false), 260);
    }
  };

  const accessibleModules = ERP_MODULES.filter((mod) =>
    isModuleAccessible(mod.id, allowedMenus, allowedNavIds)
  );
  const allowedMenuSet = useMemo(() => new Set(allowedMenus), [allowedMenus]);
  const effectiveAllowedNavSet = useMemo(
    () => getEffectiveAllowedNavSet(currentUser?.permissions),
    [currentUser]
  );

  const toggleSwitcherKey = (key: string) => {
    setSwitcherExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const renderSwitcherSubTree = (
    moduleId: MainModuleId,
    nodes: ErpNavNode[],
    depth: 1 | 2 | 3 = 1
  ): React.ReactNode => {
    const visibleNodes = nodes.filter((node) =>
      isNavNodeAllowed(node, allowedMenuSet, effectiveAllowedNavSet)
    );
    let lastSection: string | undefined;

    return visibleNodes.map((node, idx) => {
      const Icon = node.icon;
      const hasChildren = Boolean(node.children && node.children.length > 0);
      const expandKey = `node:${moduleId}:${node.id}`;
      const isExpanded = switcherExpandedIds.has(expandKey);
      const isActiveLeaf =
        !hasChildren && !isLauncher && activeModule === moduleId && activeNavId === node.id;
      const label = tNav(node.id, node.label);

      const padClass = depth === 1 ? 'pl-9' : depth === 2 ? 'pl-13' : 'pl-16';
      const showSectionHeading =
        depth === 1 && Boolean(node.section) && node.section !== lastSection;
      if (depth === 1 && node.section) {
        lastSection = node.section;
      }

      const sectionEl = showSectionHeading ? (
        <div
          className={`pl-9 pr-3 ${
            idx > 0 ? 'mt-2 pt-1.5 border-t border-[#ECE4D3] dark:border-slate-800/80' : 'mt-1'
          } pb-0.5 text-[10px] font-bold uppercase tracking-wider text-[#9A7B4F] dark:text-slate-500 select-none`}
        >
          {node.section}
        </div>
      ) : null;

      if (hasChildren && node.children) {
        return (
          <React.Fragment key={node.id}>
            {sectionEl}
            <div className="space-y-0.5">
              <button
                type="button"
                onClick={() => toggleSwitcherKey(expandKey)}
                aria-expanded={isExpanded}
                className={`w-full flex items-center justify-between gap-2 ${padClass} pr-3 py-1.5 rounded-lg text-xs font-medium text-[#5A3A22] dark:text-slate-300 hover:bg-[#FAF6EF] dark:hover:bg-slate-800/80 transition-colors text-left`}
              >
                <span className="flex items-center gap-2 min-w-0">
                  <Icon className="w-3.5 h-3.5 shrink-0 text-[#B8860B] dark:text-indigo-400" />
                  <span className="truncate">{label}</span>
                </span>
                {isExpanded ? (
                  <ChevronDown className="w-3.5 h-3.5 text-[#8C6D46] dark:text-slate-400 shrink-0" />
                ) : (
                  <ChevronRight className="w-3.5 h-3.5 text-[#8C6D46] dark:text-slate-500 shrink-0" />
                )}
              </button>
              {isExpanded && (
                <div className="space-y-0.5">
                  {renderSwitcherSubTree(
                    moduleId,
                    node.children,
                    Math.min(depth + 1, 3) as 1 | 2 | 3
                  )}
                </div>
              )}
            </div>
          </React.Fragment>
        );
      }

      return (
        <React.Fragment key={node.id}>
          {sectionEl}
          <button
            type="button"
            onClick={() => {
              setLauncherSwitcherOpen(false);
              selectNavNode(moduleId, node.id);
            }}
            className={`w-full flex items-center gap-2 ${padClass} pr-3 py-1.5 rounded-lg text-xs transition-colors text-left ${
              isActiveLeaf
                ? 'bg-[#3B2314] text-[#F5D061] font-semibold dark:bg-[#F9A602] dark:text-white'
                : 'text-[#3B2314] dark:text-slate-200 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 font-medium'
            }`}
          >
            <Icon
              className={`w-3.5 h-3.5 shrink-0 ${
                isActiveLeaf
                  ? 'text-[#D4A017] dark:text-white'
                  : 'text-[#8C6D46] dark:text-slate-400'
              }`}
            />
            <span className="truncate">{label}</span>
          </button>
        </React.Fragment>
      );
    });
  };

  return (
    <header className="relative sticky top-0 z-30 bg-[#DDD5B8] dark:bg-[#0F172A]/95 dark:backdrop-blur-sm border-b border-[#C9C09D] dark:border-slate-800 px-3 sm:px-4 lg:px-5 py-2 no-print">
      <div className="flex flex-wrap xl:flex-nowrap items-center justify-between gap-2">
        {/* Left Zone: Hamburger (when in module) + Logo/Title + Breadcrumb */}
        <div className="flex items-center gap-1.5 sm:gap-2 min-w-0 flex-1 overflow-hidden">
          {!isLauncher && (
            <button
              type="button"
              onClick={onToggleSidebar}
              title={sidebarVisible ? t('toggleSidebarHide') : t('toggleSidebarShow')}
              aria-label={sidebarVisible ? t('toggleSidebarHide') : t('toggleSidebarShow')}
              className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-200 hover:bg-[#CEC4A3] dark:hover:bg-slate-800 transition-colors shrink-0"
            >
              <Menu className="w-4 h-4" />
            </button>
          )}

          <button
            type="button"
            onClick={returnToLauncher}
            title={t('openMainMenu')}
            className="flex items-center gap-2 min-w-0 shrink-0 text-left hover:opacity-85 transition-opacity"
          >
            <ErpBrandLogo className="w-7 h-7 text-xs" />
            <span className="font-display text-sm sm:text-[15px] font-bold tracking-tight text-[#5C4E0E] dark:text-white truncate">
              {t('brandTitle')}
            </span>
          </button>

          {/* Active Breadcrumb */}
          <nav
            aria-label="Breadcrumb"
            className={`items-center gap-1 min-w-0 pl-2 border-l border-[#C9C09D] dark:border-slate-800 text-xs ${
              showDataFilters && filters.dateRangePreset === 'custom'
                ? 'hidden 2xl:flex'
                : 'hidden sm:flex'
            }`}
          >
            {breadcrumbItems.map((item, idx) => {
              const isLast = idx === breadcrumbItems.length - 1;
              return (
                <React.Fragment key={item.key}>
                  {idx > 0 && (
                    <ChevronRight
                      className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-500 shrink-0"
                      aria-hidden="true"
                    />
                  )}
                  <button
                    type="button"
                    onClick={item.onClick}
                    title={item.label}
                    className={`truncate rounded-md px-1 py-0.5 transition-colors cursor-pointer ${
                      isLast
                        ? 'font-semibold text-[#5C4E0E] dark:text-white hover:bg-[#CEC4A3]/60 dark:hover:bg-slate-800 max-w-[200px]'
                        : 'font-medium text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white hover:bg-[#CEC4A3]/60 dark:hover:bg-slate-800 max-w-[130px]'
                    }`}
                  >
                    {item.label}
                  </button>
                </React.Fragment>
              );
            })}
            {isGlobalViewLoading && (
              <span
                className="inline-flex items-center gap-1 ml-1.5 text-[11px] font-medium text-[#7A6A22] dark:text-indigo-300 shrink-0"
                aria-live="polite"
              >
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                <span className="hidden md:inline">{t('loading')}</span>
              </span>
            )}
          </nav>
        </div>

        {/* Right Zone */}
        <div className="ml-auto flex flex-wrap items-center justify-end gap-1.5 shrink-0">
          {/* Always-Visible Global Refresh Button across ALL menus */}
          <button
            type="button"
            onClick={handleGlobalRefresh}
            disabled={isGlobalRefreshing || isRefreshingWorkspace}
            title={t('refreshData')}
            aria-label={t('refreshData')}
            className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-[#C9C09D] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EAE3CB] dark:hover:bg-slate-700 transition-colors cursor-pointer disabled:opacity-70 shrink-0"
          >
            <RefreshCw
              className={`w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 ${
                isGlobalRefreshing || isRefreshingWorkspace ? 'animate-spin' : ''
              }`}
            />
            <span className="hidden md:inline">
              {isGlobalRefreshing || isRefreshingWorkspace ? t('loading') : 'Refresh'}
            </span>
          </button>

          {showDataFilters && (
            <>
              {/* Multi-Select Branch Selector */}
              <div ref={branchMenuRef} className="relative flex items-center">
                <button
                  type="button"
                  disabled={isSingleBranchRestricted}
                  onClick={() => setBranchMenuOpen((v) => !v)}
                  title={branchButtonTitle}
                  aria-haspopup="listbox"
                  aria-expanded={branchMenuOpen}
                  className={`inline-flex items-center gap-1.5 pl-2.5 pr-2 py-1 max-w-[155px] text-xs font-medium rounded-lg border transition-colors whitespace-nowrap disabled:opacity-80 disabled:cursor-not-allowed cursor-pointer ${
                    branchMenuOpen
                      ? 'border-[#7A6A22] dark:border-[#F9A602] ring-2 ring-[#7A6A22]/25 dark:ring-[#F9A602]/30 bg-[#FAF6EF] dark:bg-slate-800 text-[#5C4E0E] dark:text-white'
                      : 'border-[#C9C09D] dark:border-slate-700 bg-[#FAF6EF] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EAE3CB] dark:hover:bg-slate-700/90'
                  }`}
                >
                  <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
                  <span className="truncate">{branchButtonLabel}</span>
                  {!isAllBranchChecked && selectedBranchCount > 1 && (
                    <span className="inline-flex items-center justify-center min-w-[18px] h-[16px] px-1 rounded text-[10px] font-bold font-mono-num bg-[#7A6A22] dark:bg-[#F9A602] text-white shrink-0">
                      {selectedBranchCount}
                    </span>
                  )}
                  <ChevronDown
                    className={`w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0 transition-transform ${
                      branchMenuOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {branchMenuOpen && !isSingleBranchRestricted && (
                  <div
                    role="listbox"
                    aria-multiselectable="true"
                    className="absolute left-0 sm:left-auto sm:right-0 top-full mt-1.5 w-64 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-xl py-1.5 z-50"
                  >
                    <div className="px-2 pb-1.5 mb-1 border-b border-[#EFE9D4] dark:border-slate-800">
                      <button
                        type="button"
                        onClick={handleSelectAllBranches}
                        className={`w-full flex items-center justify-between gap-2 px-2 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                          isAllBranchChecked
                            ? 'bg-[#FAF6EF] dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-200'
                            : 'text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF6EF] dark:hover:bg-slate-800'
                        }`}
                      >
                        <span className="flex items-center gap-2 min-w-0">
                          <span
                            className={`w-4 h-4 rounded flex items-center justify-center border transition-colors shrink-0 ${
                              isAllBranchChecked
                                ? 'bg-[#7A6A22] border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602] text-white'
                                : 'border-[#C9C09D] dark:border-slate-600 bg-white dark:bg-slate-800'
                            }`}
                          >
                            {isAllBranchChecked && <Check className="w-3 h-3 stroke-[2.75]" />}
                          </span>
                          <span className="truncate">{allBranchesLabel}</span>
                        </span>
                        <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                          {selectedBranchCount}/{accessibleBranches.length}
                        </span>
                      </button>
                    </div>

                    <div className="max-h-64 overflow-y-auto px-2 space-y-0.5">
                      {accessibleBranches.map((b) => {
                        const checked = selectedBranchIdSet.has(b.id);
                        return (
                          <div
                            key={b.id}
                            className={`group flex items-center justify-between gap-1.5 rounded-lg transition-colors ${
                              checked
                                ? 'bg-[#FAF6EF]/80 dark:bg-slate-800/80'
                                : 'hover:bg-[#FAF6EF]/60 dark:hover:bg-slate-800/50'
                            }`}
                          >
                            <button
                              type="button"
                              role="option"
                              aria-selected={checked}
                              onClick={() => handleToggleBranchItem(b.id)}
                              className="flex-1 min-w-0 flex items-center gap-2 px-2 py-1.5 text-left text-xs text-[#5C4E0E] dark:text-slate-200"
                            >
                              <span
                                className={`w-4 h-4 rounded flex items-center justify-center border transition-colors shrink-0 ${
                                  checked
                                    ? 'bg-[#7A6A22] border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602] text-white'
                                    : 'border-[#C9C09D] dark:border-slate-600 bg-white dark:bg-slate-800'
                                }`}
                              >
                                {checked && <Check className="w-3 h-3 stroke-[2.75]" />}
                              </span>
                              <span
                                className={`truncate ${
                                  checked ? 'font-semibold text-[#5C4E0E] dark:text-white' : 'font-medium'
                                }`}
                              >
                                {b.name}
                              </span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleSelectOnlyBranch(b.id)}
                              className="opacity-0 group-hover:opacity-100 focus:opacity-100 mr-1.5 px-1.5 py-0.5 rounded text-[10px] font-semibold text-[#7A6A22] dark:text-indigo-300 hover:bg-[#EAE3CB] dark:hover:bg-indigo-950/70 transition-opacity shrink-0"
                            >
                              {t('onlyThis')}
                            </button>
                          </div>
                        );
                      })}
                    </div>

                    <div className="mt-1.5 pt-1.5 px-2.5 border-t border-[#EFE9D4] dark:border-slate-800 flex items-center justify-between gap-2 text-[11px]">
                      <span className="text-[#7A6A22] dark:text-slate-400 truncate">
                        {isAllBranchChecked
                          ? t('allStoresActive')
                          : `${selectedBranchCount} ${t('storesSelected')}`}
                      </span>
                      <div className="flex items-center gap-1.5 shrink-0">
                        {!isAllBranchChecked && (
                          <button
                            type="button"
                            onClick={handleSelectAllBranches}
                            className="px-2 py-0.5 rounded font-semibold text-[#7A6A22] dark:text-indigo-400 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors"
                          >
                            {t('reset')}
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setBranchMenuOpen(false)}
                          className="px-2.5 py-0.5 rounded-md font-semibold bg-[#7A6A22] dark:bg-[#F9A602] text-white hover:opacity-90 transition-opacity"
                        >
                          {t('done')}
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>

              {/* Unified Period Calendar Range Picker */}
              <SingleCalendarRangePicker
                startDate={dateBounds.startISO}
                endDate={dateBounds.endISO}
                onChangeRange={(s, e) => setCustomDateRange(s, e)}
                locale={language === 'en' ? 'en' : 'id'}
              />

              {/* Global LY Basis Switch: Masehi / Hijriyah */}
              <div
                className="flex items-center p-0.5 rounded-lg bg-[#FAF6EF]/80 dark:bg-slate-800 border border-[#C9C09D] dark:border-slate-700 text-[11px] shrink-0"
                role="group"
                aria-label="LY Calendar Basis"
              >
                <span className="hidden xl:inline-flex items-center gap-1 pl-1.5 pr-1 font-semibold text-[#7A6A22] dark:text-slate-400">
                  <CalendarRange className="w-3 h-3" />
                  <span>LY:</span>
                </span>
                <button
                  type="button"
                  onClick={() => setCalendarComparisonMode('masehi')}
                  className={`px-2 py-0.5 rounded-md font-semibold transition-colors whitespace-nowrap ${
                    calendarComparisonMode === 'masehi'
                      ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:text-white'
                  }`}
                >
                  Masehi
                </button>
                <button
                  type="button"
                  onClick={() => setCalendarComparisonMode('hijriyah')}
                  className={`px-2 py-0.5 rounded-md font-semibold transition-colors whitespace-nowrap ${
                    calendarComparisonMode === 'hijriyah'
                      ? 'bg-emerald-700 dark:bg-emerald-600 text-white'
                      : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:text-white'
                  }`}
                >
                  Hijriyah
                </button>
              </div>
            </>
          )}

          {/* Language Switcher (ID | EN) — instant, zero state reset */}
          <div
            className="inline-flex items-center p-0.5 rounded-lg bg-[#FAF6EF]/85 dark:bg-slate-800 border border-[#C9C09D] dark:border-slate-700 text-[11px] font-bold shrink-0"
            role="group"
            aria-label="Language"
          >
            <button
              type="button"
              onClick={() => setLanguage('id')}
              className={`px-2 py-0.5 rounded-md transition-colors ${
                language === 'id'
                  ? 'bg-[#3B2314] text-[#F9A602] dark:bg-[#F9A602] dark:text-[#1A1200]'
                  : 'text-[#5C4E0E] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
              }`}
            >
              ID
            </button>
            <button
              type="button"
              onClick={() => setLanguage('en')}
              className={`px-2 py-0.5 rounded-md transition-colors ${
                language === 'en'
                  ? 'bg-[#3B2314] text-[#F9A602] dark:bg-[#F9A602] dark:text-[#1A1200]'
                  : 'text-[#5C4E0E] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
              }`}
            >
              EN
            </button>
          </div>

          {/* Smart Alert Bell Popover */}
          <div ref={alertsRef} className="relative">
            <button
              type="button"
              onClick={() => setAlertsOpen((v) => !v)}
              title={t('smartAlertsTitle')}
              aria-label={t('smartAlertsTitle')}
              aria-expanded={alertsOpen}
              className={`relative p-1.5 rounded-lg transition-colors shrink-0 ${
                alertsOpen
                  ? 'bg-[#CEC4A3] dark:bg-slate-800 text-[#5C4E0E] dark:text-white'
                  : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#CEC4A3] dark:hover:bg-slate-800'
              }`}
            >
              <Bell className="w-4 h-4" />
              {totalAlertCount > 0 && (
                <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-rose-600 ring-2 ring-[#DDD5B8] dark:ring-[#0F172A]" />
              )}
            </button>

            {alertsOpen && (
              <div className="absolute right-0 mt-2 w-80 rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-xl py-2 z-50">
                <div className="px-4 py-2 border-b border-[#EFE9D4] dark:border-slate-800">
                  <div className="text-xs font-bold text-[#3B2314] dark:text-white">
                    {t('smartAlertsTitle')}
                  </div>
                  <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    {t('smartAlertsSubtitle')}
                  </div>
                </div>

                <div className="p-2 space-y-1.5 max-h-72 overflow-y-auto">
                  {isSyncingToServer && (
                    <div className="flex items-start gap-2.5 p-2.5 rounded-xl bg-sky-50/80 dark:bg-sky-950/30 border border-sky-200/70 dark:border-sky-800/60">
                      <CloudUpload className="w-4 h-4 text-sky-600 dark:text-sky-400 shrink-0 mt-0.5 animate-pulse" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-sky-900 dark:text-sky-200">
                          {t('smartAlertSync')}
                        </div>
                        <div className="text-[11px] text-sky-700 dark:text-sky-400">
                          {t('smartAlertSyncDesc')}
                        </div>
                      </div>
                    </div>
                  )}

                  {totalChatbotBadgeCount > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        setAlertsOpen(false);
                        selectNavNode('customer-service', 'crm-cs-chatbot-wa');
                      }}
                      className="w-full text-left flex items-start gap-2.5 p-2.5 rounded-xl bg-rose-50/80 dark:bg-rose-950/30 border border-rose-200/70 dark:border-rose-800/60 hover:bg-rose-100/70 dark:hover:bg-rose-950/50 transition-colors"
                    >
                      <MessageCircle className="w-4 h-4 text-rose-600 dark:text-rose-400 shrink-0 mt-0.5" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-rose-900 dark:text-rose-200">
                          {t('smartAlertChatbot')}
                        </div>
                        <div className="text-[11px] text-rose-700 dark:text-rose-400">
                          {totalChatbotBadgeCount} {t('smartAlertChatbotDesc')}
                        </div>
                      </div>
                    </button>
                  )}

                  {lowStockCount > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        setAlertsOpen(false);
                        selectNavNode('analytic-report', 'ar-inventory-stock');
                      }}
                      className="w-full text-left flex items-start gap-2.5 p-2.5 rounded-xl bg-amber-50/80 dark:bg-amber-950/30 border border-amber-200/70 dark:border-amber-800/60 hover:bg-amber-100/70 dark:hover:bg-amber-950/50 transition-colors"
                    >
                      <AlertTriangle className="w-4 h-4 text-amber-600 dark:text-amber-400 shrink-0 mt-0.5" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-amber-900 dark:text-amber-200">
                          {t('smartAlertLowStock')}
                        </div>
                        <div className="text-[11px] text-amber-800 dark:text-amber-400">
                          {lowStockCount.toLocaleString('id-ID')} {t('smartAlertLowStockDesc')}
                        </div>
                      </div>
                    </button>
                  )}

                  {totalAlertCount === 0 && (
                    <div className="flex items-start gap-2.5 p-3 rounded-xl bg-[#FAF6EF] dark:bg-slate-900/70">
                      <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
                      <div>
                        <div className="text-xs font-semibold text-[#3B2314] dark:text-white">
                          {t('smartAlertNormal')}
                        </div>
                        <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-0.5">
                          {t('smartAlertNormalDesc')}
                        </div>
                      </div>
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>

          {/* 9-Dot App Switcher Floating List Popover (does not reset current page on toggle) */}
          <div ref={switcherRef} className="relative">
            <button
              type="button"
              onClick={() => setLauncherSwitcherOpen((v) => !v)}
              title={t('appSwitcherTitle')}
              aria-label={t('appSwitcherTitle')}
              aria-expanded={launcherSwitcherOpen}
              className={`p-1.5 rounded-lg transition-colors shrink-0 ${
                launcherSwitcherOpen
                  ? 'bg-[#CEC4A3] dark:bg-slate-800 text-[#5C4E0E] dark:text-white'
                  : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#CEC4A3] dark:hover:bg-slate-800'
              }`}
            >
              <NineDotsGridIcon className="w-4 h-4" />
            </button>

            {launcherSwitcherOpen && (
              <div className="absolute right-0 mt-2 w-72 rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-xl py-2 z-50">
                <div className="px-3.5 py-1.5 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400 border-b border-[#EFE9D4] dark:border-slate-800">
                  {t('appSwitcherTitle')}
                </div>
                <div className="py-1.5 px-1.5 space-y-0.5 max-h-[68vh] overflow-y-auto">
                  {accessibleModules.map((mod) => {
                    const mt = tModule(mod.id);
                    const isCurrentMod = !isLauncher && activeModule === mod.id;
                    const modExpandKey = `mod:${mod.id}`;
                    const isModExpanded = switcherExpandedIds.has(modExpandKey);

                    return (
                      <div key={mod.id} className="space-y-0.5">
                        <button
                          type="button"
                          onClick={() => toggleSwitcherKey(modExpandKey)}
                          aria-expanded={isModExpanded}
                          className={`w-full flex items-center gap-2.5 px-2.5 py-2 rounded-xl transition-colors text-left ${
                            isCurrentMod || isModExpanded
                              ? 'bg-[#FAF6EF] dark:bg-indigo-950/50 text-[#3B2314] dark:text-indigo-200'
                              : 'hover:bg-[#FAF6EF] dark:hover:bg-slate-800 text-[#3B2314] dark:text-slate-200'
                          }`}
                        >
                          <ModuleLauncherIcon moduleId={mod.id} className="w-7 h-7 shrink-0" />
                          <span className="text-[13px] font-bold truncate flex-1 flex items-center gap-1.5">
                            <span className="truncate">{mt.title}</span>
                            {isCurrentMod && (
                              <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-[#3B2314] text-[#F5D061] dark:bg-[#F9A602] dark:text-white shrink-0">
                                {t('activeBadge')}
                              </span>
                            )}
                          </span>
                          {isModExpanded ? (
                            <ChevronDown className="w-4 h-4 text-[#8C6D46] dark:text-slate-400 shrink-0" />
                          ) : (
                            <ChevronRight className="w-4 h-4 text-[#8C6D46] dark:text-slate-500 shrink-0" />
                          )}
                        </button>

                        {isModExpanded && (
                          <div className="pb-1 space-y-0.5">
                            {renderSwitcherSubTree(mod.id, mod.nodes, 1)}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
                {!isLauncher && (
                  <div className="border-t border-[#EFE9D4] dark:border-slate-800 mt-1 pt-1.5 px-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        setLauncherSwitcherOpen(false);
                        returnToLauncher();
                      }}
                      className="w-full flex items-center gap-2.5 px-2.5 py-2 rounded-xl text-xs font-semibold text-[#5A3A22] dark:text-slate-300 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors"
                    >
                      <LayoutGrid className="w-4 h-4 shrink-0 text-[#D4A017] dark:text-indigo-400" />
                      <span>{t('openMainMenu')}</span>
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Light / Dark Mode Switch */}
          <button
            type="button"
            onClick={() =>
              updateSettings({ themeMode: settings.themeMode === 'dark' ? 'light' : 'dark' })
            }
            title={settings.themeMode === 'dark' ? t('switchToLight') : t('switchToDark')}
            aria-label={settings.themeMode === 'dark' ? t('switchToLight') : t('switchToDark')}
            className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-300 hover:bg-[#CEC4A3] dark:hover:bg-slate-800 transition-colors shrink-0"
          >
            {settings.themeMode === 'dark' ? (
              <Sun className="w-4 h-4" />
            ) : (
              <Moon className="w-4 h-4" />
            )}
          </button>

          {/* Fullscreen Toggle */}
          <button
            type="button"
            onClick={handleToggleFullscreen}
            title={isFullscreen ? t('fullscreenExit') : t('fullscreenEnter')}
            aria-label={isFullscreen ? t('fullscreenExit') : t('fullscreenEnter')}
            className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-300 hover:bg-[#CEC4A3] dark:hover:bg-slate-800 transition-colors shrink-0"
          >
            {isFullscreen ? (
              <Minimize2 className="w-4 h-4" />
            ) : (
              <Maximize2 className="w-4 h-4" />
            )}
          </button>

          {/* Settings Quick Icon on Main Menu */}
          {isLauncher && canOpenSeting && (
            <button
              type="button"
              onClick={() => setActiveMenu('seting')}
              title={t('settingsAccess')}
              aria-label={t('settingsAccess')}
              className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-300 hover:bg-[#CEC4A3] dark:hover:bg-slate-800 transition-colors shrink-0"
            >
              <Settings className="w-4 h-4" />
            </button>
          )}

          {/* Compact Read-Only Indicator for View-Only Accounts */}
          {currentUser && isViewOnlyPermissions(currentUser.permissions) && (
            <span
              title="Akun Anda berstatus Hanya Lihat (View Only) — tidak dapat edit atau import data"
              className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-amber-100/90 dark:bg-amber-950/60 border border-amber-300 dark:border-amber-700 text-[11px] font-bold text-amber-900 dark:text-amber-300 whitespace-nowrap shrink-0"
            >
              <Eye className="w-3 h-3" />
              <span>Hanya Lihat</span>
            </span>
          )}

          {/* User Login Info + Logout Dropdown (User Info lives exclusively in Top Header) */}
          <div
            ref={userMenuRef}
            className="relative pl-1.5 border-l border-[#C9C09D] dark:border-slate-800"
          >
            <button
              type="button"
              onClick={() => setUserMenuOpen((v) => !v)}
              className="flex items-center gap-1.5 px-1.5 py-0.5 rounded-lg hover:bg-[#CEC4A3] dark:hover:bg-slate-800 transition-colors"
              aria-label="User Account Menu"
            >
              <AvatarThumb src={MANAGER_AVATAR_PATH} name={displayName} size="sm" />
              <div className="hidden md:flex flex-col text-left leading-tight max-w-[130px]">
                <span className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 truncate">
                  {displayName}
                </span>
                <span className="text-[10px] font-medium text-[#7A6A22] dark:text-slate-400 truncate">
                  {roleTitle}
                </span>
              </div>
              <ChevronDown className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
            </button>

            {userMenuOpen && (
              <div className="absolute right-0 mt-2 w-60 rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-xl py-2 z-50">
                <div className="px-4 py-2.5 border-b border-[#EFE9D4] dark:border-slate-800">
                  <div className="text-sm font-bold text-[#3B2314] dark:text-white truncate">
                    {displayName}
                  </div>
                  <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5 truncate">
                    <span className="font-mono-num font-semibold text-[#3B2314] dark:text-indigo-400">
                      {usernameTag}
                    </span>{' '}
                    · {roleTitle}
                  </div>
                </div>

                <div className="p-1.5 space-y-1">
                  {/* Opsi Mode Loader: Hanya Saat Klik vs Selalu di Balik Layar */}
                  <button
                    type="button"
                    onClick={() => {
                      const next: GlobalLoaderMode =
                        loaderMode === 'background' ? 'click-only' : 'background';
                      globalLoading.setMode(next);
                      pushToast(
                        next === 'background'
                          ? 'Mode Loader di Balik Layar aktif — proses berjalan tanpa popup layar penuh'
                          : 'Mode Loader Hanya Saat Klik aktif'
                      );
                    }}
                    className="w-full flex items-center justify-between gap-2 px-3 py-2 rounded-xl text-left hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors"
                  >
                    <div className="min-w-0">
                      <div className="text-xs font-semibold text-[#3B2314] dark:text-slate-200">
                        Loader di Balik Layar
                      </div>
                      <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 leading-tight mt-0.5">
                        {loaderMode === 'background'
                          ? 'Aktif: tanpa popup penuh'
                          : 'Standar: hanya saat klik proses'}
                      </div>
                    </div>
                    <span
                      className={`inline-flex items-center w-9 h-5 rounded-full p-0.5 transition-colors shrink-0 ${
                        loaderMode === 'background'
                          ? 'bg-emerald-600'
                          : 'bg-[#D6CCB0] dark:bg-slate-700'
                      }`}
                    >
                      <span
                        className={`w-4 h-4 rounded-full bg-white shadow-xs transition-transform ${
                          loaderMode === 'background' ? 'translate-x-4' : 'translate-x-0'
                        }`}
                      />
                    </span>
                  </button>

                  {canOpenSeting && (
                    <button
                      type="button"
                      onClick={() => {
                        setActiveMenu('seting');
                        setUserMenuOpen(false);
                      }}
                      className="w-full flex items-center gap-2.5 px-3 py-2 rounded-xl text-xs font-medium text-[#3B2314] dark:text-slate-200 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors"
                    >
                      <Settings className="w-4 h-4 text-[#B8860B] dark:text-slate-400" />
                      <span>{t('settingsAccess')}</span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={() => {
                      setUserMenuOpen(false);
                      void logoutAppUser();
                    }}
                    className="w-full flex items-center gap-2.5 px-3 py-2 rounded-xl text-xs font-semibold text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/30 transition-colors"
                  >
                    <LogOut className="w-4 h-4" />
                    <span>{t('logout')}</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {isGlobalViewLoading && (
        <div
          className="absolute inset-x-0 bottom-0 h-[2.5px] overflow-hidden bg-[#C9C09D]/40 dark:bg-slate-800/70 pointer-events-none"
          role="progressbar"
          aria-label={t('loading')}
        >
          <div className="h-full w-1/3 rounded-full bg-[#D4A017] dark:bg-[#F9A602] animate-erp-indeterminate" />
        </div>
      )}
    </header>
  );
};
