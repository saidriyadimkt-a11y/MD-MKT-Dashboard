import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Database,
  Loader2,
  RefreshCw,
  Search,
  Settings,
  X,
} from 'lucide-react';
import { useAuth } from '../../context/AuthContext';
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
  onToggleDesktop: () => void;
  onExpandDesktop: () => void;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

interface FloatingTooltipState {
  label: string;
  subLabel?: string;
  top: number;
  left: number;
}

const SUBITEM_DOT_COLORS = [
  'bg-amber-400 shadow-[0_0_8px_rgba(251,191,36,0.75)]',
  'bg-emerald-400 shadow-[0_0_8px_rgba(52,211,153,0.75)]',
  'bg-pink-400 shadow-[0_0_8px_rgba(244,114,182,0.75)]',
  'bg-sky-400 shadow-[0_0_8px_rgba(56,189,248,0.75)]',
  'bg-violet-400 shadow-[0_0_8px_rgba(167,139,250,0.75)]',
];

function getInitials(fullName?: string, username?: string): string {
  const source = (fullName || username || 'U').trim();
  const parts = source.split(/\s+/).filter(Boolean);
  if (parts.length >= 2) {
    return `${parts[0][0]}${parts[1][0]}`.toUpperCase();
  }
  return source.slice(0, 2).toUpperCase();
}

export const Sidebar: React.FC<SidebarProps> = ({
  desktopOpen,
  onToggleDesktop,
  onExpandDesktop,
  mobileOpen,
  onCloseMobile,
}) => {
  const { dbConnected } = useAuth();
  const {
    activeMenu,
    activeModule,
    activeNavId,
    isNavigating,
    isSyncingToServer,
    pendingNavTarget,
    selectNavNode,
    returnToLauncher,
    setActiveMenu,
    currentUser,
    getRoleLabel,
  } = useRetailStore();
  const { activeLoadingKeys, suspenseLoadingCount } = useMasterCache();
  const { channelBadgeCounts, totalChatbotBadgeCount } = useChatbot();
  const { language, t, tModule, tNav } = useLanguage();
  const isEn = language === 'en';

  const [clickedNodeId, setClickedNodeId] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [tooltip, setTooltip] = useState<FloatingTooltipState | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const pendingFocusSearchRef = useRef(false);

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

  const activeAncestors = useMemo(
    () => new Set(findAncestorIds(currentModuleId, activeNavId)),
    [currentModuleId, activeNavId]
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

  // Clear search when switching modules
  useEffect(() => {
    setSearchQuery('');
  }, [currentModuleId]);

  // Focus search input after expanding from Collapsed Search button or Ctrl/Cmd+K
  useEffect(() => {
    if (desktopOpen && pendingFocusSearchRef.current) {
      pendingFocusSearchRef.current = false;
      const timer = window.setTimeout(() => {
        searchInputRef.current?.focus();
      }, 180);
      return () => window.clearTimeout(timer);
    }
  }, [desktopOpen]);

  // Global Cmd+K / Ctrl+K shortcut for Sidebar Quick Search
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        if (!desktopOpen && window.innerWidth >= 1024) {
          pendingFocusSearchRef.current = true;
          onExpandDesktop();
        } else {
          searchInputRef.current?.focus();
        }
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [desktopOpen, onExpandDesktop]);

  // Dismiss collapsed tooltip when sidebar expands or window scrolls
  useEffect(() => {
    if (desktopOpen) setTooltip(null);
  }, [desktopOpen]);

  const showCollapsedTooltip = useCallback(
    (e: React.MouseEvent<HTMLElement>, label: string, subLabel?: string) => {
      const rect = e.currentTarget.getBoundingClientRect();
      setTooltip({
        label,
        subLabel,
        top: rect.top + rect.height / 2,
        left: rect.right + 12,
      });
    },
    []
  );

  const hideCollapsedTooltip = useCallback(() => {
    setTooltip(null);
  }, []);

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

  // Recursive search filter preserving permission checks
  const normalizedQuery = searchQuery.trim().toLowerCase();
  const filteredNodes = useMemo(() => {
    const filterTree = (nodes: ErpNavNode[]): ErpNavNode[] => {
      const out: ErpNavNode[] = [];
      for (const node of nodes) {
        if (!isNavNodeAllowed(node, allowedSet, allowedNavSet)) continue;
        if (!normalizedQuery) {
          out.push(node);
          continue;
        }
        const label = tNav(node.id, node.label).toLowerCase();
        const rawLabel = node.label.toLowerCase();
        const selfMatches = label.includes(normalizedQuery) || rawLabel.includes(normalizedQuery);
        if (node.children && node.children.length > 0) {
          const matchedChildren = filterTree(node.children);
          if (selfMatches) {
            out.push({
              ...node,
              children: node.children.filter((c) => isNavNodeAllowed(c, allowedSet, allowedNavSet)),
            });
          } else if (matchedChildren.length > 0) {
            out.push({ ...node, children: matchedChildren });
          }
        } else if (selfMatches) {
          out.push(node);
        }
      }
      return out;
    };
    return filterTree(moduleConfig.nodes);
  }, [moduleConfig.nodes, allowedSet, allowedNavSet, normalizedQuery, tNav]);

  // Compute aggregate badge count for a parent node
  const getNodeBadgeCount = useCallback(
    (node: ErpNavNode, isExpanded: boolean): number => {
      if (node.children && node.children.length > 0) {
        if ((node.id === 'crm-cs-chatbot' || node.id === 'crm-cs') && !isExpanded) {
          return totalChatbotBadgeCount;
        }
        return 0;
      }
      return node.chatbotChannel ? channelBadgeCounts[node.chatbotChannel] : 0;
    },
    [channelBadgeCounts, totalChatbotBadgeCount]
  );

  // Render Expanded Glass Navigation Tree with Liquid Cutout Active Tab
  const renderNavTree = (nodes: ErpNavNode[], depth: 1 | 2 | 3 = 1): React.ReactNode => {
    return nodes
      .filter((node) => isNavNodeAllowed(node, allowedSet, allowedNavSet))
      .map((node, index) => {
        const Icon = node.icon;
        const hasChildren = Boolean(node.children && node.children.length > 0);
        const isExpanded = normalizedQuery ? true : expandedIds.has(node.id);
        const isActive = activeNavId === node.id && activeMenu !== 'seting';
        const isAncestorActive = activeAncestors.has(node.id) && activeMenu !== 'seting';
        const labelText = tNav(node.id, node.label);

        if (hasChildren) {
          const parentBadgeCount = getNodeBadgeCount(node, isExpanded);

          return (
            <div key={node.id} className="space-y-1">
              <button
                type="button"
                onClick={() => handleParentClick(node)}
                aria-expanded={isExpanded}
                className={`group flex items-center justify-between gap-2 transition-all duration-300 ease-out cursor-pointer ${
                  depth === 1 ? 'pl-3.5 py-2.5 text-[13px]' : 'pl-4 py-2 text-[12.5px]'
                } ${
                  isActive
                    ? 'w-full glass-sidebar-active-tab pr-4 font-bold'
                    : isAncestorActive
                      ? 'mr-3 w-[calc(100%-0.75rem)] pr-3.5 rounded-full bg-white/[0.15] border border-white/25 text-white font-semibold shadow-xs'
                      : depth === 1
                        ? 'mr-3 w-[calc(100%-0.75rem)] pr-3.5 rounded-full glass-sidebar-pill text-white/90 hover:text-white font-medium'
                        : 'mr-3 w-[calc(100%-0.75rem)] pr-3.5 rounded-2xl glass-sidebar-subpill text-white/85 hover:text-white font-medium'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <Icon
                    className={`w-4 h-4 shrink-0 transition-colors ${
                      isActive
                        ? 'text-[#3B2314] dark:text-[#0F172A]'
                        : isAncestorActive
                          ? 'text-[#F5D061] dark:text-sky-300'
                          : 'text-[#F5D061]/85 dark:text-blue-200/80 group-hover:text-white'
                    }`}
                  />
                  <span className="truncate">{labelText}</span>
                </span>
                <span className="flex items-center gap-1.5 shrink-0">
                  {parentBadgeCount > 0 && (
                    <span className="inline-flex items-center justify-center min-w-[20px] h-[20px] px-1.5 rounded-full text-[10px] font-mono-num font-bold bg-gradient-to-br from-amber-300 to-orange-500 text-slate-950 shadow-xs">
                      {parentBadgeCount}
                    </span>
                  )}
                  <ChevronDown
                    className={`w-3.5 h-3.5 transition-transform duration-200 ${
                      isExpanded ? 'rotate-0' : '-rotate-90'
                    } ${
                      isActive
                        ? 'text-[#5C4E0E] dark:text-slate-700'
                        : 'text-white/60 group-hover:text-white'
                    }`}
                  />
                </span>
              </button>

              {isExpanded && node.children && (
                <div
                  className={`space-y-1 pt-0.5 ${
                    depth === 1 ? 'ml-3 pl-2.5 border-l border-white/12' : 'ml-3 pl-2 border-l border-white/10'
                  }`}
                >
                  {renderNavTree(node.children, Math.min(depth + 1, 3) as 1 | 2 | 3)}
                </div>
              )}
            </div>
          );
        }

        const isNodePending =
          clickedNodeId === node.id ||
          (isNavigating && pendingNavTarget?.nodeId === node.id) ||
          (isActive &&
            (suspenseLoadingCount > 0 ||
              activeLoadingKeys.includes(node.id as MasterSubmenuCacheKey)));

        const channelBadgeCount = getNodeBadgeCount(node, false);

        const iconColorClass = isActive
          ? 'text-[#3B2314] dark:text-[#0F172A]'
          : node.chatbotChannel
            ? node.chatbotChannel === 'whatsapp'
              ? 'text-emerald-300'
              : node.chatbotChannel === 'instagram'
                ? 'text-pink-300'
                : node.chatbotChannel === 'facebook'
                  ? 'text-sky-300'
                  : 'text-cyan-300'
            : 'text-[#F5D061]/85 dark:text-blue-200/80 group-hover:text-white';

        const dotColor = SUBITEM_DOT_COLORS[index % SUBITEM_DOT_COLORS.length];

        return (
          <button
            key={node.id}
            type="button"
            onClick={() => handleLeafSelect(node.id)}
            className={`group flex items-center justify-between gap-2 transition-all duration-300 ease-out cursor-pointer ${
              depth === 1 ? 'pl-3.5 py-2.5 text-[13px]' : 'pl-3 py-2 text-[12.5px]'
            } ${
              isActive
                ? 'w-full glass-sidebar-active-tab pr-4 font-bold'
                : depth === 1
                  ? 'mr-3 w-[calc(100%-0.75rem)] pr-3.5 rounded-full glass-sidebar-pill text-white/90 hover:text-white font-medium'
                  : 'mr-3 w-[calc(100%-0.75rem)] pr-3.5 rounded-2xl glass-sidebar-subpill text-white/80 hover:text-white font-medium'
            }`}
          >
            <span className="flex items-center gap-2.5 min-w-0">
              {depth >= 2 ? (
                <span className="relative flex items-center justify-center w-4 h-4 shrink-0">
                  <Icon className={`w-3.5 h-3.5 shrink-0 ${iconColorClass}`} />
                  {!isActive && (
                    <span
                      className={`absolute -left-2 w-1.5 h-1.5 rounded-full ${dotColor}`}
                      aria-hidden="true"
                    />
                  )}
                </span>
              ) : (
                <Icon className={`w-4 h-4 shrink-0 transition-colors ${iconColorClass}`} />
              )}
              <span className="truncate">{labelText}</span>
            </span>

            <span className="flex items-center gap-1.5 shrink-0">
              {channelBadgeCount > 0 && (
                <span
                  className={`inline-flex items-center justify-center min-w-[20px] h-[20px] px-1.5 rounded-full text-[10px] font-mono-num font-bold shadow-xs ${
                    isActive
                      ? 'bg-[#3B2314] text-[#F9A602] dark:bg-amber-400 dark:text-slate-950'
                      : 'bg-gradient-to-br from-amber-300 to-orange-500 text-slate-950'
                  }`}
                >
                  {channelBadgeCount}
                </span>
              )}
              {isNodePending && (
                <Loader2
                  className={`w-3.5 h-3.5 animate-spin shrink-0 ${
                    isActive ? 'text-[#3B2314] dark:text-[#0F172A]' : 'text-amber-300'
                  }`}
                  aria-label={t('loading')}
                />
              )}
            </span>
          </button>
        );
      });
  };

  // Top-level allowed nodes for Collapsed Pill Rail
  const collapsedTopNodes = useMemo(
    () =>
      moduleConfig.nodes.filter((node) => isNavNodeAllowed(node, allowedSet, allowedNavSet)),
    [moduleConfig.nodes, allowedSet, allowedNavSet]
  );

  // Active parent's allowed children for quick-jump colored dots in Collapsed Pill mode
  const collapsedActiveSubNodes = useMemo(() => {
    const activeParent = collapsedTopNodes.find(
      (n) =>
        n.children &&
        n.children.length > 0 &&
        (n.id === activeNavId || activeAncestors.has(n.id))
    );
    if (!activeParent?.children) return [];
    const leaves: ErpNavNode[] = [];
    const walk = (list: ErpNavNode[]) => {
      for (const item of list) {
        if (!isNavNodeAllowed(item, allowedSet, allowedNavSet)) continue;
        if (item.children && item.children.length > 0) {
          walk(item.children);
        } else {
          leaves.push(item);
        }
      }
    };
    walk(activeParent.children);
    return leaves.slice(0, 5);
  }, [collapsedTopNodes, activeNavId, activeAncestors, allowedSet, allowedNavSet]);

  const userInitials = getInitials(currentUser?.fullName, currentUser?.username);
  const userFullName = currentUser?.fullName || currentUser?.username || 'Pengguna';
  const userRoleOrEmail = currentUser
    ? getRoleLabel(currentUser.role) || currentUser.email || `@${currentUser.username}`
    : '';

  const dbStatusTitle = isSyncingToServer
    ? isEn
      ? 'Syncing Data...'
      : 'Menyinkronkan...'
    : dbConnected
      ? 'PostgreSQL Aktif'
      : isEn
        ? 'Local Mode'
        : 'Mode Lokal';

  const dbStatusSub = isSyncingToServer
    ? isEn
      ? 'Updating server'
      : 'Memperbarui server'
    : dbConnected
      ? isEn
        ? 'Live DB connected'
        : 'Sinkronisasi aktif'
      : isEn
        ? 'Offline cache'
        : 'Penyimpanan lokal';

  // ---------------- EXPANDED GLASS SIDEBAR CONTENT ----------------
  const renderExpandedContent = (isMobileDrawer = false) => (
    <div className="glass-sidebar-shell rounded-[28px] overflow-hidden flex h-full w-full text-[#FAF6EF] dark:text-white select-none">
      {/* Main Glass Column */}
      <div className="flex-1 min-w-0 flex flex-col h-full">
        {/* Top Brand + Collapse Button */}
        <div className="flex items-center justify-between gap-2 px-3.5 pt-4 pb-3">
          <button
            type="button"
            onClick={() => {
              returnToLauncher();
              onCloseMobile();
            }}
            title={t('openMainMenu')}
            className="flex items-center gap-2.5 min-w-0 text-left group focus:outline-none cursor-pointer"
          >
            <div className="p-0.5 rounded-full bg-white/15 ring-1 ring-white/25 shadow-md shrink-0">
              <ErpBrandLogo variant="sidebar-dark" className="w-9 h-9 text-sm rounded-full" />
            </div>
            <div className="min-w-0">
              <div className="font-display text-[13.5px] font-bold tracking-tight text-white group-hover:text-[#F5D061] dark:group-hover:text-sky-200 transition-colors truncate leading-tight">
                {t('brandTitle')}
              </div>
              <div className="text-[10.5px] font-medium text-[#F5D061]/90 dark:text-blue-200/75 truncate mt-0.5">
                {modText.title}
              </div>
            </div>
          </button>

          {isMobileDrawer ? (
            <button
              type="button"
              onClick={onCloseMobile}
              className="w-7 h-7 rounded-full glass-sidebar-pill flex items-center justify-center text-white/80 hover:text-white transition-colors shrink-0 cursor-pointer"
              aria-label="Close sidebar"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          ) : (
            <button
              type="button"
              onClick={onToggleDesktop}
              title={isEn ? 'Collapse sidebar' : 'Kecilkan sidebar'}
              aria-label={isEn ? 'Collapse sidebar' : 'Kecilkan sidebar'}
              className="w-7 h-7 rounded-full glass-sidebar-pill flex items-center justify-center text-white/80 hover:text-white transition-all duration-200 shrink-0 cursor-pointer"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
          )}
        </div>

        {/* Quick Search Input (Glass Pill + ⌘K Shortcut) */}
        <div className="px-3.5 pb-2.5">
          <div className="relative flex items-center rounded-full bg-white/[0.09] border border-white/[0.15] focus-within:border-white/35 focus-within:bg-white/[0.14] transition-all backdrop-blur-md">
            <Search className="w-3.5 h-3.5 text-white/60 absolute left-3 pointer-events-none" />
            <input
              ref={isMobileDrawer ? undefined : searchInputRef}
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={isEn ? 'Search...' : 'Cari menu...'}
              aria-label={isEn ? 'Search menu' : 'Cari menu'}
              className="w-full bg-transparent pl-8 pr-12 py-1.5 text-xs text-white placeholder:text-white/50 focus:outline-none"
            />
            {searchQuery ? (
              <button
                type="button"
                onClick={() => setSearchQuery('')}
                aria-label="Clear search"
                className="absolute right-2.5 p-0.5 rounded-full text-white/60 hover:text-white hover:bg-white/15 cursor-pointer"
              >
                <X className="w-3 h-3" />
              </button>
            ) : (
              <span className="absolute right-2.5 px-1.5 py-0.5 rounded-md bg-white/10 border border-white/15 text-[9.5px] font-mono-num font-semibold text-white/65 pointer-events-none">
                ⌘K
              </span>
            )}
          </div>
        </div>

        {/* Scrollable Contextual Navigation Tree (pr-0 so active white cutout meets right rail seamlessly) */}
        <nav
          className="flex-1 overflow-y-auto glass-sidebar-scroll pt-3.5 pb-5 pl-3 pr-0 space-y-1.5"
          aria-label={modText.title}
        >
          {filteredNodes.length > 0 ? (
            renderNavTree(filteredNodes, 1)
          ) : (
            <div className="mr-3 px-3.5 py-4 rounded-2xl bg-white/[0.06] border border-white/10 text-center text-xs text-white/65">
              {isEn ? 'No matching menu found.' : 'Menu tidak ditemukan.'}
            </div>
          )}

          {activeMenu === 'seting' && (
            <div className="pt-2.5 mt-2.5 border-t border-white/12">
              <button
                type="button"
                onClick={() => {
                  setActiveMenu('seting');
                  onCloseMobile();
                }}
                className="glass-sidebar-active-tab w-full flex items-center gap-2.5 pl-3.5 pr-4 py-2.5 text-[13px] font-bold transition-all duration-300 ease-out cursor-pointer"
              >
                <Settings className="w-4 h-4 shrink-0 text-[#3B2314] dark:text-[#0F172A]" />
                <span className="truncate">{t('settingsAccess')}</span>
              </button>
            </div>
          )}
        </nav>

        {/* Compact Glass Footer: Live Sync/DB Status + Active User Profile */}
        <div className="px-3.5 pb-3.5 pt-2.5 border-t border-white/10 space-y-2.5 shrink-0">
          {/* Status Card */}
          <div className="flex items-center gap-2.5 px-2.5 py-2 rounded-2xl bg-white/[0.07] border border-white/[0.11]">
            <div
              className={`w-8 h-8 rounded-full flex items-center justify-center shrink-0 ring-2 ${
                isSyncingToServer
                  ? 'bg-amber-400/15 ring-amber-400/80 text-amber-300'
                  : dbConnected
                    ? 'bg-emerald-400/15 ring-amber-400/80 text-amber-300'
                    : 'bg-white/10 ring-white/30 text-white/75'
              }`}
            >
              {isSyncingToServer ? (
                <RefreshCw className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Database className="w-3.5 h-3.5" />
              )}
            </div>
            <div className="min-w-0 leading-tight">
              <div className="text-[11.5px] font-semibold text-white truncate">
                {dbStatusTitle}
              </div>
              <div className="text-[10px] text-white/60 truncate mt-0.5">{dbStatusSub}</div>
            </div>
          </div>

          {/* Active User Account Row */}
          {currentUser && (
            <div className="flex items-center gap-2.5 px-1">
              <div className="relative shrink-0">
                <div className="w-9 h-9 rounded-full bg-gradient-to-br from-amber-300 via-orange-300 to-rose-300 text-slate-900 font-display font-bold text-xs flex items-center justify-center shadow-md ring-2 ring-white/25">
                  {userInitials}
                </div>
                <span
                  className="absolute -bottom-0.5 -right-0.5 w-2.5 h-2.5 rounded-full bg-emerald-400 ring-2 ring-[#24150B] dark:ring-[#0A1022]"
                  title="Online"
                />
              </div>
              <div className="min-w-0 leading-tight">
                <div className="text-xs font-semibold text-white truncate">{userFullName}</div>
                <div className="text-[10.5px] text-white/60 truncate mt-0.5">
                  {userRoleOrEmail}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Slim Bright White Vertical Edge Rail — Seamlessly merges with Liquid Cutout Active Tab */}
      <div
        className="w-[7px] shrink-0 bg-white/95 dark:bg-white shadow-[-2px_0_12px_rgba(255,255,255,0.22)]"
        aria-hidden="true"
      />
    </div>
  );

  // ---------------- COLLAPSED SLIM FLOATING GLASS PILL ----------------
  const collapsedContent = (
    <div className="glass-sidebar-shell rounded-[36px] flex flex-col items-center py-3 px-2 h-full w-full text-white select-none">
      {/* Top Logo Orb */}
      <button
        type="button"
        onClick={returnToLauncher}
        onMouseEnter={(e) => showCollapsedTooltip(e, t('brandTitle'), modText.title)}
        onMouseLeave={hideCollapsedTooltip}
        aria-label={t('openMainMenu')}
        className="p-0.5 rounded-full bg-white/15 ring-1 ring-white/25 shadow-md hover:scale-105 transition-transform cursor-pointer shrink-0"
      >
        <ErpBrandLogo variant="sidebar-dark" className="w-9 h-9 text-sm rounded-full" />
      </button>

      {/* Expand (>) Trigger */}
      <button
        type="button"
        onClick={onExpandDesktop}
        onMouseEnter={(e) =>
          showCollapsedTooltip(e, isEn ? 'Expand Sidebar' : 'Perluas Sidebar')
        }
        onMouseLeave={hideCollapsedTooltip}
        aria-label={isEn ? 'Expand sidebar' : 'Perluas sidebar'}
        className="mt-2 w-7 h-7 rounded-full glass-sidebar-pill flex items-center justify-center text-white/80 hover:text-white hover:scale-105 transition-all cursor-pointer shrink-0"
      >
        <ChevronRight className="w-3.5 h-3.5" />
      </button>

      {/* Quick Search Trigger (Expands & focuses search) */}
      <button
        type="button"
        onClick={() => {
          pendingFocusSearchRef.current = true;
          onExpandDesktop();
        }}
        onMouseEnter={(e) =>
          showCollapsedTooltip(e, isEn ? 'Search Menu' : 'Cari Menu', 'Ctrl+K / ⌘K')
        }
        onMouseLeave={hideCollapsedTooltip}
        aria-label={isEn ? 'Search menu' : 'Cari menu'}
        className="mt-2.5 w-10 h-10 rounded-full glass-sidebar-pill flex items-center justify-center text-white/80 hover:text-white hover:scale-105 transition-all cursor-pointer shrink-0"
      >
        <Search className="w-4 h-4" />
      </button>

      {/* Vertical Stack of Circular Menu Icons */}
      <nav
        className="flex-1 overflow-y-auto glass-sidebar-scroll flex flex-col items-center gap-2 py-3 w-full"
        aria-label={modText.title}
      >
        {collapsedTopNodes.map((node) => {
          const Icon = node.icon;
          const hasChildren = Boolean(node.children && node.children.length > 0);
          const isDirectActive = activeNavId === node.id && activeMenu !== 'seting';
          const isBranchActive = activeAncestors.has(node.id) && activeMenu !== 'seting';
          const isHighlighted = isDirectActive || isBranchActive;
          const labelText = tNav(node.id, node.label);
          const badgeCount = getNodeBadgeCount(node, false);

          return (
            <div key={node.id} className="relative flex items-center justify-center w-full">
              {isHighlighted && (
                <span
                  className="absolute left-0.5 w-1.5 h-1.5 rounded-full bg-white shadow-[0_0_8px_#ffffff]"
                  aria-hidden="true"
                />
              )}
              <button
                type="button"
                onClick={() => {
                  if (hasChildren) {
                    setExpandedIds((prev) => {
                      const next = new Set(prev);
                      next.add(node.id);
                      return next;
                    });
                    onExpandDesktop();
                    selectNavNode(currentModuleId, node.id);
                  } else {
                    handleLeafSelect(node.id);
                  }
                }}
                onMouseEnter={(e) =>
                  showCollapsedTooltip(
                    e,
                    labelText,
                    hasChildren
                      ? isEn
                        ? 'Click to expand submenu'
                        : 'Klik untuk buka submenu'
                      : undefined
                  )
                }
                onMouseLeave={hideCollapsedTooltip}
                aria-label={labelText}
                className={`relative w-11 h-11 rounded-full flex items-center justify-center transition-all duration-300 ease-out cursor-pointer ${
                  isHighlighted
                    ? 'bg-white text-[#5C4E0E] dark:text-[#0F172A] shadow-lg shadow-black/35 scale-105'
                    : 'glass-sidebar-pill text-white/85 hover:text-white hover:scale-105'
                }`}
              >
                <Icon className="w-[18px] h-[18px]" />
                {badgeCount > 0 && (
                  <span className="absolute -top-0.5 -right-0.5 min-w-[17px] h-[17px] px-1 rounded-full text-[9px] font-mono-num font-bold bg-gradient-to-br from-amber-300 to-orange-500 text-slate-950 flex items-center justify-center ring-2 ring-[#24150B] dark:ring-[#0C1429]">
                    {badgeCount}
                  </span>
                )}
              </button>
            </div>
          );
        })}

        {/* Colored Quick-Jump Submenu Dots (Matching Reference 2) */}
        {collapsedActiveSubNodes.length > 0 && (
          <div className="pt-2 mt-1 border-t border-white/12 flex flex-col items-center gap-2 w-full">
            {collapsedActiveSubNodes.map((sub, idx) => {
              const isSubActive = activeNavId === sub.id && activeMenu !== 'seting';
              const subLabel = tNav(sub.id, sub.label);
              const dotCls = SUBITEM_DOT_COLORS[idx % SUBITEM_DOT_COLORS.length];
              return (
                <button
                  key={sub.id}
                  type="button"
                  onClick={() => handleLeafSelect(sub.id)}
                  onMouseEnter={(e) => showCollapsedTooltip(e, subLabel)}
                  onMouseLeave={hideCollapsedTooltip}
                  aria-label={subLabel}
                  className={`relative w-7 h-7 rounded-xl flex items-center justify-center transition-all cursor-pointer ${
                    isSubActive
                      ? 'bg-white/20 ring-1 ring-white/40 scale-110'
                      : 'hover:bg-white/12'
                  }`}
                >
                  <span className={`w-2.5 h-2.5 rounded-full ${dotCls}`} />
                </button>
              );
            })}
          </div>
        )}

        {activeMenu === 'seting' && (
          <div className="relative flex items-center justify-center w-full pt-1">
            <span
              className="absolute left-0.5 w-1.5 h-1.5 rounded-full bg-white shadow-[0_0_8px_#ffffff]"
              aria-hidden="true"
            />
            <button
              type="button"
              onClick={() => setActiveMenu('seting')}
              onMouseEnter={(e) => showCollapsedTooltip(e, t('settingsAccess'))}
              onMouseLeave={hideCollapsedTooltip}
              aria-label={t('settingsAccess')}
              className="w-11 h-11 rounded-full bg-white text-[#5C4E0E] dark:text-[#0F172A] shadow-lg shadow-black/35 flex items-center justify-center cursor-pointer"
            >
              <Settings className="w-[18px] h-[18px]" />
            </button>
          </div>
        )}
      </nav>

      {/* Bottom Status Ring + User Avatar */}
      <div className="pt-2.5 border-t border-white/10 flex flex-col items-center gap-2.5 shrink-0">
        <div
          onMouseEnter={(e) => showCollapsedTooltip(e, dbStatusTitle, dbStatusSub)}
          onMouseLeave={hideCollapsedTooltip}
          className={`w-9 h-9 rounded-full flex items-center justify-center ring-2 ${
            isSyncingToServer
              ? 'bg-amber-400/15 ring-amber-400/80 text-amber-300'
              : dbConnected
                ? 'bg-white/10 ring-amber-400/85 text-amber-300'
                : 'bg-white/10 ring-white/30 text-white/75'
          }`}
        >
          {isSyncingToServer ? (
            <RefreshCw className="w-4 h-4 animate-spin" />
          ) : (
            <Database className="w-4 h-4" />
          )}
        </div>

        {currentUser && (
          <div
            onMouseEnter={(e) => showCollapsedTooltip(e, userFullName, userRoleOrEmail)}
            onMouseLeave={hideCollapsedTooltip}
            className="relative cursor-default"
          >
            <div className="w-9 h-9 rounded-full bg-gradient-to-br from-amber-300 via-orange-300 to-rose-300 text-slate-900 font-display font-bold text-xs flex items-center justify-center shadow-md ring-2 ring-white/25">
              {userInitials}
            </div>
            <span className="absolute -bottom-0.5 -right-0.5 w-2.5 h-2.5 rounded-full bg-emerald-400 ring-2 ring-[#24150B] dark:ring-[#0A1022]" />
          </div>
        )}
      </div>
    </div>
  );

  const tooltipPortal =
    !desktopOpen && tooltip && typeof document !== 'undefined'
      ? createPortal(
          <div
            style={{
              position: 'fixed',
              top: tooltip.top,
              left: tooltip.left,
              transform: 'translateY(-50%)',
              zIndex: 9999,
            }}
            className="pointer-events-none px-3 py-1.5 rounded-xl bg-slate-900/95 dark:bg-slate-900/95 border border-white/15 text-white shadow-xl backdrop-blur-md whitespace-nowrap"
          >
            <div className="text-xs font-semibold leading-tight">{tooltip.label}</div>
            {tooltip.subLabel && (
              <div className="text-[10px] text-slate-300 mt-0.5 leading-tight">
                {tooltip.subLabel}
              </div>
            )}
          </div>,
          document.body
        )
      : null;

  return (
    <>
      {/* Desktop Sticky Floating Glass Sidebar (Expanded 276px <-> Collapsed 84px Pill) */}
      <aside
        className={`hidden lg:flex shrink-0 lg:sticky lg:top-[53px] lg:h-[calc(100vh-53px)] z-20 no-print py-2.5 pl-2.5 pr-1 transition-all duration-300 ease-out ${
          desktopOpen ? 'w-[280px]' : 'w-[84px]'
        }`}
      >
        <div className="w-full h-full">
          {desktopOpen ? renderExpandedContent(false) : collapsedContent}
        </div>
      </aside>

      {/* Mobile Floating Glass Drawer Overlay */}
      {mobileOpen && (
        <div className="fixed inset-0 z-40 lg:hidden flex p-2.5 no-print">
          <div
            className="fixed inset-0 bg-slate-950/55 backdrop-blur-[2px]"
            onClick={onCloseMobile}
          />
          <div className="relative z-50 w-[280px] max-w-[85vw] h-full shadow-2xl">
            {renderExpandedContent(true)}
          </div>
        </div>
      )}

      {tooltipPortal}
    </>
  );
};
