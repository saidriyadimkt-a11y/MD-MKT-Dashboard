/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { Suspense, lazy, useEffect, useState } from 'react';
import { ShieldAlert, ChevronDown, ChevronRight } from 'lucide-react';
import { AuthProvider, useAuth } from './context/AuthContext';
import { LanguageProvider, useLanguage } from './context/LanguageContext';
import { RetailStoreProvider, useRetailStore } from './context/RetailStoreContext';
import { MasterCacheProvider, useMasterCache } from './context/MasterCacheContext';
import { ChatbotProvider } from './context/ChatbotContext';
import { ErrorBoundary } from './components/common/ErrorBoundary';
import { LoginView } from './components/auth/LoginView';
import { Sidebar } from './components/layout/Sidebar';
import { TopBar } from './components/layout/TopBar';
import { ToastContainer } from './components/common/ToastContainer';
import { GlobalRadarLoadingModal } from './components/common/GlobalRadarLoadingModal';
import { WorkspaceBlankCover } from './components/common/WorkspaceBlankCover';
import { MenuUtamaView } from './components/views/MenuUtamaView';
import {
  MasterSkeletonLoader,
  MasterSkeletonVariant,
} from './components/common/MasterSkeletonLoader';
import { MENU_LABELS } from './data/seedData';
import {
  ERP_MODULES,
  findNavNodeById,
  getEffectiveAllowedNavSet,
  isModuleAccessible,
  isNavNodeAllowed,
} from './data/erpNavigation';

const ModulePlaceholderView = lazy(() =>
  import('./components/views/ModulePlaceholderView').then((m) => ({
    default: m.ModulePlaceholderView,
  }))
);
const MonitoringFlushOutView = lazy(() =>
  import('./components/views/MonitoringFlushOutView').then((m) => ({
    default: m.MonitoringFlushOutView,
  }))
);
const MonitoringReturnView = lazy(() =>
  import('./components/views/MonitoringReturnView').then((m) => ({
    default: m.MonitoringReturnView,
  }))
);
const CampaignView = lazy(() =>
  import('./components/views/CampaignView').then((m) => ({
    default: m.CampaignView,
  }))
);
const DesignManagementView = lazy(() =>
  import('./components/views/DesignManagementView').then((m) => ({
    default: m.DesignManagementView,
  }))
);
const SalesPerformView = lazy(() =>
  import('./components/views/SalesPerformView').then((m) => ({
    default: m.SalesPerformView,
  }))
);
const ReportSpdStdApcView = lazy(() =>
  import('./components/views/ReportSpdStdApcView').then((m) => ({
    default: m.ReportSpdStdApcView,
  }))
);
const ReportStokView = lazy(() =>
  import('./components/views/ReportStokView').then((m) => ({
    default: m.ReportStokView,
  }))
);
const MonthlyReportPptxView = lazy(() =>
  import('./components/views/MonthlyReportPptxView').then((m) => ({
    default: m.MonthlyReportPptxView,
  }))
);
const MonitoringUploadView = lazy(() =>
  import('./components/views/MonitoringUploadView').then((m) => ({
    default: m.MonitoringUploadView,
  }))
);
const AiAnalisaView = lazy(() =>
  import('./components/views/AiAnalisaView').then((m) => ({
    default: m.AiAnalisaView,
  }))
);
const MasterView = lazy(() =>
  import('./components/views/MasterView').then((m) => ({
    default: m.MasterView,
  }))
);
const MasterTargetView = lazy(() =>
  import('./components/views/MasterTargetView').then((m) => ({
    default: m.MasterTargetView,
  }))
);
const MasterSubmenuImportView = lazy(() =>
  import('./components/views/MasterSubmenuImportView').then((m) => ({
    default: m.MasterSubmenuImportView,
  }))
);
const MasterKalenderView = lazy(() =>
  import('./components/views/MasterKalenderView').then((m) => ({
    default: m.MasterKalenderView,
  }))
);
const SetingView = lazy(() =>
  import('./components/views/SetingView').then((m) => ({
    default: m.SetingView,
  }))
);
const ReportMemberView = lazy(() =>
  import('./components/views/ReportMemberView').then((m) => ({
    default: m.ReportMemberView,
  }))
);
const SimulasiPromoView = lazy(() =>
  import('./components/views/SimulasiPromoView').then((m) => ({
    default: m.SimulasiPromoView,
  }))
);
const ReportPromoView = lazy(() =>
  import('./components/views/ReportPromoView').then((m) => ({
    default: m.ReportPromoView,
  }))
);
const SimulasiHargaView = lazy(() =>
  import('./components/views/SimulasiHargaView').then((m) => ({
    default: m.SimulasiHargaView,
  }))
);
const TargetGmView = lazy(() =>
  import('./components/views/TargetGmView').then((m) => ({
    default: m.TargetGmView,
  }))
);
const SimulasiTargetView = lazy(() =>
  import('./components/views/SimulasiTargetView').then((m) => ({
    default: m.SimulasiTargetView,
  }))
);
const ForecastView = lazy(() =>
  import('./components/views/ForecastView').then((m) => ({
    default: m.ForecastView,
  }))
);
const ReportGmView = lazy(() =>
  import('./components/views/ReportGmView').then((m) => ({
    default: m.ReportGmView,
  }))
);
const MasterTagProductView = lazy(() =>
  import('./components/views/MasterTagProductView').then((m) => ({
    default: m.MasterTagProductView,
  }))
);
const ChatbotChannelView = lazy(() =>
  import('./components/views/ChatbotChannelView').then((m) => ({
    default: m.ChatbotChannelView,
  }))
);
const ChatbotSettingsView = lazy(() =>
  import('./components/views/ChatbotSettingsView').then((m) => ({
    default: m.ChatbotSettingsView,
  }))
);
const EventManagementView = lazy(() =>
  import('./components/views/EventManagementView').then((m) => ({
    default: m.EventManagementView,
  }))
);
const ProgramActivityView = lazy(() =>
  import('./components/views/ProgramActivityView').then((m) => ({
    default: m.ProgramActivityView,
  }))
);
const MarketplaceReportSalesView = lazy(() =>
  import('./components/views/MarketplaceReportSalesView').then((m) => ({
    default: m.MarketplaceReportSalesView,
  }))
);
const MarketplaceDailySalesView = lazy(() =>
  import('./components/views/MarketplaceDailySalesView').then((m) => ({
    default: m.MarketplaceDailySalesView,
  }))
);
const MarketingDashboardView = lazy(() =>
  import('./components/views/MarketingDashboardView').then((m) => ({
    default: m.MarketingDashboardView,
  }))
);
const DigitalMarketingMetaView = lazy(() =>
  import('./components/views/DigitalMarketingMetaView').then((m) => ({
    default: m.DigitalMarketingMetaView,
  }))
);
const DigitalMarketingTikTokView = lazy(() =>
  import('./components/views/DigitalMarketingTikTokView').then((m) => ({
    default: m.DigitalMarketingTikTokView,
  }))
);
const DigitalMarketingGoogleView = lazy(() =>
  import('./components/views/DigitalMarketingGoogleView').then((m) => ({
    default: m.DigitalMarketingGoogleView,
  }))
);
const PurchaseOrderView = lazy(() =>
  import('./components/views/PurchaseOrderView').then((m) => ({
    default: m.PurchaseOrderView,
  }))
);
const ProductView = lazy(() =>
  import('./components/views/ProductView').then((m) => ({
    default: m.ProductView,
  }))
);
const MinorMpkmView = lazy(() =>
  import('./components/views/MinorMpkmView').then((m) => ({
    default: m.MinorMpkmView,
  }))
);
const KpiView = lazy(() =>
  import('./components/views/KpiView').then((m) => ({
    default: m.KpiView,
  }))
);
const BudgetFinanceView = lazy(() =>
  import('./components/views/BudgetFinanceView').then((m) => ({
    default: m.BudgetFinanceView,
  }))
);

const WorkspaceSuspenseFallback: React.FC<{
  variant?: MasterSkeletonVariant;
  label?: string;
}> = ({ variant = 'generic', label = 'Memuat Halaman...' }) => {
  const { beginSuspenseLoading, endSuspenseLoading } = useMasterCache();

  useEffect(() => {
    beginSuspenseLoading();
    return () => {
      endSuspenseLoading();
    };
  }, [beginSuspenseLoading, endSuspenseLoading]);

  return <MasterSkeletonLoader variant={variant} label={label} />;
};

const DashboardShell: React.FC = () => {
  const { authReady } = useAuth();
  const { t, tModule, tNav } = useLanguage();
  const { activeMenu, activeModule, activeNavId, currentUser, openModule } =
    useRetailStore();
  const [desktopSidebarOpen, setDesktopSidebarOpen] = useState(true);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [restrictedMenuOpen, setRestrictedMenuOpen] = useState(false);

  const isLauncher = activeModule === null && activeMenu === 'menu-utama';
  const activeNode =
    activeModule && activeNavId ? findNavNodeById(activeModule, activeNavId) : null;

  useEffect(() => {
    if (!currentUser) {
      document.title = `Login — ${t('brandTitle')}`;
      return;
    }
    if (isLauncher) {
      document.title = t('brandTitle');
      return;
    }
    if (activeMenu === 'seting') {
      document.title = `${tModule('master').title} — ${t('settingsAccess')}`;
      return;
    }
    if (activeModule && activeNode) {
      document.title = `${tModule(activeModule).title} — ${tNav(activeNode.id, activeNode.label)}`;
      return;
    }
    document.title = MENU_LABELS[activeMenu] || t('brandTitle');
  }, [activeMenu, activeModule, activeNode, currentUser, isLauncher, t, tModule, tNav]);

  if (!authReady) {
    return (
      <div className="min-h-screen bg-[#FAF6EF] dark:bg-[#0B1021] text-[#3B2314] dark:text-slate-100 flex items-center justify-center p-6">
        <div className="text-sm font-medium text-[#7A6A22] dark:text-slate-400">
          {t('checkingSession')}
        </div>
      </div>
    );
  }

  if (!currentUser) {
    return (
      <>
        <LoginView />
        <ToastContainer />
      </>
    );
  }

  const allowedMenus = currentUser.permissions.allowedMenus;
  const allowedSet = new Set(allowedMenus);
  const allowedNavSet = getEffectiveAllowedNavSet(currentUser.permissions);

  const handleToggleSidebar = () => {
    if (typeof window !== 'undefined' && window.innerWidth >= 1024) {
      setDesktopSidebarOpen((prev) => !prev);
    } else {
      setMobileMenuOpen((prev) => !prev);
    }
  };

  const suspenseVariant: MasterSkeletonVariant =
    activeMenu === 'master-kalender' || activeNavId === 'mst-kalender'
      ? 'master-kalender'
      : activeMenu === 'monitoring-upload' || activeNavId === 'mst-monitoring'
        ? 'master-monitoring'
        : activeModule === 'master'
          ? 'master-table'
          : 'generic';

  const suspenseLabel = activeNode
    ? `${t('loading')} ${tNav(activeNode.id, activeNode.label)}`
    : t('loading');

  const accessibleMainMenus = ERP_MODULES.filter((mod) =>
    isModuleAccessible(mod.id, allowedMenus, currentUser.permissions.allowedNavIds)
  );

  const renderRestrictedView = () => (
    <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-8 text-center max-w-lg mx-auto mt-10 space-y-3">
      <div className="w-11 h-11 rounded-full bg-amber-50 dark:bg-amber-950/50 text-amber-600 dark:text-amber-400 flex items-center justify-center mx-auto">
        <ShieldAlert className="w-5 h-5" />
      </div>
      <h2 className="font-display text-lg font-bold text-[#3B2314] dark:text-white">
        {t('restrictedTitle')}
      </h2>
      <p className="text-sm text-[#6B4E31] dark:text-slate-400">
        <strong>@{currentUser.username}</strong> {t('restrictedDesc')}
      </p>
      <div className="relative inline-block text-left">
        <button
          type="button"
          onClick={() => setRestrictedMenuOpen((v) => !v)}
          className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold transition-colors"
        >
          <span>{t('selectMainMenu')}</span>
          <ChevronDown className="w-3.5 h-3.5" />
        </button>
        {restrictedMenuOpen && (
          <div className="mt-2 w-64 mx-auto rounded-xl bg-white dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700 shadow-lg py-1.5 z-30">
            <div className="px-3 py-1 text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
              {t('appSwitcherTitle')}
            </div>
            {accessibleMainMenus.map((mod) => {
              const mt = tModule(mod.id);
              return (
                <button
                  key={mod.id}
                  type="button"
                  onClick={() => {
                    setRestrictedMenuOpen(false);
                    openModule(mod.id);
                  }}
                  className="w-full flex items-center justify-between px-3 py-2 text-xs font-semibold text-[#3B2314] dark:text-slate-200 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors text-left"
                >
                  <span className="truncate">{mt.title}</span>
                  <ChevronRight className="w-3.5 h-3.5 text-[#8C6D46] dark:text-slate-500 shrink-0" />
                </button>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );

  const renderActiveView = () => {
    if (isLauncher) {
      return <MenuUtamaView />;
    }

    if (activeMenu === 'seting') {
      const canSet = allowedMenus.includes('seting') || allowedNavSet.has('seting');
      return canSet ? <SetingView /> : renderRestrictedView();
    }

    if (activeModule && activeNode && !isNavNodeAllowed(activeNode, allowedSet, allowedNavSet)) {
      return renderRestrictedView();
    }

    // Rule #5: Clicking ANY parent menu (menu induk with children) displays the Blank Cover
    if (activeModule && activeNode && activeNode.children && activeNode.children.length > 0) {
      return <WorkspaceBlankCover moduleId={activeModule} node={activeNode} />;
    }

    // If inside a module with no leaf selected yet, show Blank Cover cleanly
    if (activeModule && !activeNode && activeMenu === 'menu-utama') {
      return <WorkspaceBlankCover moduleId={activeModule} node={null} />;
    }

    if (activeModule && activeNode && !activeNode.targetMenu) {
      if (activeNode.isChatbotSettings) {
        return <ChatbotSettingsView />;
      }
      if (activeNode.chatbotChannel) {
        return (
          <ChatbotChannelView
            key={activeNode.chatbotChannel}
            channel={activeNode.chatbotChannel}
          />
        );
      }
      if (activeNode.masterDatasetKind) {
        return (
          <MasterSubmenuImportView
            key={activeNode.masterDatasetKind}
            kind={activeNode.masterDatasetKind}
          />
        );
      }
      if (activeNode.id === 'mp-report-sales') {
        return <MarketplaceReportSalesView key="mp-sales" initialTab="sales" />;
      }
      if (activeNode.id === 'mp-report-daily-sales') {
        return <MarketplaceDailySalesView />;
      }
      if (activeNode.id === 'crm-event-proposal') {
        return <EventManagementView key="event-proposal" mode="proposal" />;
      }
      if (activeNode.id === 'crm-event-jadwal') {
        return <EventManagementView key="event-schedule" mode="schedule" />;
      }
      if (activeNode.id === 'crm-event-report') {
        return <EventManagementView key="event-report" mode="report" />;
      }
      if (activeNode.id === 'crm-program-activity') {
        return <ProgramActivityView />;
      }
      if (activeNode.id === 'crm-design-proposal') {
        return <DesignManagementView key="design-proposal" mode="proposal" />;
      }
      if (activeNode.id === 'crm-design-schedule') {
        return <DesignManagementView key="design-schedule" mode="schedule" />;
      }
      if (activeNode.id === 'crm-design-report') {
        return <DesignManagementView key="design-report" mode="report" />;
      }
      if (activeNode.id === 'crm-campaign-pengajuan') {
        return <CampaignView key="campaign-submission" mode="submission" />;
      }
      if (activeNode.id === 'crm-campaign-monitoring') {
        return <CampaignView key="campaign-monitoring" mode="monitoring" />;
      }
      if (activeNode.id === 'crm-campaign-report') {
        return <CampaignView key="campaign-report" mode="report" />;
      }
      if (activeNode.id === 'inv-flush-out-food' || activeNode.id === 'inv-flush-out') {
        return <MonitoringFlushOutView key="flush-out-food" mode="food" />;
      }
      if (activeNode.id === 'inv-flush-out-nonfood') {
        return <MonitoringFlushOutView key="flush-out-nonfood" mode="non-food" />;
      }
      if (activeNode.id === 'inv-monitoring-return') {
        return <MonitoringReturnView />;
      }
      return <ModulePlaceholderView moduleId={activeModule} node={activeNode} />;
    }

    const allowedByActiveNode = Boolean(
      activeModule && activeNode && isNavNodeAllowed(activeNode, allowedSet, allowedNavSet)
    );
    if (activeMenu !== 'menu-utama' && !allowedMenus.includes(activeMenu) && !allowedByActiveNode) {
      return renderRestrictedView();
    }

    switch (activeMenu) {
      case 'sales-perform':
        return <SalesPerformView />;
      case 'report-gm':
        return <ReportGmView />;
      case 'report-spd-std-apc':
        return <ReportSpdStdApcView />;
      case 'report-stok': {
        const stockTab = activeNode?.stockTab;
        return (
          <ReportStokView
            key={`report-stok-${stockTab ?? 'all'}`}
            lockedTab={stockTab}
          />
        );
      }
      case 'inv-product-view':
        return <ProductView />;
      case 'inv-mino-pkm':
        return <MinorMpkmView />;
      case 'inv-po-jwp':
        return <PurchaseOrderView key="po-jwp" mode="jwp" />;
      case 'inv-po-monitoring':
        return <PurchaseOrderView key="po-monitoring" mode="monitoring" />;
      case 'inv-po-report':
        return <PurchaseOrderView key="po-report" mode="report" />;
      case 'inv-forecast':
        return <ForecastView />;
      case 'report-monthly-pptx':
        return <MonthlyReportPptxView />;
      case 'monitoring-upload':
        return <MonitoringUploadView />;
      case 'ai-analisis':
        return <AiAnalisaView />;
      case 'master':
        return <MasterView key={activeNavId || activeMenu} />;
      case 'master-target': {
        const ch = activeNode?.targetChannel ?? 'store';
        const subMenu: 'annual' | 'daily' = activeNavId?.endsWith('-daily') ? 'daily' : 'annual';
        return <MasterTargetView key={`master-target-${ch}`} channel={ch} initialSubMenu={subMenu} />;
      }
      case 'master-tag-product':
        return <MasterTagProductView />;
      case 'master-kalender':
        return <MasterKalenderView />;
      case 'marketing-dashboard':
        return <MarketingDashboardView />;
      case 'dm-meta':
        return <DigitalMarketingMetaView />;
      case 'dm-tiktok':
        return <DigitalMarketingTikTokView />;
      case 'dm-google':
        return <DigitalMarketingGoogleView />;
      case 'report-member':
        return <ReportMemberView />;
      case 'report-promo':
        return <ReportPromoView />;
      case 'simulasi-promo':
        return <SimulasiPromoView />;
      case 'simulasi-harga':
        return <SimulasiHargaView />;
      case 'target-gm':
        return <TargetGmView />;
      case 'simulasi-target': {
        const ch = activeNode?.targetChannel ?? 'store';
        return <SimulasiTargetView key={`simulasi-target-${ch}`} channel={ch} />;
      }
      case 'kpi':
        return <KpiView />;
      case 'budget-finance': {
        const sec =
          activeNode?.id === 'bf-weekly'
            ? 'weekly'
            : activeNode?.id === 'bf-disbursement'
            ? 'disbursement'
            : activeNode?.id === 'bf-lpj'
            ? 'lpj'
            : activeNode?.id === 'bf-report'
            ? 'report'
            : 'master';
        return <BudgetFinanceView activeSection={sec} />;
      }
      default:
        return <MenuUtamaView />;
    }
  };

  const isFullBleedChat = Boolean(
    activeModule && activeNode && !activeNode.targetMenu && activeNode.chatbotChannel
  );

  return (
    <div
      className={`${
        isFullBleedChat ? 'h-screen overflow-hidden' : 'min-h-screen'
      } flex flex-col bg-[#FAF6EF] dark:bg-[#0B1021] text-slate-900 dark:text-slate-100`}
    >
      <TopBar
        onToggleSidebar={handleToggleSidebar}
        sidebarVisible={desktopSidebarOpen}
        isLauncher={isLauncher}
      />

      {isLauncher ? (
        <main className="flex-1 flex flex-col w-full print-full">
          {renderActiveView()}
        </main>
      ) : (
        <div className={`flex-1 flex min-w-0 ${isFullBleedChat ? 'min-h-0 overflow-hidden' : ''}`}>
          <Sidebar
            desktopOpen={desktopSidebarOpen}
            mobileOpen={mobileMenuOpen}
            onCloseMobile={() => setMobileMenuOpen(false)}
          />
          <main
            className={
              isFullBleedChat
                ? 'erp-workspace flex-1 min-w-0 min-h-0 flex flex-col p-0 w-full print-full bg-[#FAF6EF] dark:bg-[#0B1021] overflow-hidden'
                : 'erp-workspace flex-1 min-w-0 p-4 sm:p-6 lg:p-7 max-w-[1440px] w-full mx-auto print-full bg-[#FAF6EF] dark:bg-[#0B1021]'
            }
          >
            <Suspense
              fallback={
                <WorkspaceSuspenseFallback variant={suspenseVariant} label={suspenseLabel} />
              }
            >
              {renderActiveView()}
            </Suspense>
          </main>
        </div>
      )}

      <ToastContainer />
    </div>
  );
};

export default function App() {
  return (
    <ErrorBoundary>
      <LanguageProvider>
        <AuthProvider>
          <RetailStoreProvider>
            <MasterCacheProvider>
              <ChatbotProvider>
                <DashboardShell />
                <GlobalRadarLoadingModal />
              </ChatbotProvider>
            </MasterCacheProvider>
          </RetailStoreProvider>
        </AuthProvider>
      </LanguageProvider>
    </ErrorBoundary>
  );
}
